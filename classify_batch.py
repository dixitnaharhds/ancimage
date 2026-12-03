"""
Document-type classification with the Gemini Files API + Batch API.

Flow
  1. Upload every image in the input folder to Gemini file storage (Files API) -> file URI.
     URIs are cached in <out>/uploads.json and reused for 46 h (Gemini keeps files 48 h).
  2. Write one request per image to <out>/batch_requests.jsonl
     (system + user text from the prompt file, image referenced by its file URI).
  3. Upload the JSONL and submit it as a Gemini Batch job (state saved to <out>/batch_state.json).
  4. Poll until the job finishes, download the results, write <out>/classification.xlsx
     (+ accuracy vs. ground truth when a ground-truth file is given / found).

Usage
  python classify_batch.py                 # steps 1-4
  python classify_batch.py --dry-run       # steps 1-2 offline with placeholder URIs (no API calls)
  python classify_batch.py --submit-only   # steps 1-3, then exit (collect later with --resume)
  python classify_batch.py --resume        # step 4 for the batch saved in batch_state.json

Needs GEMINI_API_KEY (and optionally GEMINI_MODEL) in the .env file next to this script.
"""

import argparse
import json
import os
import re
import sys
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

from dotenv import load_dotenv
from openpyxl import Workbook, load_workbook

HERE = Path(__file__).resolve().parent
load_dotenv(HERE / ".env")

DEFAULT_PROMPT = HERE / "message_classification.json"
DEFAULT_IMAGES = Path("/workspace/Ancestry-Data/Gemini-testing-3/63611.IDX.002")
DEFAULT_OUT = HERE / "classify_output"
DEFAULT_GT = HERE / "gt.xlsx"
DEFAULT_MODEL = os.environ.get("GEMINI_MODEL", "gemini-3.5-flash-lite")
DEFAULT_THINKING = "minimal"     # Gemini thinking level: minimal | low | medium | high ("none" = omit)

IMAGE_MIME = {".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".png": "image/png",
              ".webp": "image/webp", ".tif": "image/tiff", ".tiff": "image/tiff"}
CLASSES = ["Birth", "Marriage", "Death", "Mixed", "Member List", "Coverpage", "Capture",
           "Page 2", "Index", "Bad", "Duplicate", "Target"]
URI_MAX_AGE = 46 * 3600          # Gemini deletes uploaded files after 48 h
POLL_SECONDS = 30
UPLOAD_WORKERS = 8


# ── Prompt ──────────────────────────────────────────────────────────────────
def load_prompt(path):
    """(system text, user text) from a [{"role": ..., "content": ...}] JSON file."""
    raw = path.read_text(encoding="utf-8").lstrip("﻿​ \r\n")   # tolerate BOM / zero-width char
    msgs = {m["role"]: m["content"] for m in json.loads(raw)}
    if "system" not in msgs or "user" not in msgs:
        sys.exit(f"{path} must contain a 'system' and a 'user' message")
    return msgs["system"], msgs["user"]


def build_request(system_text, user_text, uri, mime, temperature, thinking_level=DEFAULT_THINKING):
    """Prompt text first, then the page image (the prompt ends with '### Document')."""
    gen = {"temperature": temperature, "response_mime_type": "application/json"}
    if thinking_level and thinking_level != "none":
        gen["thinking_config"] = {"thinking_level": thinking_level}
    return {
        "system_instruction": {"parts": [{"text": system_text}]},
        "contents": [{"role": "user", "parts": [
            {"text": user_text},
            {"file_data": {"file_uri": uri, "mime_type": mime}},
        ]}],
        "generation_config": gen,
    }


def list_images(folder):
    return sorted(p for p in folder.iterdir() if p.is_file() and p.suffix.lower() in IMAGE_MIME)


# ── Step 1: upload images ───────────────────────────────────────────────────
def upload_images(client, images, out_dir):
    cache_file = out_dir / "uploads.json"
    cache = json.loads(cache_file.read_text(encoding="utf-8")) if cache_file.exists() else {}
    now = time.time()

    def fresh(p):
        c = cache.get(str(p))
        return c and now - c["uploaded_at"] < URI_MAX_AGE and c["size"] == p.stat().st_size

    todo = [p for p in images if not fresh(p)]
    print(f"Step 1: {len(images) - len(todo)} images already uploaded, uploading {len(todo)} ...")

    def up(p):
        f = client.files.upload(file=str(p), config={"mime_type": IMAGE_MIME[p.suffix.lower()],
                                                     "display_name": p.name[:120]})
        return p, f.uri

    with ThreadPoolExecutor(UPLOAD_WORKERS) as pool:
        for i, (p, uri) in enumerate(pool.map(up, todo), 1):
            cache[str(p)] = {"uri": uri, "uploaded_at": time.time(), "size": p.stat().st_size}
            print(f"  [{i}/{len(todo)}] {p.name} -> {uri}")
            cache_file.write_text(json.dumps(cache, indent=2), encoding="utf-8")
    return {p: cache[str(p)]["uri"] for p in images}


# ── Step 2: JSONL ───────────────────────────────────────────────────────────
def write_jsonl(images, uris, system_text, user_text, out_dir, temperature, thinking_level):
    jsonl = out_dir / "batch_requests.jsonl"
    with jsonl.open("w", encoding="utf-8") as fh:
        for p in images:
            req = build_request(system_text, user_text, uris[p], IMAGE_MIME[p.suffix.lower()],
                                temperature, thinking_level)
            fh.write(json.dumps({"key": p.name, "request": req}, ensure_ascii=False) + "\n")
    print(f"Step 2: wrote {jsonl} ({len(images)} requests)")
    return jsonl


# ── Step 3: submit batch ────────────────────────────────────────────────────
def submit_batch(client, jsonl, images, model, out_dir, prompt_path):
    src = client.files.upload(file=str(jsonl), config={"mime_type": "jsonl",
                                                       "display_name": f"classify-{int(time.time())}"})
    job = client.batches.create(model=model, src=src.name,
                                config={"display_name": f"classify-{int(time.time())}"})
    state = {"batch_name": job.name, "model": model, "prompt": str(prompt_path),
             "images": [p.name for p in images], "submitted_at": time.strftime("%Y-%m-%d %H:%M:%S")}
    (out_dir / "batch_state.json").write_text(json.dumps(state, indent=2), encoding="utf-8")
    print(f"Step 3: submitted batch {job.name} (model {model})")
    return state


# ── Step 4: collect ─────────────────────────────────────────────────────────
def wait_for(client, batch_name):
    done = {"JOB_STATE_SUCCEEDED", "JOB_STATE_FAILED", "JOB_STATE_CANCELLED", "JOB_STATE_EXPIRED"}
    while True:
        job = client.batches.get(name=batch_name)
        state = job.state.name if hasattr(job.state, "name") else str(job.state)
        print(f"  {time.strftime('%H:%M:%S')} batch state: {state}")
        if state in done:
            return job, state
        time.sleep(POLL_SECONDS)


def parse_answer(result):
    """dict with page_class / class_confidence / visible_documents / rule_applied (or an error)."""
    if result.get("error"):
        return {"page_class": "ERROR", "error": json.dumps(result["error"])[:300]}
    try:
        parts = result["response"]["candidates"][0]["content"]["parts"]
        text = "".join(p.get("text", "") for p in parts if not p.get("thought")).strip()
        text = re.sub(r"^```(?:json)?\s*|\s*```$", "", text)
        ans = json.loads(text)
        if isinstance(ans, list):
            ans = ans[0]
        if ans.get("page_class") not in CLASSES:
            ans["error"] = f"unknown class {ans.get('page_class')!r}"
            ans["page_class"] = "ERROR"
        return ans
    except (KeyError, IndexError, TypeError, AttributeError, json.JSONDecodeError) as e:
        return {"page_class": "ERROR", "error": f"{type(e).__name__}: {e}"[:300]}


def load_ground_truth(path):
    """{file stem: doctype} from an xlsx whose first two columns are file name and doctype."""
    if not path or not path.is_file():
        return {}
    ws = load_workbook(path, read_only=True).active
    gt = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row and row[0] and row[1]:
            gt[Path(str(row[0]).strip()).stem] = str(row[1]).strip()
    return gt


def collect(client, state, out_dir, gt_path):
    print("Step 4: waiting for the batch ...")
    job, status = wait_for(client, state["batch_name"])
    if status != "JOB_STATE_SUCCEEDED":
        sys.exit(f"Batch ended with {status}: {getattr(job, 'error', '')}")

    raw = client.files.download(file=job.dest.file_name).decode("utf-8")
    (out_dir / "batch_results.jsonl").write_text(raw, encoding="utf-8")

    answers = {}
    for line in raw.splitlines():
        if line.strip():
            r = json.loads(line)
            answers[r.get("key")] = parse_answer(r)

    gt = load_ground_truth(gt_path)
    wb = Workbook()
    ws = wb.active
    ws.title = "Classification"
    header = ["File Name", "Class", "Confidence", "Rule Applied", "Visible Documents", "Error"]
    if gt:
        header[2:2] = ["Ground Truth", "Match"]
    ws.append(header)

    correct = scored = 0
    confusion = {}
    for name in state["images"]:
        a = answers.get(name, {"page_class": "ERROR", "error": "no result line"})
        pred = a.get("page_class", "ERROR")
        row = [name, pred, a.get("class_confidence"), a.get("rule_applied"),
               a.get("visible_documents") if isinstance(a.get("visible_documents"), str)
               else json.dumps(a.get("visible_documents"), ensure_ascii=False),
               a.get("error")]
        truth = gt.get(Path(name).stem)
        if gt:
            ok = truth is not None and pred == truth
            row[2:2] = [truth, "Y" if ok else "N"]
            if truth is not None:
                scored += 1
                correct += ok
                if not ok:
                    confusion[(truth, pred)] = confusion.get((truth, pred), 0) + 1
        ws.append(row)
    for col, width in zip("ABCDEFGHI", [32, 14, 14, 7, 11, 34, 90, 40]):
        ws.column_dimensions[col].width = width
    xlsx = out_dir / "classification.xlsx"
    wb.save(xlsx)

    counts = {}
    for a in answers.values():
        counts[a.get("page_class")] = counts.get(a.get("page_class"), 0) + 1
    print(f"Wrote {xlsx}")
    print("Predicted class counts:", ", ".join(f"{k}={v}" for k, v in sorted(counts.items())))
    if scored:
        print(f"Accuracy vs {gt_path.name}: {correct}/{scored} = {correct / scored:.1%}")
        for (t, p), n in sorted(confusion.items(), key=lambda x: -x[1]):
            print(f"  truth {t:<12} -> predicted {p:<12} x{n}")


# ── Main ────────────────────────────────────────────────────────────────────
def main():
    ap = argparse.ArgumentParser(description="Gemini Files API + Batch API page classification")
    ap.add_argument("--prompt", type=Path, default=DEFAULT_PROMPT, help="prompt JSON (system + user)")
    ap.add_argument("--images", type=Path, default=DEFAULT_IMAGES, help="folder of images to classify")
    ap.add_argument("--out", type=Path, default=DEFAULT_OUT, help="output folder")
    ap.add_argument("--gt", type=Path, default=DEFAULT_GT, help="ground-truth xlsx (optional)")
    ap.add_argument("--model", default=DEFAULT_MODEL)
    ap.add_argument("--temperature", type=float, default=0.0)
    ap.add_argument("--thinking-level", default=DEFAULT_THINKING,
                    choices=["minimal", "low", "medium", "high", "none"],
                    help="Gemini thinking level (default: minimal; 'none' leaves it to the model default)")
    mode = ap.add_mutually_exclusive_group()
    mode.add_argument("--dry-run", action="store_true", help="build the JSONL offline, no API calls")
    mode.add_argument("--submit-only", action="store_true", help="upload + submit, do not wait")
    mode.add_argument("--resume", action="store_true", help="collect the batch in batch_state.json")
    args = ap.parse_args()

    args.out.mkdir(parents=True, exist_ok=True)
    system_text, user_text = load_prompt(args.prompt)
    images = list_images(args.images)
    if not images:
        sys.exit(f"No images found in {args.images}")
    print(f"{len(images)} images in {args.images} | prompt {args.prompt.name} | model {args.model} | thinking {args.thinking_level}")

    if args.dry_run:
        uris = {p: f"<file URI of {p.name}>" for p in images}
        write_jsonl(images, uris, system_text, user_text, args.out, args.temperature, args.thinking_level)
        return

    api_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not api_key or api_key == "your-key-here":
        sys.exit(f"Set GEMINI_API_KEY in {HERE / '.env'}")
    from google import genai
    client = genai.Client(api_key=api_key)

    if args.resume:
        state = json.loads((args.out / "batch_state.json").read_text(encoding="utf-8"))
    else:
        uris = upload_images(client, images, args.out)
        jsonl = write_jsonl(images, uris, system_text, user_text, args.out, args.temperature, args.thinking_level)
        state = submit_batch(client, jsonl, images, args.model, args.out, args.prompt)
        if args.submit_only:
            print("Submitted. Collect later with: python classify_batch.py --resume")
            return
    collect(client, state, args.out, args.gt)


if __name__ == "__main__":
    main()

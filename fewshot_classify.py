"""
Doctype classification for project 63611.IDX.002 with Gemini (Files API + Batch API),
with every run kept as a separate, named experiment.

Prompt
  The default prompt (PROMPT_SYSTEM / PROMPT_USER below) is written like the project's
  Conversion Instructions (63611.IDX.002 - CI.xlsx): the CI doctype descriptions verbatim, then
  "Select when" / "Do NOT select" rules, the visibility rule for stacked banns papers, and one
  fixed decision order. `--prompt file.json` ([{"role": "system"...}, {"role": "user"...}]) runs
  any other prompt instead. `--examples ci` adds the CI example screenshots (few-shot).

Experiments
  Each run gets an id  <YYYYmmdd-HHMMSS>[_<tag>]_<suffix>   (suffix defaults to "nirmal")
    fewshot_runs/<run id>/   config.json, prompt.md, batch_requests.jsonl, batch_results.jsonl,
                             batch_state.json, summary.json,
                             63611.IDX.002 - Fewshot Classification_<run id>.xlsx
    logs/<run id>.log        full console log of the run
    logs/experiments.csv     one line per finished run (settings + accuracy) to compare runs

Usage
  python fewshot_classify.py                          # new run, default settings
  python fewshot_classify.py --tag v1 --votes 3 --temperature 1.0
  python fewshot_classify.py --examples ci --tag ci-shots
  python fewshot_classify.py --preview --tag v1       # write the prompt only, no API calls
  python fewshot_classify.py --resume <run id>        # keep waiting for / collect a submitted run
  python fewshot_classify.py --list                   # list runs and their accuracy

Needs GEMINI_API_KEY (and optionally GEMINI_MODEL) in the .env file next to this script.
"""

import argparse
import csv
import json
import logging
import os
import re
import sys
import time
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

from dotenv import load_dotenv
from openpyxl import Workbook, load_workbook

# ── Settings ────────────────────────────────────────────────────────────────
HERE = Path(__file__).resolve().parent
load_dotenv(HERE / ".env")
IMAGES_DIR = Path("/workspace/Ancestry-Data/Gemini-testing-3/63611.IDX.002")
EXAMPLES_DIR = HERE / "CI-Example-Images"
GT_FILE = HERE / "gt.xlsx"
RUNS_DIR = HERE / "fewshot_runs"
LOG_DIR = HERE / "logs"
EXPERIMENTS_CSV = LOG_DIR / "experiments.csv"
UPLOAD_CACHE = RUNS_DIR / "uploads_cache.json"

DEFAULT_SUFFIX = "nirmal"
MODEL = os.environ.get("GEMINI_MODEL", "gemini-3.5-flash-lite")
POLL_SECONDS = 30
UPLOAD_WORKERS = 8
URI_MAX_AGE = 46 * 3600            # Gemini deletes uploaded files after 48 h
MAX_EXAMPLES_PER_CLASS = 4

IMAGE_MIME = {".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".png": "image/png", ".webp": "image/webp"}
CLASSES = ["Birth", "Marriage", "Death", "Mixed", "Member List", "Coverpage", "Capture",
           "Page 2", "Index", "Bad", "Duplicate", "Target"]
DOC_TYPES = ["TARGET", "TITLE_BOARD", "ROLL_BOARD", "BLANK", "INDEX", "ILLEGIBLE", "NEWSPAPER",
             "BANNS_LIST", "BANNS_NOTICE", "BANNS_CERT", "DEATH_DOC", "BIRTH_DOC",
             "PERSON_CERT", "CHARACTER_CERT", "ATTESTATION", "OFFICIAL_LETTER",
             "MOVING_OR_COMMUNION_REGISTER", "MEMBER_REGISTER", "MIXED_REGISTER", "FRAGMENT"]

# Few-shot (--examples ci): class -> folder in CI-Example-Images, plus hand-picked files.
EXAMPLE_FOLDERS = {
    "Birth": "Birth", "Marriage": "Marriage", "Death": "Death", "Mixed": "Mixed",
    "Member List": "Member-List", "Coverpage": "Coverpage", "Capture": "Capture",
    "Index": "Index", "Target": "Target",
}
EXAMPLE_PICKS = {
    "Capture": [
        "Screenshot 2026-12-02 173133.png",  # moving-in / moving-out register
        "Screenshot 2026-12-02 173204.png",  # printed mock birth book, no real records
        "Screenshot 2026-12-02 173217.png",  # newspaper
        "Screenshot 2026-12-02 173226.png",  # communion register (Communicanter)
        "Screenshot 2026-12-02 173249.png",  # parish relocation / transfer form
    ],
}


# ── Prompt (written like the CI) ────────────────────────────────────────────
PROMPT_SYSTEM = """\
You are a trained keyer on Ancestry conversion project 63611.IDX.002 (IDX-NEW-SWEDEN BMD, pre-1860s).
You read microfilmed Swedish church and civil records (Swedish, Latin, occasionally German; 1700s-1850s handwriting).
Your ONLY task is to give each image exactly ONE doctype, exactly as the Conversion Instructions (CI) below define it. You do NOT key fields.

Rules you MUST follow:
1. Read the handwriting before deciding. Decide from the words actually written on THIS image, never from what the volume is about.
2. List every paper on the image first, then apply the Decision order. The first step that matches wins.
3. Return ONLY the JSON object requested."""

PROMPT_USER = """\
# CONVERSION INSTRUCTIONS: DOCTYPE CLASSIFICATION
Project 63611.IDX.002 | IDX-NEW-SWEDEN BMD (PRE-1860s)
Project description: Birth, marriage and death records from Sweden, pre-1860.
Expected languages: Swedish, Latin, German (rare).
Doctypes: Birth, Marriage, Death, Mixed, Member List (data) | Coverpage (header key only) | Capture, Page 2, Index, Bad, Duplicate, Target (non-data).

A doctype tells the keyer which records can be keyed from THIS image. Choose the doctype of the records that can be keyed from this image.

---
## 1. What the images look like
- Microfilm scans, usually a two-page book spread in one image, with metal pointers or clips holding the papers. Treat the whole image as one unit. The left page is often blank or shows the back of a paper.
- Two kinds of volumes:
  a) BOUND REGISTERS with ruled columns: birth/baptism (födde, döpte), banns/marriage (lysningar, vigde), death/burial (döde, begrafne), household examination, communion, moving-in/moving-out registers.
  b) "LYSNINGSHANDLINGAR" (banns papers): LOOSE PAPERS pasted or stacked on top of each other, numbered "N:o 1", "N:o 2" ... One number is one couple's banns file: the banns notice, the groom's and bride's certificates, attestations, references and court letters. The same paper appears on several images in a row: sometimes fully uncovered, sometimes partly covered by a paper lying on top of it.

## 2. Visibility rule (decisive for banns papers)
- A paper is KEYABLE on this image only when it is uncovered and readable from its first line down to its closing date and signature, with no other paper lying over its text.
- Check it concretely: find the SIGNATURE (the signer's name, e.g. "Zach. Fuchs", "Carl Fr. Ortman", "Joh. Jak. Hedrén"). If the text runs into the edge of another paper before the date line and the signature are complete, the paper is NOT keyable, however readable its upper lines are.
- The closing signature is the signer's name under the certificate's main text and its place-and-date line ("Stockholm d. 2 Martii 1815 / Birger Dahlén, Comminister"). A short added note such as "Com 26/2 1815 Dahlén" carries the initials or name of whoever wrote the NOTE; it is not the closing signature.
- Papers are often pasted like roof tiles: each lower paper lies over the bottom of the paper above it. Then only the paper whose own signature you can see is keyable.
- A paper whose lower part, date, fee line or signature is covered by another paper is PARTLY COVERED. It is keyed on the image where it is fully uncovered, so it does NOT decide the doctype of this image (only exception: step 4b).
- A paper that is too dark, faint or cut off to read the names is a FRAGMENT.

---
## 3. Doctype definitions (CI)

### Target
Description: Camera calibration images. Target images are used to determine focus and color balance in the initial digitizing process.
Select when: grey-scale or colour patches, resolution test patterns, rulers.

### Coverpage
Description: Select "Coverpage" for images that contain cover pages or title pages.
Select when: a filming title board or a volume/section title page that NAMES the records: a parish or place, a record series, years and/or an archive reference, e.g. "KUNGSHOLMEN STOCKHOLM / LYSNINGSHANDLINGAR / 1815-19 / HVA:13 / STADSARKIVET" (often white letters on black).

### Index
Description: Images of an internal index. An Index usually contains names (often in alphabetical order) with a corresponding page number so as to find the individual listed. Some indexes have alphabetical tabs on the right or left margin.

### Bad
Description: Images that are completely illegible due to poor resolution, bad exposure or other corruption. Damaged or difficult-to-read images should still be keyed unless all the fields in all records on the image are entirely illegible.
Select when: the WHOLE image is unreadable. Hard handwriting is NOT Bad.

### Capture
Description: These are images that do not fit other doctype definitions. These may be images of a completely blank page (e.g. all black or all white), archival logos and headers, descriptive details for an entire publication, leading or trailing non-content images, forms or templates that do not have any content added to them, or other non-content and non-descriptive images.
Select when (CI examples and project rulings):
- roll boards that name no parish or record series: "SWEDEN ROLL No AB 410", "BÖRJAN / BEGIN", "SLUT / END", "FORTSÄTTNING / CONTINUED";
- blank pages, all-black or all-white frames, book covers, spines, marbled endpapers, archive logos, empty printed forms, mock documents without actual records;
- newspapers and newspaper clippings (e.g. "Inrikes Tidningar", "Sveriges Stats-Tidning"), seals, envelopes;
- moving-in / moving-out registers (Inflyttnings-längd, Utflyttningsbok), communion registers (Communicanter), and parish relocation/transfer forms;
- banns-paper documents that record NO birth, banns/marriage or death event:
  * attestations: "Att Herr ... är Borgare / Arrendator / Fabrikör / Gesäll / Mästare ... intyga(s)", citizenship or trade certificates, residence attestations ("har bott hos undertecknad"), employment references ("har tjent hos mig som dräng/piga ..."), certified copies;
  * character certificates: a person born ..., with good Christian knowledge and conduct ("äger god Christendomskunskap", "nyttjat Nådemedlen"), "från äktenskapsförbindelse ledig", with NO dated communion, examination or moving note;
  * court, consistory (Domkapitel, Consistorium), Justitiæ Collegium, magistrate or military letters and decisions, discharge papers, that state no death;
  * letters that DISSOLVE an engagement ("trolofningen upplöst / upplöses", "fri och lös", "skiljas");
  * statements that someone INTENDS to marry or is FREE to marry ("ämnar / vill ingå äktenskap", "betyg om hinderslöshet till äktenskap", "till äktenskap ledig");
  * widow papers WITHOUT explicit death wording (see Death);
- images whose only birth / banns / death papers are PARTLY COVERED or FRAGMENTS.

### Birth
Description: Select "Birth" for images that contain births (födelse) or baptisms (dop).
Select when: a birth/baptism register page or a birth/baptism certificate extract (keywords "födelse", "födde", "dop", "döpte", "natus", "baptizatus").

### Marriage
Description: Select "Marriage" for images that contain marriages (giftermål, vigsel) or banns (lysning).
Select when ANY of these is KEYABLE on the image:
- a BANNS LIST or marriage register: "Förteckning på Lysningar till Äktenskap ...", numbered couples "[groom] och Jungfru / Pigan / Enkan [bride]" with a fee column; continuation pages headed "Transport"; marriage registers (Giftermålsbok, vigde, copulerade);
- a BANNS NOTICE slip: "Kungjord lysning till äktenskap emellan [groom] och [bride] ... 1., 2., 3. Söndagen ... [place] d. [date]", signed by the priest, often with a fee ("Clar.", "Ch:", "Rd");
- a BANNS CERTIFICATE whose statement is that a named couple took out banns or were married: "uttog äktenskaps-lysning för sig och ...", "i äktenskap sammanvigde den ..." as the main statement (it still counts if it adds that the banns were later stopped).
Do NOT select Marriage for: a banns notice that is partly covered (its signature or lower part hidden) or unreadable; letters that dissolve an engagement; statements that someone intends to marry or is free to marry; a person's or couple's PRIEST'S CERTIFICATE that gives birth years and, among its notes, a marriage date. The printed form "N:o ... Är född år ... Kom år ... ifrån ... Och flyttar nu til ... Läser uti bok ... i Ägtenskap sammanvigde den ... Attest. af" is ALWAYS a priest's certificate (PERSON_CERT -> Member List), never a banns certificate, even when it is for a married couple.

### Death
Description: Select "Death" for images that contain deaths (död) or burials (begrafning/begravning).
Select when a paper states a death or burial in EXPLICIT death wording:
  "afgick (härifrån / härstädes) med döden den ...", "med döden afgått / afgången", "dog den ...", "död d. ...", "Mannen död d. ...", "Hustrun död ...", "begrofs / begrafven ...", "Attesteras af församlingens Död- och Begrafnings Bok", or a death/burial register (döde, begrafne, defuncti, sepulti).
- A widow's paper or court letter IS a death document when it says the husband died: "[occupation] [man]s Enka [woman] ... hennes man med döden afgått".
- These words alone are NOT death wording: "Enka", "Enkan", "[man]s Enka", "afledne", "sal." / "salig", "framlidne", "blef Enka efter [man] den [date]". They only name a widow; a paper with nothing more is an attestation or letter (Capture).
- "[man]s Enka [woman]" means "the WIDOW of [man]". It is never "[man] och [woman]" and never a marriage.

### Mixed
Description: Select "Mixed" when an image contains two or more event types of Baptism, Marriages, or Deaths for different persons.
Select when:
- a register page whose entries are of different event types (births, marriages, deaths) for different persons;
- banns papers: a death document plus a certificate giving the birth of a DIFFERENT living person (see step 4b).

### Member List
Description: Select "Member List" when an image contains two or more event types of Birth, Marriages, or Deaths for the same person.
Select when:
- a KEYABLE priest's certificate (prästbetyg, flyttningsbetyg, "Attest."; handwritten, or the printed form "N:o ... Är född år ... uti ... Kom år ... ifrån ... Och flyttar nu til ... Läser uti bok ... Den H. Nattv. ... i Ägtenskap sammanvigde den ... Attest. af") for one person or one couple that gives the BIRTH (date, year, or age such as "16 år gammal") PLUS at least one dated parish-register note for the same person: communion "Com." / "Comm." / "Nattv. d. [date]", examination "Ex. d. [date]", moving "flyttar (nu) till ... församling", marriage "i Ägtenskap sammanvigde den ...", or death "död d. ...";
- register entries where each person has several event types (e.g. a burial register with columns "Född", "Gift", "Döds-dag", "Begrafnings-dag").
Where to look: the dated notes are often NOT in the main text. They are added BELOW the certificate text or its signature, or in the margin, often in another hand: "Com. 26/2 1815 Dahlén", "Ex. d. 22/10 1802", "flyttar till Kungsholms församling", "Upvist d. 18 Nov 1807", "död den 21/5 1814". Read the whole paper down to its last line before deciding between a character certificate (Capture) and a priest's certificate with dated notes (Member List). Count only notes on the SAME paper, not on a strip of another paper showing below it.

### Page 2
Description: Select "Page 2" when a record spans two images. Rare: only when the image is clearly the continuation of ONE register record that begins on another image and has no records of its own.

### Duplicate
Never select. You see one image at a time.

---
## 4. Decision order (apply in order; the first match wins)
1. Target -> Coverpage -> Index -> Bad (whole image illegible).
2. Only roll boards, blank pages, covers, endpapers, newspapers, empty forms -> Capture.
3. BOUND REGISTER page: moving/communion register -> Capture; entries of different event types for different persons -> Mixed; each entry has several event types of one person -> Member List; otherwise Birth / Marriage / Death by its entries.
4. BANNS PAPERS: first decide which papers are KEYABLE (Visibility rule), then:
   a. A keyable BANNS LIST, BANNS NOTICE or BANNS CERTIFICATE -> Marriage. This wins over everything else on the image.
   b. A DEATH document (explicit death wording readable, even if the paper is partly covered):
      i.   together with a FULLY KEYABLE certificate of a different, living person that ends by declaring him or her free to marry ("till äktenskap ledig") -> Marriage (the widow's and the new partner's papers for her remarriage);
      ii.  together with a certificate of a different, living person whose name and birth year are readable (even if that certificate is partly covered) -> Mixed;
      iii. otherwise -> Death. Two death papers are still Death. A certificate of the dead man or of his widow ("Mannen död d. ...") does not make it Mixed or Member List.
   c. A keyable birth/baptism document -> Birth.
   d. A keyable priest's certificate with birth + dated register note(s) -> Member List.
   e. Everything else (attestations, references, character certificates, letters, discharge papers, partly covered papers, fragments, newspapers) -> Capture.
5. Never output Duplicate.

## 5. Self-check before answering
- Is every paper you count really KEYABLE? Can you point to its signature? A banns notice or certificate whose bottom lies under another paper does not count.
- Did you read the notes written under each certificate (Com./Ex./flyttar/död)? Is a "marriage date" you found only a note on a priest's certificate (Member List, not Marriage)?
- Did you read "[man]s Enka" as "widow of [man]"? Is there EXPLICIT death wording ("med döden", "död", "dog", "begrofs"), or only "Enka" / "afledne"?
- Does the certificate give a birth AND a dated Com./Ex./moving/marriage note? Birth + good conduct only is a character certificate (Capture).
- Do not choose Capture just because the handwriting is hard, and do not choose Marriage just because a paper mentions marrying.

---
## 6. Required output format
Return exactly this JSON (keys in this order):
{
  "visible_documents": [
    {"position": "left | right-top | right-middle | right-bottom | ...",
     "doc_type": "<one of: """ + ", ".join(DOC_TYPES) + """>",
     "persons": "<names if readable>",
     "key_words": "<the words that decided the doc_type>",
     "dated_notes": "<dated Com./Ex./moving/marriage/death notes on THIS paper, or ''>",
     "covered_by_other_paper": "<'no', or which part is covered, e.g. 'lower third incl. signature'>",
     "signature_seen": "<the signer's name exactly as you can read it on this image, or 'NOT VISIBLE'>",
     "keyable": true}
  ],
"keyable" may be true ONLY when "covered_by_other_paper" is "no" and "signature_seen" is not "NOT VISIBLE".
  "step_applied": "<decision step, e.g. '4b-ii'>",
  "page_class": "<one doctype>",
  "class_confidence": 0.0
}
"""

RESPONSE_SCHEMA = {
    "type": "object",
    "properties": {
        "visible_documents": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "position": {"type": "string"},
                    "doc_type": {"type": "string", "enum": DOC_TYPES},
                    "persons": {"type": "string"},
                    "key_words": {"type": "string"},
                    "dated_notes": {"type": "string"},
                    "covered_by_other_paper": {"type": "string"},
                    "signature_seen": {"type": "string"},
                    "keyable": {"type": "boolean"},
                },
                "required": ["position", "doc_type", "persons", "key_words", "dated_notes",
                             "covered_by_other_paper", "signature_seen", "keyable"],
            },
        },
        "step_applied": {"type": "string"},
        "page_class": {"type": "string", "enum": CLASSES},
        "class_confidence": {"type": "number"},
    },
    "required": ["visible_documents", "step_applied", "page_class", "class_confidence"],
}

log = logging.getLogger("fewshot")


# ── Run bookkeeping ─────────────────────────────────────────────────────────
def setup_logging(run_id):
    LOG_DIR.mkdir(exist_ok=True)
    log.setLevel(logging.INFO)
    log.handlers.clear()
    fmt = logging.Formatter("%(asctime)s  %(message)s", "%H:%M:%S")
    for h in (logging.FileHandler(LOG_DIR / f"{run_id}.log", encoding="utf-8"),
              logging.StreamHandler(sys.stdout)):
        h.setFormatter(fmt)
        log.addHandler(h)
    log.info(f"log file: {LOG_DIR / f'{run_id}.log'}")


def new_run_id(tag, suffix):
    parts = [time.strftime("%Y%m%d-%H%M%S")]
    parts += [re.sub(r"[^A-Za-z0-9.-]+", "-", p).strip("-") for p in (tag, suffix) if p]
    return "_".join(p for p in parts if p)


def load_prompt(path):
    """(system, user) — the built-in CI-style prompt, or a [{"role", "content"}] JSON file."""
    if path is None:
        return PROMPT_SYSTEM, PROMPT_USER
    raw = Path(path).read_text(encoding="utf-8").lstrip("﻿​ \r\n")
    msgs = {m["role"]: m["content"] for m in json.loads(raw)}
    return msgs["system"], msgs["user"]


# ── Examples (few-shot) ─────────────────────────────────────────────────────
def pick_examples(mode):
    if mode == "none":
        return {}
    picks = {}
    for cls, folder_name in EXAMPLE_FOLDERS.items():
        folder = EXAMPLES_DIR / folder_name
        if cls in EXAMPLE_PICKS:
            files = [folder / f for f in EXAMPLE_PICKS[cls]]
        else:
            files = sorted(p for p in folder.iterdir() if p.suffix.lower() in IMAGE_MIME)[:MAX_EXAMPLES_PER_CLASS]
        picks[cls] = [f for f in files if f.exists()]
    return picks


def file_part(uri, path):
    return {"file_data": {"file_uri": uri, "mime_type": IMAGE_MIME[path.suffix.lower()]}}


CONTEXT_TEXT = """
---
## 7. Neighbouring images (CONTEXT ONLY, do not classify them)
You also get the image(s) filmed just before and just after the image to classify. The loose papers are the same physical papers, moved or lifted between shots.
Use them ONLY to judge coverage on the image to classify:
- If a paper shows MORE of its text on a neighbouring image (more lines, its date or signature) than on the image to classify, then on the image to classify it is PARTLY COVERED.
- A signature you can only see on a neighbouring image does NOT count as seen on the image to classify.
Classify the image to classify by what is keyable on IT, never by the content of the neighbours.
"""


def build_parts(user_text, examples, uris, target, neighbours=()):
    parts = [{"text": user_text}]
    if neighbours:
        parts.append({"text": CONTEXT_TEXT})
        for label, p in neighbours:
            parts.append({"text": f"Context image ({label}, NOT to classify): {p.name}"})
            parts.append(file_part(uris[p], p))
    if examples:
        parts.append({"text": "\n---\n## 7. CI example images (REFERENCE ONLY, not the image to classify)\n"
                              "Screenshots from the CI. Coloured boxes, arrows, lines and field labels are "
                              "keying annotations, not part of the page. Most CI examples are bound registers; "
                              "the image to classify may be loose banns papers. Use them only to recognise the doctypes.\n"})
        for cls, paths in examples.items():
            for i, p in enumerate(paths, 1):
                parts.append({"text": f"CI example {i} of doctype \"{cls}\":"})
                parts.append(file_part(uris[p], p))
    parts.append({"text": f"\n---\n## IMAGE TO CLASSIFY\nClassify ONLY the following image ({target.name}):"})
    parts.append(file_part(uris[target], target))
    return parts


def neighbours_of(targets, i, n):
    """[(label, path)] of the n images before and after targets[i] (in file-name order)."""
    before = [(f"{k} before", targets[i - k]) for k in range(n, 0, -1) if i - k >= 0]
    after = [(f"{k} after", targets[i + k]) for k in range(1, n + 1) if i + k < len(targets)]
    return before + after


def build_request(system_text, user_text, examples, uris, target, cfg, neighbours=()):
    gen = {"temperature": cfg["temperature"],
           "response_mime_type": "application/json",
           "response_json_schema": RESPONSE_SCHEMA}
    if cfg["thinking"] != "default":
        gen["thinking_config"] = {"thinking_level": cfg["thinking"].upper()}
    if cfg["media_resolution"] != "default":
        gen["media_resolution"] = f"MEDIA_RESOLUTION_{cfg['media_resolution'].upper()}"
    return {
        "system_instruction": {"parts": [{"text": system_text}]},
        "contents": [{"role": "user", "parts": build_parts(user_text, examples, uris, target, neighbours)}],
        "generation_config": gen,
    }


def write_prompt_md(run_dir, system_text, user_text, examples, cfg):
    md = [f"# Prompt of run {run_dir.name}", "", "```json", json.dumps(cfg, indent=2), "```", "",
          "## System instruction", "", system_text, "", "## User turn", "", user_text]
    if examples:
        md += ["", "## CI example images (few-shot)"]
        md += [f"- {cls}: {p.name}" for cls, ps in examples.items() for p in ps]
    md += ["", "## Then: the image to classify"]
    (run_dir / "prompt.md").write_text("\n".join(md), encoding="utf-8")


# ── Upload (cached across runs) ─────────────────────────────────────────────
def upload_all(client, paths):
    RUNS_DIR.mkdir(exist_ok=True)
    cache = json.loads(UPLOAD_CACHE.read_text(encoding="utf-8")) if UPLOAD_CACHE.exists() else {}
    now = time.time()

    def fresh(p):
        c = cache.get(str(p))
        return c and now - c["uploaded_at"] < URI_MAX_AGE and c["size"] == p.stat().st_size

    todo = [p for p in paths if not fresh(p)]
    log.info(f"Step 1: {len(paths) - len(todo)} images already uploaded, uploading {len(todo)} ...")

    def up(p):
        f = client.files.upload(file=str(p), config={"mime_type": IMAGE_MIME[p.suffix.lower()],
                                                     "display_name": p.name[:120]})
        return p, f.uri

    with ThreadPoolExecutor(UPLOAD_WORKERS) as pool:
        for i, (p, uri) in enumerate(pool.map(up, todo), 1):
            cache[str(p)] = {"uri": uri, "uploaded_at": time.time(), "size": p.stat().st_size}
            log.info(f"  [{i}/{len(todo)}] {p.name}")
    UPLOAD_CACHE.write_text(json.dumps(cache, indent=2), encoding="utf-8")
    return {p: cache[str(p)]["uri"] for p in paths}


# ── Submit / collect ────────────────────────────────────────────────────────
def submit(client, run_dir, cfg, system_text, user_text, examples, targets):
    uris = upload_all(client, [p for ps in examples.values() for p in ps] + targets)

    jsonl = run_dir / "batch_requests.jsonl"
    with jsonl.open("w", encoding="utf-8") as fh:
        for i, t in enumerate(targets):
            req = build_request(system_text, user_text, examples, uris, t, cfg,
                                neighbours_of(targets, i, cfg.get("context", 0)))
            for v in range(cfg["votes"]):
                fh.write(json.dumps({"key": f"{t.name}|{v}", "request": req}, ensure_ascii=False) + "\n")
    log.info(f"Step 2: wrote {jsonl.name} ({len(targets)} images x {cfg['votes']} vote(s))")

    src = client.files.upload(file=str(jsonl), config={"mime_type": "jsonl", "display_name": run_dir.name[:120]})
    job = client.batches.create(model=cfg["model"], src=src.name, config={"display_name": run_dir.name[:120]})
    state = {"batch_name": job.name, "images": [t.name for t in targets],
             "submitted_at": time.strftime("%Y-%m-%d %H:%M:%S")}
    (run_dir / "batch_state.json").write_text(json.dumps(state, indent=2), encoding="utf-8")
    log.info(f"Step 3: submitted batch {job.name} (model {cfg['model']})")
    return state


def wait_for(client, batch_name):
    done = {"JOB_STATE_SUCCEEDED", "JOB_STATE_FAILED", "JOB_STATE_CANCELLED", "JOB_STATE_EXPIRED"}
    while True:
        job = client.batches.get(name=batch_name)
        state = job.state.name if hasattr(job.state, "name") else str(job.state)
        log.info(f"  batch state: {state}")
        if state in done:
            return job, state
        time.sleep(POLL_SECONDS)


def parse_answer(result):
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
            ans = {**ans, "error": f"unknown class {ans.get('page_class')!r}", "page_class": "ERROR"}
        return ans
    except (KeyError, IndexError, TypeError, AttributeError, json.JSONDecodeError) as e:
        return {"page_class": "ERROR", "error": f"{type(e).__name__}: {e}"[:300]}


def load_ground_truth(path):
    if not path or not Path(path).is_file():
        return {}
    ws = load_workbook(path, read_only=True).active
    return {Path(str(r[0]).strip()).stem: str(r[1]).strip()
            for r in ws.iter_rows(min_row=2, values_only=True) if r and r[0] and r[1]}


def docs_text(ans):
    docs = ans.get("visible_documents")
    if not isinstance(docs, list):
        return str(docs or "")
    return "\n".join(f"{d.get('position')}: {d.get('doc_type')} | keyable={d.get('keyable')} | "
                     f"{d.get('persons')} | {d.get('key_words')} | notes: {d.get('dated_notes', '')} | "
                     f"covered: {d.get('covered_by_other_paper', '')} | signature: {d.get('signature_seen', '')}"
                     for d in docs if isinstance(d, dict))


def collect(client, run_dir, cfg, state):
    log.info("Step 4: waiting for the batch ...")
    job, status = wait_for(client, state["batch_name"])
    if status != "JOB_STATE_SUCCEEDED":
        log.error(f"Batch ended with {status}: {getattr(job, 'error', '')}")
        sys.exit(1)

    raw = client.files.download(file=job.dest.file_name).decode("utf-8")
    (run_dir / "batch_results.jsonl").write_text(raw, encoding="utf-8")

    votes = {}                                         # image -> [answer, ...]
    for line in raw.splitlines():
        if line.strip():
            r = json.loads(line)
            name = str(r.get("key", "")).split("|")[0]
            votes.setdefault(name, []).append(parse_answer(r))

    gt = load_ground_truth(Path(cfg["gt"]) if cfg.get("gt") else None)
    wb = Workbook()
    ws = wb.active
    ws.title = "Classification"
    ws.append(["File Name", "Class", "Ground Truth", "Match", "Votes", "Step", "Confidence",
               "Visible Documents", "Error"])
    rows, correct, scored, confusion, counts = [], 0, 0, Counter(), Counter()
    for name in state["images"]:
        answers = votes.get(name) or [{"page_class": "ERROR", "error": "no result line"}]
        tally = Counter(a["page_class"] for a in answers)
        pred = tally.most_common(1)[0][0]
        best = next(a for a in answers if a["page_class"] == pred)
        truth = gt.get(Path(name).stem)
        ok = truth is not None and pred == truth
        if truth is not None:
            scored += 1
            correct += ok
            if not ok:
                confusion[(truth, pred)] += 1
        counts[pred] += 1
        vote_str = ", ".join(f"{c}={n}" for c, n in tally.most_common())
        ws.append([name, pred, truth, ("Y" if ok else "N") if truth else None, vote_str,
                   best.get("step_applied"), best.get("class_confidence"), docs_text(best), best.get("error")])
        rows.append({"file": name, "pred": pred, "truth": truth, "votes": vote_str,
                     "step": best.get("step_applied")})
    for col, width in zip("ABCDEFGHI", [32, 13, 13, 7, 26, 8, 11, 110, 30]):
        ws.column_dimensions[col].width = width
    xlsx = run_dir / f"63611.IDX.002 - Fewshot Classification_{run_dir.name}.xlsx"
    wb.save(xlsx)

    acc = correct / scored if scored else None
    summary = {"run_id": run_dir.name, "accuracy": acc, "correct": correct, "scored": scored,
               "class_counts": dict(counts),
               "errors": [r for r in rows if r["truth"] is not None and r["pred"] != r["truth"]]}
    (run_dir / "summary.json").write_text(json.dumps(summary, indent=2, ensure_ascii=False), encoding="utf-8")

    log.info(f"Wrote {xlsx}")
    log.info("Predicted class counts: " + ", ".join(f"{k}={v}" for k, v in sorted(counts.items())))
    if scored:
        log.info(f"Accuracy vs {Path(cfg['gt']).name}: {correct}/{scored} = {acc:.1%}")
        for r in summary["errors"]:
            log.info(f"  WRONG {r['file']}: truth {r['truth']:<12} predicted {r['pred']:<12} "
                     f"(step {r['step']}; votes {r['votes']})")
    append_experiment(run_dir.name, cfg, correct, scored)


def append_experiment(run_id, cfg, correct, scored):
    LOG_DIR.mkdir(exist_ok=True)
    new = not EXPERIMENTS_CSV.exists()
    with EXPERIMENTS_CSV.open("a", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        if new:
            w.writerow(["run_id", "finished_at", "model", "prompt", "examples", "context", "votes",
                        "temperature", "thinking", "media_resolution", "correct", "scored", "accuracy"])
        w.writerow([run_id, time.strftime("%Y-%m-%d %H:%M:%S"), cfg["model"], cfg["prompt"], cfg["examples"],
                    cfg.get("context", 0), cfg["votes"], cfg["temperature"], cfg["thinking"], cfg["media_resolution"],
                    correct, scored, f"{correct / scored:.3f}" if scored else ""])


def list_runs():
    if not RUNS_DIR.exists():
        print("No runs yet.")
        return
    for d in sorted(p for p in RUNS_DIR.iterdir() if p.is_dir()):
        s = d / "summary.json"
        if s.exists():
            j = json.loads(s.read_text(encoding="utf-8"))
            print(f"{d.name:<45} {j['correct']}/{j['scored']} = {j['accuracy']:.1%}")
        else:
            print(f"{d.name:<45} (not collected)")


# ── Main ────────────────────────────────────────────────────────────────────
def main():
    ap = argparse.ArgumentParser(description="Doctype classification experiments (Gemini Batch API)")
    ap.add_argument("--suffix", default=DEFAULT_SUFFIX, help="suffix of the run id (default: nirmal)")
    ap.add_argument("--tag", default="", help="optional label in the run id, e.g. v1")
    ap.add_argument("--images", type=Path, default=IMAGES_DIR, help="folder of images to classify")
    ap.add_argument("--gt", type=Path, default=GT_FILE, help="ground-truth xlsx (file name, doctype)")
    ap.add_argument("--model", default=MODEL)
    ap.add_argument("--prompt", type=Path, default=None, help="prompt JSON instead of the built-in CI prompt")
    ap.add_argument("--examples", choices=["none", "ci"], default="none", help="add CI example images")
    ap.add_argument("--context", type=int, default=0,
                    help="also show N neighbouring images on each side (to judge covered papers)")
    ap.add_argument("--votes", type=int, default=1, help="answers per image; the majority wins")
    ap.add_argument("--temperature", type=float, default=0.0)
    ap.add_argument("--thinking", choices=["default", "minimal", "low", "medium", "high"], default="high")
    ap.add_argument("--media-resolution", choices=["default", "low", "medium", "high"], default="high")
    mode = ap.add_mutually_exclusive_group()
    mode.add_argument("--preview", action="store_true", help="write the prompt only (no API calls)")
    mode.add_argument("--resume", metavar="RUN_ID", help="collect a submitted run")
    mode.add_argument("--list", action="store_true", help="list runs and their accuracy")
    args = ap.parse_args()

    if args.list:
        list_runs()
        return

    if args.resume:
        run_dir = RUNS_DIR / args.resume
        if not (run_dir / "batch_state.json").exists():
            sys.exit(f"No submitted batch in {run_dir}")
        setup_logging(run_dir.name)
        log.info(f"Resuming run {run_dir.name}")
        cfg = json.loads((run_dir / "config.json").read_text(encoding="utf-8"))
        state = json.loads((run_dir / "batch_state.json").read_text(encoding="utf-8"))
    else:
        run_id = new_run_id(args.tag, args.suffix)
        run_dir = RUNS_DIR / run_id
        run_dir.mkdir(parents=True, exist_ok=False)
        setup_logging(run_id)
        cfg = {"run_id": run_id, "model": args.model, "prompt": str(args.prompt or "built-in CI prompt"),
               "examples": args.examples, "context": args.context, "votes": args.votes,
               "temperature": args.temperature,
               "thinking": args.thinking, "media_resolution": args.media_resolution,
               "images": str(args.images), "gt": str(args.gt) if args.gt else None}
        (run_dir / "config.json").write_text(json.dumps(cfg, indent=2), encoding="utf-8")
        system_text, user_text = load_prompt(args.prompt)
        examples = pick_examples(args.examples)
        targets = sorted(p for p in args.images.iterdir() if p.suffix.lower() in IMAGE_MIME)
        if not targets:
            sys.exit(f"No images found in {args.images}")
        write_prompt_md(run_dir, system_text, user_text, examples, cfg)
        log.info(f"Run {run_id}: {len(targets)} images | model {cfg['model']} | examples {args.examples} | "
                 f"context {args.context} | votes {args.votes} | temperature {args.temperature} | "
                 f"thinking {args.thinking} | "
                 f"media resolution {args.media_resolution}")
        if args.preview:
            log.info(f"Preview written to {run_dir / 'prompt.md'}")
            return

    api_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not api_key or api_key == "your-key-here":
        sys.exit(f"Set GEMINI_API_KEY in {HERE / '.env'}")
    from google import genai
    client = genai.Client(api_key=api_key)

    if not args.resume:
        state = submit(client, run_dir, cfg, system_text, user_text, examples, targets)
    collect(client, run_dir, cfg, state)


if __name__ == "__main__":
    main()

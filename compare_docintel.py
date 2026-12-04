"""Score DocIntel output workbooks against gt_corrected.xlsx (doctype per image).

    python compare_docintel.py hand=63611_hand.xlsx generated=63611_gen.xlsx ci=63611_ci.xlsx

Each argument is label=path of a project's Final output (.xlsx). Prints accuracy per setup
and every image where any setup disagrees with the ground truth.
"""
import sys
from pathlib import Path

from openpyxl import load_workbook

GT = Path(__file__).with_name("gt_corrected.xlsx")


def gt():
    ws = load_workbook(GT, read_only=True).active
    return {Path(str(r[0])).stem: str(r[1]).strip() for r in ws.iter_rows(min_row=2, values_only=True) if r and r[0]}


def classes(path):
    """image stem -> page_class (first row of each image; the output has one row per record)."""
    ws = load_workbook(path, read_only=True).active
    rows = ws.iter_rows(values_only=True)
    head = [str(h or "").strip() for h in next(rows)]
    src, cls = head.index("source_file"), head.index("page_class")
    out = {}
    for r in rows:
        if r and r[src]:
            out.setdefault(Path(str(r[src]).replace("\\", "/")).stem, str(r[cls] or "").strip())
    return out


def main(args):
    if not args:
        sys.exit(__doc__)
    truth = gt()
    runs = {}
    for a in args:
        label, _, path = a.partition("=")
        runs[label] = classes(path)
    for label, got in runs.items():
        scored = [k for k in truth if k in got]
        right = sum(got[k] == truth[k] for k in scored)
        missing = len(truth) - len(scored)
        print(f"{label:12} {right}/{len(scored)} correct" + (f"  ({missing} images missing from the output)" if missing else ""))
    print("\nimage                     truth        " + "  ".join(f"{label:12}" for label in runs))
    for k in sorted(truth):
        row = [runs[label].get(k, "-") for label in runs]
        if any(v != truth[k] for v in row):
            print(f"{k:25} {truth[k]:12} " + "  ".join(f"{v:12}" for v in row))


if __name__ == "__main__":
    main(sys.argv[1:])

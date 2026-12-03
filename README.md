# Doctype classification – 63611.IDX.002 (Swedish banns papers)

One Gemini call per image (`gemini-3.5-flash-lite` by default) gives each image one CI doctype.

## Setup (any machine, Python 3.11+)

```powershell
git clone https://github.com/dixitnaharhds/ancimage.git
cd ancimage
python -m venv .venv
.venv\Scripts\Activate.ps1          # macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt
copy .env.example .env              # macOS/Linux: cp .env.example .env
```

Put your key in `.env`: `GEMINI_API_KEY=...`. The `.env` file is git-ignored; never commit it.

## Run

```powershell
python fewshot_classify.py
```

This classifies the 30 images in `63611.IDX.002/` and scores them against `gt_corrected.xlsx`.
It uses the Batch API, so a run takes a few minutes. Results are written to:

- `fewshot_runs/<run id>/63611.IDX.002 - Fewshot Classification_<run id>.xlsx`: one row per image, with class, ground truth and the papers the model saw.
- `logs/<run id>.log` and `logs/experiments.csv`: accuracy per run.

Other images: `python fewshot_classify.py --images D:\path\to\folder --gt none`

If the script stops while waiting, collect the batch later with
`python fewshot_classify.py --resume <run id>`. `python fewshot_classify.py --list` lists all runs.

## Default settings

| Setting | Value |
|---|---|
| Model | `gemini-3.5-flash-lite` (override with `--model` or `GEMINI_MODEL`) |
| Thinking / media resolution / temperature | high / high / 0 |
| `--zoom` | on: the image plus contrast-enhanced left and right halves, in the same call (`--no-zoom` to switch off) |
| `--decide code` | the model lists each paper (type, first words, last visible line, signature, notes); Python applies the CI decision order to that list (`--decide model` takes the model's own answer) |
| Examples | none (`--examples roll` / `curated` add example images) |

## Files

- `fewshot_classify.py`: prompt (CI rules), batch submission, scoring.
- `gt_corrected.xlsx`: ground truth with 3 corrections and evidence per image (`gt.xlsx` is the original).
- `clean_examples.py`: crops the CI screenshots into `CI-Example-Images-clean/` (only for `--examples curated`).

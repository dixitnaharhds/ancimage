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

Default (recommended) setup, one Gemini call per image
  model gemini-3.5-flash-lite, thinking high, media resolution high, temperature 0, no example images,
  --zoom (the image plus contrast-enhanced left/right halves in the same call),
  --decide code (the model lists every paper; Python applies the decision order to that list),
  scored against gt_corrected.xlsx.

Usage
  python fewshot_classify.py                          # new run, default settings
  python fewshot_classify.py --images <folder> --gt none   # classify any folder, no scoring
  python fewshot_classify.py --decide model --no-zoom      # old behaviour (model decides, no zoom)
  python fewshot_classify.py --tag v1 --votes 3 --temperature 1.0
  python fewshot_classify.py --examples ci --tag ci-shots            # raw CI screenshots (old, ~46%)
  python clean_examples.py                                           # once: crop/grayscale CI examples
  python fewshot_classify.py --examples curated --tag curated        # cleaned + captioned examples
  python fewshot_classify.py --examples visual --tag visual          # examples only for non-data classes
  python fewshot_classify.py --examples gt --gt-shots 1 --tag gt     # labelled images of the same roll
  python fewshot_classify.py --examples roll --tag roll              # checked + captioned images of the same roll
  python fewshot_classify.py --examples roll --gt gt_corrected.xlsx  # score against the corrected ground truth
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
IMAGES_DIR = HERE / "63611.IDX.002"     # the 30 ground-truth images, committed in this repo
EXAMPLES_DIR = HERE / "CI-Example-Images"
GT_FILE = HERE / "gt_corrected.xlsx"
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
ENDS_WITH = ["CLOSING_SIGNATURE", "CUT_BY_OTHER_PAPER", "CUT_BY_IMAGE_EDGE", "NOT_A_SIGNED_PAPER"]

# Few-shot (--examples curated | visual): cleaned CI screenshots (see clean_examples.py) with a
# caption that says WHY the image has its doctype. Captions turn "looks like" into "is because",
# which is what the model needs on a rule-based task.
#
# Deliberately left out:
#   Capture/...173249.png (ab-306_2728__154-026300): the CI calls it "a parish relocation/transfer
#     form" -> Capture, but it is a priest's certificate with birth + Com./Ex./moving notes, which the
#     built-in prompt (step 4d) calls Member List. Showing it contradicts the rules. Settle which one
#     is right (and fix the prompt or the ground truth) before adding it back.
#   Target/tt3.png: a register page with a small target sticker; teaches "register page = Target".
#   Bound-register examples beyond one per data class: the test rolls are loose banns papers, and
#     many look-alike register pages pull loose papers towards Capture.
CLEAN_EXAMPLES_DIR = HERE / "CI-Example-Images-clean"
CURATED_EXAMPLES = [
    ("Target", "Target/image.png", "Kodak grey-scale and colour patch chart."),
    ("Target", "Target/tt4.png", "Resolution test chart."),
    ("Coverpage", "Coverpage/Screenshot 2026-12-02 171339.png",
     "Typed title page naming the place, the record series 'Lysnings- och Vigselbok' and the years "
     "1850-1860. No entries."),
    ("Coverpage", "Coverpage/Screenshot 2026-12-02 171301.png",
     "Handwritten title page 'Annotations Bok öfver Födde, Wigde och Döde uti Landa Församling ifrån år "
     "1846': names parish, record series and year; no entries."),
    ("Index", "Index/idx2.png",
     "Alphabetical name register ('Register') with letter headings and page numbers."),
    ("Capture", "Capture/Screenshot 2026-12-02 173217.png",
     "Newspaper 'Sveriges Stats-Tidning' beside a blank page (from roll ab-411_2699): no records."),
    ("Capture", "Capture/Screenshot 2026-12-02 173116.png",
     "Moving-in register ('Inflyttnings-Längd'): records moves, not births, marriages or deaths."),
    ("Capture", "Capture/Screenshot 2026-12-02 173204.png", "Printed mock birth book without real records."),
    ("Birth", "Birth/Screenshot 2026-12-02 171737.png",
     "LOOSE birth/baptism extract: 'År 1782 d. 10 Aug. föddes ... barn ... döptes d. 11 och kallades "
     "Johannes', signed by the pastor. One birth record."),
    ("Birth", "Birth/Screenshot 2026-12-02 171623.png",
     "Bound register 'Födelse- och Dopbok': births and baptisms only."),
    ("Marriage", "Marriage/Screenshot 2026-12-02 172252.png",
     "LOOSE marriage certificate on top of a stack: 'På grund af företedd lysningsattest ... Johannes "
     "Bergbom och Jungfru Eva Catharina Lundberg ... i lagligt äktenskap förenade. Stockholm den 9 Maji "
     "1871', signed. The couple's marriage is the statement of the paper."),
    ("Marriage", "Marriage/Screenshot 2026-12-02 172104.png",
     "Bound register 'Giftermålsbok': banns and marriages only."),
    ("Death", "Death/Screenshot 2026-12-02 172454.png",
     "Bound register 'Död- och Begrafningsbok': deaths and burials only."),
    ("Member List", "Member-List/Screenshot 2026-12-02 172953.png",
     "Burial register where every line also gives the SAME person's birth year ('Födde år') and marriage "
     "year ('Gift'): two or more vital event types for one person."),
    ("Mixed", "Mixed/Screenshot 2026-12-02 172650.png",
     "Spread with three sections 'Födde', 'Wigde' and 'Döde' (1844), for different persons."),
]
VISUAL_CLASSES = {"Target", "Coverpage", "Index", "Capture"}   # --examples visual

# In-domain examples (--examples roll): images of THIS banns-papers roll whose label was checked by
# reading the image, with the reason. Chosen as contrast pairs (same paper covered vs uncovered,
# certificate with vs without dated notes), which is what the model gets wrong. Images whose ground
# truth is disputed (000700, 001600, 002600) are never used. When classifying an image, every example
# within --gt-gap images of it is dropped, because neighbouring frames show the same physical papers.
ROLL_EXAMPLES = [
    ("ab-410_2699__105-000100", "Capture", "Roll board 'SWEDEN ROLL No AB 410': names no parish or record series."),
    ("ab-410_2699__105-000300", "Coverpage",
     "Title board 'KUNGSHOLMEN STOCKHOLM / LYSNINGSHANDLINGAR / 1815-19 / HVA:13': names place, series, years."),
    ("ab-410_2699__105-000500", "Marriage",
     "Banns list 'Förteckning på Lysningar till Äktenskap ... 1815': numbered couples '[groom] och Jungfru/Enkan "
     "[bride]' with a fee column."),
    ("ab-410_2699__105-000800", "Marriage",
     "Banns notice slip N:o 1 'Kungjord Lysning till Äktenskap emellan Arrendatorn Carl Sundelius och Jungfrun "
     "Maria Christina Holmström ... Stockholm d. 5 Januarii 1815, Zach. Fuchs, Clar. 3 Rd', fully visible with "
     "date, fee and signature. The certificate partly hidden under it does not matter."),
    ("ab-410_2699__105-000900", "Capture",
     "Character certificate only: 'Carl Sundelius, född 23/11 1787, har med god Christendomskunskap ... från "
     "äktenskaps förbindelse ledig', signed Pehr Thyselius. No dated Com./Ex./moving note ON THIS PAPER (the "
     "Com. notes on the strip along the bottom edge belong to another paper)."),
    ("ab-410_2699__105-001100", "Capture",
     "Two priest's certificates (Carin Arnqvist, Joh. Georg Chiewitz) are each cut off by a paper lying over "
     "their lower part, so their signatures are hidden. The only complete paper is attestation N:o 1."),
    ("ab-410_2699__105-001300", "Member List",
     "Chiewitz's priest's certificate is now uncovered down to its signature 'Carl Fr. Ortman': 'född ... år "
     "1786' + 'Com. d 26 februarii 1815' = birth + dated communion note."),
    ("ab-410_2699__105-001400", "Member List",
     "Arnqvist's certificate uncovered down to its signature: 'född ... 1786' + 'Com 26/2 1815 Dahlén' + "
     "'flyttar till Kungsholms församling ... Birger Dahlén'."),
    ("ab-410_2699__105-001700", "Capture",
     "Stockholm Domkapitel letter dissolving an engagement ('trolofning ... upplöst', 'fria och lösa')."),
    ("ab-410_2699__105-001800", "Marriage",
     "Banns certificate: 'Spritlagaren Nils Jansson Fogelström uttog äktenskaps-lysning för sig och Pigan Maria "
     "Elisabeth Tingvall' (the banns were later stopped; still a banns certificate)."),
    ("ab-410_2699__105-002000", "Member List",
     "Printed priest's certificate form for a couple: born 1767 and 1776, 'i Ägtenskap sammanvigde den 8 Nov. "
     "1807', and the note 'dog den 21/5' for the man. A death NOTE on the certificate, no separate death document."),
    ("ab-410_2699__105-002300", "Death",
     "Death extract: 'Erik Holmgren afgick härstädes med döden den 21 Maji 1813 - Attesteras af församlingens "
     "Död- och Begrafnings Bok', signed Joh. Jak. Hedrén."),
    ("ab-410_2699__105-002400", "Mixed",
     "Widow's letter ('Björckmans Enka ... hennes man ... död', partly covered) + certificate of a DIFFERENT "
     "living man, Eric Thedqvist, 'född 1770 ... flyttar till Solna' (partly covered): death + another person's birth."),
    ("ab-410_2699__105-002900", "Capture",
     "Banns notice N:o 5 (Baranoffski and Enkan Kjellbom) whose fee line and signature are hidden under "
     "attestation N:o 4: a covered notice does not count."),
    ("ab-410_2699__105-003000", "Marriage",
     "The SAME banns notice N:o 5, now fully visible on its grey paper: '... Påskdagen 1815, Ch: 14 ..., Zach. "
     "Fuchs'."),
]
ROLL_EXTRA_CI = ["Target", "Index"]   # classes this roll lacks: add their cleaned CI examples
# gt.xlsx labels that reading the images contradicts (details in gt_corrected.xlsx); never used as examples.
DISPUTED_GT = {"ab-410_2699__105-000700", "ab-410_2699__105-001600", "ab-410_2699__105-002600"}  # all corrected in gt_corrected.xlsx

# Raw CI screenshots (--examples ci, the original 46% setup): class -> folder in CI-Example-Images.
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
- Grey or dark-toned paper is NOT a fragment by itself: banns notice slips are often written on grey or bluish paper. If you can read the names and see the date and signature, it is keyable.
- Only what lies ON TOP counts. A header line ("Transport Rd 13.24") or the edge of a list peeking out from under another sheet is not a keyable list.
- Notes written on the BACK of a printed form (the form's printed headings show through faintly or mirrored) are back-side notes: treat them as a FRAGMENT.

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
  * "Bilagor vid Lysningar" pages: a sheet of COPIED attestations listed by couple number ("N:o 7. Att Herr ... intyga ...", "N:o 8. Att ..."), each with witnesses' signatures. It is a list of supporting attestations, NOT a banns list;
  * military discharge papers ("afskedad", "General-Mönstring", "Corporals namn"), even when they give the soldier's age ("34 år gammal"): an age in a discharge is not a birth record;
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
  A priest's statement that a person is free of any "äktenskaps förbindelse" (no marriage promise to anyone else) is an ATTESTATION, not a banns paper.
  A banns paper always names TWO people, groom AND bride ("emellan [groom] och [bride]", "för sig och [bride]"). A priest's certificate for ONE person (or one couple already married) that is "född ..." with notes such as "Com. 26/2 1815" and "flyttar till Kungsholms församling" is a PERSON_CERT, never a banns paper, even when a note mentions the parish where the banns are read.
- a BANNS CERTIFICATE whose statement is that a named couple took out banns or were married: "uttog äktenskaps-lysning för sig och ...", "i äktenskap sammanvigde den ..." as the main statement (it still counts if it adds that the banns were later stopped).
Do NOT select Marriage for: a banns notice that is partly covered (its signature or lower part hidden) or unreadable; letters that dissolve an engagement; statements that someone intends to marry or is free to marry; a person's or couple's PRIEST'S CERTIFICATE that gives birth years and, among its notes, a marriage date. The printed form "N:o ... Är född år ... Kom år ... ifrån ... Och flyttar nu til ... Läser uti bok ... i Ägtenskap sammanvigde den ... Attest. af" is ALWAYS a priest's certificate (PERSON_CERT -> Member List), never a banns certificate, even when it is for a married couple.

### Death
Description: Select "Death" for images that contain deaths (död) or burials (begrafning/begravning).
Select when a paper states a death or burial in EXPLICIT death wording:
  "afgick (härifrån / härstädes) med döden den ...", "med döden afgått / afgången", "hennes man vid sin död ...", "efter hennes mans död", "sedan mannen dött", "dog den ...", "död d. ...", "Mannen död d. ...", "Hustrun död ...", "begrofs / begrafven ...", "Attesteras af församlingens Död- och Begrafnings Bok", or a death/burial register (döde, begrafne, defuncti, sepulti).
- A widow's paper or court letter IS a death document when it says the husband died: "[occupation] [man]s Enka [woman] ... hennes man med döden afgått", or "[man]s Enka [woman], som ... intygat ..., att bemälda hennes man vid sin död icke efterlemnat någon egendom" (a Justitiæ Collegium letter about what the husband left AT HIS DEATH). Read such widow letters to the end before calling them an OFFICIAL_LETTER.
- Two Justitiæ Collegium widow letters look alike; only the wording separates them:
  * DEATH document: the letter contains a CLAUSE about the death itself, a verb phrase "hennes man vid sin död ..." / "med döden afgått" (what the man left or did AT his death).
  * OFFICIAL_LETTER (Capture): the man is named only with a title word, "Den afledne [occupation] [man]s Enka [woman]", and the letter is about the widow's estate inventory or debts (she has "försummat" the Bouppteckning in due time, "Boets gäld", "tillgången", a fine or exemption). "afledne" is a title, not a statement of death.
  Quote in key_words ONLY words you actually read on THIS image. The phrases quoted in these instructions are examples; never copy them into key_words unless you see them written.
- These words alone are NOT death wording: "Enka", "Enkan", "[man]s Enka", "afledne", "sal." / "salig", "framlidne", "blef Enka efter [man] den [date]". They only name a widow; a paper with nothing more is an attestation or letter (Capture).
- Short slips that begin "Att Herr [name] ..." (two or three lines, a place and date, two witnesses' signatures) attest a fact about a LIVING person (his lease, trade, residence, that he is free to marry). They are ATTESTATIONs, never death documents. Call a paper a DEATH_DOC only when you can quote its death words letter by letter.
- "[man]s Enka [woman]" means "the WIDOW of [man]". It is never "[man] och [woman]" and never a marriage.
- DEATH DOCUMENT vs DEATH NOTE: a death document is a paper whose MAIN statement is the death (a death/burial extract, a widow's letter or court letter saying the husband died). A short death note added on a PRIEST'S CERTIFICATE that also gives the same person's birth ("dog den 21/5 1813", "död d. ...", written in the margin or under the form) is a dated register note OF THAT CERTIFICATE, not a separate death document (see Member List).

### Mixed
Description: Select "Mixed" when an image contains two or more event types of Baptism, Marriages, or Deaths for different persons.
Select when:
- a register page whose entries are of different event types (births, marriages, deaths) for different persons;
- banns papers: a death document plus a certificate giving the birth of a DIFFERENT living person (see step 4b).

### Member List
Description: Select "Member List" when an image contains two or more event types of Birth, Marriages, or Deaths for the same person.
Select when:
- a KEYABLE priest's certificate (prästbetyg, flyttningsbetyg, "Attest."; handwritten, or the printed form "N:o ... Är född år ... uti ... Kom år ... ifrån ... Och flyttar nu til ... Läser uti bok ... Den H. Nattv. ... i Ägtenskap sammanvigde den ... Attest. af") for one person or one couple that gives the BIRTH (date, year, or age such as "16 år gammal") PLUS at least one dated parish-register note for the same person: communion "Com." / "Comm." / "Nattv. d. [date]", examination "Ex. d. [date]", moving "flyttar (nu) till ... församling", marriage "i Ägtenskap sammanvigde den ...", or death "död d. ...";
- register entries where each person has several event types (e.g. a burial register with columns "Född", "Gift", "Döds-dag", "Begrafnings-dag");
- a priest's certificate for a couple that gives their births, their marriage ("i Ägtenskap sammanvigde den ...") and a death note for one of them ("dog den ..."), when NO separate death document is on the image: all events belong to the persons of that one certificate.
Where to look: the dated notes are often NOT in the main text. They are added BELOW the certificate text or its signature, or in the margin, often in another hand: "Com. 26/2 1815 Dahlén", "Ex. d. 22/10 1802", "flyttar till Kungsholms församling", "Upvist d. 18 Nov 1807", "död den 21/5 1814". Read the whole paper down to its last line before deciding between a character certificate (Capture) and a priest's certificate with dated notes (Member List). Count only notes on the SAME paper, not on a strip of another paper showing below it.
  Check it concretely: find the certificate's own lower edge. Notes count only if they lie between its closing date/signature and that edge. A narrow strip of writing along the very bottom of the image, below the certificate's lower edge or running across under several papers ("Com ...", "flyttar ..."), belongs to a DIFFERENT paper lying underneath; it does not turn a character certificate into Member List.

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
   b. A separate DEATH DOCUMENT (explicit death wording as its main statement, readable even if the paper is partly covered; a death NOTE on a priest's certificate does not count here, see 4d):
      i.   together with a certificate of a different, living person whose name AND birth year (or age) are both readable ON THIS IMAGE (a strip of Com. notes, or a certificate whose name or birth line is covered, does not count) (partly covered or fully visible, with or without "till äktenskap ledig") -> Mixed (a death and a different person's birth = two event types for different persons, CI definition of Mixed);
      ii.  otherwise -> Death. Two death papers are still Death. A certificate of the dead man or of his widow ("Mannen död d. ...") does not make it Mixed or Member List.
   c. A keyable birth/baptism document -> Birth.
   d. A keyable priest's certificate with birth + dated register note(s) (Com./Ex./moving, a marriage date, or a death note for the same person) -> Member List.
   e. Everything else (attestations, references, character certificates, letters, discharge papers, partly covered papers, fragments, newspapers) -> Capture.
5. Never output Duplicate.

## 5. Self-check before answering
- Is every paper you count really KEYABLE? Can you point to its signature? A banns notice or certificate whose bottom lies under another paper does not count.
- Did you read the notes written under each certificate (Com./Ex./flyttar/död)? Is a "marriage date" you found only a note on a priest's certificate (Member List, not Marriage)?
- Did you read "[man]s Enka" as "widow of [man]"? Is there EXPLICIT death wording ("med döden", "död", "dog", "begrofs"), or only "Enka" / "afledne"?
- Does the certificate give a birth AND a dated Com./Ex./moving/marriage note? Birth + good conduct only is a character certificate (Capture).
- Did you read every widow / Justitiæ Collegium letter to the end? Is there a written death CLAUSE ("hennes man vid sin död", "med döden afgått") -> DEATH document; or only the title "afledne" in a letter about a late Bouppteckning / debts -> OFFICIAL_LETTER? Is each word in your key_words really on the image?
- For a Member List: are the dated notes really on the certificate's own paper, above its lower edge, or on a strip of another paper along the bottom of the image?
- Is your "death document" really a separate paper about the death, or only a "dog den ..." note on a priest's certificate that also gives the same person's birth (then 4d, Member List)?
- Is a fully signed banns notice on grey paper being skipped only because the paper is dark? Grey paper is still keyable.
- Is your "banns list" really a list of couples with fees, or a "Bilagor" sheet of copied attestations (Capture)?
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
     "first_words": "<copy the FIRST words of this paper (after any 'N:o' number), e.g. 'Kungjord Lysning till Äktenskap emellan', 'Mademoiselle Carin Arnqvist, född', 'Att'>",
     "last_visible_line": "<copy the LAST line of this paper's writing that you can see>",
     "ends_with": "<one of: """ + ", ".join(ENDS_WITH) + """>",
     "keyable": true}
  ],
"ends_with" says what is directly below "last_visible_line":
  CLOSING_SIGNATURE = that line IS the closing signature (or its title such as "Comminister"), with free paper of the SAME sheet below it;
  CUT_BY_OTHER_PAPER = the edge of another paper starts right below or cuts through that line (letters cut in half). A short note like "Com 26/2 1815 Dahlén" cut by the next paper's edge is CUT_BY_OTHER_PAPER: the closing signature lies under that paper;
  CUT_BY_IMAGE_EDGE = the image or page edge; NOT_A_SIGNED_PAPER = registers, lists, boards, blank pages.
"keyable" may be true ONLY when "covered_by_other_paper" is "no", "signature_seen" is not "NOT VISIBLE", and "ends_with" is CLOSING_SIGNATURE (or NOT_A_SIGNED_PAPER for registers and lists).
  "step_applied": "<decision step, e.g. '4b-i'>",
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
                    "first_words": {"type": "string"},
                    "last_visible_line": {"type": "string"},
                    "ends_with": {"type": "string", "enum": ENDS_WITH},
                    "keyable": {"type": "boolean"},
                },
                "required": ["position", "doc_type", "persons", "key_words", "dated_notes",
                             "covered_by_other_paper", "signature_seen", "first_words", "last_visible_line",
                             "ends_with",
                             "keyable"],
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
# An example is (doctype, path, caption). Modes:
#   none     no examples
#   ci       raw CI screenshots, up to MAX_EXAMPLES_PER_CLASS per class (the original setup)
#   curated  CURATED_EXAMPLES: cleaned, captioned, one or two per class
#   visual   curated, only the classes decided by how the frame looks (Target/Coverpage/Index/Capture)
#   gt       per image: labelled images of the SAME roll, skipping the --gt-gap images on each side
#            of the image to classify (neighbours show the same loose papers, so they would leak)
def pick_examples(mode):
    """Fixed examples shared by every request ([] for 'none' and 'gt'; for 'roll' only the CI part,
    the roll part is chosen per image in examples_for)."""
    if mode in ("none", "gt"):
        return []
    if mode == "roll":
        return [(cls, CLEAN_EXAMPLES_DIR / rel, cap) for cls, rel, cap in CURATED_EXAMPLES if cls in ROLL_EXTRA_CI]
    if mode in ("curated", "visual"):
        missing = [rel for _, rel, _ in CURATED_EXAMPLES if not (CLEAN_EXAMPLES_DIR / rel).exists()]
        if missing:
            sys.exit(f"Missing cleaned examples ({missing[0]} ...). Run: python clean_examples.py")
        return [(cls, CLEAN_EXAMPLES_DIR / rel, cap) for cls, rel, cap in CURATED_EXAMPLES
                if mode == "curated" or cls in VISUAL_CLASSES]
    picks = []
    for cls, folder_name in EXAMPLE_FOLDERS.items():
        folder = EXAMPLES_DIR / folder_name
        if cls in EXAMPLE_PICKS:
            files = [folder / f for f in EXAMPLE_PICKS[cls]]
        else:
            files = sorted(p for p in folder.iterdir() if p.suffix.lower() in IMAGE_MIME)[:MAX_EXAMPLES_PER_CLASS]
        picks += [(cls, f, "") for f in files if f.exists()]
    return picks


def gt_examples(targets, gt, i, per_class, gap):
    """In-domain examples for targets[i]: for each doctype, the per_class labelled images closest to
    it in the roll but more than `gap` images away."""
    by_class = {}
    for j in sorted(range(len(targets)), key=lambda j: abs(j - i)):
        cls = gt.get(targets[j].stem)
        if targets[j].stem in DISPUTED_GT:
            continue
        if cls and abs(j - i) > gap and len(by_class.setdefault(cls, [])) < per_class:
            by_class[cls].append(targets[j])
    return [(cls, p, "Image from this same volume, classified by the keying team.")
            for cls in CLASSES for p in by_class.get(cls, [])]


def file_part(uri, path, resolution="default"):
    part = {"file_data": {"file_uri": uri, "mime_type": IMAGE_MIME[path.suffix.lower()]}}
    if resolution != "default":     # per-part resolution (Gemini 3; may need the v1alpha API)
        part["media_resolution"] = {"level": f"MEDIA_RESOLUTION_{resolution.upper()}"}
    return part


CONTEXT_TEXT = """
---
## 7. Neighbouring images (CONTEXT ONLY, do not classify them)
You also get the image(s) filmed just before and just after the image to classify. The loose papers are the same physical papers, moved or lifted between shots.
Use them ONLY to judge coverage on the image to classify:
- If a paper shows MORE of its text on a neighbouring image (more lines, its date or signature) than on the image to classify, then on the image to classify it is PARTLY COVERED.
- A signature you can only see on a neighbouring image does NOT count as seen on the image to classify.
Classify the image to classify by what is keyable on IT, never by the content of the neighbours.
"""


EXAMPLES_INTRO = """\
# REFERENCE EXAMPLES (NOT the image to classify)
Labelled example images from this project. They show what each doctype can LOOK like.
- Examples cannot show every case. Most doctypes here are decided by WORDS on the page (born, banns, married, died), not by layout: a loose paper and a bound register can have the same doctype.
- When an example and the Conversion Instructions that follow seem to disagree, the Conversion Instructions win. Never pick a doctype only because the image looks like an example.
- Faint grey boxes on some examples are leftovers of keying annotations; ignore them.
"""


ZOOM_DIR = RUNS_DIR / "zoom_cache"
ZOOM_TEXT = ("Zoomed views of the SAME image (not separate images, not extra papers), contrast-enhanced so "
             "the handwriting is easier to read: first its LEFT half, then its RIGHT half. Count papers and "
             "judge coverage on the full image above; use the zoomed views to read the words.")


def zoom_crops(target):
    """[left, right] contrast-enhanced halves (10 % overlap) of target, cached on disk."""
    from PIL import Image, ImageOps
    ZOOM_DIR.mkdir(parents=True, exist_ok=True)
    out = [ZOOM_DIR / f"{target.stem}_L.jpg", ZOOM_DIR / f"{target.stem}_R.jpg"]
    if not all(p.exists() for p in out):
        im = Image.open(target).convert("L")
        w, h = im.size
        for p, box in zip(out, [(0, 0, int(w * 0.55), h), (int(w * 0.45), 0, w, h)]):
            ImageOps.autocontrast(im.crop(box), cutoff=1).save(p, quality=92)
    return out


def build_parts(user_text, examples, uris, target, neighbours=(), example_resolution="default", zoom=False):
    """Examples first, then the rules, then the image to classify: the rules and the target stay
    next to each other at the end of the context, where the model weighs them most."""
    parts = []
    if examples:
        parts.append({"text": EXAMPLES_INTRO})
        for n, (cls, p, caption) in enumerate(examples, 1):
            label = f"Example {n}: doctype \"{cls}\"" + (f". Why: {caption}" if caption else "")
            parts.append({"text": label})
            parts.append(file_part(uris[p], p, example_resolution))
        parts.append({"text": "\n# END OF EXAMPLES\n"})
    parts.append({"text": user_text})
    if neighbours:
        parts.append({"text": CONTEXT_TEXT})
        for label, p in neighbours:
            parts.append({"text": f"Context image ({label}, NOT to classify): {p.name}"})
            parts.append(file_part(uris[p], p))
    parts.append({"text": f"\n---\n## IMAGE TO CLASSIFY\nClassify ONLY the following image ({target.name}):"})
    parts.append(file_part(uris[target], target))
    if zoom:
        parts.append({"text": ZOOM_TEXT})
        parts += [file_part(uris[p], p) for p in zoom_crops(target)]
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
        "contents": [{"role": "user", "parts": build_parts(user_text, examples, uris, target, neighbours,
                                                           cfg.get("example_resolution", "default"),
                                                           cfg.get("zoom", False))}],
        "generation_config": gen,
    }


def write_prompt_md(run_dir, system_text, user_text, examples, cfg):
    md = [f"# Prompt of run {run_dir.name}", "", "```json", json.dumps(cfg, indent=2), "```", "",
          "## System instruction", "", system_text, ""]
    if examples:
        md += ["## User turn, part 1: example images", "", EXAMPLES_INTRO]
        md += [f"- Example {n}: {cls} — {p.name}" + (f" — {cap}" if cap else "")
               for n, (cls, p, cap) in enumerate(examples, 1)]
        md += [""]
    elif cfg["examples"] == "gt":
        md += [f"## User turn, part 1: per-image examples from the same roll "
               f"({cfg['gt_shots']} per doctype, skipping {cfg['gt_gap']} images on each side)", ""]
    md += ["## User turn, part 2: Conversion Instructions", "", user_text, "", "## Then: the image to classify"]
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
def roll_examples(targets, i, gap):
    """ROLL_EXAMPLES that exist among the targets and lie more than `gap` frames from targets[i]."""
    index = {t.stem: j for j, t in enumerate(targets)}
    return [(cls, targets[index[stem]], cap) for stem, cls, cap in ROLL_EXAMPLES
            if stem in index and abs(index[stem] - i) > gap]


def examples_for(cfg, examples, targets, gt, i):
    if cfg["examples"] == "gt":
        return gt_examples(targets, gt, i, cfg["gt_shots"], cfg["gt_gap"])
    if cfg["examples"] == "roll":
        return examples + roll_examples(targets, i, cfg["gt_gap"])
    return examples


def submit(client, run_dir, cfg, system_text, user_text, examples, targets):
    zooms = [z for t in targets for z in zoom_crops(t)] if cfg.get("zoom") else []
    uris = upload_all(client, list(dict.fromkeys([p for _, p, _ in examples] + targets + zooms)))
    gt = load_ground_truth(Path(cfg["gt"]) if cfg.get("gt") else None)

    jsonl = run_dir / "batch_requests.jsonl"
    with jsonl.open("w", encoding="utf-8") as fh:
        for i, t in enumerate(targets):
            req = build_request(system_text, user_text, examples_for(cfg, examples, targets, gt, i), uris, t, cfg,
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


BANNS_DOCS = {"BANNS_LIST", "BANNS_NOTICE", "BANNS_CERT"}
BIRTH_RE = re.compile(r"f[öo]dd|född|f\. ?1[78]\d\d|år gammal|är född|natus|\b1[78]\d\d\b", re.I)
DEAD_OR_WIDOW_RE = re.compile(r"mannen d[öo]d|hustrun d[öo]d|\benka\b|\benkan\b|änka|dog den|död d", re.I)
SIMPLE_DOCS = [("TARGET", "Target"), ("TITLE_BOARD", "Coverpage"), ("INDEX", "Index")]


BANNS_START_RE = re.compile(r"kungjord|kungjord|lysning till [äa]ktenskap|förteckning på lysningar", re.I)
TITLE_ONLY_RE = re.compile(r"^\W*den\s+(af|aff|fram)l[ie]dne", re.I)
NOTE_LINE_RE = re.compile(r"^\W*(com|comm|ex|nattv|flyttar)\b", re.I)


def is_keyable(d):
    """Keyable from the observed fields, not the model's own true/false: uncovered, a signature seen,
    and the paper ends in its closing signature (registers/lists: no signature needed). A paper whose
    last visible line is a dated note ("Com 26/2 1815 Dahlén") continues under the next paper."""
    if "ends_with" not in d:                                   # runs before the ends_with field
        return bool(d.get("keyable"))
    ends, last = d.get("ends_with"), d.get("last_visible_line", "")
    if ends == "NOT_A_SIGNED_PAPER":
        return d["doc_type"] not in ("FRAGMENT",) and str(d.get("covered_by_other_paper", "")).lower().startswith("no")
    sig = str(d.get("signature_seen", "NOT VISIBLE"))
    if ends not in ("CLOSING_SIGNATURE", "CUT_BY_IMAGE_EDGE") or "NOT VISIBLE" in sig.upper():
        return False
    # "signature" that is only the writer of the last note ("Com 26/2 1815 Dahlén" / sig "Dahlén"):
    # the real closing signature is not visible
    surname = (re.findall(r"[A-Za-zÅÄÖåäöé]{3,}", sig) or [""])[-1].lower()
    return not (NOTE_LINE_RE.search(last) and surname and surname[:4] in last.lower())


LIVING_ATT_RE = re.compile(r"^\W*att\s+(herr|h:r|mamsell|jungfru|mademoiselle)\b", re.I)
NAME_STOP = {"greta", "stina", "maria", "anna", "brita", "johan", "peter", "eric", "erik", "carl", "lisa",
             "caisa", "sophia", "elisabeth", "elisabet", "christina", "catharina", "enka", "enkan", "herr",
             "jungfru", "pigan", "drängen", "visible", "justitiae", "collegium"}


def name_tokens(text):
    return {t.lower() for t in re.findall(r"[A-Za-zÅÄÖåäöéü]{5,}", text or "")} - NAME_STOP


def same_family(a, b):
    """True when two persons fields share a surname (fuzzy: OCR-like misreads 'Björkman'/'Bjfrkman')."""
    from difflib import SequenceMatcher
    return any(SequenceMatcher(None, x, y).ratio() >= 0.75 for x in a for y in b)


def decide_code(docs):
    """Decision order of the prompt (section 4), applied in code to the model's list of papers.
    The model reads the papers; this removes its mistakes in APPLYING the rules (e.g. a death letter
    plus another person's certificate answered as Capture instead of Mixed)."""
    types = [d.get("doc_type") for d in docs]
    for dt, cls in SIMPLE_DOCS:
        if dt in types:
            return cls, "code-1"
    if docs and all(t == "ILLEGIBLE" for t in types):
        return "Bad", "code-1"
    for d in docs:
        first = d.get("first_words", "")
        # a slip that opens with the banns formula is a banns notice, whatever it was called
        if BANNS_START_RE.search(first) and d["doc_type"] not in BANNS_DOCS | {"FRAGMENT"}:
            d["doc_type"] = "BANNS_NOTICE"
        # writing that BEGINS with a Com./Ex. note is the back of a form or a note slip, not a certificate
        if d["doc_type"] in ("PERSON_CERT", "MEMBER_REGISTER") and NOTE_LINE_RE.search(first):
            d["doc_type"] = "ATTESTATION"
        # "Den afledne [man]s Enka ...": the man is named by title only -> a letter, not a death document
        # "Att Herr [name] ..." attests a fact about a living man (a dead one is "afledne"/"salig")
        if d["doc_type"] == "DEATH_DOC" and LIVING_ATT_RE.search(first):
            d["doc_type"] = "ATTESTATION"
        if d["doc_type"] == "DEATH_DOC" and TITLE_ONLY_RE.search(first):
            d["doc_type"] = "OFFICIAL_LETTER"
    keyable = [d for d in docs if is_keyable(d)]
    if any(d["doc_type"] == "MOVING_OR_COMMUNION_REGISTER" for d in keyable) and \
            not any(d["doc_type"] in BANNS_DOCS | {"DEATH_DOC", "BIRTH_DOC", "PERSON_CERT"} for d in keyable):
        return "Capture", "code-3"
    if any(d["doc_type"] == "MIXED_REGISTER" for d in keyable):
        return "Mixed", "code-3"
    if any(d["doc_type"] in BANNS_DOCS for d in keyable):
        return "Marriage", "code-4a"
    deaths = [d for d in docs if d["doc_type"] == "DEATH_DOC"]   # readable even if partly covered
    if deaths:
        dead_names = name_tokens(" ".join(d.get("persons", "") for d in deaths))
        # 4b-i: a certificate of a DIFFERENT person (no shared surname with the death document)
        # 4b-ii: a certificate of the dead man or his widow does not make it Mixed
        living = [d for d in docs if d["doc_type"] in ("PERSON_CERT", "CHARACTER_CERT", "BIRTH_DOC",
                                                         "MEMBER_REGISTER")
                  and BIRTH_RE.search(f"{d.get('key_words', '')} {d.get('persons', '')}")
                  and not same_family(name_tokens(d.get("persons", "")), dead_names)]
        return ("Mixed", "code-4b-i") if living else ("Death", "code-4b-ii")
    if any(d["doc_type"] == "BIRTH_DOC" for d in keyable):
        return "Birth", "code-4c"
    if any(d["doc_type"] == "MEMBER_REGISTER" or
           (d["doc_type"] == "PERSON_CERT" and d.get("dated_notes", "").strip()) for d in keyable):
        return "Member List", "code-4d"
    return "Capture", "code-4e"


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
            a = parse_answer(r)
            if cfg.get("decide") == "code" and "visible_documents" in a:
                a["model_class"], a["model_step"] = a["page_class"], a.get("step_applied")
                a["page_class"], a["step_applied"] = decide_code(a["visible_documents"])
            votes.setdefault(name, []).append(a)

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
    ap.add_argument("--examples", choices=["none", "ci", "curated", "visual", "gt", "roll"], default="none",
                    help="few-shot images: ci = raw CI screenshots (old), curated = cleaned + captioned CI "
                         "examples, visual = curated non-data classes only, gt = labelled images of the same roll, "
                         "roll = checked + captioned images of the same roll (contrast pairs) + CI Target/Index")
    ap.add_argument("--gt-shots", type=int, default=1, help="--examples gt: examples per doctype")
    ap.add_argument("--gt-gap", type=int, default=3,
                    help="--examples gt: never use the N images on each side of the image to classify")
    ap.add_argument("--example-resolution", choices=["default", "low", "medium", "high"], default="default",
                    help="per-image media resolution for the examples (Gemini 3 per-part setting)")
    ap.add_argument("--context", type=int, default=0,
                    help="also show N neighbouring images on each side (to judge covered papers)")
    ap.add_argument("--votes", type=int, default=1, help="answers per image; the majority wins")
    ap.add_argument("--temperature", type=float, default=0.0)
    ap.add_argument("--decide", choices=["model", "code"], default="code",
                    help="code (default) = apply the decision order in Python to the model's list of papers; "
                         "model = take the model's own page_class")
    ap.add_argument("--zoom", action=argparse.BooleanOptionalAction, default=True,
                    help="also send contrast-enhanced left/right halves of the image in the same call "
                         "(default on; --no-zoom to switch off)")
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
               "examples": args.examples, "gt_shots": args.gt_shots, "gt_gap": args.gt_gap,
               "example_resolution": args.example_resolution, "context": args.context, "votes": args.votes,
               "temperature": args.temperature, "zoom": args.zoom, "decide": args.decide,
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

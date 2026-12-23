"""
Voter list PDF -> Excel
-----------------------
Run:  python voter_pdf_to_excel.py            (opens a file picker)
      python voter_pdf_to_excel.py main.pdf   (or pass the PDF path)

Creates <pdf name>.xlsx next to the PDF with one row per voter card.
Requires: pip install pymupdf openpyxl
"""
import difflib
import os
import re
import shutil
import subprocess
import sys
import statistics
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import pymupdf as fitz  # PyMuPDF
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

EPIC_RE = re.compile(r"^[A-Z]{2,4}\d{6,8}$")          # e.g. CNX0670885
RELATION_RE = re.compile(r"^(Father|Husband|Mother|Wife|Guardian|Others?)('?s)?\b", re.I)
# House label is sometimes garbled in the PDF text: "House Nu Number", "Houen House Number", "Houea Number"
HOUSE_RE = re.compile(r"^(Hou\w*\b(\s+\w{1,5})*?\s*)?Number\b\s*:?", re.I)
SKIP_RE = re.compile(r"^(Photo\w*|Availab\w*)$", re.I)   # photo placeholder text, incl. OCR "Photol"


def relation_value(line, m):
    """Text after a relation label, tolerating garbled labels such as
    "Husband's eNa Name:", "Husband's Name ame:", "Husband's N Sanjay"."""
    rest = line[m.end():]
    c = re.match(r"^[\s\w]{0,14}?:", rest)
    if c and all(len(t) <= 4 or t.lower() == "name" for t in rest[:c.end() - 1].split()):
        rest = rest[c.end():]
    elif m.group(2):                       # "Husband's N Sanjay" - colon missing
        rest = re.sub(r"^\s*(N|Na|Nam|Name)\b", "", rest, flags=re.I)
    else:
        return None                        # not really a relation label
    return re.sub(r"^\s*Name\s*:", "", rest).strip(" :")

COLUMNS = ["Serial No", "EPIC No", "Name", "Relation Type", "Relative Name",
           "House Number", "Age", "Gender", "Assembly Constituency",
           "Section", "Part No", "Page", "Note"]


def page_header(text):
    """Read Assembly / Section / Part from the page header."""
    def find(pattern):
        m = re.search(pattern, text)
        return m.group(1).strip() if m else ""
    return {
        "Assembly Constituency": re.sub(r"\s*Part No.*$", "", find(
            r"Assembly Constituency No and Name\s*:\s*(.+)")),
        "Section": find(r"Section No and Name\s*:\s*(.+)"),
        "Part No": find(r"Part No\.?\s*:\s*(\S+)"),
    }


def group_lines(words, tol=10):
    """Group words (x0,y0,x1,y1,text) into lines top->bottom, left->right.
    A word joins the current line when its vertical centre is within `tol` of the
    line's average centre: words of one printed line can sit at different heights
    ("plot 2 gat 128 no no")."""
    lines = []                         # [sum of centres, words]
    for w in sorted(words, key=lambda w: ((w[1] + w[3]) / 2, w[0])):
        mid = (w[1] + w[3]) / 2
        if lines and abs(lines[-1][0] / len(lines[-1][1]) - mid) <= tol:
            lines[-1][0] += mid
            lines[-1][1].append(w)
        else:
            lines.append([mid, [w]])
    return [" ".join(x[4] for x in sorted(ws, key=lambda x: x[0])) for _, ws in lines]


# Some PDFs contain Cyrillic look-alike letters (e.g. "ВНОТ"); map them to English.
CYRILLIC_FIX = str.maketrans("АВЕКМНОРСТХУаеорсхукьІі", "ABEKMHOPCTXYaeopcxykbIi")


def after_label(line, label_re):
    """Return the text after a label like 'Name:' / 'House Number:'."""
    return re.sub(label_re, "", line, count=1, flags=re.I).strip(" :")


def parse_card(lines):
    """Card layout is always: Name / Relative's name / House Number / Age + Gender.
    Some cards miss label words in the PDF text, so field order is used as a fallback."""
    rec = {"Name": "", "Relation Type": "", "Relative Name": "",
           "House Number": "", "Age": "", "Gender": ""}
    current = None
    for line in lines:
        line = re.sub(r"\s+", " ", line.translate(CYRILLIC_FIX)).strip()
        if not line:
            continue
        rel = RELATION_RE.match(line)
        rel_val = relation_value(line, rel) if rel else None
        if re.search(r"\bGender\b|^Age\b|\b(Male|Female)$", line, re.I):
            # prefer a clean number; tokens like ":12" are stray hidden text
            a = re.search(r"(?<![:\d])\b(\d{1,3})\b", line) or re.search(r"(\d{1,3})", line)
            g = re.search(r"\b(Fem\w*|Mal\w*|Third\w*|Other)", line, re.I)
            rec["Age"] = int(a.group(1)) if a else ""
            if g:
                word = g.group(1).lower()
                rec["Gender"] = ("Female" if word.startswith("f") else
                                 "Male" if word.startswith("m") else "Third Gender"
                                 if word.startswith("t") else "Other")
            current = None
        elif HOUSE_RE.match(line):
            rec["House Number"] = HOUSE_RE.sub("", line, count=1).strip(" :")
            current = "House Number"
        elif rel_val is not None:
            rec["Relation Type"] = rel.group(1).capitalize()
            if rel_val or not rec["Relative Name"]:  # bare "Father's" keeps a name read earlier
                rec["Relative Name"] = rel_val
            current = "Relative Name"
        elif re.match(r"^Name\b", line, re.I):
            value = after_label(line, r"^Name\s*:?")
            if not value:                # stray "Name:" left over from a split label
                continue
            # "Name:" seen again after the voter's name = relative line with a missing label
            field = "Name" if not rec["Name"] else "Relative Name"
            if field == "Relative Name" and rec["Relative Name"]:
                rec[field] += " " + value
            else:
                rec[field] = value
            current = field
        elif not rec["Name"] and current is None:
            rec["Name"] = line          # name line whose "Name:" label is missing
            current = "Name"
        elif current:                   # wrapped text continues the previous field
            rec[current] = (rec[current] + " " + line).strip()
    if rec["House Number"].strip("-: ") == "":
        rec["House Number"] = ""
    return rec


def fill_missing_serials(cards):
    """Serial numbers run left->right, top->bottom; fill any that are missing in the text."""
    prev = 0
    for c in cards:
        if c["Serial No"] == "":
            c["Serial No"] = prev + 1
        prev = c["Serial No"]
    # OCR can misread a serial ("97" -> "7"); fix one that breaks an otherwise
    # continuous run, e.g. 96, 7, 98 -> 96, 97, 98
    for i in range(1, len(cards)):
        before, cur = cards[i - 1]["Serial No"], cards[i]["Serial No"]
        after = cards[i + 1]["Serial No"] if i + 1 < len(cards) else None
        if cur != before + 1 and after in (before + 2, None):
            cards[i]["Serial No"] = before + 1


SKIP_FIRST_PAGES = 2   # opening pages hold roll/part info, not voter cards

# ---- OCR for scanned (image-only) PDFs ----
MIN_TEXT_WORDS = 20    # a page with fewer real text words is treated as a scanned image
OCR_WIDTH_PX = 2000    # pages are rendered about this wide before OCR
OCR_WORKERS = max(1, min(4, (os.cpu_count() or 2) - 1))


def find_tesseract():
    for p in (shutil.which("tesseract"), "/usr/bin/tesseract", "/usr/local/bin/tesseract",
              r"C:\Program Files\Tesseract-OCR\tesseract.exe",
              r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe"):
        if p and Path(p).exists():
            return p
    return None


def needs_ocr(page):
    return len(page.get_text("words")) < MIN_TEXT_WORDS


def render_for_ocr(page):
    """Render a page to PNG (main thread only: PyMuPDF is not thread-safe)."""
    zoom = OCR_WIDTH_PX / page.rect.width
    return page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), colorspace=fitz.csGRAY).tobytes("png"), zoom


def ocr_words(png, zoom, tesseract):
    """OCR a rendered page with Tesseract (safe to run in threads).
    Returns words as (x0, y0, x1, y1, text) in page units."""
    flags = subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0
    out = subprocess.run([tesseract, "stdin", "stdout", "-l", "eng", "--psm", "3", "tsv"],
                         input=png, capture_output=True, check=True, creationflags=flags)
    words = []
    for line in out.stdout.decode("utf-8", "replace").splitlines()[1:]:
        f = line.split("\t")
        if len(f) < 12 or f[0] != "5" or not f[11].strip():
            continue
        left, top, w, h = (int(v) / zoom for v in f[6:10])
        words.append((left, top, left + w, top + h, f[11].strip()))
    return words


def words_to_text(words):
    return "\n".join(group_lines(words))


# OCR often garbles the EPIC prefix ("TW4J2000586", "TWUJ3121266", "TWI1411644").
# Indian EPIC numbers are 3 letters + 7 digits, so keep the last 7 digits and snap
# the prefix to the closest clean prefix seen on the same page.
LOOSE_EPIC_RE = re.compile(r"^([A-Za-z][A-Za-z0-9|!]{1,4}?)([0-9OIlS]{7})$")
DIGIT_FIX = str.maketrans("OIlS", "0115")


def _prefix_distance(a, b):
    """Edit distance between two short strings."""
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb)))
        prev = cur
    return prev[-1]


def _merge_split_epics(words):
    """OCR sometimes splits an EPIC in two ("TWJ457" "1667"); join such neighbours."""
    out, i = [], 0
    while i < len(words):
        w = words[i]
        if i + 1 < len(words):
            n = words[i + 1]
            joined = w[4].strip(".,:;|") + n[4].strip(".,:;|")
            if (abs(n[1] - w[1]) < 10 and 0 <= n[0] - w[2] < 40
                    and not EPIC_RE.match(w[4]) and LOOSE_EPIC_RE.match(joined)):
                out.append((w[0], min(w[1], n[1]), n[2], max(w[3], n[3]), joined))
                i += 2
                continue
        out.append(w)
        i += 1
    return out


def repair_ocr_epics(words):
    """Fix OCR-garbled EPIC numbers (returns a new word list)."""
    words = _merge_split_epics(words)
    clean = [w[4].strip(".,:;|") for w in words]
    counts = {}
    for t in clean:
        if re.match(r"^[A-Z]{3}\d{7}$", t):
            counts[t[:3]] = counts.get(t[:3], 0) + 1
    if not counts:
        return words
    common = {p for p, n in counts.items() if n >= 3} or set(counts)
    fixed = []
    for w, t in zip(words, clean):
        if re.match(r"^[A-Z]{3}\d{7}$", t):
            # a rare prefix one letter away from a common one is an OCR slip ("TWI" -> "TWJ")
            if t[:3] not in common:
                near = [p for p in common if _prefix_distance(t[:3], p) == 1]
                if len(near) == 1:
                    t = near[0] + t[3:]
        elif m := LOOSE_EPIC_RE.match(t):
            got = m.group(1).upper()
            pre = min(counts, key=lambda p: (_prefix_distance(got, p), -counts[p]))
            if _prefix_distance(got, pre) <= 2:
                t = pre + m.group(2).translate(DIGIT_FIX)
        fixed.append((*w[:4], t if EPIC_RE.match(t) else w[4]))
    return fixed


def page_is_scanned(page):
    """True when one image covers (nearly) the whole page, i.e. a scanned page.
    Such pages may still carry a hidden text layer made by someone else's OCR."""
    area = abs(page.rect)
    return any(abs(fitz.Rect(i["bbox"]) & page.rect) > 0.8 * area
               for i in page.get_image_info())


def extract(pdf_path=None, pdf_bytes=None, progress=None, skip_pages=SKIP_FIRST_PAGES,
            ocr="auto"):
    """Read voter cards from a PDF path or from raw PDF bytes (e.g. an upload).
    `skip_pages` is either an int (skip the first N pages) or a collection of
    1-based page numbers to skip (e.g. {1, 2, 30}).
    `ocr`: "auto" = OCR every scanned page and, where the PDF also has a hidden text
    layer, combine both readings word by word; "always" = OCR every page;
    "never" = only use the PDF's own text.
    progress(page_no, total_pages, voters_so_far) is called after each page."""
    doc = fitz.open(stream=pdf_bytes, filetype="pdf") if pdf_bytes else fitz.open(pdf_path)
    skip = set(range(1, skip_pages + 1)) if isinstance(skip_pages, int) else set(skip_pages)

    def wants_ocr(page):
        if ocr == "always":
            return True
        if ocr == "never":
            return False
        return needs_ocr(page) or page_is_scanned(page)

    # scanned pages: render them here, OCR them in parallel in the background
    ocr_pages = [pno for pno, page in enumerate(doc, start=1)
                 if pno not in skip and wants_ocr(page)]
    ocr_jobs, pool = {}, None
    if ocr_pages:
        tesseract = find_tesseract()
        if not tesseract:
            raise RuntimeError(
                "This PDF is scanned images and needs OCR, but Tesseract OCR is not installed. "
                "On Streamlit Cloud: keep packages.txt (tesseract-ocr) in the repo root and "
                "reboot the app. On Windows: install it from "
                "https://github.com/UB-Mannheim/tesseract/wiki")
        pool = ThreadPoolExecutor(OCR_WORKERS)
        for pno in ocr_pages:
            ocr_jobs[pno] = pool.submit(ocr_words, *render_for_ocr(doc[pno - 1]), tesseract)

    pages = []          # (text-layer cards or None, OCR cards or None) per page
    count = 0
    try:
        for pno, page in enumerate(doc, start=1):
            if progress:
                progress(pno - 1, len(doc), count)
            if pno in skip:
                continue
            text_cards = ocr_cards = None
            if not needs_ocr(page) and ocr != "always":
                words = [w[:5] for w in page.get_text("words")]
                text_cards = parse_page(words, page_header(page.get_text()),
                                        page.rect.width, pno)
            if pno in ocr_jobs:
                words = repair_ocr_epics(ocr_jobs[pno].result())
                ocr_cards = parse_page(words, page_header(words_to_text(words)),
                                       page.rect.width, pno)
            pages.append((text_cards, ocr_cards))
            count += max(len(text_cards or []), len(ocr_cards or []))
    finally:
        if pool:
            pool.shutdown(cancel_futures=True)

    vocab = build_vocab(pages)
    rows = []
    for text_cards, ocr_cards in pages:
        rows.extend(merge_page(text_cards, ocr_cards, vocab))

    if progress:
        progress(len(doc), len(doc), len(rows))
    fill_missing_serials(rows)
    add_notes(rows)
    return rows


def add_notes(rows):
    """Explain rows worth a second look in a 'Note' column (values are not changed)."""
    for r in rows:
        notes = []
        name, rel = r["Name"].split(), r["Relative Name"].split()
        if name and rel:
            a, b = _key(name[-1]), _key(rel[-1])
            # same family name spelt two ways in the PDF itself ("Mali" / "Malai",
            # "Pawar" / "Pruvar"): kept as printed, flagged for a human to decide
            if a != b and min(len(a), len(b)) >= 3 and a[0] == b[0] and \
                    difflib.SequenceMatcher(None, a, b).ratio() >= 0.5:
                notes.append(f"Surname spelt differently in the PDF: '{name[-1]}' / "
                             f"'{rel[-1]}'")
        if r["Age"] in ("", None):
            notes.append("Age not read")
        elif not _valid_age(r["Age"]):
            notes.append(f"Age {r['Age']} looks wrong (check the PDF)")
        if r["Gender"] not in ("Male", "Female", "Third Gender"):
            notes.append("Gender not read")
        if not r["Name"] or not r["Relative Name"]:
            notes.append("Name missing")
        r["Note"] = "; ".join(notes)


# ---- combining the PDF's own text with our OCR ----
NAME_FIELDS = ("Name", "Relative Name")
NAME_DEBRIS_RE = re.compile(r"^[a-z]{0,2}a?me[.,]?[a-z]?$|^name$", re.I)   # "ame:", "me.", "wame.y"
JUNK = ",.;:|!*\u201c\u201d\"'`~=_-\u2018\u2019"


def clean_tokens(text, house=False, keep_punct=False):
    """Split a field into words, dropping label debris and stray OCR symbols.
    keep_punct keeps commas/dots printed in names ("Bramha, Hatagade") - used for
    the PDF's own text; OCR adds stray dots and commas, so they go there."""
    out = []
    for tok in str(text or "").translate(CYRILLIC_FIX).split():
        if house:
            # house numbers keep their punctuation ("Plot No. 32,", "Hari V. N.");
            # only drop a leftover label word and tokens that are pure symbols
            if not out and re.match(r"^(Num\w*|Number)[:.]?$", tok, re.I):
                continue                                # "Number Girja Pamp" -> "Girja Pamp"
            if not out:
                tok = tok.lstrip(":;.,")
            if re.search(r"\w", tok):
                out.append(tok)
            continue
        had_colon = ":" in tok or ";" in tok
        if had_colon:
            tok = re.split(r"[:;]", tok)[-1]            # "Name:Vaishali" -> "Vaishali"
        if NAME_DEBRIS_RE.match(tok) and (had_colon or "." in tok or tok.lower() in ("ame", "name")):
            continue
        if re.search(r"[A-Za-z]", tok):
            tok = tok.replace("|", "I")                 # "PALLAV|" -> "PALLAVI"
        tok = tok.strip(JUNK.replace(",", "").replace(".", "") if keep_punct else JUNK)
        if tok and re.search(r"\w", tok):
            out.append(tok)
    return out


def _is_name_word(tok):
    """Words that can't be part of a person's name: numbers, house-label pieces."""
    return not re.search(r"\d", tok) and not re.match(r"^Hou\w*$|^Number$", tok, re.I)


def _key(tok):
    return re.sub(r"\W", "", tok.lower())


def _near(a, b):
    a, b = _key(a), _key(b)
    return a == b or (min(len(a), len(b)) >= 4 and _prefix_distance(a, b) <= 2)


def build_vocab(pages):
    """How often each name word occurs in the whole document (both readings)."""
    vocab = {}
    for cards in (c for pair in pages for c in pair if c):
        for rec in cards:
            for f in NAME_FIELDS:
                for tok in clean_tokens(rec[f]):
                    k = _key(tok)
                    vocab[k] = vocab.get(k, 0) + 1
    return vocab


def choose_word(t, o, vocab):
    """Pick between the text-layer word t and the OCR word o."""
    tk, ok = _key(t), _key(o)
    if tk == ok:
        return t
    if len(ok) > len(tk) and ok.startswith(tk) and o.isalpha():
        return o                         # text layer cut the word short: "Pati" -> "Patil"
    if not o.replace(".", "").isalpha():
        return t                         # OCR word has digits/symbols in it
    if not t.replace(".", "").isalpha():
        return o
    # OCR wins only when its spelling is clearly more common in this roll
    # ("Ishag" -> "Ishaq"), not on a tie ("Shauqat" read by OCR as "Shaugat")
    return o if vocab.get(ok, 0) >= 2 * vocab.get(tk, 0) + 1 else t


def merge_text(t_text, o_text, vocab, house=False):
    """Combine two readings of one field word by word."""
    tt, ot = clean_tokens(t_text, house, keep_punct=True), clean_tokens(o_text, house)
    if house:
        # the text layer is more exact for numbers ("180/2B" vs OCR "180/28"); OCR only
        # fills in a house number the text layer does not have at all
        if not ot and len(tt) == 1 and len(_key(tt[0])) <= 3 and not re.search(r"\d", tt[0]) \
                and o_text is not None and tt[0].islower():
            return ""          # stray word of the hidden text layer ("har"); OCR sees nothing
        if ot:                 # stray ".197" in front of "187" that OCR does not see
            okeys = {_key(x) for x in ot}
            tt = [x for x in tt if not (re.match(r"^[.,]\w", x) and _key(x) not in okeys)]
        return " ".join(tt) if tt else " ".join(ot)
    if not tt or not ot:
        return " ".join(tt or ot)
    sm = difflib.SequenceMatcher(None, [_key(x) for x in tt], [_key(x) for x in ot],
                                 autojunk=False)
    out = []                       # (word, only_in_text_layer)
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == "equal":
            out += [(w, False) for w in tt[i1:i2]]
            continue
        n = min(i2 - i1, j2 - j1) if op == "replace" else 0
        for a, b in zip(tt[i1:i1 + n], ot[j1:j1 + n]):
            out.append((choose_word(a, b, vocab), False))
        out += [(w, True) for w in tt[i1 + n:i2]]
        # words only OCR has are skipped: they are mostly text from neighbouring lines
    # words only the text layer has: drop non-name words and doubled/broken copies of
    # a neighbour ("syama syama", "Shimpi Shimni", "GA GAJANAN"); keep the rest
    final = []
    for i, (tok, t_only) in enumerate(out):
        if t_only:
            nxt = out[i + 1][0] if i + 1 < len(out) else ""
            nxt_kept = i + 1 < len(out) and not out[i + 1][1]
            if (not _is_name_word(tok)
                    or any(_near(tok, w) for w in final)
                    or (nxt_kept and _near(tok, nxt))
                    or any(_near(tok, w) for w, o in out[i + 1:] if not o)
                    or (len(_key(tok)) <= 2 and _key(nxt).startswith(_key(tok)))):
                continue
        final.append(tok)
    return " ".join(final)


def _valid_age(v):
    return isinstance(v, int) and 18 <= v <= 120


def merge_record(t, o, vocab):
    if o is None:
        return t
    rec = dict(t)
    for f in NAME_FIELDS:
        rec[f] = merge_text(t[f], o[f], vocab)
    rec["House Number"] = merge_text(t["House Number"], o["House Number"], vocab, house=True)
    if not _valid_age(t["Age"]) and _valid_age(o["Age"]):
        rec["Age"] = o["Age"]
    for f in ("Gender", "Relation Type", "Serial No", "Assembly Constituency", "Section",
              "Part No"):
        if rec[f] in ("", None):
            rec[f] = o[f]
    return rec


def merge_page(text_cards, ocr_cards, vocab):
    if text_cards is None or ocr_cards is None:
        cards = text_cards if ocr_cards is None else ocr_cards
        if ocr_cards is not None:        # OCR only: still remove label debris
            for rec in cards:
                for f in NAME_FIELDS:
                    rec[f] = " ".join(clean_tokens(rec[f]))
                rec["House Number"] = " ".join(clean_tokens(rec["House Number"], house=True))
        return [_strip_pos(c) for c in cards or []]
    # pair the two readings of a card by where it sits on the page, not by EPIC:
    # OCR can misread an EPIC digit ("NIE7776909" for "NIE7776906")
    def same_card(t, o):
        return abs(t["_x"] - o["_x"]) < 100 and abs(t["_y"] - o["_y"]) < 40

    unused = list(ocr_cards)
    merged = []
    for t in text_cards:
        o = next((o for o in unused if same_card(t, o)), None)
        if o is not None:
            unused.remove(o)
        merged.append(merge_record(t, o, vocab))
    merged += unused                     # cards whose EPIC the text layer does not have
    # reading order: cards whose EPIC lines are within 50 units form one row, then left->right
    merged.sort(key=lambda c: c["_y"])
    row, last = -1, None
    for c in merged:
        if last is None or c["_y"] - last > 50:
            row += 1
        c["_row"], last = row, c["_y"]
    merged.sort(key=lambda c: (c["_row"], c["_x"]))
    return [_strip_pos(c) for c in merged]


def _strip_pos(c):
    return {k: v for k, v in c.items() if not k.startswith("_")}


def parse_page(words, header, page_width, pno):
    """Turn one page's words into voter rows."""
    rows = []
    col_w = page_width / 3

    epics = [w for w in words if EPIC_RE.match(w[4])]
    if not epics:
        return rows
    ys = sorted({round(e[1]) for e in epics})
    gaps = [b - a for a, b in zip(ys, ys[1:]) if b - a > 50]
    row_h = statistics.median(gaps) if gaps else 300

    # reading order: row by row (rows = EPIC lines within 50px), then left->right
    row_of, row_no, last_y = {}, -1, None
    for y in ys:
        if last_y is None or y - last_y > 50:
            row_no += 1
        row_of[y], last_y = row_no, y
    epics.sort(key=lambda e: (row_of[round(e[1])], e[0]))

    for e in epics:
        col = int(e[0] // col_w)
        x_lo, x_hi = col * col_w, (col + 1) * col_w
        top = e[1] - 10
        below = [o[1] for o in epics
                 if int(o[0] // col_w) == col and o[1] > e[1] + 20]
        bottom = min(below) - 10 if below else top + row_h

        card = [w for w in words
                if x_lo <= w[0] < x_hi and top <= w[1] < bottom
                and w is not e and not SKIP_RE.match(w[4])]
        serial = next((w[4] for w in card
                       if w[4].isdigit() and abs(w[1] - e[1]) < 15 and w[0] < e[0]), "")
        body = [w for w in card if w[1] > e[3]]  # everything under the serial/EPIC line

        rec = parse_card(group_lines(body))
        rec.update({"Serial No": int(serial) if serial else "", "EPIC No": e[4],
                    "Page": pno, **header, "_y": e[1], "_x": e[0]})
        rows.append(rec)
    return rows


def save_excel(rows, out_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Voters"
    ws.append(COLUMNS)
    for r in rows:
        ws.append([r.get(c, "") for c in COLUMNS])

    head_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for i, col in enumerate(COLUMNS, start=1):
        width = max(len(col), *(len(str(r.get(col, ""))) for r in rows)) if rows else len(col)
        ws.column_dimensions[get_column_letter(i)].width = min(width + 2, 60)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(out_path)


def choose_pdf():
    import tkinter as tk
    from tkinter import filedialog
    root = tk.Tk()
    root.withdraw()
    path = filedialog.askopenfilename(title="Select voter list PDF",
                                      filetypes=[("PDF files", "*.pdf")])
    root.destroy()
    return path


def main():
    pdf = sys.argv[1] if len(sys.argv) > 1 else choose_pdf()
    if not pdf:
        print("No PDF selected.")
        return
    pdf = Path(pdf)
    rows = extract(pdf)
    out = pdf.with_suffix(".xlsx")
    save_excel(rows, out)
    print(f"Extracted {len(rows)} voters -> {out}")

    try:  # show a popup when run from the file picker
        if len(sys.argv) == 1:
            from tkinter import messagebox
            messagebox.showinfo("Done", f"Extracted {len(rows)} voters\n\nSaved to:\n{out}")
    except Exception:
        pass


if __name__ == "__main__":
    main()

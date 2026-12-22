"""
Voter list PDF -> Excel
-----------------------
Run:  python voter_pdf_to_excel.py            (opens a file picker)
      python voter_pdf_to_excel.py main.pdf   (or pass the PDF path)

Creates <pdf name>.xlsx next to the PDF with one row per voter card.
Requires: pip install pymupdf openpyxl
"""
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
           "Section", "Part No", "Page"]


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
    """Group words (x0,y0,x1,y1,text) into lines top->bottom, left->right."""
    lines = []
    for w in sorted(words, key=lambda w: (w[1], w[0])):
        if lines and abs(lines[-1][0] - w[1]) <= tol:
            lines[-1][1].append(w)
        else:
            lines.append([w[1], [w]])
    return [" ".join(x[4] for x in sorted(ws, key=lambda x: x[0])) for _, ws in lines]


# Some PDFs contain Cyrillic look-alike letters (e.g. "ВНОТ"); map them to English.
CYRILLIC_FIX = str.maketrans("АВЕКМНОРСТХУаеорсхукь", "ABEKMHOPCTXYaeopcxykb")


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
    for p in (shutil.which("tesseract"), r"C:\Program Files\Tesseract-OCR\tesseract.exe",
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


def extract(pdf_path=None, pdf_bytes=None, progress=None, skip_pages=SKIP_FIRST_PAGES):
    """Read voter cards from a PDF path or from raw PDF bytes (e.g. an upload).
    `skip_pages` is either an int (skip the first N pages) or a collection of
    1-based page numbers to skip (e.g. {1, 2, 30}).
    progress(page_no, total_pages, voters_so_far) is called after each page."""
    doc = fitz.open(stream=pdf_bytes, filetype="pdf") if pdf_bytes else fitz.open(pdf_path)
    skip = set(range(1, skip_pages + 1)) if isinstance(skip_pages, int) else set(skip_pages)

    # scanned pages: render them here, OCR them in parallel in the background
    ocr_pages = [pno for pno, page in enumerate(doc, start=1)
                 if pno not in skip and needs_ocr(page)]
    ocr_jobs, pool = {}, None
    if ocr_pages:
        tesseract = find_tesseract()
        if not tesseract:
            raise RuntimeError("This PDF is scanned images and needs OCR, but Tesseract OCR is "
                               "not installed (https://github.com/UB-Mannheim/tesseract/wiki).")
        pool = ThreadPoolExecutor(OCR_WORKERS)
        for pno in ocr_pages:
            ocr_jobs[pno] = pool.submit(ocr_words, *render_for_ocr(doc[pno - 1]), tesseract)

    rows = []
    try:
        for pno, page in enumerate(doc, start=1):
            if progress:
                progress(pno - 1, len(doc), len(rows))
            if pno in skip:
                continue
            if pno in ocr_jobs:
                words = repair_ocr_epics(ocr_jobs[pno].result())
                header = page_header(words_to_text(words))
            else:
                words = [w[:5] for w in page.get_text("words")]
                header = page_header(page.get_text())
            rows.extend(parse_page(words, header, page.rect.width, pno))
    finally:
        if pool:
            pool.shutdown(cancel_futures=True)

    if progress:
        progress(len(doc), len(doc), len(rows))
    fill_missing_serials(rows)
    return rows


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
                    "Page": pno, **header})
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

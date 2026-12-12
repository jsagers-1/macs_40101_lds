"""
Scrape the wives of early LDS ecclesiastical leaders from three papers and
write a leader x wife marriage matrix plus a per-wife detail table to Excel.

Sources (expected in the same folder as this script, or pass --pdf-dir):
  - Dialogue_V29N02_21.pdf          Todd Compton, "A Trajectory of Plurality"
                                    (Joseph Smith; table on PDF pp. 2-3)
  - Dialogue_V20N03_59.pdf          Jeffery O. Johnson, "Determining and Defining
                                    'Wife'" (Brigham Young; Table 1, journal
                                    pp. 65-69 = PDF pp. 9-13)
  - Kimball-HeberCKimball-1975.pdf  Stanley B. Kimball, "Heber C. Kimball and
                                    Family, The Nauvoo Years" (BYU Studies;
                                    narrative text, no table)

Matrix cell values:
  0 = not married to this leader (in the source papers)
  1 = the first of these leaders the woman married (by marriage date)
  2 = the second of these leaders she married, 3 = the third, ...

Usage:
  python wives_scraper.py                 # writes _test.xlsx next to the PDFs for testing purposes
  python wives_scraper.py --out other.xlsx --pdf-dir path/to/pdfs
"""

import argparse
import re
from pathlib import Path

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

JS_PDF = "Dialogue_V29N02_21.pdf"
BY_PDF = "Dialogue_V20N03_59.pdf"
HCK_PDF = "Kimball-HeberCKimball-1975.pdf"

LEADERS = ["Joseph Smith", "Brigham Young", "Heber C. Kimball"]

MONTHS = {m: i for i, m in enumerate(
    ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], 1)}

# Spelling differences between papers that automatic matching can't catch.
NAME_ALIASES = {"presendia": "prescendia", "francis": "frances"}


# --------------------------------------------------------------------------- helpers
def page_lines(page):
    """Group a page's words into visual lines (words within ~3pt vertically)."""
    words = sorted(page.extract_words(), key=lambda w: (w["top"], w["x0"]))
    lines = []
    for w in words:
        if lines and abs(w["top"] - lines[-1]["top"]) <= 3:
            lines[-1]["words"].append(w)
        else:
            lines.append({"top": w["top"], "words": [w]})
    for ln in lines:
        ln["words"].sort(key=lambda w: w["x0"])
        ln["text"] = " ".join(w["text"] for w in ln["words"])
    return lines


def join_fragments(frags):
    """Join wrapped text fragments, closing up end-of-line hyphenation."""
    out = ""
    for f in frags:
        f = f.strip()
        if not f:
            continue
        if out.endswith("-") and f[:1].islower():
            out = out[:-1] + f
        else:
            out = f"{out} {f}" if out else f
    return re.sub(r"\s+", " ", out).strip()


def fix_ocr_spacing(s):
    """'LucyBigelow' -> 'Lucy Bigelow', 'James T.Cobb' -> 'James T. Cobb'."""
    s = re.sub(r"(?<=[a-z])(?=[A-Z][a-z])", " ", s)
    s = re.sub(r"(?<=\.)(?=[A-Z][a-z])", " ", s)
    return s


def first_year(s):
    m = re.search(r"(1[78]\d\d)", s or "")
    return int(m.group(1)) if m else None


def first_number(s):
    m = re.search(r"\d+", s or "")
    return int(m.group()) if m else None


def sort_key(year, date_text):
    """(year, month) for ordering marriages; month 0 if unknown."""
    month = 0
    m = re.search(r"\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)", (date_text or "").lower())
    if m:
        month = MONTHS[m.group(1)]
    return (year or 9999, month)


def match_key(name):
    """Identity key for cross-paper matching: first given name + maiden surname.

    Parenthesised married surnames are dropped, e.g.
    'Zina Diantha Huntington (Jacobs)' and 'Zina Huntington' both -> 'zina huntington'.
    """
    base = re.sub(r"\(.*?\)", "", name)
    base = re.sub(r"[^A-Za-z .'-]", " ", base)
    toks = [t.strip(".").lower() for t in base.split() if t.strip(".")]
    if not toks:
        return name.lower()
    first, last = toks[0], toks[-1]
    first = NAME_ALIASES.get(first, first)
    return f"{first} {last}"


# --------------------------------------------------------------------------- Joseph Smith
def scrape_joseph_smith(pdf_path):
    """Parse Compton's chart (PDF pp. 2-3) by column x-positions.

    Columns: Date of Marriage | Status | Age | Name at Time of Marriage | After Joseph.
    A record starts at an 'N.' token in the Name column; every word below it (in any
    column) belongs to that record until the next 'N.' token.
    """
    confirmed, possible = [], []
    posthumous_text = ""
    with pdfplumber.open(pdf_path) as pdf:
        section = "confirmed"
        records = []
        for pno in (1, 2):  # 0-based: PDF pages 2 and 3
            page = pdf.pages[pno]
            lines = page_lines(page)
            # Column boundaries from header words on p.2; p.3 uses the same layout
            # (offsets measured from the 'N.' anchors per page).
            # Most common x of 'N.' tokens = left edge of the Name column (the footnote
            # paragraph on p.3 also has '1.', '2.' tokens, so don't use min()).
            anchor_xs = [round(w["x0"]) for ln in lines for w in ln["words"]
                         if re.fullmatch(r"\d+\.", w["text"])]
            name_x = max(set(anchor_xs), key=anchor_xs.count) - 3
            status_x, age_x, after_x = name_x - 58, name_x - 31, name_x + 96
            for ln in lines:
                txt = ln["text"]
                if txt.startswith("Possible Wives"):
                    section = "possible"
                    continue
                if txt.startswith("SG: Single"):
                    section = "end"
                if section == "end":
                    continue
                if ln["top"] < 75 and pno == 1:  # title + header rows
                    continue
                cols = {"date": [], "status": [], "age": [], "name": [], "after": []}
                anchor = None
                for w in ln["words"]:
                    x = w["x0"]
                    if x >= after_x:
                        cols["after"].append(w["text"])
                    elif x >= name_x:
                        if anchor is None and re.fullmatch(r"\d+\.", w["text"]) and not cols["name"]:
                            anchor = w["text"]
                        else:
                            cols["name"].append(w["text"])
                    elif x >= age_x:
                        cols["age"].append(w["text"])
                    elif x >= status_x:
                        cols["status"].append(w["text"])
                    else:
                        cols["date"].append(w["text"])
                if anchor:
                    records.append({"section": section, "num": int(anchor[:-1]),
                                    "page": pno + 1, **{k: [] for k in cols}})
                if not records:
                    continue
                rec = records[-1]
                for k, v in cols.items():
                    if v:
                        rec[k].append(" ".join(v))
            if section == "end":
                full = page.extract_text()
                m = re.search(r"Early posthumous marriages.*?There\s+is no evidence", full, re.S)
                if m:
                    posthumous_text = m.group(0)

    for rec in records:
        # Name column = woman's name, then (optionally) first-husband lines that start
        # with a marker (*, ", \) or a parenthetical note like '(widow of ...)'.
        name_parts, husband_parts = [], []
        for frag in rec["name"]:
            if husband_parts or re.match(r'^[*"\\“]|^\(widow|^\(Mulholland', frag) \
                    or re.search(r"\b(non-)?LDS\b", frag) and name_parts and not name_parts[-1].endswith("-"):
                husband_parts.append(frag)
            else:
                name_parts.append(frag)
        name = join_fragments(name_parts)
        name = re.sub(r"\s+\)", ")", name)
        row = {
            "leader": "Joseph Smith",
            "num": rec["num"],
            "name_as_printed": name,
            "date_raw": join_fragments(rec["date"]),
            "status_raw": " ".join(rec["status"]),
            "age_raw": " ".join(rec["age"]),
            "first_husband": re.sub(r'^[*"\\“]\s*', "", join_fragments(husband_parts)),
            "after": join_fragments(rec["after"]),
            "pdf_page": rec["page"],
        }
        row["year"] = first_year(row["date_raw"])
        row["age"] = first_number(row["age_raw"])
        (confirmed if rec["section"] == "confirmed" else possible).append(row)

    posthumous = []
    if posthumous_text:
        body = re.sub(r"\s+", " ", posthumous_text)
        body = body.split(":", 1)[1].rsplit(". There", 1)[0]
        for part in re.split(r";\s*(?:and\s+)?", body):
            part = re.sub(r"^\d+\.\s*", "", part.strip()).strip(" .")
            part = re.sub(r"(\w)- (\w)", r"\1\2", part)
            if part:
                posthumous.append(part)
    return confirmed, possible, posthumous


JS_STATUS = {"SG": "Single", "WD": "Widowed", "MD": "Married to another man (polyandrous)"}


# --------------------------------------------------------------------------- Brigham Young
def scrape_brigham_young(pdf_path):
    """Parse Johnson's Table 1 (journal pp. 65-69 = PDF pp. 9-13).

    Columns: [No.] Marriage Date | Name, birth-death | Other Husbands.
    'Other Husbands' are numbered by the woman's marriage sequence: (1) = before
    Brigham Young, (2)+ = after him.
    """
    rows = []
    with pdfplumber.open(pdf_path) as pdf:
        for pno in range(8, 13):
            page = pdf.pages[pno]
            lines = page_lines(page)
            started = False
            for ln in lines[1:]:  # skip running head
                txt = ln["text"]
                first = ln["words"][0]["text"]
                # footnotes (e.g. '1 Miriam Works. "History...') end the table on each page
                if re.fullmatch(r"\d+", first) or txt.startswith("Unless otherwise"):
                    break
                if txt.startswith(("TABLE", "WIVES OF", "Marriage Date")) or txt.startswith("Married "):
                    continue
                m = re.match(r"^(\d+)\.\s*(.*)$", txt)
                if m:
                    started = True
                    rows.append({"num": int(m.group(1)), "page": pno + 1, "lines": [m.group(2)]})
                elif started and rows:
                    rows[-1]["lines"].append(txt)

    out = []
    for r in rows:
        text = fix_ocr_spacing(" ".join(r["lines"]))
        text = text.replace("—", "-")
        text = re.sub(r"^(18\d\d)(Jan|Feb|March|April|May|June|July|Aug|Sept|Oct|Nov|Dec)\.?(\d+)",
                      r"\1 \2. \3", text)  # '1846Feb.3' -> '1846 Feb. 3'
        m = re.match(
            r"^(?P<date>(?:before\s+)?1[78]\d\d"
            r"(?:\s+(?:Jan|Feb|March|April|May|June|July|Aug|Sept|Oct|Nov|Dec)[a-z]*\.?)?"
            r"(?:\s+\d{1,2}(?!\d))?)\s+"
            r"(?P<name>.+?),\s*(?P<born>1[78]\d\d)\s*-\s*(?P<died>\d{2,4}|not known)\s*(?P<rest>.*)$",
            text)
        if not m:
            raise ValueError(f"Unparsed Brigham Young row {r['num']}: {text!r}")
        born, died = int(m.group("born")), m.group("died")
        if died.isdigit() and len(died) == 2:
            died = int(str(born)[:2] + died)
            if died < born:
                died += 100
        elif died.isdigit():
            died = int(died)
        rest = m.group("rest").strip()
        husbands = re.findall(r"\((\d)\)\s*([^()]+?)(?=\s*\(\d\)|$)", rest)
        husbands = [(int(n), fix_ocr_spacing(h.strip())) for n, h in husbands]
        year = first_year(m.group("date"))
        prior = [h for n, h in husbands if n == 1]
        if "not known" in rest:
            status = "Unknown (table: 'not known')"
        elif prior and prior[0] == "Joseph Smith":
            status = "Widow of Joseph Smith"
        elif prior:
            status = "Previously married (husband (1) listed)"
        else:
            status = "No prior husband listed"
        out.append({
            "leader": "Brigham Young",
            "num": r["num"],
            "name_as_printed": m.group("name").strip(),
            "date_raw": re.sub(r"\s+", " ", m.group("date")).strip(),
            "year": year,
            "birth": born,
            "death": died,
            "age": (year - born) if year else None,
            "status": status,
            "other_husbands": "; ".join(f"({n}) {h}" for n, h in husbands) or rest,
            "pdf_page": r["page"],
        })
    return out


# --------------------------------------------------------------------------- Heber C. Kimball
def scrape_kimball(pdf_path):
    """Find wives named in Kimball's narrative text.

    The paper has no table, so the scraper targets the passages that list wives:
      1. the plural-marriage overview ('first plural wife ... in 1842. Then in
         September 1844, he married ... In 1845 he married ...')
      2. the exodus paragraph ('twelve wives (including ...)', 'Among his wives
         temporarily left behind were ...')
      3. 'Vilate, his first wife' / 'Vilate Murray Kimball'
    and splits the name lists on commas / 'and'.
    """
    with pdfplumber.open(pdf_path) as pdf:
        pages = [(i + 1, p.extract_text() or "") for i, p in enumerate(pdf.pages)]
    full = ""
    offsets = []
    for pno, t in pages:
        offsets.append((len(full), pno))
        full += t + "\n"
    flat = re.sub(r"-\s*\n\s*-?\s*\n?", "", full)          # rejoin hyphenated words
    flat = re.sub(r"\s+", " ", flat)

    def page_of(pattern):
        m = re.search(pattern, full)
        if not m:
            return None
        return max(p for off, p in offsets if off <= m.start())

    found = []

    def add(name, year, date_raw, passage, quote, note=""):
        name = re.sub(r"\[.*?\]", "", name).strip(" .,")
        name = re.sub(r"^the sisters\s+", "", name)

        def same(a, b):  # same key, or a bare first name matching an earlier full name
            ka, kb = match_key(a), match_key(b)
            return ka == kb or (" " not in a.strip() and kb.split()[0] == ka.split()[0])
        if name and not any(same(name, f["name_as_printed"]) for f in found):
            found.append({"leader": "Heber C. Kimball", "name_as_printed": name, "year": year,
                          "date_raw": date_raw, "passage": passage, "quote": quote, "note": note})

    def split_names(s):
        s = re.sub(r",\s*grandmother of President Spencer W\. Kimball", "", s)
        parts = re.split(r",\s*(?:and\s+)?|\s+and\s+", s)
        return [p for p in (x.strip() for x in parts) if p]

    # Vilate (first wife). Paper: 'married forty-five wives between 1822 and 1857'.
    if re.search(r"Vilate, his first wife", flat):
        m = re.search(r"Vilate Murray Kimball", flat)
        add("Vilate Murray" if m else "Vilate", 1822, "1822 (inferred)",
            "Plural marriage overview / fn. 36", "Vilate, his first wife ...",
            "Year inferred: paper says his 45 marriages ran 1822-1857 and Vilate was his first wife.")

    # Overview paragraph
    m = re.search(r"first plural wife, (?P<w1>[A-Z][\w .]+?), in (?P<y1>18\d\d)\. "
                  r"Then in (?P<m2>\w+) (?P<y2>18\d\d), he married (?P<l2>.+?)\. "
                  r"In (?P<y3>18\d\d) he married at least \w+ more wives (?P<l3>.+?)\. Then", flat)
    if m:
        p = page_of(r"first plural wife")
        add(m.group("w1"), int(m.group("y1")), m.group("y1"), f"PDF p.{p}",
            m.group(0)[:120], "First plural wife.")
        for n in split_names(m.group("l2")):
            add(n, int(m.group("y2")), f"{m.group('m2')} {m.group('y2')}", f"PDF p.{p}",
                f"Then in {m.group('m2')} {m.group('y2')}, he married ...")
        l3 = re.sub(r"^the sisters (\w+) and (\w+) (\w+),", r"\1 \3, \2 \3,", m.group("l3"))
        for n in split_names(l3):
            add(n, int(m.group("y3")), m.group("y3"), f"PDF p.{p}",
                f"In {m.group('y3')} he married at least five more wives ...")

    # Exodus paragraph (Feb. 1846)
    p = page_of(r"Among his wives")
    m = re.search(r"\w+ wives \(including (?P<l>.+?)\), four young sons", flat)
    if m:
        l = re.sub(r"\s*\[who was preg-? ?nant\]", "", m.group("l"))
        l = re.sub(r"(\w+) and (\w+) (Sanders)", r"\1 \3, \2 \3", l)
        for n in split_names(l):
            add(n, None, "", f"PDF p.{p}", "twelve wives (including ...) [left Nauvoo with him, Feb. 1846]",
                "Named as a wife leaving Nauvoo with Kimball (Feb. 1846); marriage date not given.")
    m = re.search(r"Among his wives temporarily left behind were (?P<l>.+?)\. Kimball and", flat)
    if m:
        l = m.group("l")
        l = re.sub(r"with a [\w -]+? (?:infant|baby)", "", l)
        l = re.sub(r"the sis-? ?ters (\w+) and (\w+) (\w+)", r"\1 \3, \2 \3", l)
        l = re.sub(r",? who were all pregnant", "", l)
        for n in split_names(l):
            add(n, None, "", f"PDF p.{p}", "Among his wives temporarily left behind were ...",
                "Named as a wife left behind in Nauvoo (Feb. 1846); marriage date not given.")
    return found


# --------------------------------------------------------------------------- assemble
def build(pdf_dir):
    js, js_possible, js_posthumous = scrape_joseph_smith(pdf_dir / JS_PDF)
    by = scrape_brigham_young(pdf_dir / BY_PDF)
    hck = scrape_kimball(pdf_dir / HCK_PDF)

    marriages = []
    for r in js:
        marriages.append({
            **r, "source": "Compton (1996), Dialogue 29:2, table p. 2-3",
            "status": JS_STATUS.get(r["status_raw"], r["status_raw"]),
            "status_derived": "No (table code: %s)" % r["status_raw"],
            "age_derived": "No",
            "other": (("First husband: " + r["first_husband"].strip("()") + ". ") if r["first_husband"] else "")
                     + "After Joseph: " + r["after"],
            "note": "",
        })
    for r in by:
        marriages.append({
            **r, "source": "Johnson (1987), Dialogue 20:3, Table 1 pp. 65-69",
            "age_raw": "", "status_derived": "Yes (from 'Other Husbands')",
            "age_derived": "Yes (marriage year - birth year, +/-1)",
            "other": f"Born-died: {r['birth']}-{r['death']}. Other husbands: {r['other_husbands'] or 'none listed'}",
            "note": "",
        })
    for r in hck:
        marriages.append({
            **r, "source": "S. Kimball (1975), BYU Studies 15:4", "pdf_page": r["passage"],
            "age": None, "age_raw": "", "status": "", "status_derived": "Not given in paper",
            "age_derived": "Not given in paper",
            "other": f'Text: "{r["quote"]}"',
            "note": ("Named in Kimball (1975), which says he married 45 wives in all; "
                     "only the wives named in the paper are listed. " + r["note"]).strip(),
        })

    # Assign each woman one identity across papers.
    women = {}   # key -> display name
    order = []
    for r in marriages:
        k = match_key(r["name_as_printed"])
        r["key"] = k
        if k not in women:
            women[k] = re.sub(r"\s*\(.*?\)", "", r["name_as_printed"]).strip()
            order.append(k)

    # Marriage order among these leaders (1 = first, 2 = second, ...).
    by_woman = {}
    for r in marriages:
        by_woman.setdefault(r["key"], []).append(r)
    for k, rs in by_woman.items():
        rs.sort(key=lambda r: sort_key(r["year"], r["date_raw"]))
        for i, r in enumerate(rs, 1):
            r["order"] = i
        if len(rs) > 1:
            for r in rs:
                others = [f"{o['leader']} ({o['year'] or 'n.d.'})" for o in rs if o is not r]
                r["also_married"] = "; ".join(others)
    for r in marriages:
        r.setdefault("also_married", "")
        r["wife"] = women[r["key"]]

    return marriages, women, order, js_possible, js_posthumous


def write_excel(out_path, marriages, women, order, js_possible, js_posthumous):
    wb = Workbook()
    bold = Font(bold=True)
    head_fill = PatternFill("solid", fgColor="DDEBF7")

    # ---- Tab 1: matrix
    ws = wb.active
    ws.title = "Marriage Matrix"
    ws.cell(1, 1, "Leader \\ Wife").font = bold
    for j, k in enumerate(order, 2):
        c = ws.cell(1, j, women[k])
        c.font = bold
        c.fill = head_fill
        c.alignment = Alignment(text_rotation=90, horizontal="center")
        ws.column_dimensions[get_column_letter(j)].width = 4
    cell_val = {(r["leader"], r["key"]): r["order"] for r in marriages}
    for i, leader in enumerate(LEADERS, 2):
        ws.cell(i, 1, leader).font = bold
        for j, k in enumerate(order, 2):
            v = cell_val.get((leader, k), 0)
            c = ws.cell(i, j, v)
            c.alignment = Alignment(horizontal="center")
            if v == 1:
                c.fill = PatternFill("solid", fgColor="C6EFCE")
            elif v >= 2:
                c.fill = PatternFill("solid", fgColor="FFEB9C")
    ws.column_dimensions["A"].width = 18
    ws.row_dimensions[1].height = 190
    ws.freeze_panes = "B2"
    n = len(LEADERS) + 3
    ws.cell(n, 1, "Key:").font = bold
    ws.cell(n + 1, 1, "0 = not married to this leader in the source papers")
    ws.cell(n + 2, 1, "1 = first of these leaders she married (by date)")
    ws.cell(n + 3, 1, "2 = second of these leaders she married (e.g., Joseph Smith's widows later married to Brigham Young or Heber C. Kimball)")
    ws.cell(n + 4, 1, "Heber C. Kimball row: only the wives named in Kimball (1975) are included; the paper says he married 45 in all.")

    # ---- Tab 2: details
    wd = wb.create_sheet("Wife Details")
    cols = [("Leader", "leader"), ("Wife (matched name)", "wife"), ("Name as printed", "name_as_printed"),
            ("No. in source table", "num"), ("Marriage date (as printed)", "date_raw"),
            ("Year married", "year"), ("Age at marriage", "age"), ("Age as printed", "age_raw"),
            ("Age derived?", "age_derived"), ("Status at marriage", "status"),
            ("Status derived?", "status_derived"), ("Marriage order among these leaders", "order"),
            ("Also married (these leaders)", "also_married"), ("Other husbands / after-life details", "other"),
            ("Source", "source"), ("PDF page", "pdf_page"), ("Note", "note")]
    for j, (h, _) in enumerate(cols, 1):
        c = wd.cell(1, j, h)
        c.font = bold
        c.fill = head_fill
    leader_rank = {l: i for i, l in enumerate(LEADERS)}
    rows = sorted(marriages, key=lambda r: (leader_rank[r["leader"]], r.get("num") or 999,
                                            sort_key(r["year"], r["date_raw"])))
    for i, r in enumerate(rows, 2):
        for j, (_, key) in enumerate(cols, 1):
            wd.cell(i, j, r.get(key))
    widths = [16, 28, 36, 8, 18, 8, 8, 10, 22, 34, 24, 10, 32, 70, 34, 10, 60]
    for j, w in enumerate(widths, 1):
        wd.column_dimensions[get_column_letter(j)].width = w
    wd.freeze_panes = "C2"
    wd.auto_filter.ref = wd.dimensions

    # ---- Tab 3: Joseph Smith possible / posthumous (not in matrix)
    wp = wb.create_sheet("JS Possible+Posthumous")
    hdr = ["Category", "No.", "Name as printed", "Date (as printed)", "Status code", "Age (as printed)", "Notes", "Source"]
    for j, h in enumerate(hdr, 1):
        c = wp.cell(1, j, h)
        c.font = bold
        c.fill = head_fill
    i = 2
    for r in js_possible:
        for j, v in enumerate(["Possible wife (ambiguous/limited evidence)", r["num"], r["name_as_printed"],
                               r["date_raw"], r["status_raw"], r["age_raw"],
                               join_fragments([r["first_husband"], r["after"]]),
                               "Compton (1996), table p. 3"], 1):
            wp.cell(i, j, v)
        i += 1
    for n, name in enumerate(js_posthumous, 1):
        for j, v in enumerate(["Posthumous sealing (after Joseph's death)", n, name, "", "", "",
                               "Compton: no evidence of marriage during Joseph's lifetime",
                               "Compton (1996), table p. 3"], 1):
            wp.cell(i, j, v)
        i += 1
    for j, w in enumerate([40, 6, 40, 22, 10, 14, 60, 28], 1):
        wp.column_dimensions[get_column_letter(j)].width = w

    wb.save(out_path)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    here = Path(__file__).resolve().parent
    ap.add_argument("--pdf-dir", type=Path, default=here)
    ap.add_argument("--out", type=Path, default=here / "lds_wives_test.xlsx")
    a = ap.parse_args()
    marriages, women, order, js_possible, js_posthumous = build(a.pdf_dir)
    write_excel(a.out, marriages, women, order, js_possible, js_posthumous)
    counts = {l: sum(r["leader"] == l for r in marriages) for l in LEADERS}
    shared = sum(1 for k in order if sum(r["key"] == k for r in marriages) > 1)
    print(f"Wrote {a.out}")
    print(f"  marriages: {counts}  unique women: {len(order)}  married to 2+ leaders: {shared}")
    print(f"  JS possible wives: {len(js_possible)}  JS posthumous sealings: {len(js_posthumous)}")


if __name__ == "__main__":
    main()

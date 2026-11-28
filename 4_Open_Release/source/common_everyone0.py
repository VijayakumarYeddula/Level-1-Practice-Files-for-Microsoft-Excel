# SPDX-License-Identifier: MIT
# Copyright (c) 2026 Vijayakumar Yeddula
"""Shared helpers for the builders of "Level 1: Microsoft Excel for Absolute Beginners".

Numbers come only from Facts_Everyone0.md; section titles and objectives come only from curriculum.json
(release copy of the course register, at the top of 4_Open_Release). Data rows come from the CSV files in 1_Learner_Data.
"""
# Tested with: Python 3.13.18, openpyxl 3.1.5, pypdf 6.17.0, LibreOffice 24.2.7.2 (the command soffice makes the PDF files).
# Install the Python packages with: pip install openpyxl==3.1.5 pypdf==6.17.0
import csv, datetime, json, os, pathlib, re, shutil, subprocess, tempfile
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
DATA = os.path.join(ROOT, "1_Learner_Data")
XL = os.path.join(ROOT, "3_Excel_Files")
PACK = os.path.join(ROOT, "2_Learner_Pack")
AUTHOR = "Vijayakumar Yeddula | Engineering & Career Skills"
CC = "Licence: CC BY 4.0 (https://creativecommons.org/licenses/by/4.0/). Credit: Vijayakumar Yeddula | Engineering & Career Skills."
TRADEMARK = ("Microsoft and Excel are trademarks of the Microsoft group of companies. "
             "This is an independent course, not affiliated with any company.")
VERSIONS = "Every function in this course works in Excel 2016 and later and in Excel for the web."
SCREENSHOTS = "The course videos show Microsoft Excel screens. No screenshots are included in these files."
FICTION = "Fictional shop Engxtech and a household budget. Synthetic data, for learning only."
WEB = ("Most steps also work in Excel for the web. Steps marked Desktop Excel or Keyboard (Windows) are for desktop Excel. "
       "The task then gives another way.")
FIXED_TIME = datetime.datetime(2026, 11, 21, 9, 0, 0)
# The files in 3_Excel_Files appear in the recorded videos. They keep the course name the videos show (the course was
# renamed on 2026-11-28), so they still match the videos. Only build_everyone0.py uses these two names.
RECORDED_COURSE = "Everyone 0: Microsoft Excel for Absolute Beginners"
RECORDED_NEXT_COURSE = "Everyone 1: Microsoft Excel Basics"

# House style (S04 style guide): default theme font, two accent colours, units in every number header
BOLD = Font(name="Calibri", scheme="minor", bold=True)
TITLE = Font(name="Calibri", scheme="minor", bold=True, size=14)
ACCENT1 = "FF1F4E78"   # dark blue: header row, sheet tabs
ACCENT2 = "FFDDEBF7"   # light blue: total rows
HDR_FONT = Font(name="Calibri", scheme="minor", bold=True, color="FFFFFFFF")
HDR_FILL = PatternFill("solid", fgColor=ACCENT1, bgColor=ACCENT1)
SUM_FILL = PatternFill("solid", fgColor=ACCENT2, bgColor=ACCENT2)
ANS_FILL = PatternFill("solid", fgColor="FFFFF2CC", bgColor="FFFFF2CC")
HDR_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
WRAP = Alignment(wrap_text=True, vertical="top")
THIN = Side(style="thin", color="FFBFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
# S08 conditional formatting (opaque ARGB fills: fgColor and bgColor both set)
CF_RED_FILL = PatternFill(fill_type="solid", fgColor="FFFFC7CE", bgColor="FFFFC7CE")
CF_RED_FONT = Font(color="FF9C0006")
CF_BAR = "FF5B9BD5"


def curriculum():
    return json.load(open(os.path.join(os.path.dirname(HERE), "curriculum.json"), encoding="utf-8"))


def section(sid):
    return next(s for s in curriculum()["sections"] if s["id"] == sid)


def course():
    return curriculum()["course"]


def prefix():
    return curriculum()["file_prefix"]


def next_course():
    return curriculum()["next_course"]


def read_facts():
    """{id: [values]}; each value is a float when it looks like a number, else a string (dates, item names)."""
    facts = {}
    for line in open(os.path.join(HERE, "Facts_Everyone0.md"), encoding="utf-8"):
        m = re.match(r"\|\s*([A-Z]\d+)\s*\|[^|]*\|[^|]*\|\s*([^|]+?)\s*\|", line)
        if m:
            vals = []
            for t in m.group(2).split(" / "):
                t = t.strip()
                try:
                    vals.append(float(t))
                except ValueError:
                    vals.append(t)
            facts[m.group(1)] = vals
    return facts


def read_csv(name):
    return list(csv.DictReader(open(os.path.join(DATA, name), encoding="utf-8")))


def stock_rows():
    out = []
    for r in read_csv("Everyone0_stock.csv"):
        out.append([r["Item code"], r["Item"], r["Category"], r["Supplier"], int(r["Qty (pcs)"]), float(r["Price each (USD)"]),
                    float(r["Weight each (g)"]), datetime.date.fromisoformat(r["Date added"])])
    return out


STOCK_HDR = ["Item code", "Item", "Category", "Supplier", "Qty (pcs)", "Price each (USD)", "Weight each (g)", "Date added"]
SALES_HDR = ["Date", "Planned (pcs)", "Sold (pcs)", "Returned (pcs)"]
PLAN_HDR = ["Date", "Regular (pcs)", "Extra (pcs)", "Planned (pcs)"]
BUDGET_HDR = ["Category", "Budget (USD)", "Actual (USD)"]
INCOME_LABEL = "Income after tax (USD)"
LEFT_LABEL = "Left to save (USD)"


def sales_days(F):
    """[(date, regular, extra, planned, sold, returned)] from Facts D1..D5."""
    out = []
    for i in range(1, int(F["L01"][0]) + 1):
        d, reg, ext, pl, so, re_ = F[f"D{i}"]
        out.append((datetime.date.fromisoformat(d), int(reg), int(ext), int(pl), int(so), int(re_)))
    return out


def income(F):
    return F["B07"][0]


def budget_rows():
    return [[r["Category"], float(r["Budget (USD)"]), float(r["Actual (USD)"])] for r in read_csv("Everyone0_budget.csv")]


def props(wb, title, subject=None):
    p = wb.properties
    p.creator = AUTHOR; p.lastModifiedBy = AUTHOR
    p.title = title; p.subject = subject or course()
    p.description = FICTION; p.keywords = None
    p.created = FIXED_TIME; p.modified = FIXED_TIME


def widths(ws, d):
    for col, w in d.items():
        ws.column_dimensions[col].width = w


def head_row(ws, row):
    for c in ws[row]:
        if c.value is not None:
            c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = HDR_ALIGN; c.border = BOX


def _alt_text(items, alt):
    """Write alt text (descr) on each chart frame whose chart title is a key of alt."""
    files = {i.filename: d for i, d in items}
    out = {}
    for name, data in files.items():
        m = re.fullmatch(r"xl/drawings/(drawing\d+\.xml)", name)
        if not m:
            continue
        rels = files.get(f"xl/drawings/_rels/{m.group(1)}.rels", b"").decode()
        target = re.search(r'Target="/?(xl/charts/chart\d+\.xml)"', rels)
        chart = files.get(target.group(1), b"").decode() if target else ""
        for title, text in alt.items():
            if f">{title}<" in chart:
                safe = text.replace("&", "&amp;").replace('"', "&quot;").replace("<", "&lt;")
                out[name] = re.sub(rb'(<cNvPr id="\d+" name="[^"]*")', lambda mm: mm.group(1) + f' descr="{safe}" title="{title}"'.encode(),
                                   data, count=1)
    return out


def _footer_newlines(data):
    """openpyxl writes a line break in a header or footer as _x000a_; Excel and LibreOffice need a real line break."""
    return re.sub(rb"<(oddHeader|oddFooter)>(.*?)</\1>", lambda m: m.group(0).replace(b"_x000a_", b"&#10;"), data, flags=re.S)



def tidy_charts(wb):
    """Desktop Excel draws a title, axis title or legend on top of the plot unless overlay is off (found in the 23 Nov open test)."""
    for ws in wb.worksheets:
        for ch in getattr(ws, "_charts", []):
            charts = [ch] + list(getattr(ch, "_charts", []))
            ch.roundedCorners = False
            for c in charts:
                if c.title is not None: c.title.overlay = False
                for ax in (getattr(c, "x_axis", None), getattr(c, "y_axis", None)):
                    if ax is not None and ax.title is not None: ax.title.overlay = False
                if c.legend is not None: c.legend.overlay = False
    return wb


def save(wb, path, alt=None):
    """Save, then remove the application name and version and set a fixed modified time (no program or library name in the file properties).
    alt = {chart title: alt text} adds alt text to those charts."""
    import zipfile
    tidy_charts(wb)
    wb.save(path)
    zin = zipfile.ZipFile(path); items = [(i, zin.read(i.filename)) for i in zin.infolist()]; zin.close()
    fixed = _alt_text(items, alt or {})
    stamp = FIXED_TIME.strftime("%Y-%m-%dT%H:%M:%SZ")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for info, data in items:
            data = fixed.get(info.filename, data)
            if info.filename.startswith("xl/worksheets/sheet"):
                data = _footer_newlines(data)
            if info.filename == "docProps/app.xml":
                # openpyxl writes Application = "Microsoft Excel", but Excel did not make these files. Both fields are optional,
                # so they are removed: the properties make no claim about the program that wrote the file.
                data = re.sub(rb"<Application>.*?</Application>", b"", data)
                data = re.sub(rb"<AppVersion>.*?</AppVersion>", b"", data)
            if info.filename == "docProps/core.xml":
                data = re.sub(rb"(<dcterms:modified[^>]*>).*?(</dcterms:modified>)", rb"\g<1>" + stamp.encode() + rb"\g<2>", data)
            info.date_time = FIXED_TIME.timetuple()[:6]
            zout.writestr(info, data)
    return path


def pdf_footer(ws, extra=""):
    """PDF footer: trademark line and licence line (small type), plus an optional third line."""
    ws.oddFooter.center.text = (TRADEMARK + "\n" + CC).replace("&", "&&") + ("\n" + extra if extra else "")   # & is a footer code in Excel: escape only the text, never the page codes in extra
    ws.oddFooter.center.size = 7
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.bottom = 0.9
    ws.page_margins.footer = 0.3


def _figures(node, out):
    node = node.get_object()
    if isinstance(node, dict):
        if node.get("/S") == "/Figure":
            out.append(node)
        k = node.get("/K")
        if k is not None:
            _figures(k, out)
    elif isinstance(node, list):
        for x in node:
            _figures(x, out)
    return out


def soffice_pdf(xlsx, dst, title, figure_alt=None, subject=None):
    """Convert one xlsx to a tagged PDF with LibreOffice (real text, structure tree, language en) and set the title and author."""
    tmp = tempfile.mkdtemp()
    prof = pathlib.Path(tmp, "profile").as_uri()
    fmt = 'pdf:calc_pdf_Export:{"UseTaggedPDF":{"type":"boolean","value":"true"}}'
    subprocess.run(["soffice", f"-env:UserInstallation={prof}", "--headless", "--convert-to", fmt, "--outdir", tmp, xlsx],
                   check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=240)
    src = os.path.join(tmp, os.path.splitext(os.path.basename(xlsx))[0] + ".pdf")
    from pypdf import PdfReader, PdfWriter
    from pypdf.generic import BooleanObject, DictionaryObject, NameObject, TextStringObject
    w = PdfWriter(clone_from=PdfReader(src))       # keeps the structure tree (tags) and the reading order
    root = w._root_object
    root[NameObject("/Lang")] = TextStringObject("en")
    if "/StructTreeRoot" in root:      # alt text on every figure (charts), in page order
        for i, fig in enumerate(_figures(root["/StructTreeRoot"], [])):
            if "/Alt" not in fig:
                fig[NameObject("/Alt")] = TextStringObject((figure_alt or [])[i] if i < len(figure_alt or []) else title)
    root[NameObject("/MarkInfo")] = DictionaryObject({NameObject("/Marked"): BooleanObject(True)})
    prefs = root.get("/ViewerPreferences")
    prefs = prefs.get_object() if prefs is not None else DictionaryObject()
    prefs[NameObject("/DisplayDocTitle")] = BooleanObject(True)
    root[NameObject("/ViewerPreferences")] = prefs
    if "/Metadata" in root:
        del root["/Metadata"]
    w.metadata = None
    w.add_metadata({"/Author": AUTHOR, "/Creator": AUTHOR, "/Producer": AUTHOR, "/Title": title, "/Subject": subject or course()})
    with open(dst, "wb") as fh:
        w.write(fh)
    shutil.rmtree(tmp, ignore_errors=True)
    return dst

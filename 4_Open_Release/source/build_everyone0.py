# SPDX-License-Identifier: MIT
# Copyright (c) 2026 Vijayakumar Yeddula
"""Build the Excel files of "Level 1: Microsoft Excel for Absolute Beginners".

Writes to <course>/3_Excel_Files:
  sections/Everyone0_S03_start.xlsx ... Everyone0_S11_finished.xlsx (the finished file of a section = start file of the next)
  sections/Everyone0_S11_budget_one_page.pdf (what the learner gets after "save as PDF" in S11)
  Everyone0_start.xlsx (= start of S03) and Everyone0_finished.xlsx (= end of S11)
Numbers: Facts_Everyone0.md. Titles and objectives: curriculum.json (release copy, no durations). Data rows: 1_Learner_Data.
These files appear in the videos, so their README sheets and file properties keep the course name the videos show
(RECORDED_COURSE and RECORDED_NEXT_COURSE in common_everyone0.py).
Usage: python3 build_everyone0.py
"""
import datetime, os, tempfile
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule, DataBarRule
from openpyxl.styles import Alignment, Font
from common_everyone0 import (ACCENT1, BOLD, BOX, CC, VERSIONS, CF_BAR, CF_RED_FILL, CF_RED_FONT, FICTION, HDR_ALIGN, HDR_FILL, HDR_FONT,
                              SUM_FILL, TITLE, WEB, WRAP, XL, BUDGET_HDR, INCOME_LABEL, LEFT_LABEL, PLAN_HDR, SALES_HDR, STOCK_HDR,
                              RECORDED_COURSE, RECORDED_NEXT_COURSE, budget_rows, income,
                              head_row, pdf_footer, prefix, props, read_facts, save, sales_days, section, soffice_pdf, stock_rows, widths)

F = read_facts()
DAYS = sales_days(F)
STOCK = stock_rows()
BUDGET = budget_rows()
N_ITEMS = int(F["K01"][0]); N_DAYS = int(F["L01"][0]); N_CAT = int(F["B01"][0])
LOW = F["K12"][0]; RET = F["L09"][0]
assert len(STOCK) == N_ITEMS and len(DAYS) == N_DAYS and len(BUDGET) == N_CAT
assert [sum(d[i] for d in DAYS) for i in (3, 4, 5)] == F["L05"][:3], "sales log does not match Facts L05"
S_LAST = 1 + N_ITEMS            # last data row of Stock (21)
D_LAST = 1 + N_DAYS             # last data row of Sales log and Plan (6)
D_TOT = D_LAST + 2              # Sales log total row (8)
B_LAST = 1 + N_CAT              # last data row of Budget (11)
B_TOT = B_LAST + 2              # Budget total row (13)
B_INC = B_TOT + 2               # Budget income row (15); Left to save (USD) is the row below
B_CHART = B_TOT + 6             # first row of the budget chart (19); row 17 holds the Remaining (USD) note
INCOME = income(F)
ALT = {"Items sold per day": f"Column chart of items sold per day for {N_DAYS} days. The most is {F['L06'][0]:g} items on {F['L07'][0]}. "
                             f"The fewest is {F['L06'][1]:g} items.",
       "Budget and actual by category": f"Column chart of budget and actual (USD) for {N_CAT} categories. "
                                        f"Categories over budget: {F['B05'][0]:g}."}
FIRST, LAST = 3, 11             # sections with files


def state_text(k):
    """k = last finished section number (2 = start of S03 ... 11 = end of S11)."""
    if k == FIRST - 1:
        return f"Start file for S{FIRST:02d}"
    if k == LAST:
        return f"Finished file for S{LAST:02d} (course finished)"
    return f"End of S{k:02d} = start of S{k + 1:02d}"


def readme(rd, k):
    rd.title = "README"
    rd["A1"] = f"{RECORDED_COURSE}: {state_text(k)[0].lower() + state_text(k)[1:]}"; rd["A1"].font = TITLE
    rd["A2"] = FICTION
    r = 4
    if k < LAST:
        s = section(f"S{k + 1:02d}")
        rd[f"A{r}"] = f"Next: S{k + 1:02d} {s['title']}"; rd[f"A{r}"].font = BOLD; r += 1
        rd[f"A{r}"] = "After this section:"; r += 1
        for o in s["objectives"]:
            rd[f"A{r}"] = o; rd[f"A{r}"].alignment = Alignment(indent=1); r += 1
    else:
        rd[f"A{r}"] = f"Well done. Next course: {RECORDED_NEXT_COURSE}."; rd[f"A{r}"].font = BOLD; r += 1
    r += 1
    rd[f"A{r}"] = "Sheets: Stock (the shop stock list), Sales log (" + f"{N_DAYS} days of sales), Plan (the planned numbers)" + \
        (", Budget (household budget)" if k >= 9 else "") + (", Style guide" if k >= 4 else "") + (", Error examples" if k >= 5 else "") + "."
    r += 1
    rd[f"A{r}"] = WEB; r += 1
    rd[f"A{r}"] = VERSIONS; r += 1
    rd[f"A{r}"] = CC
    rd.column_dimensions["A"].width = 110


def look(ws, last_row, last_col, freeze=True):
    """S04 look: styled header, thin borders, frozen top row (not on the short Budget sheet, so Page Layout view in S11 asks nothing), tab colour."""
    head_row(ws, 1)
    for row in ws.iter_rows(min_row=1, max_row=last_row, max_col=last_col):
        for c in row:
            c.border = BOX
    ws.row_dimensions[1].height = 32
    if freeze:
        ws.freeze_panes = "A2"
    ws.sheet_properties.tabColor = ACCENT1


def build_stock(ws, k):
    hdr = list(STOCK_HDR) + (["Line value (USD)", "Line weight (g)", "Line weight (kg)"] if k >= 7 else [])
    ws.append(hdr)
    rows = STOCK
    if k >= 8:   # S08 ends with Line value (USD) largest to smallest
        rows = sorted(STOCK, key=lambda r: -(r[4] * r[5]))
    if k >= 4:   # S04 formats the whole columns F and G (column letter > Number), so new cells below inherit it (S06 relies on this)
        ws.column_dimensions["F"].number_format = "0.00"
        ws.column_dimensions["G"].number_format = "0.0"
    for i, r in enumerate(rows, 2):
        ws.append(list(r) + ([f"=E{i}*F{i}", f"=E{i}*G{i}", f"=J{i}/1000"] if k >= 7 else []))
        ws.cell(row=i, column=8).number_format = "yyyy-mm-dd"
        if k >= 4:
            ws.cell(row=i, column=6).number_format = "0.00"
            ws.cell(row=i, column=7).number_format = "0.0"
        if k >= 7:
            ws.cell(row=i, column=9).number_format = "0.00"
            ws.cell(row=i, column=10).number_format = "0.0"
            ws.cell(row=i, column=11).number_format = "0.000"
    for c in ws[1]:
        c.font = BOLD
    ws.column_dimensions["H"].width = 12
    if k >= 4:
        look(ws, S_LAST, len(hdr))
        widths(ws, {"A": 11, "B": 20, "C": 12, "D": 12, "E": 10, "F": 12, "G": 12, "H": 12, "I": 12, "J": 12, "K": 12})
    if k >= 6:
        stats = [("Average", "AVERAGE"), ("Highest", "MAX"), ("Lowest", "MIN")]
        for j, (lab, fn) in enumerate(stats):
            r = S_LAST + 3 + j
            ws[f"D{r}"] = lab   # plain: the S06 demo types labels without bold (E10, L2b S1)
            ws[f"F{r}"] = f"={fn}(F2:F{S_LAST})"; ws[f"F{r}"].number_format = "0.00"
            ws[f"G{r}"] = f"={fn}(G2:G{S_LAST})"; ws[f"G{r}"].number_format = "0.0"
        r = S_LAST + 6
        ws[f"A{r}"] = "Number of items"   # labels in A so they show in full beside the counts in E
        ws[f"E{r}"] = f"=COUNT(G2:G{S_LAST})"   # counts in E: column G has the 0.0 format from S04 (would show 20.0)
        ws[f"A{r + 1}"] = "Item names (COUNTA counts text)"
        ws[f"E{r + 1}"] = f"=COUNTA(B2:B{S_LAST})"
        ws[f"A{r + 2}"] = "Item names (COUNT counts only numbers)"
        ws[f"E{r + 2}"] = f"=COUNT(B2:B{S_LAST})"
    if k >= 7:
        r = S_LAST + 2
        ws[f"H{r}"] = "Total"
        for col, fmt in (("I", "0.00"), ("J", "0.0"), ("K", "0.000")):
            ws[f"{col}{r}"] = f"=SUM({col}2:{col}{S_LAST})"; ws[f"{col}{r}"].number_format = fmt
        # plain total row: the total-row look is taught only on the Budget sheet in S10 (E10, L2b M3)
    if k >= 8:
        ws.auto_filter.ref = f"A1:K{S_LAST}"
        ws.conditional_formatting.add(f"E2:E{S_LAST}", CellIsRule(operator="lessThan", formula=[f"{LOW:g}"], fill=CF_RED_FILL, font=CF_RED_FONT))


def build_sales(ws, k):
    ws.append(SALES_HDR + (["Net sold (pcs)"] if k >= 5 else []))
    for c in ws[1]:
        c.font = BOLD
    if k < 3:   # S03 types the dates: pre-format A2:A6 so a typed 2026-10-26 shows as typed in every region (23 Nov recording)
        for i in range(2, D_LAST + 1):
            ws.cell(row=i, column=1).number_format = "yyyy-mm-dd"
        ws.column_dimensions["A"].width = 12
    if k >= 3:
        for i, (d, reg, ext, pl, so, re_) in enumerate(DAYS, 2):
            ws.append([d, pl if k >= 5 else None, so, re_] + ([f"=C{i}-D{i}"] if k >= 5 else []))
            ws.cell(row=i, column=1).number_format = "yyyy-mm-dd"
        ws.column_dimensions["A"].width = 12
    if k >= 4:
        look(ws, D_LAST, len(SALES_HDR) + (1 if k >= 5 else 0))
        widths(ws, {"A": 26, "B": 11, "C": 11, "D": 11, "E": 11})
    if k >= 6:
        ws[f"A{D_TOT}"] = "Total"
        for col in "BCDE":
            ws[f"{col}{D_TOT}"] = f"=SUM({col}2:{col}{D_LAST})"
    if k >= 8:
        ws.conditional_formatting.add(f"D2:D{D_LAST}", CellIsRule(operator="greaterThan", formula=[f"{RET:g}"], fill=CF_RED_FILL, font=CF_RED_FONT))
        ws.conditional_formatting.add(f"C2:C{D_LAST}", DataBarRule(start_type="min", end_type="max", color=CF_BAR, showValue=True))
    if k >= 9:
        ch = BarChart(); ch.type = "col"; ch.style = 10; ch.varyColors = False
        ch.title = "Items sold per day"
        ch.x_axis.title = "Date"; ch.y_axis.title = "Items sold (pcs)"
        ch.add_data(Reference(ws, min_col=3, min_row=1, max_row=D_LAST), titles_from_data=True)
        ch.set_categories(Reference(ws, min_col=1, min_row=2, max_row=D_LAST))
        ch.x_axis.number_format = "yyyy-mm-dd"
        ch.x_axis.delete = False; ch.y_axis.delete = False
        ch.legend.position = "b"   # Excel's own chart keeps a legend; no step removes it (L2b S6)
        ch.height, ch.width = 7.5, 15
        ws.add_chart(ch, "G2")
    if k >= 6:   # S06: average and percent of the planned total B8
        ws[f"A{D_TOT + 2}"], ws[f"C{D_TOT + 2}"] = "Average sold per day (pcs)", f"=AVERAGE(C2:C{D_LAST})"
        ws[f"C{D_TOT + 2}"].number_format = "0.0"
        ws[f"A{D_TOT + 3}"], ws[f"C{D_TOT + 3}"] = "Sold against planned (%)", f"=C{D_TOT}/B{D_TOT}"
        ws[f"C{D_TOT + 3}"].number_format = "0%"


def build_plan(ws, k):
    ws.append(PLAN_HDR)
    for c in ws[1]:
        c.font = BOLD
    for i, (d, reg, ext, pl, so, re_) in enumerate(DAYS, 2):
        ws.append([d, reg, ext, f"=B{i}+C{i}"])
        ws.cell(row=i, column=1).number_format = "yyyy-mm-dd"
    ws.column_dimensions["A"].width = 12
    ws[f"A{D_LAST + 2}"] = "Planned (pcs) = Regular (pcs) + Extra (pcs). The cells in column D have a formula."
    if k >= 4:
        look(ws, D_LAST, 4)
        widths(ws, {"A": 26, "B": 11, "C": 11, "D": 11})


def build_budget(ws, k):
    ws.append(BUDGET_HDR + (["Remaining (USD)", "Used (%)"] if k >= 10 else []))
    for i, (cat, b, a) in enumerate(BUDGET, 2):
        ws.append([cat, b, a] + ([f"=B{i}-C{i}", f"=C{i}/B{i}"] if k >= 10 else []))
        for col in (2, 3, 4):
            ws.cell(row=i, column=col).number_format = "0.00"
        ws.cell(row=i, column=5).number_format = "0.0%"
    look(ws, B_LAST, ws.max_column, freeze=False)
    widths(ws, {"A": 22, "B": 13, "C": 13, "D": 13, "E": 11})
    ws[f"A{B_INC}"], ws[f"B{B_INC}"] = INCOME_LABEL, INCOME   # income is given; Left to save (USD) is built in S10
    ws[f"B{B_INC}"].number_format = "0.00"
    ws[f"A{B_INC}"].font = BOLD
    if k >= 10:
        ws[f"A{B_TOT}"] = "Total"
        for col in "BCD":
            ws[f"{col}{B_TOT}"] = f"=SUM({col}2:{col}{B_LAST})"; ws[f"{col}{B_TOT}"].number_format = "0.00"
        ws[f"E{B_TOT}"] = f"=C{B_TOT}/B{B_TOT}"; ws[f"E{B_TOT}"].number_format = "0.0%"
        for c in ws[B_TOT]:
            c.font = BOLD; c.fill = SUM_FILL   # bold + fill as in S10 D4; no border (not taught, L2b S9)
        ws[f"A{B_INC + 1}"], ws[f"B{B_INC + 1}"] = LEFT_LABEL, f"=B{B_INC}-C{B_TOT}"
        ws[f"B{B_INC + 1}"].number_format = "0.00"
        ws[f"A{B_INC + 1}"].font = BOLD; ws[f"B{B_INC + 1}"].font = BOLD
        ws[f"A{B_INC + 2}"] = "Remaining (USD) = Budget - Actual. A number less than 0 means over budget."
        ch = BarChart(); ch.type = "col"; ch.grouping = "clustered"; ch.style = 10; ch.varyColors = False
        ch.title = "Budget and actual by category"
        ch.x_axis.title = "Category"; ch.y_axis.title = "Amount (USD)"
        ch.add_data(Reference(ws, min_col=2, max_col=3, min_row=1, max_row=B_LAST), titles_from_data=True)
        ch.set_categories(Reference(ws, min_col=1, min_row=2, max_row=B_LAST))
        ch.x_axis.delete = False; ch.y_axis.delete = False
        ch.y_axis.number_format = "0"
        ch.legend.position = "b"
        ch.height, ch.width = 9, 24
        ws.add_chart(ch, f"A{B_CHART}")
    if k >= 11:   # S11: one page, landscape, footer, print area = table and chart
        ws.print_area = f"A1:L{B_CHART + 20}"
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 1
        ws.print_options.horizontalCentered = True   # no header/footer: not taught in S11 (teaching seat S11-1)


def style_guide(sg):
    sg["A1"] = "Style guide for the practice sheets"; sg["A1"].font = TITLE
    sg["A2"] = "Three rules. Use them on every sheet you make."
    sg.append([]); sg.append(["Rule", "What", "How"])
    rules = [(1, "One font", "Use the default theme font of your Excel on the whole sheet. Change only the size and bold."),
             (2, "At most two accent colours", "Dark blue for the header row, light blue for total rows. No other colours."),
             (3, "Units in every header", "Every number column says its unit, for example Price each (USD) or Qty (pcs).")]
    for r in rules:
        sg.append(list(r))
    sg.append([])
    sg.append(["", "Format", "Where we use it"])
    fmts = [("Header row", "Bold, white text, dark blue fill, wrap text, Center alignment"),
            ("Total row", "Bold, light blue fill"),
            ("Borders", "Thin grey border around each cell of the table"),
            ("Price (USD)", "Number format 0.00 (2 decimals)"),
            ("Weight (g)", "Number format 0.0 (1 decimal)"),
            ("Weight (kg)", "Number format 0.000 (3 decimals)"),
            ("Date", "Ctrl+1 > Number > Date, then pick the type that looks like 2012-03-14. If your list has none, choose Custom and type yyyy-mm-dd (German Excel: JJJJ-MM-TT, French: AAAA-MM-JJ)."),
            ("Top row", "View > Freeze Panes > Freeze Top Row"),
            ("Column width", "Double-click the line right of the column letter (AutoFit)"),
            ("Same look again", "Format Painter: click a formatted cell, click Format Painter, click the new cells"),
            ("Title", "Bold, size 14 (or Home > Cell Styles > Heading 1)")]
    for f in fmts:
        sg.append([""] + list(f))
    for r in (4, 9):
        head_row(sg, r)
    for row in list(sg.iter_rows(min_row=5, max_row=7, max_col=3)) + list(sg.iter_rows(min_row=10, max_row=9 + len(fmts), min_col=2, max_col=3)):
        for c in row:
            c.border = BOX; c.alignment = Alignment(vertical="top", wrap_text=True)
    for r in range(5, 8):
        sg[f"B{r}"].font = BOLD
        sg[f"A{r}"].alignment = Alignment(horizontal="center", vertical="top")
    sg["E4"] = "Accent 1"; sg["E4"].fill = HDR_FILL; sg["E4"].font = HDR_FONT; sg["E4"].alignment = HDR_ALIGN
    sg["E5"] = "Accent 2"; sg["E5"].fill = SUM_FILL; sg["E5"].font = BOLD; sg["E5"].alignment = HDR_ALIGN
    widths(sg, {"A": 7, "B": 26, "C": 80, "D": 3, "E": 12})
    sg.sheet_properties.tabColor = ACCENT1


def error_examples(er):
    er["A1"] = "Error examples: what they mean and how to fix them"; er["A1"].font = Font(name="Calibri", scheme="minor", bold=True, size=13)
    for col, t in zip("ABCDF", ("Error or sign", "Example", "What went wrong", "How to fix it", "Numbers for the examples")):
        er[f"{col}2"] = t
    head_row(er, 2)
    er["F3"], er["F4"], er["F5"] = DAYS[0][4], 0, "Forty"
    ex = [("#DIV/0!", "=F3/F4", "The formula divides by 0 or by an empty cell (cell F4 is 0).",
           "Type a number that is not 0 in cell F4, or divide by another cell that has a number."),
          ("#NAME?", "=F3*Price", "Excel does not know the word Price. It is not a cell address or a function name.",
           "Use a cell address, for example =F3*F4. A misspelt function name gives the same error."),
          ("#VALUE!", "=F3+F5", "The formula adds a number and text (cell F5 has the word Forty).", "Type a number in cell F5, not a word."),
          ("#REF!", "=#REF!*2", "The formula used a cell that was deleted. Excel cannot find the cell any more.",
           "Press Ctrl+Z to undo the delete. Or type the formula again with a cell that exists."),
          ("####", DAYS[0][0], "Not an error: a column-width sign. The column is too narrow to show the date.",
           "Make column B wider: double-click the line right of the letter B. Keyboard (Windows): Alt, H, O, I.")]
    for i, (e, f, why, fix) in enumerate(ex, 3):
        er[f"A{i}"], er[f"B{i}"], er[f"C{i}"], er[f"D{i}"] = e, f, why, fix
        er[f"A{i}"].font = BOLD
        for col in "CD":
            er[f"{col}{i}"].alignment = WRAP
    er["B7"].number_format = "yyyy-mm-dd hh:mm"   # ISO date and time: too wide for column B, so Excel shows ####
    widths(er, {"A": 10, "B": 10, "C": 46, "D": 50, "E": 3, "F": 24})
    er["A9"] = "Tip: click a cell with an error and look at the formula bar to see the formula."


def build_state(k, title=None):
    wb = Workbook()
    readme(wb.active, k)
    build_stock(wb.create_sheet("Stock"), k)
    build_sales(wb.create_sheet("Sales log"), k)
    build_plan(wb.create_sheet("Plan"), k)
    if k >= 9:
        build_budget(wb.create_sheet("Budget"), k)
    if k >= 4:
        style_guide(wb.create_sheet("Style guide"))
    if k >= 5:
        error_examples(wb.create_sheet("Error examples"))
    props(wb, title or ("Section file - " + state_text(k)), RECORDED_COURSE)   # see RECORDED_COURSE in common_everyone0.py
    return wb


def budget_pdf(dst):
    wb = build_state(LAST)
    for n in list(wb.sheetnames):
        if n != "Budget":
            wb.remove(wb[n])
    pdf_footer(wb["Budget"])
    tmp = os.path.join(tempfile.mkdtemp(), prefix() + "S11_budget_one_page.xlsx")
    save(wb, tmp, ALT)
    return soffice_pdf(tmp, dst, "Household budget on one page", [ALT["Budget and actual by category"]], RECORDED_COURSE)


def main():
    sec = os.path.join(XL, "sections"); os.makedirs(sec, exist_ok=True)
    made = []
    for s in range(FIRST, LAST + 1):
        for k, tag in ((s - 1, "start"), (s, "finished")):
            p = os.path.join(sec, f"{prefix()}S{s:02d}_{tag}.xlsx")
            save(build_state(k, f"{RECORDED_COURSE}: section {s} {tag} file"), p, ALT); made.append(p)
    p = os.path.join(XL, prefix() + "start.xlsx"); save(build_state(FIRST - 1, f"{RECORDED_COURSE}: course start file"), p, ALT); made.append(p)
    p = os.path.join(XL, prefix() + "finished.xlsx"); save(build_state(LAST, f"{RECORDED_COURSE}: course finished file"), p, ALT); made.append(p)
    made.append(budget_pdf(os.path.join(sec, prefix() + "S11_budget_one_page.pdf")))
    print(f"PASS built {len(made)} Excel and PDF files")


if __name__ == "__main__":
    main()

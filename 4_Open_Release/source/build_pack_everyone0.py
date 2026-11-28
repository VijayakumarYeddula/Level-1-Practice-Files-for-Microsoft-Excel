# SPDX-License-Identifier: MIT
# Copyright (c) 2026 Vijayakumar Yeddula
"""Build the learner pack of "Everyone 0: Microsoft Excel for Absolute Beginners" in <course>/2_Learner_Pack:
  sections/Everyone0_S02_exercises.xlsx ... Everyone0_S11_exercises.xlsx (tasks, answer cells in column C, check cells, answers)
  Everyone0_Ready_for_Basics_Checklist.xlsx (the "I can..." lines come from the objectives in curriculum.json, plus a 10-task
  quiz with check cells) and .pdf (checklist and quiz, no answers)
  Everyone0_Shortcuts_and_Words.xlsx and .pdf
  README.txt (section list from curriculum.json; no durations) and the course root README.txt
Numbers: Facts_Everyone0.md only. Run build_everyone0.py first (the S11 task reads nothing from it, but the files belong together).
Usage: python3 build_pack_everyone0.py
"""
import datetime, os, shutil
from openpyxl import Workbook
from openpyxl.styles import Alignment, Protection
from openpyxl.worksheet.datavalidation import DataValidation
from common_everyone0 import (ANS_FILL, BOLD, CC, FICTION, PACK, ROOT, SCREENSHOTS, TITLE, TRADEMARK, VERSIONS, WEB, WRAP, course, curriculum, head_row,
                              next_course, pdf_footer,
                              prefix, props, read_facts, save, sales_days, section, soffice_pdf, widths)

F = read_facts()
DAYS = sales_days(F)
N_ITEMS = int(F["K01"][0]); N_DAYS = int(F["L01"][0]); N_CAT = int(F["B01"][0])
S_LAST, D_LAST, B_LAST = 1 + N_ITEMS, 1 + N_DAYS, 1 + N_CAT
S_TOT, D_TOT, B_TOT = S_LAST + 2, D_LAST + 2, B_LAST + 2
B_INC = B_TOT + 2               # Budget: income row; Left to save (USD) is the row below (same layout as build_everyone0.py)
LOW, RET = F["K12"][0], F["L09"][0]
D1 = DAYS[0][0]


def day_of(iso):
    return int(iso[-2:])


def L(*lines):
    """One action per line: the lines of one task, shown in one cell."""
    return "\n".join(lines)


def DAY(iso):
    """Tolerance marker for a day-number answer: the day number or the full date (real date or ISO text) is correct."""
    return ("day", iso)


CODES = "Codes: 1 = #DIV/0!, 2 = #NAME?, 3 = #VALUE!, 4 = #REF!, 5 = #### (column too narrow)."
OWN = "On your own: "


def ex_tasks():
    """{section id: [(task text, expected, tolerance, source)]}. tolerance 0 = exact, "pct" = 0.93 or 93.
    The last task of each section is done on your own: no formula and no steps are given."""
    d = [x[0].isoformat() for x in DAYS]
    zero_row = 2 + d.index(F["L08"][0])
    eg = f"(For {d[0]} type {D1.day}.)"
    n_sheets = int(F["L15"][0])
    return {
        "S02": [
            (L("Download the pack.", "Unzip it into a folder on your computer, for example Documents\\Excel practice.",
               "Windows: right-click the zip file and choose Extract All. Mac: double-click it.",
               f"Open the folder and double-click the file {prefix()}S03_start.xlsx.",
               "How many sheet tabs do you see at the bottom?"), n_sheets, 0, "Facts L15"),
            (L("Click the sheet tab Stock.", "Click in the Name Box, left of the formula bar.", "Type E2 and press Enter.",
               "What number is in cell E2?"), F["K20"][0], 0, "Facts K20"),
            (L("Press Ctrl+PgDn two times to go to the sheet Plan.", "Excel for the web: press Ctrl+Alt+PgDn.",
               "Mac: press Option+Right arrow.", "What number is in cell C3?"), DAYS[1][2], 0, "Facts D2 (extra)"),
            (L("Save a copy of the file with a new name: File > Save As.", "Pick the same folder on your computer and type the new name.",
               "Close the file. Then find your copy in the folder and open it.",
               "How many sheet tabs does your copy have?"), n_sheets, 0, "Facts L15"),
            (L("Start a new blank workbook: File > New > Blank workbook. Keyboard: Ctrl+N (Mac: Cmd+N).",
               "Count the sheet tabs at the bottom.", "Close the new workbook. Do not save it.",
               "How many sheet tabs did the new workbook have?"), F["L16"][0], 0, "Facts L16"),
            (L(OWN + "find cell D4 on the sheet Plan.", "No steps are given.", "What number is in cell D4?"),
             DAYS[2][3], 0, "Facts D3 (planned)"),
        ],
        "S03": [
            (L("Go to the sheet Sales log.", f"In cell A2 type {d[0]} and press Enter.", "Click cell A2.",
               f"Drag the fill handle down to cell A{D_LAST}. The fill handle is the small square at the bottom right of the cell.",
               f"Keyboard (Windows): select cells A2:A{D_LAST} with Shift+Down arrow, then press Alt, H, F, I, S and Enter.",
               "Excel may show the dates in the date style of your computer. That is fine.",
               f"What is the day number of the date in cell A{D_LAST}? {eg}"), DAYS[-1][0].day, DAY(d[-1]), f"Facts D{N_DAYS} (date)"),
            (L("Type the Sold (pcs) and Returned (pcs) numbers from the table below the tasks.",
               f"Type them in cells C2:D{D_LAST}.", "Leave column B (Planned (pcs)) empty. You fill it in a later section.",
               f"How many items were sold on {d[3]}?"), DAYS[3][4], 0, "Facts D4 (sold)"),
            (L(f"How many items were returned on {d[1]}?"), DAYS[1][5], 0, "Facts D2 (returned)"),
            (L("Click cell C3.", "Press F2 (Mac: Ctrl+U) and change the number.", "Press Enter.", "Press Ctrl+Z (Mac: Cmd+Z) to undo.",
               "What number is in cell C3 now?"), DAYS[1][4], 0, "Facts D2 (sold)"),
            (L(f"Click cell D2, hold Shift and click cell D{D_LAST}.", f"Keyboard: click cell D2 and press Shift+Down arrow {N_DAYS - 1} times.",
               "Look at the status bar at the bottom of the window.", "What Sum does it show?"), F["L05"][2], 0, "Facts L05 (returned)"),
            (L("Right-click the row number 3 and choose Insert. An empty row appears.",
               "Keyboard (Windows): click cell A3, press Shift+Space, then Ctrl+Plus sign (+).",
               "Look at cell A4 and write down its day number.",
               "Right-click the row number 3 and choose Delete. Keyboard (Windows): Ctrl+Minus sign (-).",
               "Columns work the same way: right-click a column letter.",
               "What day number did cell A4 show after the insert?"), DAYS[1][0].day, DAY(d[1]), "Facts D2 (date)"),
            (L("Click the + button right of the sheet tabs to add a sheet. Keyboard (Windows): Shift+F11.",
               "Double-click the new tab, type Notes and press Enter. Or right-click the tab and choose Rename.",
               "Count the sheet tabs.", "Right-click the tab Notes and choose Delete. You do not need it later.",
               "How many sheet tabs did you count?"), n_sheets + 1, 0, "Facts L15, plus the sheet Notes"),
            (L("Click cell C2 and press Ctrl+C (Mac: Cmd+C) to copy.", "Click cell F2 and press Ctrl+V (Mac: Cmd+V) to paste.",
               "Ctrl+X (Mac: Cmd+X) cuts in the same way, but it moves the cell.", "What number is in cell F2?",
               "Then click cell F2 and press Delete."), DAYS[0][4], 0, "Facts D1 (sold)"),
            (L(OWN + "select the Sold (pcs) numbers of all days.", "No steps are given.",
               "What Sum does the status bar show?"), F["L05"][1], 0, "Facts L05 (sold)"),
        ],
        "S04": [
            (L("Go to the sheet Stock.", "Select column F (Price each (USD)).",
               "On the Home tab, open the Number Format box and choose Number (2 decimal places). Keyboard (Windows): Alt, H, N.",
               f"Find the item {F['K06'][0]}.", "What price each do you see?"), F["K03"][1], 0.005, "Facts K03 (lowest), K06"),
            (L("Show column G (Weight each (g)) with 1 decimal place.", "Select column G.",
               "On the Home tab, open the Number Format box and choose Number. Then click Home > Decrease Decimal once.",
               f"What is the weight each of the item {F['K07'][0]}?"), F["K05"][0], 0.05, "Facts K05 (heaviest), K07"),
            (L("Go to the sheet Sales log.", "Make column A wider: double-click the line right of the letter A.",
               "Keyboard (Windows): Alt, H, O, I (AutoFit).", f"Select cells A2:A{D_LAST}.", "Press Ctrl+1 (Mac: Cmd+1) and choose Number > Date.",
               "Pick the type that looks like 2012-03-14.", "If your list has none, choose Custom and type yyyy-mm-dd.",
               "German Excel: JJJJ-MM-TT. French Excel: AAAA-MM-JJ.",
               f"Find the day with 0 returned. What is its day number? {eg}"), day_of(F["L08"][0]), DAY(F["L08"][0]), "Facts L08"),
            (L("Go to the sheet Stock.", "The header row is already bold. Give it a dark blue fill and white text.",
               "Click Home > Wrap Text and Home > Center. Each header now shows in full.",
               "Select columns A:H. Double-click the line right of the letter H, so every column fits.",
               "Right-click the sheet tab Stock, choose Tab Color and pick the same dark blue.",
               f"Add borders to the table: select cells A1:H{S_LAST} and click Home > Borders > All Borders.",
               "Freeze the top row: View > Freeze Panes > Freeze Top Row. Keyboard (Windows): Alt, W, F, R.",
               "Scroll down. The header stays on the screen.", "How many rows of items are below the header?"), N_ITEMS, 0, "Facts K01"),
            (L("Click cell A1 on the sheet Stock.", "Click Home > Format Painter. Keyboard (Windows): Alt, H, F, P.",
               "Go to the sheet Sales log and select cells A1:D1.",
               "Select cells A1:D6 and click Home > Borders > All Borders.", "Then choose View > Freeze Panes > Freeze Top Row.",
               "Give the tab Sales log the same dark blue colour.",
               "How many header cells in Sales log now have the dark blue fill?"), F["L02"][0], 0, "Facts L02"),
            (L(OWN + "give the header row of the sheet Plan the same look.", "No steps are given.",
               "Add the same borders, freeze and tab colour on the sheet Plan.",
               "How many header cells in Plan have the dark blue fill?"), F["L13"][0], 0, "Facts L13"),
        ],
        "S05": [
            (L("Go to the sheet Sales log.", "In cell E1 type Net sold (pcs).", "In cell E2 type =C2-D2 and press Enter.",
               "What number do you see in cell E2?"), F["L03"][0], 0, "Facts L03 (day 1)"),
            (L(f"Copy cell E2 down to cell E{D_LAST}. Drag the fill handle, or use Ctrl+C and Ctrl+V (Mac: Cmd+C and Cmd+V).",
               f"Keyboard: select cells E2:E{D_LAST} with Shift+Down arrow and press Ctrl+D (Mac: Cmd+D).", "What is in cell E5?"),
             F["L03"][3], 0, "Facts L03 (day 4)"),
            (L(f"In cell G2 type =C2/D{zero_row} and press Enter. Cell D{zero_row} is 0.", "Which error do you see? Type its code.",
               CODES, "Then click cell G2 and press Delete."), 1, 0, f"Cell D{zero_row} is 0 (Facts L08): #DIV/0! (code 1)"),
            (L("In cell G2 type =C2*Price and press Enter.", "Excel does not know the word Price.",
               "Which error do you see? Type its code.", CODES, "Then clear cell G2."), 2, 0, "Price is not a cell address or a function name: #NAME? (code 2)"),
            (L("In cell G2 type the word Forty.", "In cell G3 type =C2+G2 and press Enter.",
               "Which error do you see in cell G3? Type its code.", CODES, "Then clear cells G2:G3."),
             3, 0, "A number plus text: #VALUE! (code 3)"),
            (L("In cell G2 type =D2*2 and press Enter.", "Right-click the column letter D and choose Delete.",
               "Your formula moves to cell F2. Look at it.", "Which error do you see? Type its code.", CODES,
               "Then press Ctrl+Z (Mac: Cmd+Z) to get column D back. Clear cell G2."), 4, 0, "The formula lost its cell: #REF! (code 4)"),
            (L("Make column A narrow: drag the line right of the letter A to the left.",
               "Keyboard (Windows): Alt, H, O, W, type 3 and press Enter.", "What do you see in the date cells? Type its code.",
               CODES, "This is not an error. It is a column-width sign.", "Press Ctrl+Z (Mac: Cmd+Z) to make column A wide again."),
             5, 0, "Column too narrow: #### (code 5)"),
            (L(f"Go to the sheet Plan. Cells D2:D{D_LAST} have a formula.", f"Select cells D2:D{D_LAST} and press Ctrl+C (Mac: Cmd+C).",
               "Go to the sheet Sales log and click cell B2.", "Choose Home > Paste > Paste Values.",
               "Keyboard (Windows): Ctrl+Alt+V, then V and Enter.", "Click cell B2. The formula bar shows a number, not a formula.",
               "What number is in cell B4?"), DAYS[2][3], 0, "Facts D3 (planned)"),
            (L("In cell G2 type =B5-C5 and press Enter.", f"This is planned minus sold on {d[3]}.", "What is the result?",
               "Then clear cell G2."), F["L04"][3], 0, "Facts L04 (day 4)"),
            (L(OWN + f"in cell G2, work out planned minus sold on {d[1]}.", "No formula is given.", "What is the result?",
               "Then clear cell G2."), F["L04"][1], 0, "Facts L04 (day 2)"),
        ],
        "S06": [
            (L("Go to the sheet Stock.", f"In cell A{S_LAST + 6} type Number of items.", f"In cell E{S_LAST + 6} type =COUNT(G2:G{S_LAST}).",
               "How many items are in the list?"), N_ITEMS, 0, "Facts K01"),
            (L(f"In cell A{S_LAST + 7} type Item names (COUNTA counts text).", f"In cell E{S_LAST + 7} type =COUNTA(B2:B{S_LAST}).",
               "What number do you see?"), F["K16"][0], 0, "Facts K16"),
            (L(f"In cell A{S_LAST + 8} type Item names (COUNT counts only numbers).", f"In cell E{S_LAST + 8} type =COUNT(B2:B{S_LAST}).",
               "Column B has text, not numbers. What number do you see?"), F["K17"][0], 0, "Facts K17"),
            (L(f"In cell D{S_LAST + 3} type Average.", f"In cell F{S_LAST + 3} type =AVERAGE(F2:F{S_LAST}).",
               f"Select cell F{S_LAST + 3}. Click Home > Increase Decimal or Decrease Decimal until it shows 2 decimal places.",
               "What is the average price each (USD)?"), F["K02"][0], 0.005, "Facts K02"),
            (L(f"In cell D{S_LAST + 4} type Highest.", f"In cell G{S_LAST + 4} type =MAX(G2:G{S_LAST}).",
               f"In cell F{S_LAST + 4} type =MAX(F2:F{S_LAST}). This is the highest price each (USD).",
               "What is the heaviest weight each (g)?"), F["K05"][0], 0.05, "Facts K05 (heaviest)",
             f"Not yet: check the formula =MAX(G2:G{S_LAST}) and its cells."),
            (L(f"In cell D{S_LAST + 5} type Lowest.", f"In cell F{S_LAST + 5} type =MIN(F2:F{S_LAST}).",
               f"In cell G{S_LAST + 5} type =MIN(G2:G{S_LAST}). This is the lowest weight each (g).",
               "What is the lowest price each (USD)?"), F["K03"][1], 0.005, "Facts K03 (lowest)",
             f"Not yet: check the formula =MIN(F2:F{S_LAST}) and its cells."),
            (L("Go to the sheet Sales log.", f"Type Total in cell A{D_TOT}.", f"Click cell C{D_TOT} and click Home > AutoSum.",
               "Keyboard: Alt+= (Mac: Cmd+Shift+T). Press Enter.", "How many items were sold in total?"), F["L05"][1], 0, "Facts L05 (sold)"),
            (L(f"Use AutoSum in cell B{D_TOT} as well. This is the planned total.", f"Click cell D{D_TOT} and use AutoSum.", f"Check the moving border. It is around B{D_TOT}:C{D_TOT}, which is wrong.",
               f"Drag over cells D2:D{D_LAST} and press Enter.", f"Keyboard: press Alt+=, type D2:D{D_LAST} and press Enter.",
               f"Do the same in cell E{D_TOT}, with cells E2:E{D_LAST}.",
               f"What is the planned total in cell B{D_TOT}?"), F["L05"][0], 0, "Facts L05 (planned)"),
            (L(f"In cell A{D_TOT + 2} type Average sold per day (pcs).", f"In cell C{D_TOT + 2} type =AVERAGE(C2:C{D_LAST}).",
               "Show 1 decimal place.", "What is the average?"), F["L11"][0], 0.05, "Facts L11"),
            (L(f"In cell A{D_TOT + 3} type Sold against planned (%).", f"In cell C{D_TOT + 3} type =C{D_TOT}/B{D_TOT}.",
               "Click Home > Percent Style (%). Keyboard: Ctrl+Shift+%.",
               "What percent do you see? Type it as a number or with %, like 12.5 or 12.5%."), F["L12"][0] / 100, "pct", "Facts L12"),
            (L(OWN + f"in cell G{S_LAST + 3} of the sheet Stock, work out the average weight each (g).", "No formula is given.",
               "Show 1 decimal place. What is the average weight each?"), F["K04"][0], 0.05, "Facts K04"),
        ],
        "S07": [
            (L("Go to the sheet Stock.", "In cell I1 type Line value (USD).", "In cell I2 type =E2*F2.",
               f"Copy it down to cell I{S_LAST}. Keyboard: type I2:I{S_LAST} in the Name Box, press Enter, then Ctrl+D (Mac: Cmd+D).",
               f"In cell H{S_TOT} type Total.", f"In cell I{S_TOT} type =SUM(I2:I{S_LAST}).",
               f"Show cells I2:I{S_TOT} with 2 decimal places: Home > Number Format box > Number.", "What is the total line value (USD)?"),
             F["K08"][0], 0.005, "Facts K08"),
            (L("In cell J1 type Line weight (g).", "In cell J2 type =E2*G2 and copy it down.", f"In cell J{S_TOT} add the total with SUM.",
               f"Show cells J2:J{S_TOT} with 1 decimal place: Number, then Decrease Decimal once.",
               "What is the total line weight in grams?"), F["K09"][0], 0.05, "Facts K09"),
            (L(OWN + "in column K, turn the line weight into kilograms (1000 g = 1 kg).", "Type Line weight (kg) in cell K1.",
               f"Add the total in cell K{S_TOT}. Show cells K2:K{S_TOT} with 3 decimal places.", "No formula is given.",
               f"Then select cells A1:K{S_LAST} and click Home > Borders > All Borders.", "What is the total in kilograms?"),
             F["K10"][0], 0.0005, "Facts K10"),
        ],
        "S08": [
            (L("Go to the sheet Stock.", "Click any cell in column F (Price each (USD)).",
               "Choose Home > Sort & Filter > Sort Largest to Smallest. Keyboard (Windows): Alt, A, S, D.",
               "What price each is in cell F2 now?"), F["K03"][0], 0.005, "Facts K03 (highest)"),
            (L("Now sort column F Smallest to Largest. Keyboard (Windows): Alt, A, S, A.", "What price each is in cell F2 now?"),
             F["K03"][1], 0.005, "Facts K03 (lowest)"),
            (L("Click cell A1.", "Choose Home > Sort & Filter > Filter. Keyboard: Ctrl+Shift+L (Mac: Cmd+Shift+F).",
               "Click the arrow in Category. Keyboard: Alt+Down arrow (Mac: Option+Down arrow).", "Show only Kitchen. Count the items you see.",
               "Clear the filter of Category.", "How many items did you count?"), F["K14"][0], 0, "Facts K14"),
            (L(f"Select cells E2:E{S_LAST} (Qty (pcs)).", "Choose Home > Conditional Formatting > Highlight Cells Rules > Less Than.",
               "Keyboard (Windows): Alt, H, L, H, L.", f"Type {LOW:g} and choose Light Red Fill with Dark Red Text.",
               "These are the low-stock items.", "How many items are highlighted?"), F["K13"][0], 0, "Facts K12, K13"),
            (L("Go to the sheet Sales log.", f"Select cells D2:D{D_LAST} (Returned (pcs)).",
               f"Add the rule Greater Than {RET:g}. Keyboard (Windows): Alt, H, L, H, G.", "Choose Light Red Fill with Dark Red Text.",
               "How many days are highlighted?"), F["L10"][0], 0, "Facts L09, L10"),
            (L(f"Select cells C2:C{D_LAST} (Sold (pcs)).", "Choose Conditional Formatting > Data Bars and pick a blue bar.",
               "Keyboard (Windows): Alt, H, L, D.", f"Which day has the longest data bar? Type its day number. {eg}"),
             day_of(F["L07"][0]), DAY(F["L07"][0]), "Facts L07"),
            (L("Go to the sheet Stock.", "Sort column I (Line value (USD)) Largest to Smallest.", "The next start file has this order.",
               "What line value is in cell I2?"), F["K11"][0], 0.005, "Facts K11"),
            (L(OWN + "show only the items from Supplier A. Count them.", "No steps are given.", "Clear the filter.",
               "How many items did you count?"), F["K15"][0], 0, "Facts K15"),
        ],
        "S09": [
            (L("Go to the sheet Sales log.", f"Select cells A1:A{D_LAST}.", f"Hold Ctrl (Mac: Cmd) and select cells C1:C{D_LAST}.",
               f"Keyboard (Windows): select cells A1:A{D_LAST}, then press Shift+F8.",
               f"Move to cell C1 with the arrow keys and press Shift+Down arrow {N_DAYS} times.",
               "Choose Insert > Column > Clustered Column.", "Keyboard (Windows): Alt+F1 inserts the default chart, a clustered column chart.",
               "Excel adds the dates as a second series of numbers. Fix it: Chart Design > Select Data.",
               f"Select Date and click Remove. Under Horizontal (Category) Axis Labels, click Edit and select cells A2:A{D_LAST}. Click OK twice.",
               "What is the value of the tallest column?"), F["L06"][0], 0, "Facts L06 (most)"),
            (L("What is the value of the shortest column?"), F["L06"][1], 0, "Facts L06 (fewest)"),
            (L("Add the chart title Items sold per day.", "Add the axis titles Date and Items sold (pcs).",
               "Desktop Excel: click the + button next to the chart.", "Excel for the web: click the chart, then Chart > Format Pane.",
               "How many columns does the chart have?"), N_DAYS, 0, "Facts L01"),
            (L("Right-click the chart and choose View Alt Text (older versions: Edit Alt Text).",
               f"Type: Column chart of items sold per day for {N_DAYS} days.", "Add one sentence with the most sold and its date.",
               "Screen readers read this text to people who cannot see the chart.",
               f"Which day has the most sold? Type its day number. {eg}"), day_of(F["L07"][0]), DAY(F["L07"][0]), "Facts L07"),
            (L(OWN + "make a second column chart of Returned (pcs) per day.", "No steps are given.", "Check the series, as in task 1.",
               "Look at the tallest column. Then click the second chart and press Delete.",
               "What was the value of the tallest column?"), F["L14"][0], 0, "Facts L14"),
        ],
        "S10": [
            (L("Go to the sheet Budget.", f"Type Total in cell A{B_TOT}.", f"In cell B{B_TOT} type =SUM(B2:B{B_LAST}).",
               f"Do the same in cell C{B_TOT} for the actual column.", "What is the total actual (USD)?"),
             F["B02"][1], 0.005, "Facts B02 (actual)", f"Not yet: check the formula =SUM(C2:C{B_LAST}) in cell C{B_TOT}."),
            (L("In cell D1 type Remaining (USD).", f"In cell D2 type =B2-C2 and copy it down to cell D{B_LAST}.",
               "A number less than 0 means over budget.", f"In cell D{B_TOT} type =SUM(D2:D{B_LAST}).",
               "What is the total remaining (USD)?"), F["B03"][0], 0.005, "Facts B03"),
            (L("In cell E1 type Used (%).", "In cell E2 type =C2/B2 and copy it down.",
               "Column E already shows a percent with 1 decimal place.",
               "If a cell shows a decimal number, press Ctrl+1 (Mac: Cmd+1) and choose Percentage with 1 decimal place.", f"In cell E{B_TOT} type =C{B_TOT}/B{B_TOT}.",
               f"What percent is in cell E{B_TOT}? Type it as a number or with %, like 12.5 or 12.5%."), F["B04"][0] / 100, "pct", "Facts B04"),
            (L(f"Select cells A1:C{B_LAST}.", "Insert a Clustered Column chart. Keyboard (Windows): Alt+F1.",
               "Give it the title Budget and actual by category.", "Add alt text, as in the section before.",
               "Move the chart so its top left corner is in cell A19, below the table.",
               "Over budget means: the actual column is taller, and Remaining (USD) is less than 0.",
               "How many categories are over budget?"), F["B05"][0], 0, "Facts B05"),
            (L(OWN + f"in cell B{B_INC + 1}, work out Left to save (USD): income minus total actual.",
               f"Cell B{B_INC} has the income after tax (USD).", f"Type Left to save (USD) in cell A{B_INC + 1}.", f"Select cells A{B_INC + 1}:B{B_INC + 1} and press Ctrl+B (Mac: Cmd+B).", "No formula is given.",
               "How much is left to save (USD)?"), F["B08"][0], 0.005, "Facts B07, B08"),
        ],
        "S11": [
            (L("Go to the sheet Budget.", "Choose File > Print. Keyboard: Ctrl+P (Mac: Cmd+P).", "Set the orientation to Landscape.",
               "Set the scaling to Fit Sheet on One Page.", "Excel for the web: also choose Print: Active sheet.",
               "How many pages does the preview show?"), F["B06"][0], 0, "Facts B06"),
            (L("Look at the preview.", "What total actual (USD) is printed?"), F["B02"][1], 0.005, "Facts B02 (actual)"),
            (L("Save the sheet as a PDF file.", "Desktop Excel (Windows): File > Export > Create PDF/XPS Document > Create PDF/XPS.",
               "Mac: File > Save As, then File Format: PDF.", "Excel for the web: File > Print > Print.",
               "Choose Active sheet, Landscape and Fit Sheet on One Page, then click Print.",
               "In the browser window, choose Save as PDF as the printer.", "Open the PDF. How many categories are in the table?"),
             N_CAT, 0, "Facts B01"),
            (L(OWN + "find the income after tax (USD) in the preview.", "No steps are given.", "What income do you see?"),
             F["B07"][0], 0.005, "Facts B07"),
        ],
    }


def quiz_tasks():
    """Ten mixed tasks for the end of the course, in mixed order, on the course start file. No formula or steps are given."""
    d0, dl = DAYS[0][0].isoformat(), DAYS[-1][0]
    return [
        (L("Work out the average price each (USD) of all items.", "Show 2 decimal places. What is it?"), F["K02"][0], 0.005, "Facts K02", "Not yet: watch section S06 again (AVERAGE)."),
        (L(f"On the sheet Sales log, fill the {N_DAYS} sales-log dates from {d0}, starting in cell A2.",
           f"What is the day number of the last date?"), dl.day, DAY(dl.isoformat()), f"Facts D{N_DAYS} (date)", "Not yet: watch section S03 again (fill a date series)."),
        (L("Work out the line value (Qty x Price each) of every item.", "What is the total line value (USD)?"), F["K08"][0], 0.005, "Facts K08", "Not yet: watch section S07 again (line value)."),
        (L("On the sheet Stock, show only the items from Supplier C. Count them.", "Clear the filter.", "How many items did you count?"),
         F["K19"][0], 0, "Facts K19", "Not yet: watch section S08 again (filter)."),
        (L("In an empty cell, divide a price by 0.", "Which error do you see? Type its code.", CODES), 1, 0, "Divide by 0: #DIV/0! (code 1)", "Not yet: watch section S05 again (error messages)."),
        (L("Work out the total line weight in kilograms (1000 g = 1 kg).", "Show 3 decimal places. What is it?"), F["K10"][0], 0.0005, "Facts K10", "Not yet: watch section S07 again (grams to kilograms)."),
        (L("On the sheet Stock, sort Qty (pcs) from largest to smallest.", "What number is in cell E2 now?"), F["K18"][0], 0, "Facts K18", "Not yet: watch section S08 again (sort)."),
        (L(f"Highlight the Qty (pcs) cells that are less than {LOW:g}.", "How many cells are highlighted?"), F["K13"][0], 0, "Facts K12, K13", "Not yet: watch section S08 again (conditional formatting)."),
        (L("On the sheet Plan, add up Planned (pcs) for all days.", "What is the total?"), F["L05"][0], 0, "Facts L05 (planned)", "Not yet: watch section S06 again (SUM)."),
        (L("Find the heaviest weight each (g) with a function.", "What is it?"), F["K05"][0], 0.05, "Facts K05 (heaviest)", "Not yet: watch section S06 again (MAX)."),
    ]


def n(x):
    return f"{x:.10g}"


def hint(text, tol):
    """Short hint shown by the check cell when the answer is not correct yet."""
    import re
    if text.startswith("On your own"):
        return "Not yet: look at the tasks before this one. They show the steps."
    if isinstance(tol, tuple):
        return "Not yet: type the day number, for example 26."
    if tol == "pct":
        return "Not yet: type the percent, for example 12.5 or 12.5%."
    if "Codes:" in text:
        return "Not yet: compare the error in the cell with the codes list."
    m = re.findall(r"type (=[A-Z]+\([A-Z]+\d+:[A-Z]+\d+\)|=[A-Z]+\d+[-+*/][A-Z0-9]+)", text)
    if m:
        return f"Not yet: check the formula {m[-1]} and its cells."
    if "decimal" in text:
        return "Not yet: check the cells and the decimal places."
    return "Not yet: do each step again and look at the cell."


def check_formula(cell, exp, tol, text="", fixed_hint=None):
    """Correct forms: the number, a rounded number within tol, text with spaces (trimmed), a percent typed as 93 or 93%
    (within 0.5 for a whole percent, within 0.05 for a percent with 1 decimal place),
    and for a day number also the full date (real date or ISO text). Anything else shows a short hint."""
    v = f"--TRIM({cell})"
    if tol == "pct":
        whole = abs(exp * 100 - round(exp * 100)) < 1e-9     # 0-decimal percent (93): +-0.5; 1-decimal percent (95.7): +-0.05
        cond = (f"OR(ABS({v}-{n(exp)})<=0.005,ABS({v}-{n(exp * 100)})<=0.5)" if whole
                else f"OR(ABS({v}-{n(exp)})<=0.0005,ABS({v}-{n(exp * 100)})<=0.05)")
    elif isinstance(tol, tuple):
        serial = (datetime.date.fromisoformat(tol[1]) - datetime.date(1899, 12, 30)).days
        cond = f"OR({v}={n(exp)},{v}={serial})"
    elif tol:
        cond = f"ABS({v}-{n(exp)})<={n(tol)}"
    else:
        cond = f"{v}={n(exp)}"
    h = fixed_hint or hint(text, tol)
    return f'=IF(TRIM({cell})="","",IF(ISNUMBER({v}),IF({cond},"Correct","{h}"),"{h}"))'


def row_height(text, width):
    """Rows hold several lines; give each wrapped line about 15 points."""
    lines = sum(max(1, -(-len(x) // int(width * 1.15))) for x in text.split("\n"))
    return max(18, 15 * lines + 4)


def task_sheet(ws, title, intro, tasks):
    """Task rows from row 5: A task number, B what to do, C your answer (unlocked, yellow), D check."""
    ws["A1"] = title; ws["A1"].font = TITLE
    ws["A2"] = intro
    ws["A3"] = "Type each answer in column C (Your answer), on the row of the task. Column D (Check) says Correct, or Not yet with a hint."
    for col, t in zip("ABCD", ("Task", "What to do", "Your answer", "Check")):
        ws[f"{col}4"] = t
    head_row(ws, 4)
    for n, t in enumerate(tasks, 1):
        text, exp, tol, src = t[:4]
        r = 4 + n
        ws[f"A{r}"], ws[f"B{r}"] = n, text
        ws[f"A{r}"].alignment = Alignment(horizontal="center", vertical="top")
        ws[f"B{r}"].alignment = WRAP
        ws[f"C{r}"].fill = ANS_FILL; ws[f"C{r}"].protection = Protection(locked=False)
        ws[f"C{r}"].alignment = Alignment(vertical="top")
        ws[f"D{r}"] = check_formula(f"C{r}", exp, tol, text, t[4] if len(t) > 4 else None); ws[f"D{r}"].font = BOLD
        ws[f"D{r}"].alignment = Alignment(vertical="top", wrap_text=True)
        ws.row_dimensions[r].height = row_height(text, 80)
        one = DataValidation(type="custom", formula1=f"ISNUMBER(--TRIM(C{r}))", allow_blank=True, showInputMessage=True,
                             showErrorMessage=True, errorStyle="warning", promptTitle=f"Your answer, task {n}",
                             prompt=f"Type your answer to task {n} in this cell, C{r}.", errorTitle="A number is expected",
                             error="Type a number, for example 12, 4.50 or 12%. Click Yes to keep your entry.")
        one.add(f"C{r}"); ws.add_data_validation(one)
    widths(ws, {"A": 6, "B": 80, "C": 14, "D": 24})


def fact_names():
    import re
    out = {}
    for line in open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "Facts_Everyone0.md"), encoding="utf-8"):
        m = re.match(r"\|\s*([A-Z]\d+)\s*\|[^|]*\|\s*([^|]+?)\s*\|", line)
        if m:
            out[m.group(1)] = m.group(2)
    return out


FACT_NAMES = fact_names()


def plain_source(src):
    """Answers sheet: say in words where the answer comes from (no internal fact codes)."""
    import re

    def one(m):
        parts = [p.strip() for p in m.group(1).split(", ")]
        words = []
        for p in parts:
            mm = re.fullmatch(r"([A-Z]\d+)(?: \(([^)]*)\))?", p)
            if mm and mm.group(1) in FACT_NAMES:
                words.append(FACT_NAMES[mm.group(1)] + (f" ({mm.group(2)})" if mm.group(2) else ""))
            else:
                words.append(p)
        return "; ".join(words)
    t = re.sub(r"\(Facts ([^()]*(?:\([^)]*\)[^()]*)*)\)", lambda m: "(" + one(m) + ")", src)
    t = re.sub(r"^Facts (.*)$", one, t)
    return t[0].upper() + t[1:]


def answers_sheet(an, tasks):
    an.append(["Task", "Answer", "Where the answer comes from"])
    head_row(an, 1)
    for n, t in enumerate(tasks, 1):
        text, exp, tol, src = t[:4]
        an.append([n, round(exp, 10) if isinstance(exp, float) else exp, plain_source(src)])
        c = an.cell(row=an.max_row, column=2)
        if tol == "pct":
            c.number_format = "0%" if abs(exp * 100 - round(exp * 100)) < 1e-9 else "0.0%"
        elif isinstance(exp, float) and exp != int(exp):
            c.number_format = "0.0##"
        c.alignment = Alignment(horizontal="left")
    widths(an, {"A": 6, "B": 12, "C": 80})
    for row in an.iter_rows(min_row=2, min_col=3, max_col=3):
        for c in row:
            c.alignment = WRAP
    protect(an)


def protect(ws):
    ws.protection.sheet = True
    ws.protection.formatCells = False
    ws.protection.formatColumns = False


def build_exercise(sid, tasks):
    s = section(sid)
    wb = Workbook()
    rd = wb.active; rd.title = "README"
    start = f"{prefix()}{'S03' if sid == 'S02' else sid}_start.xlsx"
    lines = [f"Exercises for {sid} - {course()}", FICTION,
             f"1. Open the file {start} (folder 3_Excel_Files/sections).",
             "2. Do each task on the sheet Tasks. Each line of a task is one step.",
             "3. Type your answer in column C (Your answer), on the row of the task. These cells are yellow.",
             "4. Column D (Check) says Correct, or Not yet with a short hint.",
             "5. The last task says On your own. It gives no formula and no steps.",
             "6. Stuck? Watch the video again, or look at the sheet Answers.",
             WEB, VERSIONS, CC, TRADEMARK]
    for i, t in enumerate(lines, 1):
        rd[f"A{i}"] = t
    rd["A1"].font = TITLE; rd.column_dimensions["A"].width = 110
    ws = wb.create_sheet("Tasks")
    task_sheet(ws, f"{sid} - {s['title']}", f"Open the file {start}. Do each task.", tasks)
    r = 6 + len(tasks)
    if sid == "S03":
        ws[f"A{r}"] = "Sales log: type Sold (pcs) and Returned (pcs) from this table"; ws[f"A{r}"].font = BOLD
        for col, t in zip("BCD", ("Date", "Sold (pcs)", "Returned (pcs)")):
            ws[f"{col}{r + 1}"] = t; ws[f"{col}{r + 1}"].font = BOLD
        for i, x in enumerate(DAYS, r + 2):
            ws[f"B{i}"], ws[f"C{i}"], ws[f"D{i}"] = x[0].isoformat(), x[4], x[5]
    if sid == "S08":
        ws[f"A{r}"] = "Try it: Conditional Formatting > Manage Rules shows all rules on the sheet."; ws[f"A{r}"].font = BOLD
        ws[f"A{r + 1}"] = "Conditional Formatting > Clear Rules > Clear Rules from Selected Cells takes a rule away."
        ws[f"A{r + 2}"] = "Press Ctrl+Z (Mac: Cmd+Z) to get it back."
    protect(ws)
    answers_sheet(wb.create_sheet("Answers"), tasks)
    props(wb, f"Everyone 0 - exercises for section {int(sid[1:])}")
    p = os.path.join(PACK, "sections", f"{prefix()}{sid}_exercises.xlsx"); save(wb, p)
    return p


def page_fit(ws, last_col, last_row):
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.print_area = f"A1:{last_col}{last_row}"


def checklist_lines():
    out = []
    for s in curriculum()["sections"]:
        for o in s["objectives"]:
            t = o[len("You can "):] if o.startswith("You can ") else o[0].lower() + o[1:]
            out.append(("I can " + t.replace("your ", "my "), s["id"]))
    return out


def build_checklist():
    wb = Workbook(); ws = wb.active; ws.title = "Ready for Basics"
    ws["A1"] = f"Ready for the next course? {course()}"; ws["A1"].font = TITLE
    ws["A2"] = "Tick each line you can do. If you cannot do a line yet, watch that section again. Then do the sheet Quiz."
    for col, t in zip("ABCD", ("Number", "I can...", "Section", "Done (type x)")):
        ws[f"{col}4"] = t
    head_row(ws, 4)
    for n, (t, s) in enumerate(checklist_lines(), 1):
        ws.append([n, t, s, None])
        for c in ws[ws.max_row]:
            c.alignment = Alignment(vertical="center", wrap_text=True)
        d = ws.cell(row=ws.max_row, column=4)
        d.fill = ANS_FILL; d.protection = Protection(locked=False); d.alignment = Alignment(horizontal="center", vertical="center")
        dv = DataValidation(type="custom", formula1=f'OR(TRIM(D{ws.max_row})="",LOWER(TRIM(D{ws.max_row}))="x")', allow_blank=True,
                            showInputMessage=True, showErrorMessage=True, errorStyle="warning", promptTitle=f"Line {n}",
                            prompt="Type x when you can do this line.", errorTitle="Type x", error="Type x, or leave the cell empty.")
        dv.add(f"D{ws.max_row}"); ws.add_data_validation(dv)
        ws.row_dimensions[ws.max_row].height = max(22, row_height(t, 80))
    r = ws.max_row + 2
    ws[f"A{r}"] = f"All lines ticked? Go on to {next_course()}."; ws[f"A{r}"].font = BOLD
    ws[f"A{r + 1}"] = FICTION
    ws[f"A{r + 2}"] = CC
    widths(ws, {"A": 8, "B": 80, "C": 10, "D": 12})
    page_fit(ws, "D", r + 2)
    protect(ws); pdf_footer(ws)
    qz = wb.create_sheet("Quiz")
    tasks = quiz_tasks()
    task_sheet(qz, "Quiz: ready for Basics?",
               f"Open the file {prefix()}start.xlsx (folder 3_Excel_Files). Ten mixed tasks. No formulas and no steps are given.", tasks)
    qz[f"A{6 + len(tasks)}"] = "Most tasks Correct? Go on to the next course. Try again? Watch that section again."
    protect(qz)
    page_fit(qz, "D", 6 + len(tasks)); pdf_footer(qz)
    answers_sheet(wb.create_sheet("Quiz answers"), tasks)
    props(wb, "Everyone 0 - Ready for Basics checklist and quiz")
    p = os.path.join(PACK, f"{prefix()}Ready_for_Basics_Checklist.xlsx"); save(wb, p)
    return p


SHORTCUTS = [("Ctrl+S", "Cmd+S", "Save", "Save your workbook. Excel for the web saves for you (AutoSave)."),
             ("Ctrl+Z", "Cmd+Z", "Undo", "Take back your last change."),
             ("Ctrl+Y", "Cmd+Y", "Redo", "Do again the change you took back."),
             ("Ctrl+C", "Cmd+C", "Copy", "Copy the selected cells."),
             ("Ctrl+X", "Cmd+X", "Cut", "Cut the selected cells, to move them."),
             ("Ctrl+V", "Cmd+V", "Paste", "Paste the cells you copied or cut."),
             ("Ctrl+Alt+V", "Cmd+Ctrl+V", "Paste Special", "Paste only a part, for example Paste Values."),
             ("F2", "Ctrl+U", "Edit cell", "Edit the selected cell. You can also double-click the cell."),
             ("Shift+arrow keys", "Shift+arrow keys", "Select a range", "Make the selection one cell bigger in that direction."),
             ("Ctrl+PgDn / Ctrl+PgUp", "Option+Right / Option+Left arrow", "Next / previous sheet",
              "Excel for the web: Ctrl+Alt+PgDn / Ctrl+Alt+PgUp."),
             ("Ctrl+D", "Cmd+D", "Fill down", "Copy the top cell of the selection into the cells below."),
             ("Ctrl+1", "Cmd+1", "Format cells", "Open the window for number, date and percent formats."),
             ("Alt+=", "Cmd+Shift+T", "AutoSum", "Add a SUM formula for the numbers above."),
             ("Ctrl+Shift+L", "Cmd+Shift+F", "Filter", "Turn the filter arrows on or off."),
             ("Ctrl+P", "Cmd+P", "Print", "Open the print preview. From there you can also save a PDF file."),
             ("Alt, then letters", "Not on a Mac", "Ribbon keys", "Windows desktop: press Alt and follow the letters, for example Alt, H, O, I.")]
WORDS = [("Workbook", "An Excel file. It has one or more sheets."),
         ("Sheet", "One page in a workbook. The tabs at the bottom show the sheets."),
         ("Cell", "One box in a sheet. It has an address, for example B4."),
         ("Row", "A line of cells from left to right. Rows have numbers: 1, 2, 3..."),
         ("Column", "A line of cells from top to bottom. Columns have letters: A, B, C..."),
         ("Range", "A group of cells next to each other, for example F2:F21."),
         ("Ribbon", "The bar at the top with tabs and buttons, for example Home and Insert."),
         ("Formula bar", "The bar above the sheet. It shows what is in the selected cell."),
         ("Name Box", "The box left of the formula bar. It shows the address of the selected cell."),
         ("Formula", "A calculation in a cell. It starts with =, for example =C2-D2."),
         ("Function", "A ready-made formula with a name, for example SUM or AVERAGE."),
         ("Fill handle", "The small square at the bottom right of a selected cell. Drag it to copy a cell or to fill a series of dates."),
         ("Status bar", "The bar at the bottom of the window. It shows the Sum of the selected numbers."),
         ("Zip file", "A packed folder. Unzip it (Extract All) before you open the files."),
         ("Folder", "A place on your computer that holds files, for example Documents\\Excel practice."),
         ("Paste Special", "Paste only a part of what you copied, for example Paste Values: only the numbers, not the formula."),
         ("AutoSum", "A button that adds a SUM formula for you."),
         ("Format Painter", "A button that copies the look of one cell to other cells."),
         ("Freeze Panes", "Keep the top row on the screen when you scroll down (View > Freeze Panes)."),
         ("Cell style", "A ready-made look for a cell, for example Heading 1 (Home > Cell Styles)."),
         ("Sort", "Put the rows in order, for example largest to smallest."),
         ("Filter", "Show only the rows you want. The other rows are hidden, not deleted."),
         ("Conditional formatting", "Excel changes the look of a cell when the value follows a rule, for example low stock."),
         ("Data bar", "A bar inside a cell. A longer bar means a bigger number."),
         ("Chart", "A picture of your numbers, for example a column chart."),
         ("Alt text", "A short text that says what a chart shows. Screen readers read it aloud."),
         ("Error message", "A code that says a formula has a problem, for example #DIV/0!, #NAME?, #VALUE!, #REF!."),
         ("Hash signs (####)", "Not an error. The column is too narrow to show the number or date. Make it wider."),
         ("Print preview", "A picture of the printed page before you print (File > Print)."),
         ("PDF", "A file type that looks the same on every computer. Good for sending a page."),
         ("AutoSave", "Excel for the web saves your work for you while you work."),
         ("Item code", "The short code of an item in the stock list, for example ST-101."),
         ("Qty", "Quantity: how many pieces we have."),
         ("Pcs", "Pieces. Qty (pcs) means the number of pieces."),
         ("USD", "US dollars, the money unit in the practice files. Use your own currency if you like."),
         ("CSV", "Comma-separated values: a plain text file with one row per line. The practice data comes as CSV files."),
         ("ISO date", f"A date written year-month-day, for example {F['D1'][0]} (the international standard ISO 8601)."),
         ("Badge", "A short note next to a function that needs a newer Excel. This course needs none."),
         ("Weight (g, kg)", "How heavy an item is, in grams (g) or kilograms (kg). 1000 g = 1 kg."),
         ("Line value", "Qty x Price each: the value of all pieces of one item."),
         ("Low stock", "Only a few pieces are left. Time to order more."),
         ("Budget", "The money you plan to spend."),
         ("Actual", "The money you really spent."),
         ("Remaining", "Budget minus actual. A number less than 0 means over budget."),
         ("Income", "The money that comes in, for example pay after tax."),
         ("Left to save", "Income minus the money you spent.")]


def build_shortcuts():
    wb = Workbook(); ws = wb.active; ws.title = "Shortcuts"
    ws["A1"] = f"The {len(SHORTCUTS)} shortcuts in this course"; ws["A1"].font = TITLE
    ws["A2"] = "On a Mac, use the keys in the column Mac. Not every Mac key is Cmd in place of Ctrl."
    ws["A3"] = "In Excel for the web, the browser may catch a key first. Then use the ribbon."
    for col, t in zip("ABCD", ("Keys (Windows)", "Mac", "Name", "What it does")):
        ws[f"{col}4"] = t
    head_row(ws, 4)
    for s in SHORTCUTS:
        ws.append(list(s)); ws.cell(row=ws.max_row, column=1).font = BOLD
        for c in ws[ws.max_row]:
            c.alignment = Alignment(vertical="top", wrap_text=True)
    r = ws.max_row + 2
    ws[f"A{r}"] = CC
    widths(ws, {"A": 20, "B": 20, "C": 18, "D": 56}); page_fit(ws, "D", r); pdf_footer(ws)
    wd = wb.create_sheet("Glossary")
    wd["A1"] = "Glossary: words and codes used in this course"; wd["A1"].font = TITLE
    wd["A3"], wd["B3"] = "Word", "What it means"
    head_row(wd, 3)
    for w in WORDS:
        wd.append(list(w)); wd.cell(row=wd.max_row, column=1).font = BOLD
        wd.cell(row=wd.max_row, column=1).alignment = Alignment(vertical="top")
        wd.cell(row=wd.max_row, column=2).alignment = WRAP
    r = wd.max_row + 2
    wd[f"A{r}"] = FICTION
    wd[f"A{r + 1}"] = CC
    widths(wd, {"A": 22, "B": 80}); page_fit(wd, "B", r + 1); pdf_footer(wd)
    props(wb, "Everyone 0 - shortcuts and glossary")
    p = os.path.join(PACK, f"{prefix()}Shortcuts_and_Words.xlsx"); save(wb, p)
    return p


def readme_text(n_check):
    cur = curriculum(); P = prefix()
    sec = []
    for s in cur["sections"]:
        if s["files"] == "section":
            f = f"Files: {P}{s['id']}_start.xlsx, {P}{s['id']}_finished.xlsx, {P}{s['id']}_exercises.xlsx"
        elif s["files"] == "look":
            f = f"Files: {P}S03_start.xlsx (look only)" + (f", {P}{s['id']}_exercises.xlsx" if s["exercises"] else "")
        else:
            f = "Files: none"
        sec.append(f"{s['id']}  {s['title']}\n     {f}")
    return f"""{cur['course']} - learner pack
{'=' * (len(cur['course']) + 15)}

A free course in Excel for absolute beginners. No certificate.
{FICTION}
{WEB.replace('. ', '.' + chr(10))}
{VERSIONS}
Codes used here: USD = US dollars. CSV = comma-separated values (plain text data files).
PDF = Portable Document Format (a file that looks the same on every computer).
ISO date = a date written year-month-day, for example {F['D1'][0]} (the international standard ISO 8601).
Next course: {cur['next_course']}.

Get the files ready
-------------------
1. Download the pack (a zip file) to your computer.
2. Unzip it into a folder on your computer, for example Documents\\Excel practice.
   Windows: right-click the zip file and choose Extract All. Mac: double-click it.
   The zip file from GitHub has one more folder inside. Its name ends in -main. Open that folder.
3. Open the folder and double-click a file, for example 3_Excel_Files/sections/{P}S03_start.xlsx.
   Excel may show a yellow bar with the words Protected View. Click Enable Editing. Then you can type in the file.
4. Save your work in the same folder.

Folders and files
-----------------
3_Excel_Files/sections/{P}S03_start.xlsx to {P}S11_finished.xlsx
     One start file and one finished file for each section from S03 to S11.
     The finished file of one section is the start file of the next section.
     S04 adds the sheet Style guide (3 rules). S05 adds the sheet Error examples.
     Error examples shows #DIV/0!, #NAME?, #VALUE!, #REF!, plus the #### sign (column too narrow).
     S05 also pastes the planned numbers as values.
     S08 finished has 3 conditional formatting rules: low stock, returned items and data bars.
     S09 finished has the column chart with alt text. It also has the sheet Budget, ready for S10.
     You do not make the sheet Budget in S09.
     S10 adds to the household budget: totals, Remaining (USD), Used (%), Left to save (USD) and a chart.
     S11 sets the budget to print on one page.
3_Excel_Files/sections/{P}S11_budget_one_page.pdf
     The budget saved as a PDF file: what you get at the end of S11.
3_Excel_Files/{P}start.xlsx and {P}finished.xlsx
     The start of the course (same as S03 start) and the end of the course (same as S11 finished).
2_Learner_Pack/sections/{P}S02_exercises.xlsx to {P}S11_exercises.xlsx
     One exercise file for each section from S02 to S11.
     Type your answer in column C (Your answer). Column D (Check) says Correct, or Not yet with a short hint.
     The last task of each section is On your own: no formula and no steps are given.
     The sheet Answers has all answers.
2_Learner_Pack/{P}Ready_for_Basics_Checklist.pdf (and .xlsx)
     {n_check} "I can..." lines. Tick them before {cur['next_course']}.
     The sheet Quiz has 10 mixed tasks with check cells. The answers are in the .xlsx file only.
2_Learner_Pack/{P}Shortcuts_and_Words.pdf (and .xlsx)
     The {len(SHORTCUTS)} shortcuts of the course with Windows, Mac and web keys, and a glossary of words and codes.
1_Learner_Data/{P}stock.csv, {P}sales_log.csv, {P}budget.csv, {P}income.csv
     The practice data as plain text files.

Sections
--------
{chr(10).join(sec)}

Tips
----
On a Mac, see the column Mac in the shortcuts file. For F2 (edit cell) on a Mac, press Ctrl+U.
Microsoft no longer updates Office 2016 and Office 2019 (support ended on 2025-10-14).
Excel for the web is always up to date.
Excel in another language shows the function names in that language (for example SUMME for SUM). The files still work.
Format codes also change with the Excel language (German Excel: JJJJ-MM-TT in place of yyyy-mm-dd).
If a format code does not work, pick the date type in Format Cells (Ctrl+1 > Number > Date) in place of typing a code.
Dates are typed as ISO dates, yyyy-mm-dd (for example {F['D1'][0]}). The files show them in that style too.
Use your own currency: change the header text; the formulas stay the same.
If your computer uses a decimal comma, Excel shows {str(f"{F['K02'][0]:.2f}").replace('.', ',')} in place of {F['K02'][0]:.2f}. Type your answers in your own style.

Licence
-------
{CC}
You may share and change these files, also for other uses, if you give credit.
{TRADEMARK}
{SCREENSHOTS.replace('. ', '.' + chr(10))}
"""


REPO = "https://github.com/VijayakumarYeddula/everyone-0-microsoft-excel-practice-files"
CREDIT_EXAMPLE = (f"\"{course()}\" practice files by Vijayakumar Yeddula | Engineering & Career Skills, {REPO}. "
                  "Licence: CC BY 4.0 (https://creativecommons.org/licenses/by/4.0/).")


def release_readme_text():
    return f"""# Everyone 0: Microsoft Excel for Absolute Beginners - practice files

Practice files for a free course in Excel for absolute beginners.
Fictional shop Engxtech and a household budget. Synthetic data, for learning only. No certificate.

## What is in this folder
- `curriculum.json`: Section titles and objectives of the course.
- `source/gen_everyone0.py`: Seeded generator for the practice data (writes the CSV files to 1_Learner_Data).
- `source/make_facts_everyone0.py`: Writes `source/Facts_Everyone0.md`, the list of every number used in the files.
- `source/build_everyone0.py`: Builds the section workbooks and the budget PDF in 3_Excel_Files.
- `source/build_pack_everyone0.py`: Builds the exercises, the checklist with its quiz, shortcuts and words, and README.txt in 2_Learner_Pack.
  It also writes README.txt in the course folder and this file, 4_Open_Release/README.md.
- `source/common_everyone0.py`: Shared helpers for the builders.
- `CHANGELOG.md`: Versions of the release.

## How to rebuild
You need Python 3, two Python packages and LibreOffice (for the PDF files):
- The package that writes the xlsx files. The scripts import it in their first lines.
- `pypdf`: sets the title, language and tags of the PDF files.
- LibreOffice: turns the xlsx files into PDF files (the command `soffice`).

Tested with Python 3.13.18, pypdf 6.17.0 and LibreOffice 24.2.7.2.
The tested version of each package and the install command are at the top of `source/common_everyone0.py`.

Warning: a rebuild overwrites the files in place. This includes README.txt in the course folder and this file, 4_Open_Release/README.md.
Run the scripts in a copy of the folder if you changed any of these files by hand.

Run from the folder `source`:

1. `python3 gen_everyone0.py`
2. `python3 make_facts_everyone0.py`
3. `python3 build_everyone0.py`
4. `python3 build_pack_everyone0.py`

The scripts write into the course folder one level above 4_Open_Release (1_Learner_Data, 2_Learner_Pack, 3_Excel_Files); Facts_Everyone0.md is written to `source`.
The same seed gives the same data and the same facts.

## Licence
Course files: CC BY 4.0 (LICENSE.md). Scripts in source/: MIT (LICENSE-CODE.md).
LICENSE.md is a short note. The full CC BY 4.0 text is in LICENSE, at the top of the GitHub repository.
LICENSE-CODE.md has the MIT text. The same text is in LICENSE-MIT, at the top of the GitHub repository.

{CC}

Example credit line (copy it and change it to fit your use):
{CREDIT_EXAMPLE}
If you changed the files, say so after the credit line, for example: "Changes: I added a sheet."

{TRADEMARK}
{SCREENSHOTS.replace('. ', '.' + chr(10))}
"""


def root_readme_text():
    cur = curriculum()
    return f"""{cur['course']}
{'=' * len(cur['course'])}

A free course in Excel for absolute beginners. No certificate.
{FICTION}
{WEB.replace('. ', '.' + chr(10))}

Folders
-------
1_Learner_Data   The practice data as CSV files (comma-separated values: plain text).
2_Learner_Pack   Exercises, the Ready for Basics checklist and quiz, shortcuts and glossary. Start with its README.txt.
3_Excel_Files    The start and finished file of each section.
4_Open_Release   The scripts that make the files, and the licence files.

Next course: {cur['next_course']}.

{CC}
{TRADEMARK}
{SCREENSHOTS.replace('. ', '.' + chr(10))}
"""


PDF_TITLES = {f"{prefix()}Ready_for_Basics_Checklist.xlsx": "Everyone 0 - Ready for Basics checklist",
              f"{prefix()}Shortcuts_and_Words.xlsx": "Everyone 0 - Shortcuts and words"}


def pdf_copy(xlsx):
    """The PDF leaves out the answer sheets: a temporary copy without them is converted."""
    import tempfile
    from openpyxl import load_workbook
    wb = load_workbook(xlsx)
    for n in [n for n in wb.sheetnames if n.endswith("answers")]:
        wb.remove(wb[n])
    tmp = os.path.join(tempfile.mkdtemp(), os.path.basename(xlsx))
    save(wb, tmp)
    return tmp


def main():
    os.makedirs(PACK, exist_ok=True)
    psec = os.path.join(PACK, "sections")
    shutil.rmtree(psec, ignore_errors=True); os.makedirs(psec)
    built = [build_exercise(sid, t) for sid, t in ex_tasks().items()]
    for x in (build_checklist(), build_shortcuts()):
        built += [x, soffice_pdf(pdf_copy(x), x[:-5] + ".pdf", PDF_TITLES[os.path.basename(x)])]
    open(os.path.join(PACK, "README.txt"), "w", encoding="utf-8", newline="\n").write(readme_text(len(checklist_lines())))
    built.append(os.path.join(PACK, "README.txt"))
    open(os.path.join(ROOT, "README.txt"), "w", encoding="utf-8", newline="\n").write(root_readme_text())
    open(os.path.join(ROOT, "4_Open_Release", "README.md"), "w", encoding="utf-8", newline="\n").write(release_readme_text())
    built.append(os.path.join(ROOT, "README.txt"))
    print(f"PASS built {len(built)} pack files")


if __name__ == "__main__":
    main()

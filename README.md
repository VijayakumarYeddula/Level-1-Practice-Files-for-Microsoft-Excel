# Level 1: Microsoft Excel for Absolute Beginners: free practice files

Practice files for the free video course **Level 1: Microsoft Excel for Absolute Beginners**.
A fictional shop (Engxtech) and a household budget. Synthetic data, for learning only. No certificate.
The file names and the files in `3_Excel_Files` still show the earlier course name, "Everyone 0", as in the videos.

**Video playlist:** the link is added here when the videos are published.

## Download the files
1. Click the green **Code** button at the top of this page, then **Download ZIP**.
2. Unzip the file into a folder on your computer, for example *Excel practice* in *Documents*.
   - Windows: right-click the zip file and choose **Extract All**.
   - Mac: double-click the zip file.
   - The zip file has one more folder inside. Its name ends in **-main**. Open that folder.
3. Open the folder **3_Excel_Files**, then **sections**, and double-click the start file of your section.
4. Excel may show a yellow bar with the words **Protected View**. Click **Enable Editing**. Then you can type in the file.

You need Excel 2016 or later, or the free Excel for the web (it needs a free Microsoft account). Most steps work in both.

## What you learn
- You can open Excel on your computer or in Excel for the web.
- You can download the practice files and unzip them into a folder on your computer.
- You can type and edit text, numbers and dates, and undo a mistake.
- You can change column width, use bold and set number and date formats.
- You can write a formula with = and cell addresses, and copy it down.
- You can use SUM, AVERAGE, MIN, MAX, COUNT and the AutoSum button.
- You can work out line value and line weight (g) with a formula on each row.
- You can sort and filter a list, and clear the filter.
- You can make a column chart with a chart title and axis titles.
- You can build a small budget with totals, Remaining (USD), percent used and a chart.
- You can print one sheet on one page in landscape.

## Folder guide
| Folder | What is in it |
|---|---|
| `1_Learner_Data` | The practice data as CSV files (comma-separated values: plain text). |
| `2_Learner_Pack` | Exercises with answer checks, the Ready for Basics checklist and quiz, shortcuts and a glossary. Start with its `README.txt`. |
| `3_Excel_Files` | The start file and the finished file of each section (in `sections`), and the budget saved as a PDF file. |
| `4_Open_Release` | The scripts that make the files, the course outline and the licence files. You do not need them to learn. |

Slides and videos are not in this repository; the videos are on YouTube.

## Which file goes with which video
| Section | Video | Practice files | Exercises |
|---|---|---|---|
| 1 | Welcome and how to get Excel (desktop or web) | No files | - |
| 2 | The Excel screen, the practice files and saving | `3_Excel_Files/sections/Everyone0_S03_start.xlsx` (look only) | `2_Learner_Pack/sections/Everyone0_S02_exercises.xlsx` |
| 3 | Typing and editing data (type the sales log) | `3_Excel_Files/sections/Everyone0_S03_start.xlsx`, `Everyone0_S03_finished.xlsx` | `2_Learner_Pack/sections/Everyone0_S03_exercises.xlsx` |
| 4 | Make your sheet look good | `3_Excel_Files/sections/Everyone0_S04_start.xlsx`, `Everyone0_S04_finished.xlsx` | `2_Learner_Pack/sections/Everyone0_S04_exercises.xlsx` |
| 5 | First formulas, error messages and Paste Values | `3_Excel_Files/sections/Everyone0_S05_start.xlsx`, `Everyone0_S05_finished.xlsx` | `2_Learner_Pack/sections/Everyone0_S05_exercises.xlsx` |
| 6 | SUM, AVERAGE, MIN, MAX, COUNT, COUNTA and AutoSum | `3_Excel_Files/sections/Everyone0_S06_start.xlsx`, `Everyone0_S06_finished.xlsx` | `2_Learner_Pack/sections/Everyone0_S06_exercises.xlsx` |
| 7 | Line value, line weight and grams to kilograms | `3_Excel_Files/sections/Everyone0_S07_start.xlsx`, `Everyone0_S07_finished.xlsx` | `2_Learner_Pack/sections/Everyone0_S07_exercises.xlsx` |
| 8 | Sort, filter and highlight | `3_Excel_Files/sections/Everyone0_S08_start.xlsx`, `Everyone0_S08_finished.xlsx` | `2_Learner_Pack/sections/Everyone0_S08_exercises.xlsx` |
| 9 | First column chart with alt text (items sold per day) | `3_Excel_Files/sections/Everyone0_S09_start.xlsx`, `Everyone0_S09_finished.xlsx` | `2_Learner_Pack/sections/Everyone0_S09_exercises.xlsx` |
| 10 | Mini project: a household budget | `3_Excel_Files/sections/Everyone0_S10_start.xlsx`, `Everyone0_S10_finished.xlsx` | `2_Learner_Pack/sections/Everyone0_S10_exercises.xlsx` |
| 11 | Print one page and save as PDF | `3_Excel_Files/sections/Everyone0_S11_start.xlsx`, `Everyone0_S11_finished.xlsx`, `Everyone0_S11_budget_one_page.pdf` | `2_Learner_Pack/sections/Everyone0_S11_exercises.xlsx` |

The finished file of one section is the start file of the next section.
`Everyone0_S09_finished.xlsx` already has the sheet **Budget**, ready for section 10. You do not make it in section 9.
`3_Excel_Files/Everyone0_start.xlsx` is the start of the course (same as S03 start) and `3_Excel_Files/Everyone0_finished.xlsx` is the end of the course (same as S11 finished).

## How to use the files
- Watch the section video, then open the start file and do the same steps.
- Compare your work with the finished file.
- Open the exercise file: type your answer in column C (**Your answer**). Column D (**Check**) says *Correct*, or *Not yet* with a short hint. The sheet **Answers** has all answers.
- Before the next course (Level 2: Microsoft Excel Formulas, XLOOKUP, Pivot Tables and a Dashboard), tick the lines in `2_Learner_Pack/Everyone0_Ready_for_Basics_Checklist.pdf`.

## Notes on the data
- Engxtech is a fictional shop. All names, prices and numbers are synthetic data, made up by a seeded script (`4_Open_Release/source/gen_everyone0.py`).
- Amounts are in US dollars (USD). Dates are written year-month-day (ISO 8601), for example 2026-10-26.

## Licence
- **Course files** (data, workbooks, exercises, checklist, shortcuts and glossary, PDF files, the course outline, the READMEs and every other file that is not a `.py` script): Creative Commons Attribution 4.0 International (CC BY 4.0). The full licence text is in `LICENSE`.
  You may share and change them, also for other uses, if you give credit: *Vijayakumar Yeddula | Engineering & Career Skills*.
- **Scripts** (`4_Open_Release/source/*.py`): MIT License. The full licence text is in `LICENSE-MIT`.
- `4_Open_Release/LICENSE.md` is a short note on the CC BY 4.0 licence. `4_Open_Release/LICENSE-CODE.md` has the same MIT text as `LICENSE-MIT`.

Example credit line (copy it and change it to fit your use):

> "Level 1: Microsoft Excel for Absolute Beginners" practice files by Vijayakumar Yeddula | Engineering & Career Skills, https://github.com/VijayakumarYeddula/level-1-practice-files-for-microsoft-excel. Licence: CC BY 4.0 (https://creativecommons.org/licenses/by/4.0/).

If you changed the files, say so after the credit line, for example: "Changes: I added a sheet."
- Copyright (c) 2026 Vijayakumar Yeddula. The credit line above adds the channel name.
- Not covered by these licences: Microsoft software, Microsoft screenshots, Microsoft fonts and any third-party icons.

Provided as is, for learning only. The household budget is a practice example, not financial advice.

Accessibility: the chart has alt text, and every data table is also included as a plain-text CSV file in `1_Learner_Data`.

## Screenshots and trademarks
The course videos show Microsoft Excel screens. No screenshots are included in these files.

Microsoft and Excel are trademarks of the Microsoft group of companies. This is an independent course, not affiliated with any company.
All other trademarks are the property of their respective owners.

## How to cite
Use **Cite this repository** on the right side of this page, or `CITATION.cff`.

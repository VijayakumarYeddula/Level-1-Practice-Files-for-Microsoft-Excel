# Everyone 0: Microsoft Excel for Absolute Beginners - practice files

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

Licence: CC BY 4.0 (https://creativecommons.org/licenses/by/4.0/). Credit: Vijayakumar Yeddula | Engineering & Career Skills.

Example credit line (copy it and change it to fit your use):
"Everyone 0: Microsoft Excel for Absolute Beginners" practice files by Vijayakumar Yeddula | Engineering & Career Skills, https://github.com/VijayakumarYeddula/everyone-0-microsoft-excel-practice-files. Licence: CC BY 4.0 (https://creativecommons.org/licenses/by/4.0/).
If you changed the files, say so after the credit line, for example: "Changes: I added a sheet."

Microsoft and Excel are trademarks of the Microsoft group of companies. This is an independent course, not affiliated with any company.
The course videos show Microsoft Excel screens.
No screenshots are included in these files.

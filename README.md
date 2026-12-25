# Table Editor

Open, edit, check and summarise tabular data. It is a single HTML file that runs entirely in the browser. Data never leaves your device.

## Start

- **Locally:** download `index.html` and open it.
- **As a web page:** publish the repository with GitHub Pages (Settings, Pages, branch `main`, folder `/`). The page then also works offline after the first visit and can be added to the Home Screen on an iPad.

The interface is available in **German and English** and in light and dark.

## Functions

| Goal | How |
|---|---|
| Open data | CSV, TSV, Excel (.xlsx), JSON, GeoJSON attributes or a project file. Separator, encoding and column types are detected. Cells copied from Excel can be pasted |
| Edit | Double-click or type. Enter goes down, Tab goes right, Ctrl+D fills down |
| Column type | Number, text, date, yes/no. Values that do not fit stay as text and are marked red |
| Sort, filter | Select a column name and use the details on the right. Sorting never changes the stored order |
| Calculate | Formula column, for example `[Consumption] / [Population] * 1000`. Suggestions and a preview appear while typing, **All functions** opens a searchable directory. Function names work in English and German (`round`, `runden`) |
| Use another table | `lookup([ID], "Other table", "ID", "Name")` or `sverweis(…)` |
| Format | Bold, italic, underline, strikethrough, text colour, highlight, alignment, percent, decimals and unit |
| Conditional formatting | Rules per column: comparisons, duplicates, top and bottom values, average, formula, data bars. **Colour gradients** with 12 palettes or own colours, limits by values, percentiles or fixed numbers with a middle, smooth or in 3, 5 or 7 classes. **One colour per value** for categories, each colour can be changed. **Symbols** with own limits. A rule can colour the whole row. Tap a rule to change it |
| Charts | **New chart** in the toolbar makes a sheet of its own next to the tables. Columns, bars, line, area, scatter, ring, histogram and box plot. Settings are on the right, on phones and upright tablets below the chart. The **Charts** switch in the side panel shows small previews of all charts of a table. Charts follow the data and the filters. Save as PNG or SVG, copy as a picture, or turn the numbers into a table |
| Total row, frozen columns | In the column details |
| Rows | Right-click or press and hold: insert, duplicate, delete, fill down, show only this value |
| Continue a series | Pull the corner of a selection down with the mouse. Ctrl+D copies down |
| Summarise | Group by one or more columns. The visible rows become a new table |
| Export | CSV, Excel, JSON, project file, or copy as Markdown or R code |

## Reading numbers and dates

- `1'500`, `1 500`, `12.5` and `12,5` are read as numbers.
- `1,234` alone is ambiguous, so a column that only holds such values stays text. Changing the type to Number reads the comma as a decimal comma.
- Codes with leading zeros and numbers with more than 15 digits stay text.
- Dates: `2024-12-31` and `31.12.2024`, with or without time.

## Limits

- Excel files: values only. Formulas, colours and merged cells are not read. When exporting, formula columns are written as values and cell formats are kept. Data bars, smooth gradients (as three colours) and symbols stay live in Excel, other rules are written as fixed colours. Charts are not part of the Excel file. They are kept in the project file.
- The current state is saved in the browser. Browsers may clear this storage, so export important data.

## Switching apps

Tap the logo at the top left to switch between Feder, Table Editor, Schematic Editor, Slide Editor, Image Editor and R IDE. Your work is stored before the switch. The apps find each other as neighbouring folders on the same address, so the menu does not appear in a single downloaded file. The block between "App switcher start" and "App switcher end" in `index.html` is the same in all six apps.

## Code

No build step and no dependency. Everything is in `index.html`, the interface texts are in `STRINGS` at the top of the script. Tests: `python3 tests/test.py` (needs Playwright and openpyxl).

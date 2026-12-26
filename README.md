# Table Editor

Open, edit, check and summarise tabular data. It is a single HTML file that runs entirely in the browser. Data never leaves your device.

## Start

- **Locally:** download `index.html` and open it.
- **As a web page:** publish the repository with GitHub Pages (Settings, Pages, branch `main`, folder `/`). The page then also works offline after the first visit and can be added to the Home Screen on an iPad.

The interface is available in **German and English** and in light and dark.

## Functions

| Goal | How |
|---|---|
| Find a function | The functions are grouped in tabs as in Feder: **Start** (clipboard, format), **Insert**, **Data** (sort, filter, group), **View** (freeze, details) and, on a chart, **Chart**. A second tap on the open tab folds the functions away. **…** holds appearance and language |
| Keep order | At the bottom each table stands together with its charts. Tables are green, charts are amber. Every group always shows all its sheets, so nothing moves when one is opened. Everything stands in one row. If the names do not fit, the longest are cut first, and at last the charts turn into symbols. On phones the row holds only **All sheets** and the tabs, new and delete are in **All sheets**, and sums appear above the row while cells are marked, as on tablets. On phones the top row holds the function tabs, Save and More, as in Feder. New table, open and search are in the More menu there. The button at the far left opens **All sheets** with previews, to open, rename or delete. The bin next to it deletes the open sheet, a table takes its charts along, **Undo** brings them back. Right-click or press and hold a tab for more |
| Open data | CSV, TSV, Excel (.xlsx), JSON, GeoJSON attributes or a project file. Separator, encoding and column types are detected. Cells copied from Excel can be pasted |
| Edit | Double-click or type. Enter goes down, Tab goes right, Ctrl+D fills down |
| Column type | Number, text, date, yes/no. Values that do not fit stay as text and are marked red |
| Sort, filter | Select a column name and use the details on the right. Sorting never changes the stored order |
| Calculate | Formula column, for example `[Consumption] / [Population] * 1000`. Function names, arguments and operators are those of R. Suggestions appear while typing, and the parameter the cursor is in is explained. Columns and signs can be tapped under the formula, so nothing has to be searched on the keyboard. **All functions** opens a searchable directory that also finds German words such as `runden` |
| Calculate per group | `ave([Consumption], [Region], FUN = sum)` |
| Use another table | `lookup([ID], "Other table", "ID", "Name")` |
| Format | Bold, italic, underline, strikethrough, text colour, highlight, alignment, percent, decimals and unit |
| Conditional formatting | Rules per column: comparisons, duplicates, top and bottom values, average, formula, data bars. **Colour gradients** with 12 palettes or own colours, limits by values, percentiles or fixed numbers with a middle, smooth or in 3, 5 or 7 classes. **One colour per value** for categories, each colour can be changed. **Symbols** with own limits. A rule can colour the whole row. Tap a rule to change it |
| Empty sheet | Every start offers an empty sheet with 100 columns and 1000 rows. If you come back within 30 minutes, the last sheet stays open. Columns take their type from what you type. It grows when you paste or write near the edge. Files, charts and groups only use the filled part. Texts in the first row above numbers or dates count as headers |
| Freeze | **View, Freeze**: first row, first column, up to the selected cell, or any number of rows (up to 50) and columns (up to 30). Column names always stay visible. Frozen rows are the top rows of the current view |
| Charts | **Insert, Chart** suggests charts that suit the marked cells, with previews. If only some rows are marked, the chart can be limited to them. Every chart is a sheet next to its table. Columns, bars, line, area, scatter, ring, histogram, box plot, waterfall, calendar, Q-Q plot, density, violin, cumulative distribution, heatmap, correlations, Sankey and network. Settings are on the right, on phones and upright tablets below the chart. **About this chart** explains each kind and names the matching R functions. **Examples** adds invented data with a finished chart. The **Charts** switch in the side panel shows small previews of all charts of a table. Charts follow the data and the filters. Save as PNG or SVG, copy as a picture, or turn the numbers into a table |
| Table next to the chart | On monitors and tablets an open chart shows its table on the left. The columns it uses are marked with their role (axis, values, colour), and every row carries the colour of its series, slice or node. Rows the chart leaves out stay plain. The table can be edited, sorted and filtered there, and the chart follows. Pull the line in between to change the widths, double-click resets it. **Table** in the Chart and View tabs hides or shows the table. The side panel switches between **Column** and **Chart** |
| Density, violin, cumulative | One or several groups on one graph, as ridges (density) or on separate graphs. Single values as jitter, ticks or inside the shape. The bandwidth follows `bw.nrd0` in R and is changed with **Smoothing** |
| Q-Q plot | Compare with a normal, log-normal or exponential distribution. Points and line as in `qqnorm()` and `qqline()`, with a 95 % range |
| Calendar | One value per day from a date column. Whole years on wide screens, half years on narrow ones, up to 12 years |
| Waterfall | One row per step, in the order of the table. Rows that are subtotals can be marked, so they are not added twice |
| Sankey, network | Need a column with the origin, one with the target and, if wanted, an amount. A Sankey diagram can have up to six steps |
| Total row | In the column details |
| Rows | Right-click or press and hold: insert, duplicate, delete, fill down, show only this value |
| Continue a series | Pull the corner of a selection down with the mouse. Ctrl+D copies down |
| Summarise | Group by one or more columns. The visible rows become a new table |
| Export | CSV, Excel, JSON, project file, or copy as Markdown or R code |

## Formulas and R

- Columns: `[Name]`, `` `Name` `` or just `Name`. Brackets are added when the formula is applied.
- Operators: `+ - * / ^ %% %/% == != < <= > >= & | ! %in% c(…) %m+%`. Named arguments work, for example `round([A], digits = 1)`.
- From base R: `sum mean median sd var min max quantile round signif ifelse is.na pmin pmax cumsum ave paste paste0 substr nchar gsub sub grepl format sprintf Sys.Date as.Date` and more. From dplyr, lubridate and stringr: `case_when coalesce between lag lead min_rank n_distinct year month isoweek wday months str_extract str_pad str_squish`. `lookup` is an own function.
- Different from R: missing values are skipped as with `na.rm = TRUE`, also in `cumsum` and `paste`. `round` rounds 0.5 away from zero. `[date] + months(1)` stays within the month, like `%m+%`. `%in%` and the group functions do not distinguish capitals.
- Formulas from earlier versions are converted when they are opened. A missing condition in `ifelse` now gives a missing result, as in R. Before, it gave the third value.

## Reading numbers and dates

- `1'500`, `1 500`, `12.5` and `12,5` are read as numbers.
- `1,234` alone is ambiguous, so a column that only holds such values stays text. Changing the type to Number reads the comma as a decimal comma.
- Codes with leading zeros and numbers with more than 15 digits stay text.
- Dates: `2024-12-31` and `31.12.2024`, with or without time.

## Limits

- Networks show at most 150 points, heatmaps 60 rows and columns, correlations 25 columns. More than 4000 single values are thinned out, the curves use all of them. The chart then says so.
- Excel files: values only. Formulas, colours and merged cells are not read. When exporting, formula columns are written as values and cell formats are kept. Data bars, smooth gradients (as three colours) and symbols stay live in Excel, other rules are written as fixed colours. Charts are not part of the Excel file. They are kept in the project file.
- The current state is saved in the browser. Browsers may clear this storage, so export important data.

## Switching apps

Tap the logo at the top left to switch between Feder, Table Editor, Schematic Editor, Slide Editor, Image Editor and R IDE. Your work is stored before the switch. The apps find each other as neighbouring folders on the same address, so the menu does not appear in a single downloaded file. The block between "App switcher start" and "App switcher end" in `index.html` is the same in all six apps.

## Code

No build step and no dependency. Everything is in `index.html`, the interface texts are in `STRINGS` at the top of the script. Tests: `python3 tests/test.py` (needs Playwright and openpyxl).

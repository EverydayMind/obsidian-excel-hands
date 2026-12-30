# Excel Hands

Open Excel workbooks (`.xlsx`) in an Obsidian tab, edit cells, and save back to the same file. Only the cells you changed are written, and the previous file is kept as a backup. You can also hand a selected range to Markdown, JSON or an AI agent.

[한국어 설명](README.ko.md)

![A workbook open in Excel Hands: sheet tabs, merged title, fills and column widths](images/grid-en.png)

**Contents:** [What you can do](#what-you-can-do) · [Saving is careful](#saving-is-careful) · [Hand a range to an AI](#hand-a-range-to-an-ai) · [Better with Verbex](#better-with-verbex) · [Settings](#settings) · [Limits](#limits) · [Large files](#large-files) · [With other .xlsx plugins](#with-other-xlsx-plugins) · [Privacy](#privacy) · [Installation](#installation)

## What you can do

- **Open** an `.xlsx` file from the file explorer. Each sheet has a tab.
- **See the layout of the file.** Column widths, merged cells, hidden rows and columns, number and date formats, bold, italic, underline, strikethrough, font colour, solid fills, and horizontal and vertical alignment.
- **Select** with a click, drag, Shift+click, the arrow keys or Ctrl+A. The status bar shows the range and the number of cells.
- **Edit** by typing, double-clicking or pressing F2. A value that starts with `=` is a formula. Enter moves down, Tab moves right, Esc cancels. Delete clears the selection. Ctrl+Z and Ctrl+Y undo and redo.
- **Copy and paste** with Ctrl+C and Ctrl+V. Ranges travel as tab-separated text, so they paste into Excel and other spreadsheets.
- **Save** with Ctrl+S or the Save button.
- **Find cells** from the `.xlsx` file menu, spreadsheet toolbar or pane menu. The right sidebar groups matches by sheet. Click a match to go to its cell.
- **Aggregate selection** from the spreadsheet toolbar or pane menu. Pick grouping and value columns, a calculation, sort order and optional conditions. Copy either result as a Markdown table or insert it into the last note you opened in editing mode.

## Saving is careful

- **Only changed cells are written.** Formatting, charts, images, pivot tables and every part of the file you did not touch stay byte for byte as they were.
- **A backup before every save.** The previous file goes to a backups folder (see [Privacy](#privacy)). The newest backups of each file are kept, 10 by default.
- **External changes are not overwritten.** If the file changed on disk since you opened it (for example, Excel or a sync tool saved it), Excel Hands refuses to save and tells you.
- **The result is checked.** After writing, the file is read back and compared with what was intended.
- **You can keep typing.** What you type while a save is running stays unsaved and goes into the file with the next save.
- **New cells take the row or column format**, as in Excel. Cells hidden under a merged area are never written.
- Formulas you type are saved without a result. Excel calculates them when it opens the file, and may ask whether to save when you close it.

## Hand a range to an AI

Select a range, open the **Send to AI** panel above the grid, and press **Copy selection**. You get a Markdown table or JSON on the clipboard, headed with the file, sheet and range.

![The Send to AI panel with a Markdown preview of the selected range](images/preview-en.png)

- **Displayed values, raw values or formulas.** Raw values keep date serials and percentages as numbers, for calculation.
- **First row as column names**, a **column filter** (for example `B,D,F`) and optional **summary statistics** (count, sum, min and max per column).
- **Preview** shows what will be copied and an estimate of the tokens. Copying more than 2,000 cells asks first.

Nothing leaves Obsidian here. You paste the text wherever you like.

## Better with Verbex

Excel Hands works on its own. With [Verbex](https://github.com/EverydayMind/obsidian-verbex), an AI agent for Obsidian, you can ask about a workbook in plain words:

| You ask | Verbex uses |
| --- | --- |
| "Summarize the selected cells." | `get_selection` reads the range you selected when you sent the question. |
| "What is the total of Sheet1!B2:F20?" | `read_range` reads the cells, with per-column sums. |
| "Chart the totals by region." | `aggregate_range` groups and sums the cells in Excel Hands and returns labels and values ready for a chart. |
| "What were the North region's sales from July to September?" | `aggregate_range` with conditions (`where`) includes only the rows that match, such as a date range and a region. |
| "Which department is employee E-2417 in?" | `find_cells` finds the cells that hold a value, in every sheet or only where you say, and gives the row to read next. |
| "Which workbooks are open?" | `list_workbooks` lists open workbooks and the `.xlsx` files in your vault. |

- **The agent can only read.** It cannot change cells or save. Totals and shares are calculated by Excel Hands, not by the model, in decimal numbers and right to the last digit.
- The agent sees your unsaved edits, and each tool result says when it includes them.
- The agent does not need to know how large a table is: a read without a range returns the whole area that holds data. One read covers at most 5,000 cells; for more, the agent is told which range to start with. `aggregate_range` and `find_cells` work over larger ranges and send only the result.
- Total and subtotal rows of a table are left out of the calculation and named, so nothing is counted twice. A column of rates that is one column divided by another is aggregated as the ratio of their sums.
- A group whose label is merged over several rows is counted with all of its rows. When a number format shows a column in thousands or millions, the agent is told, and totals come in the stored numbers and in the unit on screen.
- Reads and totals also say where the sheet's data lies, whether the requested range covers all of it, and which other sheets the workbook has.
- After installing or updating Excel Hands, approve its tools in Verbex under **Settings › Tool management › Tool approval**. Verbex offers the tools to the model only after that.

## Settings

- **Open .xlsx files in this view.** On by default. Turn it off to let another plugin open `.xlsx` files. The file menu and the command **Open in spreadsheet view** still open them here. The change applies after a restart or after turning the plugin off and on.
- **Backups to keep.** How many backups to keep for each file, from 1 to 100.

## Limits

- **Unsaved edits are lost when Obsidian closes.** Closing a tab keeps them (you get a notice, and reopening the file continues), but quitting Obsidian or turning the plugin off discards them. There is no auto-save. Save before you quit.
- **Hidden rows and columns are included** when you copy a range or an agent reads one. Excel's copy leaves hidden cells out.
- **Formulas are not recalculated.** A formula cell shows the result stored in the file. After you edit a cell, formulas that depend on it keep their old result until Excel recalculates.
- **Not shown:** font family and size, borders, row heights, text wrapping, patterned or gradient fills, conditional formatting, images and charts.
- **Not supported:** inserting or deleting rows and columns, editing formats, adding, renaming or deleting sheets, `.xls` files, password-protected files.
- **Desktop only.** Excel Hands uses Node's zlib, which is not available on mobile.

## Large files

All sheets load when the file opens. Measured with synthetic files in Obsidian 1.16:

| File | Cells | Opening the tab | Longest pause | Memory |
| --- | --- | --- | --- | --- |
| 10 MB | about 1.4 million | 2.3 s | 1.5 s | about 200 MB |
| 30 MB | about 4.2 million | 9.8 s | 4.4 s | about 610 MB |

A closed tab's workbook stays in memory until Obsidian closes, so reopening it is instant.

## With other .xlsx plugins

If another plugin already opens `.xlsx` files, Excel Hands leaves that to it and does not take over. Open a file here from the file menu or with the command **Open in spreadsheet view**. The setting shows which view currently owns `.xlsx` files.

## Privacy

- Excel Hands does not use the network and has no telemetry.
- Backups are written to `<vault config folder>/plugins/excel-hands/backups/` (`.obsidian` unless you changed it), one folder per file path. If you rename a workbook, its older backups stay in the old folder.
- The clipboard is written only when you press a copy button or Ctrl+C.

## Installation

From Obsidian: **Settings › Community plugins › Browse**, search for "Excel Hands", install and enable it.

Manually: download `main.js`, `manifest.json` and `styles.css` from the [latest release](https://github.com/EverydayMind/obsidian-excel-hands/releases/latest) into `<vault>/.obsidian/plugins/excel-hands/`, then enable the plugin.

Requires Obsidian 1.7.2 or later on desktop.

## License

MIT. Includes JSZip and decimal.js; see [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md).

Excel Hands is not affiliated with or endorsed by Microsoft. Excel is a trademark of Microsoft Corporation.

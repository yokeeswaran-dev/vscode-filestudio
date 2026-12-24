# FileStudio – Excel, CSV, Word, PDF & PowerPoint Viewer for VS Code

**Open `.xlsx`, `.csv`, `.docx`, `.pdf`, `.pptx` and `.md` files right inside VS Code, and edit Excel, CSV and Markdown files.**
No Microsoft Office, no LibreOffice, no browser: click the file and work with it next to your code.

⚡ Fast · 🔒 Offline and private · 🎨 Follows your VS Code theme · ⌨️ Keyboard and screen-reader friendly

---

## 📂 Supported files

| | Format | File types | |
| --- | --- | --- | --- |
| 📊 | **Excel spreadsheets** | `.xlsx` | view and edit |
| 🧾 | **CSV and delimited text** | `.csv` `.tsv` `.psv` `.ssv` | view and edit |
| 📄 | **Word documents** | `.docx` | view |
| 📕 | **PDF documents** | `.pdf` | view |
| 📽️ | **PowerPoint presentations** | `.pptx` `.pptm` `.ppsx` `.ppsm` `.potx` `.potm` | view |
| 📝 | **Markdown** | `.md` `.markdown` | view and edit |

## 🆕 What's new in 0.2.1

**CSV, TSV, PSV and SSV files**
- **Edit in the grid:** type, F2 or double-click, Delete, and paste a block from Excel (one undo step).
- **Right-click** to insert or delete rows and columns, clear cells, or **sort** (row 1 stays on top as the header).
- **Find and Replace** with Ctrl+F / Ctrl+H.
- Only the cells you edit change in the file. Quotes, line endings and the other lines stay as they are.

**Excel (`.xlsx`)**
- **Big sheets open in seconds** and use little memory: only the rows you scroll to are read.
- **Edit big workbooks** of up to 25 MB unpacked (about 500,000 cells). Saving runs in the background, so VS Code
  keeps responding.
- The first edit of a big workbook no longer makes you wait.
- Your cell draft is kept, and the focus stays in the grid after a refused edit.
- Workbooks with XML comments can now be edited.
- Very large files (for example 190 MB unpacked) still open **read-only**.

**Markdown (`.md`)**
- The modes are now **Preview**, **Edit** and **Text edit**. **Text edit** switches the same tab to VS Code's text
  editor. It does not open a split view.
- A clear text caret in Edit mode. Preview and Edit look the same, so the text does not move when you switch.
- The Preview **adapts to the panel width**, like VS Code's own Markdown preview.
- **Diagram toolbar** on hover or focus: zoom in and out, pan, fit to screen, copy, save as SVG or PNG, and full
  screen. It does not move the text.
- Big documents load without a long freeze.

![FileStudio showing an Excel workbook](assets/screenshots/spreadsheet.png)

## ✨ Features

### 📊 Excel / XLSX viewer and editor
- Excel-like grid with the workbook's **fonts, colours, borders, number formats** and merged cells.
- **Sheet tabs**, frozen panes, hidden rows, columns and sheets, comments and links.
- **Formula bar** and status bar with **Sum, Average, Count, Min and Max**, as in Excel.
- Copy cells and paste them into Excel. Smooth scrolling, even with **100,000 rows**.
- **Edit cells:** type to start, F2 or double-click to edit in the cell, or edit in the formula bar. Enter, Tab and
  Esc work as in Excel, Delete clears, and you can paste a block from Excel or a text table.
- Numbers, dates, percentages, `TRUE` / `FALSE` and formulas (`=SUM(A1:A3)`) are understood.
- **Rows, columns and sorting:** insert and delete rows and columns (right-click, or the toolbar). Right-click a column
  to sort all rows by it (row 1 is the header and stays on top).
  Formulas, names, conditional formats, data validation, merged cells, links and notes move with the cells, as in Excel.
- **Formatting toolbar:** bold, italic, underline, font and fill colour, borders, alignment, wrap text, number formats,
  merge and unmerge. Right-click for **Clear formats** and **Clear all**. Drag a header border to change a row height or column width, or double-click it to fit the text.
- **Find and Replace:** values or formulas, one sheet or all sheets, Excel's wildcards (`*` `?` `~`) or a regular
  expression. **Column filter:** hides rows in your view only, never in the file.
- **Sheet tabs:** insert, rename, duplicate, delete, move (also by drag), colour, hide and unhide sheets. Formulas
  follow a renamed sheet.
- **Undo, Redo, Save and Revert** work as in any VS Code editor. One action is one undo step.
- **Safe saving:** only the edited cells change in the file. Charts, pivot tables, comments and other content stay
  as they are. The new file is checked before it is written. The first save keeps a copy as `<name>.xlsx.bak`.
- **Big sheets:** most big sheets are read row by row, so they open in seconds and use little memory. You can edit
  them while the workbook unpacks to at most **25 MB** (about 500,000 cells). Saving runs in the background, so VS Code
  does not stop responding; a long save shows its step in the status bar. Bigger files stay read-only (see
  **Known limitations**).

### 🧾 CSV / TSV viewer and editor
- Comma, semicolon, tab, pipe or space: the **delimiter is detected automatically** (Excel's `sep=` line too).
- Stays in sync while you edit the file as text. **FileStudio: Change Delimiter** picks another one.
- **Edit in the grid:** type, F2 or double-click, Delete, paste a block (one undo step), and **right-click** a cell, row
  or column header to insert or delete rows and columns, clear, or sort (row 1 is the header and stays on top).
  **Find and Replace** with Ctrl+F / Ctrl+H.
- **Only what you edit changes in the file:** other lines, quotes, line endings and the BOM stay as they are. What you
  type is saved as text (`=1+1` stays text). Files over 50 MB, files with a wrong encoding and files that VS Code would
  save differently stay in the text editor (a file with mixed line endings asks first: **Edit anyway**). Columns of a
  file split on spaces cannot be inserted or deleted. Turn editing off with **FileStudio > Csv > Editing**.

### 📄 Word / DOCX viewer
- Clean reading view with headings, lists, **tables, images** and links.

### 📕 PDF viewer
- **Zoom**, fit width or page, page navigation, **outline** (bookmarks) and **Find** (Ctrl+F, F3).
- Selectable, copyable text and clickable links.

### 📽️ PowerPoint / PPTX viewer
- **Slides** with text, shapes, pictures, **tables and charts**.
- Slide thumbnails, **speaker notes** and hidden slides.

### 📝 Markdown preview and editor
- GitHub-style preview with **math (KaTeX)**, **Mermaid diagrams**, code highlighting and clickable task lists.
- Each diagram has a small toolbar on hover or focus: **zoom**, **pan**, **fit to screen**, **copy**, **save as SVG or
  PNG**, **open in a new tab** and **full screen**. It does not move the text. The Preview looks the same as the **Edit** mode.
- Drag the **bottom edge of a diagram** to change its height, or Tab to the edge and press the up and down arrow keys. The
  height is not saved in the file. A diagram in its own tab does not follow later edits: click the button again to update it.
- Right-click an **image** (or Tab to it and press Enter) to **copy it as a picture**, **open** the image file, or show it in
  **full screen** with zoom (+, -, Ctrl+wheel), pan (drag or arrow keys) and fit (0). Esc closes it.
- Point at a **code block** to see its buttons: **Copy**, and **Wrap long lines** when a line does not fit. They stay in reach
  while you read a long block. Wrapping changes only the view, never the file or the copied text.
- Toolbar: **Preview**, **Edit** (edit the formatted document directly) and **Text edit** (switch this tab to VS Code's
  plain text editor at the same place). To come back in the same mode and at the same place, press **Ctrl+Shift+V**
  (**Cmd+Shift+V** on macOS) or click **Back to Preview** / **Back to Edit** in the status bar.
- In the Preview: **find** with Ctrl+F (Enter / Shift+Enter: next / previous match), and **zoom** with Ctrl+= / Ctrl+- /
  Ctrl+0, Ctrl+wheel or the buttons in the toolbar. Ctrl+wheel over a diagram zooms the diagram.
- A link to another Markdown file opens in the FileStudio Preview, at the linked heading. To open it in the text editor,
  set VS Code's `markdown.preview.openMarkdownLinks` to `inEditor`.
- The Preview follows VS Code's settings `markdown.preview.breaks`, `linkify`, `typographer`, `lineHeight`, `fontSize` and
  `fontFamily`. The Edit mode uses the same font size and family.
- Edit writes back only the parts you change. Line endings, spaces and everything you did not touch stay as
  they were.
- Edit mode shows a clear text caret in the theme's cursor colour. The Preview scales with the panel: wide tables and
  code scroll inside their block, and images get smaller.
- In Edit mode, **Tab** stays in the editor. Press **Esc** (or **Shift+Tab**) to move focus out of it.
- A **table of contents** panel: click a heading to jump to it. The panel follows the place you read and marks its heading.
- After a jump (a link, a footnote or a contents entry), the **Back** button or **Alt+Left** (**Option+Left** on macOS) goes
  back to where you were. **Alt+Right** goes forward again. With no place to go back to, the keys work as usual in VS Code.
- Point at a link to see the **address** it opens, or at a footnote number to see its text. A link to a heading that does not
  exist says so in the toolbar, or at the bottom of a narrow panel.
- An image that cannot be loaded shows a box with its **file path** as written in the document.
- The **header row of a long table** stays at the top of the Preview while you scroll through the table.

### 🔀 Works with Git
- **Open Changes** shows the old and the new version of a workbook, document, PDF or presentation side by side.

<p align="center">
  <img src="assets/screenshots/pdf.png" width="49%" alt="PDF viewer in VS Code">
  <img src="assets/screenshots/pptx.png" width="49%" alt="PowerPoint viewer in VS Code">
</p>

## 🚀 Getting started

1. Install **FileStudio** from the Extensions view (search for *FileStudio*, *Excel viewer* or *PDF viewer*).
2. **Click any supported file.** It opens in FileStudio.
3. Markdown opens as text by default: right-click it → **Open with FileStudio**. The **Reopen as Text** button in
   the editor title bar shows the raw text of a CSV or Markdown file.

Requires VS Code 1.123 or later. If you used the earlier **File Viewer** extension (`Yokeeswaran.file-viewer`),
uninstall it, so that it does not open the files instead of FileStudio.

## ✏️ Editing

### Settings

| Setting | Default | What it does |
| --- | --- | --- |
| **FileStudio > Editing: Enabled** (`fileStudio.editing.enabled`) | on | Turn off to make every FileStudio view read-only. |
| **FileStudio > Xlsx: Editing** (`fileStudio.xlsx.editing`) | on | Editing of `.xlsx` workbooks. |
| **FileStudio > Csv: Editing** (`fileStudio.csv.editing`) | on | Editing of `.csv`, `.tsv`, `.psv` and `.ssv` files in the grid. |
| **FileStudio > Markdown: Editing** (`fileStudio.markdown.editing`) | on | Edit mode and task checkboxes in Markdown. |
| **FileStudio > Markdown: Default Mode** (`fileStudio.markdown.defaultMode`) | Preview | The mode a Markdown file opens in: `preview` or `edit`. Old values still work: `wysiwyg` = edit, `split` = preview. FileStudio shows an **Update setting** button once; the setting changes only when you click it. |
| **FileStudio > Markdown: Double Click To Text Edit** (`fileStudio.markdown.doubleClickToTextEdit`) | off | Double-click in the Preview to open **Text edit** at that line. |
| **FileStudio > Xlsx: Backup On Save** (`fileStudio.xlsx.backupOnSave`) | on | Copy the file to `<name>.xlsx.bak` before the first save. An existing `.bak` is never replaced. |

### When a workbook is read-only

A workbook opens read-only (you can view, scroll and copy) when:
- editing is turned off in the settings,
- VS Code treats the file as read-only: for example a Git version in **Open Changes**, or a file matched by the
  **Files: Readonly Include** setting,
- the workbook is too large: its sheets, strings and styles unpack to more than **25 MB** (pictures do not count),
  or it has a sheet with more than about **100,000 cells** that FileStudio cannot load row by row (for example a sheet
  with comments, tables or hyperlinks). A banner says so.
- FileStudio cannot save the file safely, for example a Strict Open XML or ZIP64 file, or a damaged file. A banner
  gives the reason.

A workbook with content FileStudio cannot update (for example charts, pivot tables or external links) asks
**Edit anyway** first. That content is kept as it is.

Some cells are never changed, and FileStudio says why: the header or totals row of a table, array formulas, some
shared formulas, merged blocks that a paste does not fit, and cells on a protected sheet.

A Markdown file that cannot be edited without risk opens read-only, with a short reason.

## ❓ FAQ

**How do I open an Excel (`.xlsx`) file in VS Code?**
Install FileStudio and click the file. The workbook opens in a spreadsheet grid.

**Can I view PDF, Word (`.docx`) and PowerPoint (`.pptx`) files in VS Code?**
Yes, all three open in FileStudio, without Microsoft Office.

**Does it open the old `.doc`, `.xls` or `.ppt` formats?**
Not yet. Save them as `.docx`, `.xlsx` or `.pptx` first.

**Can I edit the files?**
Yes: cells, rows, columns, sorting, cell formatting and sheets in `.xlsx` workbooks (cells from 0.2.0, the rest
from 0.2.2), delimited text files `.csv` `.tsv` `.psv` `.ssv` (from 0.2.1), and
Markdown files (Edit mode and task checkboxes; Text edit uses VS Code's own text editor). Word, PDF and PowerPoint
files are view-only in FileStudio.

**Will saving change parts of my workbook that I did not edit?**
No. FileStudio changes only the cells you edited. The new file is checked before it is written, and it is never left
half-written. The first save keeps a copy of the original as `<name>.xlsx.bak`.

**Why are my formulas not calculated?**
FileStudio does not calculate formulas. A formula you type shows no result, and formulas that use an edited cell can
show their old result. Excel calculates the whole workbook the next time you open the file.

**How do I turn editing off?**
Turn off **FileStudio > Editing: Enabled** in the settings, or the setting for one format (see **Editing** above).

**Is my file uploaded anywhere?**
No. Everything runs on your computer: no telemetry, no uploads. Links open only when you click them.

## ⚠️ Known limitations

- Big sheets open fast: FileStudio reads only the rows you look at. You can edit them while the sheets, strings and
  styles of the file unpack to at most **25 MB** (about 500,000 cells). A bigger file (for example 100,000 rows x 50
  columns, about 190 MB unpacked) opens in a few seconds but **stays read-only**: you can view, scroll and copy, but
  not edit. The 25 MB limit is the same as in 0.2.0.
- On a big sheet that is read row by row, one paste into cells more than 10,000 rows apart is refused ("Change fewer
  rows at a time"). Paste into each place separately.
- FileStudio does not calculate formulas (see the FAQ).
- In `.xlsx`, a change that FileStudio cannot make exactly as Excel does is **refused** with a message, and nothing
  changes. This keeps your file correct. The main cases:
  - Insert or delete rows or columns that would break a formula (`#REF!`), push data off the end of the sheet, cut an
    array formula, cross a table, or delete a column that has a filter.
  - A conditional format or data validation rule that compares each row with another row, or that covers whole
    columns (for example `C:C`), when rows are inserted or deleted inside it.
  - Sheets with page breaks, scenarios, custom views, form controls, embedded objects, a saved sort or threaded
    comments, and workbooks with charts, pivot tables, slicers or other content FileStudio does not show: rows,
    columns and sorting are refused there. Protected sheets and workbooks are not changed.
  - Sort: only text of plain letters, digits and spaces is sorted (other text needs Excel's collation); a formula
    without a saved result cannot be a sort key; merged cells in the range are refused, and so are rows with their own
    format (a format of the whole row) that would change places. Hidden rows stay in place.
  - Inserting rows or columns when the last row or column of the sheet has a formatted cell.
  - Deleting a sheet that formulas or names use, or deleting or moving a sheet inside a 3D reference (`Jan:Dec!A1`).
  - A workbook with a very large sheet (more than about 3 MB of sheet data): no insert, delete or sort of rows and
    columns, and no rename, delete or duplicate of a sheet, on any sheet of it. Editing cells, formatting, and adding,
    moving, hiding and colouring sheets work.
  - A workbook with threaded comments: no insert, delete or sort, and no rename, delete or duplicate, on any sheet.
  - Duplicating a sheet that has links, notes, pictures, tables, charts or printer settings.
- In `.xlsx`, some merges and clears are refused, with the reason:
  - **Merge cells** over a table, an array formula, a pivot table or a part of other merged cells, when a cell that is not
    the upper-left one has a note, a link, conditional formatting or data validation, or when only other cells than the
    upper-left one have a value. Whole rows and columns, and several ranges at once, are refused too.
  - **Clear formats** and **Clear all** on a part of merged cells, on cells with conditional formatting, on the whole header
    row of a filter, and on whole rows or columns that have a format. **Clear all** also on cells with notes, links or data validation, and on pivot tables.
- In `.xlsx`, the column filter is cleared after rows, columns or sheets change, and after Replace All. The filter and
  Replace All are not available for very large sheets, and Find stops there after 10 seconds with a message.
- Replace All in `.xlsx` is refused if the searched sheets contain dates or times, or if a match has mixed formatting.
- New rows and columns are inserted without formatting (Excel copies the format of the row above or column to the left).
- Cut (Ctrl+X) is not available in the grid: use Copy and then Delete.
- If you close a tab while a cell is still open for typing, VS Code asks first (the tab shows as unsaved once you type). Choose **Save** to save the text too, **Cancel** to go back to the cell, or **Don't Save** to drop it. The tab stays unsaved after you press Esc on typed text (or undo back to the start), until the next save (nothing is written for it). If you move the focus out of the editor and then it is refused (for example an invalid formula), the refused text is not opened again.
- Very large Markdown files are slow to open in Edit mode (a Loading message with a percentage is shown while the
  editor is built). Edit mode is turned off above 200,000 characters, 3,000 blocks, or a weight of 10,000 points (a
  paragraph counts 1, a table row about 1.5, a list line 1): use Text edit for those. Above about 1,500 points the editor
  uses the browser's own text caret and shows no drop line when you drag a block, to keep typing fast.
- In Markdown Edit mode, a file whose line breaks are only carriage returns (old Mac-style files) cannot be edited:
  the change is refused ("could not read this change") and nothing is written. Use Text edit.
- In Markdown Edit mode, raw HTML, front matter and some special blocks are shown as protected blocks. You edit
  them as plain Markdown text.
- In the Markdown Preview, the header row does not stay in view in an HTML table with a caption or joined cells, or when
  the header is higher than 40 % of the panel.
- Charts and pivot tables in `.xlsx`, and video and animations in `.pptx`, are not shown yet.
- `.docx` shows the content, not the exact Word page layout.

See the [issues](https://github.com/yokeeswaran-dev/vscode-filestudio/issues) for more, or to report a bug.

## 🗺️ Roadmap

**0.1.x** viewer fixes · **0.2.0** editing · **1.0.0** stable

- **0.2.0:** edit cells in spreadsheets (`.xlsx`) and edit Markdown. CSV, Word, PDF and PowerPoint files stay
  view-only.
- **0.2.1:** edit CSV, TSV, PSV and SSV files in the grid (cells, rows, columns, sort, Find and Replace); faster big
  `.xlsx` sheets; Markdown modes Preview, Edit and Text edit, and a diagram toolbar.
- **Under consideration (planned, no date):**
  - **0.2.2:** insert and delete rows and columns, sort, change cell formatting, and insert, rename, duplicate, delete,
    move, colour and hide sheets in `.xlsx` (in progress).
  - **0.2.3:** formulas in `.xlsx` are calculated after an edit; more conditional formats and data-validation
    drop-down lists.
- **Next (planned):** fill PDF forms and add notes to PDF pages; change text and table cells in Word files and add
  comments; change slide text and speaker notes in PowerPoint files, hide slides and change their order.
- **Later:** rotate, delete and reorder PDF pages; track changes in Word files; delete and copy slides.
- **Not planned:** layout and design editing (fonts, images, page setup). Use Word, PowerPoint or a PDF editor for that.
- **Safety first:** FileStudio changes only the parts of a file that you edit, checks the new file before it saves,
  and keeps a backup. Encrypted, digitally signed or damaged files, and PDF forms with scripts, stay view-only.

## 🤝 Contributing & license

Contributions are welcome: see [CONTRIBUTING.md](CONTRIBUTING.md).
Released under the [MIT License](LICENSE). Third-party licences: [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md).

Microsoft, Excel, Word and PowerPoint are trademarks of Microsoft Corporation. FileStudio is an independent
open-source project and is not affiliated with Microsoft.
# FileStudio – Excel, CSV, Word, PDF & PowerPoint Viewer for VS Code

**Open and edit `.xlsx`, `.csv`, `.docx`, `.pptx` and `.md` files right inside VS Code. In `.pdf` files, fill in forms, add comments and change the pages.**
No Microsoft Office, no LibreOffice, no browser: click the file and work with it next to your code.

⚡ Fast · 🔒 Offline and private · 🎨 Follows your VS Code theme · ⌨️ Keyboard and screen-reader friendly

![An Excel workbook in FileStudio: data bars, colours that follow the values, and an open drop-down list](assets/screenshots/spreadsheet.png)

**Edit Word, PowerPoint and PDF files**, without Microsoft Office. Light or dark, as your VS Code theme.

![A Word document in Edit, with the format bar, coloured and highlighted text, a list and a table](assets/screenshots/docx.png)

<p align="center">
  <img src="assets/screenshots/pptx.png" width="49%" alt="A PowerPoint slide in Edit: a selected shape with its handles, charts, thumbnails and speaker notes, in a dark theme">
  <img src="assets/screenshots/pdf.png" width="49%" alt="A PDF in Edit: a filled form, highlighted text, a note, a text box and a signature, in a dark theme">
</p>

**Markdown in three modes, in one tab:** read it, edit the formatted page, or edit the source.

![Markdown Preview with the table of contents](assets/screenshots/markdown.png)

<p align="center">
  <img src="assets/screenshots/markdown-edit.png" width="49%" alt="Markdown Edit: a section is moved, a frame shows what moves and a line shows where it will land">
  <img src="assets/screenshots/markdown-text.png" width="49%" alt="Markdown Text edit: the source with colours and line numbers, in a dark theme">
</p>

---

## 📂 Supported files

| | Format | File types | |
| --- | --- | --- | --- |
| 📊 | **Excel spreadsheets** | `.xlsx` | view and edit |
| 🧾 | **CSV and delimited text** | `.csv` `.tsv` `.psv` `.ssv` | view and edit |
| 📄 | **Word documents** | `.docx` | view and edit |
| 📕 | **PDF documents** | `.pdf` | view, fill in and comment |
| 📽️ | **PowerPoint presentations** | `.pptx` `.pptm` `.ppsx` `.ppsm` `.potx` `.potm` | view and edit (`.pptx` `.ppsx` `.potx`) |
| 📝 | **Markdown** | `.md` `.markdown` | view and edit |

## 🆕 What's new in 0.2.5

**All formats can be edited now.**
- **Word:** type on the page, change formats, lists, tables, pictures and links. Track your changes, answer comments, add
  footnotes, bookmarks, a table of contents and page numbers, set up the page, and paste with the format.
- **PowerPoint:** type on the slide, move, group and copy objects, crop pictures, add slides and **sections**, write comments and change
  the slide size. Start a **slide show**, insert tables and slides from another presentation, and change the numbers of simple charts.
- **PDF:** fill in forms, highlight, comment and sign. Merge, split and crop pages, make bookmarks and form fields, and save a page as
  a picture.
- **Excel:** formulas calculate after an edit. **Charts, sparklines and pictures** are shown, and you can add them. Cell notes, cut and
  paste, names for cells, sort by several columns, rules for cell values, and conditional formats that you can change.
- **CSV and Markdown:** filter, sort by several columns, cut and paste cells, save a table as Excel or JSON; save a document as one HTML
  file, find and replace in Edit, insert diagrams and formulas.
- **Safe:** only what you edit changes in the file. The new file is checked before it is written, and the first save keeps a copy
  of the original (`.bak`; not for CSV and Markdown, which are text files).

The [changelog](CHANGELOG.md) has all changes.

## ✨ Features

### 📊 Excel / XLSX viewer and editor
- Excel-like grid with the workbook's **fonts, colours, borders, number formats** and merged cells.
- **Sheet tabs**, frozen panes, hidden rows, columns and sheets, comments and links.
- **Formula bar** and status bar with **Sum, Average, Count, Min and Max**, as in Excel. Click a result to copy it.
- Copy cells and paste them into Excel. Smooth scrolling, even with **100,000 rows**.
- **Edit cells:** type to start, F2 or double-click to edit in the cell, or edit in the formula bar. Enter, Tab and
  Esc work as in Excel, Delete clears, and you can paste a block from Excel or a text table.
- Numbers, dates, percentages, `TRUE` / `FALSE` and formulas (`=SUM(A1:A3)`) are understood.
- **Formulas calculate:** after an edit, every formula that uses the changed cells shows its new result, on all
  sheets. About 340 of Excel's functions work. Undo and save include the results.
- **Rows, columns and sorting:** insert and delete rows and columns (right-click, or the toolbar). To sort all rows by a
  column, right-click it or use **Sort and filter** in the toolbar (row 1 is the header and stays on top). **Sort by several
  columns** (up to 8) is in the right-click menu. Formulas, names, conditional formats, data validation, merged cells, links and notes
  move with the cells, as in Excel.
- **Names:** the button beside the Name Box lists the named ranges of the workbook. Add, change and delete them, or jump to one. You
  can also type a name in the Name Box.
- **Charts and pictures** are shown on their sheet. Charts follow your edits. Insert a picture, or make a chart from the selected
  cells (column, bar, line, area, pie, doughnut, scatter); change its type, title, legend and data range; move, resize or delete it,
  or save it as a PNG picture.
- **Copy, cut and paste** charts and pictures, also to another sheet. Simple **shapes, lines and text boxes** are shown.
- **Sparklines** (small charts in a cell) are shown and follow your edits. Insert them as lines, columns or win/loss, or clear them.
  They move with their cells when you insert, delete or cut.
- **Clean up data:** remove duplicate rows, paste transposed (rows become columns), trim spaces, and change text to UPPER, lower or
  Title Case.
- **Conditional formats:** colours, colour scales, data bars and icon sets are shown and follow your edits, also rules with
  your own formula (`=$B2>$D$1`) and date rules (for example "yesterday"). Add, change and delete rules. Some kinds of rules are
  not shown yet (see **Known limitations**).
- **Drop-down lists:** click the arrow beside a cell with a list, or press Alt+Down, and choose a value.
- **Data validation:** set which values a cell accepts (a list, numbers, dates, times, a text length or your own formula), with a
  message. A wrong value is refused, or FileStudio asks first.
- **Cell notes:** add, change and delete them.
- **Cut and paste** (Ctrl+X, Ctrl+V) moves cells in a sheet. Formulas, notes, links and rules follow.
- **Fill:** drag the corner of the selection, or press Ctrl+D or Ctrl+R. Numbers and dates go on as a series, and formulas adjust.
- **AutoSum** (Alt+=), **paste values only** (Ctrl+Shift+V) and **links** in cells (Ctrl+K).
- **Freeze panes**, and hide or unhide rows and columns.

![The same workbook in a dark theme: the selected totals are formulas, and the status bar shows their sum](assets/screenshots/spreadsheet-dark.png)

- **Formatting toolbar:** font and size, bold, italic, underline, strikethrough, **format painter**, font and fill colour (40 colours, and those of the sheets you opened), borders
  (also **Outside borders**), alignment, wrap text, number formats, merge and unmerge. Right-click for **Clear formats** and
  **Clear all**. In a narrow panel, the tools that do not fit are in the **More tools** menu (`…`).
- **Row height and column width:** drag a header border, or double-click it to fit the text. You can also right-click a
  header and type the size.
- **Find and Replace** (Ctrl+F, Ctrl+H, or the button at the end of the formula bar): values or formulas, one
  sheet or all sheets, Excel's wildcards (`*` `?` `~`) or a regular expression.
- **Column filter** (**Sort and filter** in the toolbar, or Alt+Down): choose or search the values to show. It hides rows in
  your view only, never in the file.
- **White page:** in a dark theme, the sun button in the status bar shows the sheet on white, as in Excel. FileStudio
  remembers your choice.
- **Sheet tabs:** insert, rename, duplicate, delete, move (also by drag), colour, hide and unhide sheets. Formulas
  follow a renamed sheet. When there are too many tabs for the panel, the **All sheets** button lists them.
- **Undo, Redo, Save and Revert** work as in any VS Code editor. One action is one undo step.
- **Safe saving:** only the parts you change, and the formulas and rules that must follow them, change in the file.
  Charts, pivot tables, comments and other content stay as they are. The new file is checked before it is written. The first save keeps a copy as `<name>.xlsx.bak`.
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
- **Filter** the rows by the values of a column (Alt+Down). It changes only your view, never the file. **Sort** by up to eight columns.
- **Cut and paste** (Ctrl+X, Ctrl+V) moves cells, as one undo step.
- **Save a copy** as an Excel workbook, JSON or a Markdown table, and see the **facts of a column**: count, sum, smallest and largest value.
- **More tools in the right-click menu:** fill, duplicate and move rows and columns, remove duplicate rows (FileStudio says how many
  first), trim spaces, UPPER or lower case, split a column, join columns, number the rows, fill empty cells.
- **Only what you edit changes in the file:** other lines, quotes, line endings and the BOM stay as they are. What you
  type is saved as text (`=1+1` stays text). Files over 50 MB, files with a wrong encoding and files that VS Code would
  save differently stay in the text editor (a file with mixed line endings asks first: **Edit anyway**). Columns of a
  file split on spaces cannot be inserted or deleted. Turn editing off with **FileStudio > Csv > Editing**.

### 📄 Word / DOCX viewer and editor
The toolbar has two modes: **Preview** (clean reading view with headings, lists, **tables, images** and links) and **Edit**.

- **Text:** type, delete, copy, cut and paste, also with an input method (for example Tamil or Japanese) and emoji. **Paste keeps the
  format**, also from Word and web pages; Ctrl+Shift+V pastes only the text.
- **Text format:** bold, italic, underline, strikethrough, superscript, subscript, font colour, highlight, size, font,
  **format painter**, **change case** and **Clear format**.
- **Paragraphs:** styles (Normal, Title, Quote, headings and the styles of the file), alignment, indent and spacing.
- **Lists** with bullets or numbers. Tab and Shift+Tab change the level.
- **Insert:** tables, pictures, links, a page break, a horizontal line, a header or a footer. In a table you can add and delete
  rows and columns, **merge and split cells**, and set cell colours and borders. Click a picture to change its size, its description or the picture itself, or to move it with cut and paste.
- **Find and Replace** (Ctrl+F, Ctrl+H), with match case and whole word. It works in Edit: in the Preview, the keys open Edit first.
- **Number of words** in the toolbar. The **outline panel** lists the headings and jumps to them, in both modes.
- **Comments:** add, change, answer, resolve and delete them; the panel shows them all.
- **Track changes:** your own typing, deleting and formatting are marked as changes. Accept or reject one or all of them.
- **Footnotes and endnotes**, a **table of contents**, page numbers and today's date.
- **Bookmarks:** add, go to and delete them, and link to a bookmark or a heading in the same document.
- **Page setup:** paper size, portrait or landscape, and margins, for one section or the whole document.
- **Only what you edit changes in the file.** Everything else stays as it was, and the first save keeps a copy as `<name>.docx.bak`.

### 📕 PDF viewer, forms and comments
- **Zoom**, fit width or page, page navigation, **outline** (bookmarks) and **Find** (Ctrl+F, F3). In a narrow panel, zoom
  and fit are in the **More** menu (`…`).
- Selectable, copyable text and clickable links.
- **Edit** (the switch at the top left): fill in **forms** · **highlight**, underline or strike through text · add **text**,
  drawings, **shapes** and arrows, **stamps**, **links**, pictures, notes and your **signature** · change, move or delete them later, also after you closed the file.
- **Pages:** turn, move, copy, **crop** and delete pages, insert blank pages. **Merge** other PDFs and pictures into the file, or
  **split** it into several new files. Add **page numbers**, a **header and footer** or a text **watermark**, and take them away later.
- **Bookmarks:** add, rename, move and delete them in the Outline panel.
- **Comments panel:** search and filter all comments, jump to one, and answer it.
- **Make form fields:** text, check box, dropdown, and a place for a signature. **Flatten** comments and fields into the page.
- **Mark all matches** of Find in one step. Save a page as a **PNG picture** or the text as a **.txt** file. Change the title, author,
  subject and keywords.
- Undo and redo for all of it. Your changes are added at the end of the file; the old content is not written again.
- The printed text of a PDF cannot be changed (see **Known limitations**).

### 📽️ PowerPoint / PPTX viewer and editor
The toolbar has two modes: **Preview** and **Edit**.

- **Slides** with text, shapes, pictures, **tables and charts**.
- Slide thumbnails, **speaker notes** and hidden slides. In a narrow panel, zoom and speaker notes are in the **More**
  menu (`…`).
- **Edit text on the slide:** in titles, text boxes, shapes and table cells. The text keeps its look while you type. Change the
  font, size, colour, highlight, alignment, bullets, numbers, level and line spacing.
- **Slides:** add (with a layout of the file), duplicate, delete and hide slides. Drag a thumbnail to move a slide. Change the
  background colour. Click the notes to edit them.
- **Objects:** select, move, resize, turn, align, **group**, duplicate and delete. **Copy** them to another slide, or give them the
  same size. Lines show when an object is in line with others.
- **Insert** text boxes, shapes, lines and pictures. Change the fill, the line and the order. Replace or **crop** a picture, or write its
  alternative text.
- **Tables:** insert a table, add and delete rows and columns, **merge and split cells**, and colour them.
- **Slide show:** F5 from the start, Shift+F5 from this slide, with a laser pointer, a black screen, and a speaker view with notes and
  the next slide.
- **Links** on text and objects: to a web page, a mail address or a slide. Dashed lines, arrow heads, transparency, shadows and
  many more shapes.
- **Slides from another presentation**, with their own look or the look of this one.
- **Comments:** see, add, answer, change and delete the comments of a slide, also those of Microsoft 365.
- **Slide size:** 16:9, 4:3 or your own size. Everything on the slides is scaled to fit, or keeps its size.
- **Sections** are shown beside the slides. Add, rename, move and remove them, or delete one with its slides. **Save as picture** saves
  a slide as a PNG file.
- **Charts:** change the title, type and numbers of simple charts. The workbook inside the file changes with them.
- **Find and replace** (Ctrl+F) in all slides and notes. It works in Edit: in the Preview, the keys open Edit first.
- **Only what you edit changes in the file.** Everything else stays as it was, and the first save keeps a copy as `<name>.pptx.bak`.

### 📝 Markdown preview and editor

The toolbar has three modes: **Preview**, **Edit** and **Text edit**. The reading place, the cursor and undo go along when you switch.

**In all modes**
- **Table of contents:** click a heading to jump to it. The panel follows the place you read. With 10 or more headings you can
  search them, and collapse or expand all parts. Drag the border of the panel to change its width.
- **Find** (Ctrl+F) with **match case** and **whole word**. Marks beside the scroll bar show where the matches are: click one to go
  there.
- **Zoom** with the buttons, the keys or Ctrl+wheel. The **Reset** button goes back to 100%.
- The text is in a centred column that is easy to read. **Full width** gives it the whole panel (a narrow panel is always
  used in full, so the button is not there). FileStudio remembers your choice.
- The toolbar shows the **number of words** and the **reading time**, or the words in the selected text. **Back to top** shows after two
  screens.
- In a narrow panel, the tools that do not fit are in the **More** menu (`…`).

**Preview**
- GitHub-style page with **math (KaTeX)**, **Mermaid diagrams**, code highlighting, notes, footnotes and task lists you can click.

![Markdown Preview with a Mermaid diagram, a formula and a code block, in a dark theme](assets/screenshots/markdown-dark.png)

- **Diagrams** have a small toolbar when you point at them: zoom, pan, fit, copy, save as SVG or PNG, open in a new tab and full
  screen. Drag the bottom edge to change the height (or Tab to the edge and press the up and down arrow keys). The height is
  not saved in the file. A diagram in its own tab does not follow later edits: click the button again to update it.
- **Images:** right-click one (or Tab to it and press Enter) to copy it as a picture, open the file, or show it in full screen with
  zoom and pan. An image that cannot be loaded shows its file path.
- **Code blocks** have a **Copy** button, and **Wrap long lines** when a line does not fit. Wrapping changes only the view.
- **Links:** point at a link to see the address it opens, or at a footnote number to see its text. A link to another Markdown
  file opens in the FileStudio Preview, at the linked heading. To open it in the text editor, set VS Code's
  `markdown.preview.openMarkdownLinks` to `inEditor`. A link to a heading that does not exist says so.
- **Link to a heading:** point at a heading and click the link button to copy a link such as `guide.md#install`. Or press Ctrl+C on
  an entry of the table of contents.
- After a jump, the **Back** button or **Alt+Left** goes back to where you were.
- The **header row of a long table** stays at the top while you scroll through the table.
- The Preview follows VS Code's settings `markdown.preview.breaks`, `linkify`, `typographer`, `lineHeight`, `fontSize` and
  `fontFamily`. Edit uses the same font size and family.

**Edit**
- Edit the formatted page directly. It looks the same as the Preview.
- The **Insert** button, or **/** on an empty line, adds a heading, a list, a table, a code block and more. An empty file has a
  **Start writing** button in the Preview.
- **Move a part:** drag the handle beside a block. A frame shows what moves: a heading moves with its whole section, a list item
  with its sub-items. A line shows where it will land. Where it cannot go, there is no line and nothing changes.
- A click on the handle of a heading selects its whole section, so you can copy, cut or delete it.
- **Tools** menu: insert a **picture** from a file (or paste it), change **tables** (rows, columns, alignment, sort), and insert or
  update a **table of contents**. A new picture is saved beside your document. Cells copied in Excel become a table.
- The **Insert** menu also has notes (callouts), footnotes, formulas and eight **diagram** templates. A diagram is drawn while you type it.
- **Find and replace** (Ctrl+H), one match or all in one undo step.
- **Save as one HTML file** that works offline, with its local pictures and diagrams inside.
- **Check the links** of the document, and change the **front matter** in a small form.
- Only the parts you change are written back. Line endings, spaces and everything you did not touch stay as they were.
- **Tab** stays in the editor. Press **Esc** (or **Shift+Tab**) to move the focus out of it.

**Text edit**
- The Markdown source with colours, line numbers and wrapped lines.
- Enter goes on with a list, Tab and Shift+Tab move a list item in or out. **Esc** and then **Tab** leaves the text.
- **Find and Replace** (Ctrl+F, Ctrl+H), and more than one cursor (Alt+click).
- **Tools** menu: picture, table of contents, and **Tidy table**, which lines up the columns of the table at the cursor.
- **More** (`…`) > **Open in VS Code text editor** shows the file in VS Code's own editor in this tab. To come back in the same mode
  and at the same place, press **Ctrl+Shift+V** (**Cmd+Shift+V** on macOS) or click **Back to Preview** / **Back to Edit** /
  **Back to Text edit** in the status bar.

### 🔀 Works with Git
- **Open Changes** shows the old and the new version of a workbook, document, PDF or presentation side by side.

## 🚀 Getting started

1. Install **FileStudio** from the Extensions view (search for *FileStudio*, *Excel viewer* or *PDF viewer*).
2. **Click any supported file.** It opens in FileStudio.
3. Markdown opens as text by default: right-click it → **Open with FileStudio**. The **Reopen as Text** button in
   the editor title bar shows the raw text of a CSV or Markdown file.

Requires VS Code 1.123 or later.

If you used the earlier **File Viewer** extension (`Yokeeswaran.file-viewer`),
uninstall it, so that it does not open the files instead of FileStudio.

## ⌨️ Keyboard keys

On macOS, use Cmd in place of Ctrl, and Option in place of Alt.

**Excel and CSV**

| Key | What it does |
| --- | --- |
| Type, or F2 | Edit the cell (F2 keeps its text) |
| Enter / Tab / Esc | Finish and go down / finish and go right / cancel |
| Delete | Clear the cells |
| Ctrl+C, Ctrl+V | Copy, paste |
| Ctrl+B, Ctrl+I, Ctrl+U, Ctrl+5 | Bold, italic, underline, strikethrough (`.xlsx`) |
| Ctrl+D, Ctrl+R | Fill down, fill right |
| Ctrl+X | Cut; the next paste moves the cells |
| Ctrl+Shift+V, Alt+=, Ctrl+K | Paste values, AutoSum, link (`.xlsx`) |
| Ctrl+Alt+5 | Go to the charts and pictures (`.xlsx`): then Tab, arrow keys, Shift+arrow keys, Enter, Delete |
| Ctrl+F, Ctrl+H, F3 | Find, replace, next match |
| Alt+Down | Column filter |
| Ctrl+G | Go to a cell |
| Ctrl+Page Up / Page Down | Previous / next sheet |
| Shift+F10 | Menu of the cell |

**Markdown**

| Key | Mode | What it does |
| --- | --- | --- |
| Ctrl+F | all | Find. Enter or Down: next match, Shift+Enter or Up: previous match |
| Alt+C, Alt+W | all | In the find field: match case, whole word |
| Ctrl+= / Ctrl+- / Ctrl+0 | all | Zoom in / zoom out / 100% |
| Alt+Left, Alt+Right | Preview | Back and forward after a jump |
| Alt+Up, Alt+Down | Edit | Move the block, the section or the list item |
| / | Edit | Insert menu, on an empty line |
| Ctrl+H | Edit, Text edit | Replace |
| Ctrl+B, Ctrl+I | Edit, Text edit | Bold, italic |
| Ctrl+K | Text edit | Link |
| Alt+Up, Alt+Down | Text edit | Move the line |
| Ctrl+Shift+V | VS Code text editor | Back to FileStudio |

**Word, Edit**

| Key | What it does |
| --- | --- |
| Ctrl+B, Ctrl+I, Ctrl+U, Ctrl+Shift+X | Bold, italic, underline, strikethrough |
| Ctrl+Space | Clear the format of the selected text |
| Ctrl+V, Ctrl+Shift+V | Paste with the format, paste only the text |
| Ctrl+., Ctrl+, | Superscript, subscript |
| Ctrl+Alt+C, Ctrl+Alt+V | Copy a format, paste it |
| Shift+F3 | Change case |
| Ctrl+Alt+M | New comment |
| Ctrl+Alt+1 to 6, Ctrl+Alt+0 | Heading 1 to 6, normal text |
| Ctrl+L, Ctrl+E, Ctrl+R, Ctrl+J | Align left, centre, right, justify |
| Ctrl+Shift+7, Ctrl+Shift+8 | List with numbers, list with bullets |
| Tab, Shift+Tab | Next / previous table cell, or list level in / out |
| Shift+Enter, Ctrl+Enter | New line in the paragraph, page break |
| Ctrl+K | Link. Ctrl+click opens a link |
| Ctrl+F, Ctrl+H | Find, replace (from the Preview: opens Edit) |
| Alt+F10, Esc | Go to the format bar, go to Preview / Edit |

**PDF and PowerPoint**

| Key | What it does |
| --- | --- |
| Ctrl+F, F3 | PDF: find, next match |
| Ctrl+= / Ctrl+- / Ctrl+0 | Zoom in / zoom out / normal size |
| Page Up / Page Down | PDF: one screen up / down. PowerPoint: previous / next slide |
| Home / End | Start / end |
| V, H, U, K, T, D, N, P, S | PDF, in Edit: select, highlight, underline, strike through, text, draw, note, picture, signature |
| R, E, L, A, M, W | PDF, in Edit: rectangle, ellipse, line, arrow, stamp, link |
| C, F | PDF, in Edit: crop, form field |
| F5, Shift+F5 | PowerPoint: slide show from the start, from this slide |
| Arrows, Ctrl+Arrows | PDF, in Edit: move the selected comment, change its size (with Shift: bigger steps) |
| Ctrl+B, Ctrl+I | PDF, in a text box: bold, italic |
| Enter, Delete | PDF, in Edit: open the text of the selected comment, delete it |
| Alt+Up, Alt+Down | PDF, in the Pages panel: move the selected pages |
| Esc | PDF, in Edit: end the tool, then the selection |

**PowerPoint, Edit**

| Key | What it does |
| --- | --- |
| Tab, Shift+Tab | Next / previous object. In a text: more / less indent. In a table: next / previous cell |
| Enter or F2 | Edit the text of the object (or just start to type) |
| Esc | Leave the text, then the object |
| Arrow keys (with Ctrl) | Move the object by 5 points (1 point) |
| Shift+arrow keys | Change the size |
| Alt+Left, Alt+Right | Turn by 15 degrees |
| Ctrl+D, Delete | Duplicate / delete the object, or the slide when the thumbnails have the focus |
| Ctrl+C, Ctrl+X, Ctrl+V | Copy, cut, paste objects, also on another slide |
| Ctrl+G, Ctrl+Shift+G | Group, ungroup |
| Ctrl+., Ctrl+, | Superscript, subscript |
| Ctrl+Shift+], Ctrl+Shift+[ | To the front / to the back |
| Ctrl+M | New slide |
| Ctrl+Alt+M | New comment |
| Ctrl+A | Select the whole text you edit, or all slides when the thumbnails have the focus |
| Alt+Up, Alt+Down | Move the slide (in the thumbnails) |
| Ctrl+B, Ctrl+I, Ctrl+U | Bold, italic, underline |
| Ctrl+L, Ctrl+E, Ctrl+R, Ctrl+J | Align left, centre, right, justify |
| Ctrl+Shift+>, Ctrl+Shift+< | Bigger / smaller text |
| Ctrl+F | Find and replace (from the Preview: opens Edit) |
| While you drag | Shift: straight or in proportion. Alt: no snap lines. Ctrl: a copy |

## ✏️ Editing

### Settings

| Setting | Default | What it does |
| --- | --- | --- |
| **FileStudio > Editing: Enabled** (`fileStudio.editing.enabled`) | on | Turn off to make every FileStudio view read-only. |
| **FileStudio > Xlsx: Editing** (`fileStudio.xlsx.editing`) | on | Editing of `.xlsx` workbooks. |
| **FileStudio > Csv: Editing** (`fileStudio.csv.editing`) | on | Editing of `.csv`, `.tsv`, `.psv` and `.ssv` files in the grid. |
| **FileStudio > Docx: Editing** (`fileStudio.docx.editing`) | on | Editing of `.docx` documents. |
| **FileStudio > Docx: Backup On Save** (`fileStudio.docx.backupOnSave`) | on | Copy the file to `<name>.docx.bak` before the first save. An existing `.bak` is never replaced. |
| **FileStudio > Pptx: Editing** (`fileStudio.pptx.editing`) | on | Editing of `.pptx` presentations. |
| **FileStudio > Pptx: Backup On Save** (`fileStudio.pptx.backupOnSave`) | on | Copy the file to `<name>.pptx.bak` before the first save. An existing `.bak` is never replaced. |
| **FileStudio > Markdown: Editing** (`fileStudio.markdown.editing`) | on | Edit, Text edit and task checkboxes in Markdown. When it is off, the **Text edit** button opens VS Code's own text editor. |
| **FileStudio > Markdown: Default Mode** (`fileStudio.markdown.defaultMode`) | Preview | The mode a Markdown file opens in: `preview` or `edit`. Old values still work: `wysiwyg` = edit, `split` = preview. FileStudio shows an **Update setting** button once; the setting changes only when you click it. |
| **FileStudio > Markdown: Double Click To Text Edit** (`fileStudio.markdown.doubleClickToTextEdit`) | off | Double-click in the Preview to open **Text edit** at that line. |
| **FileStudio > Pdf: Editing** (`fileStudio.pdf.editing`) | on | The **Edit** side of the switch in PDF files. |
| **FileStudio > Pdf: Backup On Save** (`fileStudio.pdf.backupOnSave`) | on | Copy the file to `<name>.pdf.bak` before the first save. An existing `.bak` is never replaced. |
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

A Word file can be viewed but not edited when it has a password, a digital signature, macros or edit protection, when it is a
Strict Open XML or ZIP64 file, when its text is not stored as UTF-8, or when it is very large, damaged or empty (0 bytes).
FileStudio gives the reason.

A Markdown file that cannot be edited without risk opens read-only, with a short reason.

## ❓ FAQ

**How do I open an Excel (`.xlsx`) file in VS Code?**
Install FileStudio and click the file. The workbook opens in a spreadsheet grid.

**Can I view PDF, Word (`.docx`) and PowerPoint (`.pptx`) files in VS Code?**
Yes, all three open in FileStudio, without Microsoft Office.

**Does it open the old `.doc`, `.xls` or `.ppt` formats?**
Not yet. Save them as `.docx`, `.xlsx` or `.pptx` first.

**Can I edit the files?**
Yes: Excel (`.xlsx`), CSV (`.csv` `.tsv` `.psv` `.ssv`), Word (`.docx`), PowerPoint (`.pptx`) and Markdown files. In PDF files
you can fill in forms, add comments, text and pictures, and change the pages.

**Can I change the text of a PDF?**
No. A PDF keeps each letter at a fixed place, without paragraphs, so FileStudio does not change the printed text. You can
put your own text on the page, and strike through or highlight the old text.

**Is the signature a digital signature?**
No. It is a picture of your signature on the page. It does not prove who signed, and it does not protect the file.

**Will saving change parts of my workbook that I did not edit?**
No. FileStudio changes only what you edited. If you insert, delete or sort rows or columns, or rename a sheet, the
formulas, names and rules that use them are updated too, as in Excel. The new file is checked before it is written,
and it is never left half-written. The first save keeps a copy of the original as `<name>.xlsx.bak`.

**Why is a formula not calculated?**
Such a cell has a small grey triangle in its top left corner. Point at the cell: a tooltip gives the reason. FileStudio calculates a formula when a cell that it uses changes. It does not
guess: a formula that it cannot calculate, and the formulas that use it, keep the last result. A formula that never had a
result (for example a new one with a function it does not know) shows `#NAME?`. Both have the triangle, and Excel calculates the whole workbook the next time you open the file.
See **Known limitations** for the list.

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
- Formulas in `.xlsx` are calculated after an edit, with these limits. A cell that was not calculated is marked (a small
  grey triangle in its top left corner, and a tooltip), and Excel calculates it when it opens the file:
  - `SUBTOTAL` and `AGGREGATE` do not follow the column filter of FileStudio (it is only in your view).
  - Array formulas over several cells, spilled results, data tables and the formulas that use them keep their old result. Formulas
    with other workbooks keep it too.
  - Formulas with references to tables (`Table1[Price]`) are calculated, but you cannot type such a reference. Not
    calculated: columns whose name starts with `@`, and two references joined by `:` or a space.
  - `NOW`, `TODAY`, `RAND` and `RANDBETWEEN` get a new result only when their formula, or a cell it uses, changes, or when
    the whole workbook is calculated.
  - A circular reference is named in the status bar, and its cells keep their old values. FileStudio does not repeat the
    calculation as Excel can.
  - Text that a formula makes from numbers and dates (`TEXT`, `FIXED`) follows the English (US) rules, not the language and region of
    your computer.
  - Nothing is calculated in a workbook with more than 300,000 formulas, or one that uses Excel's "precision as displayed".
    When one calculation takes longer than 10 seconds, FileStudio stops it, tells you, and marks the formulas until you
    open the file again. If you save then, the file gets the old results of the marked formulas. Excel corrects them when it
    opens the file; a program that only reads the stored results does not.
  - `IFS`, `SWITCH`, `CONCAT`, `TEXTJOIN`, `MAXIFS`, `MINIFS`, `XLOOKUP`, `XMATCH` and `LET` follow Microsoft's documentation, but
    were not compared with real Excel.
  - The marks are not saved in the file: after you save, close and open it again, an old result has no mark until the next edit.
  - With 300,000 formulas, the first edit takes about 7 seconds, later ones about 3 seconds, and it needs about 700 MB of
    memory.
- In `.xlsx`, a **conditional format** that FileStudio cannot show exactly is **not drawn**. It stays in the file. A rule
  with a lower priority that sets the same part of the cell is then not drawn either. Not drawn:
  - Rules whose formula uses `NOW`, `TODAY`, `RAND`, `OFFSET`, `INDIRECT`,
    `SUBTOTAL`, `AGGREGATE` or a function that FileStudio does not know.
  - Rules whose formula takes too long. FileStudio stops it after about half a second, so that the sheet does not wait.
  - Rules that Excel saves in its newer format (2010 and later): most rules that name another sheet, text rules that
    compare with a cell, the icon sets with stars, triangles and boxes, and custom icon sets.
  - Colour scales, data bars and icon sets with a percentile that comes from a formula or a cell, and "above average" rules
    with a standard deviation when a value is exactly on the limit.
  - Duplicate and unique rules on texts that Excel can read as a number, a date or a pattern (for example `1-2` or `a*`),
    and "greater than" or "less than" rules on texts with special characters.
  - On a big sheet that is read row by row: colour scales, data bars, icon sets, and top, bottom, duplicate and unique
    rules, because they need all the values of the sheet; also "above average" rules, and formulas that read more than
    2,000 rows.
  - Rules that depend on a formula with a mark (its result is not known, or can be old).
  - Empty cells more than 100 columns to the right of the data. Other empty cells are painted as in Excel, also below the
    data.
- The colours of a colour scale can differ from Excel by 1 of 255 steps. Copied cells do not take the look of a
  conditional format with them.
- In `.xlsx`, **data validation** checks what you type or paste. Results of formulas, Fill, Replace All and cut are not checked, and
  neither are rules with `TODAY` or `NOW`, rules with a formula when you paste over 500 cells, and lists that FileStudio cannot
  read (a source such as `INDIRECT`, or more than 1,000 values). A paste with a wrong value is refused. The arrow of a list is
  there also when the file turns it off. Rules in Excel's newer format cannot be changed.
- In `.xlsx`, conditional format rules with a formula or with special Excel settings can only be deleted, and the order of the rules
  cannot be changed (a new rule goes first).
- In `.xlsx`, notes and rules cannot be changed on very large or protected sheets. Threaded comments of Excel 365 are read-only.
- In `.xlsx`, **charts** look close to Excel, but not the same. Other chart types (for example radar or 3D) show a card with a text.
  Excel updates the numbers stored inside a chart when it opens the file.
- In `.xlsx`, simple **shapes, lines and text boxes** are shown, but cannot be changed. Groups and free forms are kept, but not shown.
  In a workbook with shapes, rows and columns cannot be inserted, deleted or sorted, and sheets cannot be renamed, deleted or duplicated.
- In `.xlsx`, a copied **chart or picture** can be pasted only in the tab it was copied in. Only PNG, JPEG and GIF pictures can be copied,
  without their borders and effects. Charts of pivot tables cannot be copied.
- In `.xlsx`, **Remove duplicate rows** works on the selected rows or the whole sheet. Upper and lower case count as equal,
  numbers that are shown in another way (`1` and `100%`) count as different. It is refused,
  with the reason, for merged cells, tables, hidden rows, a note on a duplicate row, different borders, results that are not sure, and
  data beside the selection. **Paste transposed** pastes values, not formulas, and not cut cells. **Change text** leaves formulas and
  numbers as they are, and refuses text with mixed formatting.
- In `.xlsx`, a change that FileStudio cannot make exactly as Excel does is **refused** with a message, and nothing
  changes. This keeps your file correct. The main cases:
  - Insert or delete rows or columns that would break a formula (`#REF!`), push data off the end of the sheet, cut an
    array formula, cross a table, or delete a column that has a filter.
  - A conditional format or data validation rule that compares each row with another row, or that covers whole
    columns (for example `C:C`), when rows are inserted or deleted inside it.
  - A sheet with page breaks, scenarios, custom views or a saved sort: no insert, delete or sort of rows and columns, and
    no duplicate of that sheet.
  - A workbook with charts: insert, delete and sort of rows and columns work, and the charts follow. Refused are: deleting the whole data
    or the name of a series, deleting all rows or columns under a chart, deleting a sheet that a chart on another sheet uses,
    duplicating a sheet with a chart, and charts that FileStudio cannot read (for example new chart types, pivot charts, charts with
    filtered series and chart sheets).
  - A workbook with pivot tables, slicers, external links, form controls, embedded objects, threaded comments or
    other content that FileStudio cannot move: no insert, delete or sort of rows and columns, and no rename, delete or
    duplicate of a sheet, on **any** sheet of it.
  - A workbook with a very large sheet (more than about 3 MB of sheet data): the same changes are refused on **any** sheet
    of it. Editing cells, formatting, and adding, hiding and colouring sheets work. Moving a sheet works only if the very
    large sheet has no formulas.
  - Insert or delete rows or columns on a sheet with a picture that is fixed to one cell only, and delete rows or columns
    that have a note.
  - Protected sheets, and the sheet tabs of a workbook with a protected structure, are not changed.
  - Sort: only text of plain letters, digits and spaces is sorted (other text needs Excel's collation); a formula
    without a known result, or with a mark (FileStudio could not calculate it), cannot be a sort key. When the file asks
    for a new calculation (as after a save in FileStudio), sort by a formula column after your first edit. Merged
    cells in the range are refused, and so are rows with a different format of the whole row, or with different borders, that
    would change places (Excel leaves borders in place). Hidden rows stay in place.
  - Inserting or deleting several rows at once where the filter of the file hides some of them.
  - Inserting rows or columns when the last row or column of the sheet has a formatted cell.
  - Deleting a sheet that formulas or names use, or deleting or moving a sheet inside a 3D reference (`Jan:Dec!A1`).
  - Duplicating a sheet that has links, notes, pictures, tables, charts, printer settings or names of its own
    (such as a print area), a hidden sheet, or a sheet with formulas that name the sheet itself.
  - Font formats (bold, italic, underline, colour) and **Clear formats** on a cell that has text with mixed formatting.
- In `.xlsx`, some merges and clears are refused, with the reason:
  - **Merge cells** over a table, an array formula, a pivot table or a part of other merged cells, when a cell that is not
    the upper-left one has a note, a link, conditional formatting or data validation, or when only other cells than the
    upper-left one have a value. Whole rows and columns, and several ranges at once, are refused too.
  - **Clear formats** and **Clear all** on a part of merged cells, on cells with conditional formatting, on the whole header
    row of a filter, and on whole rows or columns that have a format. **Clear all** also on cells with notes, links or
    data validation, and on pivot tables.
- In `.xlsx`, the column filter is cleared after rows, columns or sheets change, and after Replace All. The filter and
  Replace All are not available for very large sheets, and Find stops there after 10 seconds with a message.
- Replace All in `.xlsx` is refused if the searched sheets contain dates or times or have more than 500,000 cells, or if a
  match has mixed formatting.
- In `.xlsx`, Fit to text works for one row or column at a time.
- **Fill** does not copy conditional formats, drop-down rules or links, and is refused for merged cells, array formulas, protected
  sheets and rows that a filter hides. In CSV files, dates with slashes, times and decimal commas are copied, not counted up.
- In `.xlsx`, a link cannot be set on a cell with a `HYPERLINK` formula or on a very large sheet, and only web and mail addresses and places in the
  workbook are allowed. The format painter works on one sheet and does not copy merged cells.
- New rows and columns are inserted without formatting (Excel copies the format of the row above or column to the left).
  Only a column between two columns with the same column format and width gets them too.
- When all columns of an `.xlsx` sheet have a format (for example after Ctrl+A and a colour), a format of a whole row is
  refused if the sheet has more than about 6 used rows, because each of the 16,384 columns needs a cell. Select only
  the cells you need, for example `A1:H1`.
- Cut (Ctrl+X) works in `.xlsx`, inside one sheet. It is refused, with the reason, in a workbook with charts, pivot tables or other
  content that FileStudio cannot move, for parts of tables, merged cells and array formulas, for rows that a filter hides, and on very
  large or protected sheets. Pictures stay where they are.
- In CSV files, Cut works on one range inside the same file; pasted in another file or program, it is a copy. Rows that a filter hides
  are refused.
- In `.xlsx`, **sparklines** are drawn in the first 10,000 rows that have them, and you can insert at most 2,000 at once. Their colours and
  axis cannot be changed. They follow their cells, and a sort leaves them in their place, as in Excel. A new row or column between
  sparklines gets no sparkline. Refused, with the reason: deleting a sheet that sparklines on another sheet use, pasting cut cells over
  all the numbers of a sparkline, a change that pushes a sparkline off the sheet, and changes with sparklines that FileStudio cannot read.
- In `.xlsx`, a **name** that a formula uses cannot be deleted. A name that a rule, drop-down list, chart, sparkline, table, link or array formula uses,
  or that is in a workbook with pivot tables or a very large sheet, cannot be renamed or deleted. A new name can have letters, digits,
  `_` and `.`. Hidden names are not listed, and at most 5,000 names are.
- In `.xlsx`, rows and columns cannot be inserted or deleted on a sheet that shares its charts and pictures with another sheet.
- In a workbook with a conditional format that points to a missing format, a new rule with a colour or font is refused.
- In CSV files, undo or a change of the rows or columns ends the filter. **Save a copy** writes all rows, also the filtered ones.
- In a saved HTML file, pictures from the web become links, and video and audio become text.
- If you close a tab while a cell is still open for typing, VS Code asks first (the tab shows as unsaved once you type).
  Choose **Save** to save the text too, **Cancel** to go back to the cell, or **Don't Save** to drop it.
- After you press Esc on typed text, or undo back to the start, the tab stays unsaved until the next save. That save
  writes nothing for it.
- If you leave a cell by a click outside the grid and its text is refused (for example an invalid formula), the refused
  text is not kept.
- Very large Markdown files are slow to open in Edit mode (a Loading message with a percentage is shown while the
  editor is built). Edit mode is turned off above 200,000 characters, 3,000 blocks, or a weight of 10,000 points (a
  paragraph counts 1, a table row about 1.5, a list line 1): use Text edit for those.
- In Markdown Edit mode, a file whose line breaks are only carriage returns (old Mac-style files) cannot be edited:
  the change is refused ("could not read this change") and nothing is written. Use Text edit.
- In Markdown Edit mode, raw HTML, front matter and some special blocks are shown as Markdown source. You edit them as plain text. So are a
  table with a row that has more cells than the header, a table without rows, and a note (`> [!TIP]`) that Edit would write in another
  way, for example with a line without `>`.
- In Markdown Edit mode, a longer cell does not make the other rows of a table straight again: use **Tidy this table**. A table inside a
  list, a quote or a note is written again as a whole when you edit it. A note can be inserted only outside lists and quotes.
- Text edit in the FileStudio tab works up to 2 million characters. A bigger file opens in VS Code's own text editor.
- In Markdown Edit mode, a code block of more than about 40 lines has one colour, so typing stays fast. The Preview shows
  all colours.
- In the Markdown Preview, the header row does not stay in view in an HTML table with a caption or joined cells, or when
  the header is higher than 40 % of the panel.
- **Check the links** in Markdown stops after 15 seconds and says how many links did not answer. Links to another drive are not
  checked.
- The page zoom of the Markdown Preview goes back to 100 % after **Open in VS Code text editor**. The line wrap of a code block is not
  kept after you close the tab.
- **White page** is for `.xlsx` files in dark themes. It is not there in light and high contrast themes or for text tables.
- **Outside borders** need selected cells, not whole rows or columns.
- In CSV files, **Remove duplicate rows** compares whole rows of the whole file, also row 1.
- In Markdown, undo takes away the link of a new picture, but the picture file stays in your folder.
- Pivot tables in `.xlsx`, and video and animations in `.pptx`, are not shown yet.
- The **slide show** fills the panel and uses VS Code's Zen Mode. It has no animations or transitions, and the speaker view is in the same
  window.
- In `.pptx` files, comments belong to the slide and have no marks on it. "Resolved" is only shown. A comment with a link, a name (@) or
  a task can be answered or deleted, but not changed. Duplicated and inserted slides have no comments.
- A new **slide size** uses one scale for everything and puts it in the middle, so free space can stay at the edges. Lines and effects
  keep their width, and guides keep their place.
- In `.pptx` files, you can change the numbers of column, bar, line, area, pie and doughnut charts that have their own simple workbook.
  For other charts FileStudio says why not. New charts cannot be inserted.
- In `.pptx` files, FileStudio keeps these parts but cannot change them: SmartArt, equations, fields (for example the
  date), video, sound, animations, and the layouts and masters. Copy and paste work inside one file,
  not for SmartArt and embedded objects. Titles, tables and animated objects cannot be grouped.
- In `.pptx` files, sections cannot be collapsed or dragged: move them with their menu. A slide saved as a picture looks as FileStudio
  draws it.
- In `.pptx` files, text that does not fit its box is not made smaller while you type, also in a box that is set to
  *Shrink text on overflow*. PowerPoint does it when you edit the text there.
- New pictures in `.pptx` files are saved as PNG, JPEG or GIF.
- The text on a slide can break its lines a little differently than in PowerPoint, because the fonts are drawn by VS Code.
- A presentation with a password, a digital signature or macros (`.pptm`, `.ppsm`, `.potm`) is view-only.
- `.docx` shows the content, not the exact Word page layout: there are no pages. In a narrow panel, a table with many columns can
  break long words. The Preview is a simple reading view: it does not show text colours, fonts, sizes, alignment, headers and
  footers. Edit shows them.
- In `.docx` files, FileStudio keeps these parts but cannot change them: text boxes, shapes, charts, equations, content controls,
  and fields other than page numbers, dates and the table of contents. Pictures cannot be cropped or moved
  freely on the page. Cell colours and borders show in Edit only.
- In `.docx` files, **page setup** is refused while **Track changes** is on. The page on the screen keeps its width: Word shows the new paper.
  The name of a bookmark begins with a letter and can have letters, numbers and `_`, at most 40. A new or deleted bookmark is not marked
  as a tracked change.
- FileStudio does not count the pages of a `.docx` file: new lines of a table of contents can have no page number until Word opens
  the file. A table of contents with special options must be updated in Word.
- In `.docx` files, a picture that you delete or replace is not shown any more, but its data can stay inside the file. Do not use
  this to remove a secret picture. Edit shows the colours, lines and bold text of a table style, but not
  its fonts, sizes and alignment. The Preview shows none of them.
- In `.docx` files, paste leaves out pictures and says so. From web pages it keeps headings, lists, tables, links and emphasis, but not
  fonts and sizes. While your changes are tracked, some actions are refused with the reason: merge or split cells, cell colours and
  borders, add or delete columns, the text of a note, and the table of contents.
- **PDF, Edit:**
  - The printed text and pictures of a PDF cannot be changed, only what lies on top: form fields, comments, text boxes,
    drawings and pictures. Marks need text that can be selected: a scanned page is one picture.
  - Files that are signed, protected with a password or damaged are view-only. In forms made with Adobe LiveCycle (XFA) you
    can add comments, but not fill in fields or change pages.
  - Scripts in a form (they check or calculate fields) are not run. Fill in calculated fields yourself.
  - A page that you delete is not shown any more, but its content stays inside the file. For a secret page, save the pages
    you want to keep as a new PDF.
  - "Save pages as a new PDF" and **Split** keep the bookmarks and page labels of the saved pages. The title of the
    document comes along. Names of fonts, layers, form sections and special colours from other pages can come along too, also in scripts
    of a saved page. If FileStudio cannot read how a page is drawn, everything that this page shares in one list with other pages
    (pictures, patterns, fonts, hidden text) comes along, although you do not see it.
  - A new note gets the login name of your computer as its author. You can change it in the note.
  - **Crop** only hides: the cut part stays in the file. **Flatten** hides nothing either, and the older version stays in the file.
    It is refused when a form has a field that shows only on the screen or only in print.
  - Only form fields made with FileStudio can be moved, changed or deleted; the fields of other programs can be filled in. The signature
    field is an empty place: FileStudio cannot sign.
  - Text in other scripts than Latin (for example Tamil) is kept as text for the next edit, but it lies on the page as a
    picture: you cannot select or find it there.
  - The signature is a picture, not a digital signature.
  - A stamp or watermark does not protect the file. Page numbers, also in a header or footer, do not change when you move pages
    later: add them again.

See the [issues](https://github.com/yokeeswaran-dev/vscode-filestudio/issues) for more, or to report a bug.

## 🗺️ Roadmap

**0.1.x** viewer fixes · **0.2.0** to **0.2.2** editing · **0.2.3** a new look · **0.2.4** Markdown · **0.2.5** all formats can be edited · **1.0.0** stable

- **0.2.0:** edit cells in spreadsheets (`.xlsx`) and edit Markdown.
- **0.2.1:** edit CSV, TSV, PSV and SSV files in the grid (cells, rows, columns, sort, Find and Replace); faster big
  `.xlsx` sheets; Markdown modes Preview, Edit and Text edit, and a diagram toolbar.
- **0.2.2:** rows, columns, sorting, cell formatting, sheets, and Find and Replace in `.xlsx`; an easy way back from
  Text edit, and Find, zoom and reading tools in the Markdown Preview.
- **0.2.3:** a new look for all formats, and small new tools in `.xlsx` and Markdown.
- **0.2.4:** Text edit in the same tab, moving blocks and sections, and Find and zoom in all Markdown modes.
- **0.2.5:** edit Word and PowerPoint files, forms, comments and pages in PDF files, and formulas that calculate, charts,
  pictures, conditional formats and data validation in `.xlsx`.
- **Not planned:** slide masters and animations, and the printed text of a PDF. Use Word, PowerPoint or a PDF editor
  for that.
- **Safety first:** FileStudio changes only the parts of a file that you edit, checks the new file before it saves,
  and keeps a backup. Encrypted, digitally signed or damaged files stay view-only.

## 🤝 Contributing & license

Contributions are welcome: see [CONTRIBUTING.md](CONTRIBUTING.md).
Released under the [MIT License](LICENSE). Third-party licences: [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md).

Microsoft, Excel, Word and PowerPoint are trademarks of Microsoft Corporation. FileStudio is an independent
open-source project and is not affiliated with Microsoft.
# Changelog

All notable changes to FileStudio are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project follows [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [0.2.5] - 2026-12-31

### Added

#### Spreadsheets (`.xlsx`)

- **Formulas calculate after an edit.** Type, paste, clear or replace values, merge, sort, insert or delete rows and
  columns, or change the sheets: every formula that uses the changed cells shows its new result, on all sheets. About 340
  of Excel's functions work; most were compared with real Excel (the README names the others). Undo and redo include the
  results, and a save writes them into the file.
- FileStudio does not guess. A formula that it cannot calculate keeps its last result (a new one shows `#NAME?`). The cell
  has a small grey triangle in its top left corner, and a **tooltip** gives the reason (screen readers read it too). Excel
  calculates these cells when it opens the file.
- The status bar shows **Calculating…** with a percentage when a calculation takes longer, and names the cell of a
  **circular reference**.
- A calculation that takes longer than 10 seconds stops, so that undo and save do not wait. The formulas are then marked,
  and the status bar says so until you open the file again.
- **Sort by a column with formulas** also after an edit: the new results give the order, as in Excel. If FileStudio could
  not calculate a formula of that column, the sort is refused with the reason. Undo and redo bring back the exact order and
  the results.
- **Conditional formats** are shown: rules for cell values, texts, blanks, errors, duplicate and unique values, top or
  bottom values, and values above or below the average, **rules with your own formula** (for example `=$B2>$D$1`), and also
  colour scales, data bars and icon sets. The cells are painted again after each edit, also when the rule reads other
  rows, other sheets or the result of a formula. Empty cells below and beside the data are painted too, when a rule
  matches them. Date rules (for example "yesterday") are shown too. You can **add, change and delete rules**. If FileStudio is not sure of the result of a rule,
  it does not draw it. See **Known limitations** in the README.
- **Drop-down lists:** a cell with a list (data validation) has an arrow button. Click it, or press Alt+Down, and choose
  a value. The list follows the cells it is read from, also after Replace All.
- **Data validation:** set which values a cell accepts, with a message. A wrong value is refused, or FileStudio asks first.
- **Charts are shown** on their sheet and follow your edits. **Make a chart** from the selected cells, and change its type, title,
  legend and data range. When you insert, delete or sort rows and columns, the charts and their data follow as in Excel. Save a chart
  as a PNG picture.
- **Copy, cut and paste charts and pictures**, also to another sheet. Simple **shapes, lines and text boxes** are shown.
- **Sparklines** are shown in their cells and follow your edits. Insert them (line, column, win/loss) or clear them. They move with
  their cells when you insert, delete or cut.
- **Names:** see, add, change, delete and jump to named ranges, from the button beside the Name Box.
- **Paste transposed**, **Remove duplicate rows**, and **Change text** (trim spaces, upper, lower or title case).
- Formulas with table references such as `Table1[Price]` are calculated.
- **Sort by several columns** at once (up to 8).
- **Pictures** are shown. Insert them, move and resize them, describe them for screen readers, or delete them.
- **Cell notes:** add, change and delete them.
- **Cut and paste** (Ctrl+X) moves cells in a sheet; formulas, notes, links and rules follow.
- **Fill:** drag the corner of the selection, or press Ctrl+D (down) or Ctrl+R (right). Numbers and dates go on as a series, and
  formulas adjust. It works in CSV files too.
- **Font and font size**, strikethrough (Ctrl+5) and a **format painter** that copies the look of cells to other cells.
- **Paste values only** (Ctrl+Shift+V) and **AutoSum** (the button or Alt+=).
- **Freeze and unfreeze panes**, and hide or unhide rows and columns.
- **Links:** add, change or remove the link of a cell (Ctrl+K).

#### CSV, TSV and other text tables

- Duplicate rows and columns, or move them, from the right-click menu.
- **Remove duplicate rows.** FileStudio tells you how many before it removes them.
- Trim spaces, or change the selected cells to UPPER CASE or lower case.
- Split a column at a separator, or join columns into one.
- **Filter** the rows by the values of a column. The file does not change.
- **Sort by up to eight columns** at once, each with its own order.
- **Save a copy** as an Excel workbook, JSON or a Markdown table.
- See the **facts of a column**, such as its count, sum, smallest and largest value.
- Number the rows, and fill empty cells.
- **Cut and paste** (Ctrl+X, Ctrl+V or the menu) moves cells, as one undo step.

#### Markdown (`.md`)

- **Tools** menu in Edit and Text edit. **Insert a picture** from a file or paste it: a new picture is saved beside your document
  and linked. Undo takes away the link, not the picture file.
- Edit: add, move, align and delete the rows and columns of a table from the menu.
- Insert a **table of contents** with links to your headings, and update it with one click.
- Text edit: **tidy the table** at the cursor, so that its columns line up.
- **Save as one HTML file** that works offline, with its local pictures and diagrams inside.
- Edit: **find and replace** (Ctrl+H), one match or all in one undo step.
- Edit: the Insert menu has callouts, footnotes, formulas and eight diagram templates. A diagram is drawn while you type it.
- **Check the links** of a document. The check stops after 15 seconds and says how many links did not answer.
- Preview, Edit and Text edit keep the reading place also inside a list, a quote, a long paragraph, code in a quote, and an HTML
  block or table.
- Edit: sort a table by a column, and paste cells from Excel as a table.
- Edit: change the **front matter** in a small form.

#### Word (`.docx`)

- **Edit Word files.** The toolbar has two modes, **Preview** and **Edit**. Undo, redo and save work as in every VS Code tab.
  Only what you edit changes in the file, the new file is checked before it is written, and the first save keeps a copy of
  the original as `<name>.docx.bak`.
- **Text:** type, delete, copy, cut and paste. **Paste keeps the format**, also from Word and web pages; Ctrl+Shift+V pastes only the
  text. Input methods (for example Tamil or Japanese) and emoji work.
- **Text format:** bold, italic, underline, strikethrough, font colour, highlight, size, font and **Clear format**.
- **Paragraphs:** styles, alignment, indent and spacing. **Lists** with bullets or numbers, and levels.
- **Find and Replace** with match case and whole word. **Replace all** is one undo step.
- **Tables:** insert a table, add and delete rows and columns. **Pictures:** insert, replace, delete, change the size and the
  description, copy, cut and paste in the same document.
- **Alignment keys** as in Word: Ctrl+L, Ctrl+E, Ctrl+R and Ctrl+J.
- **Ctrl+F in the Preview** opens Edit with the find bar.
- The Preview is a simple reading view: colours, sizes, alignment, headers and footers are shown in Edit. FileStudio says so when
  you go back to the Preview after a change.
- **Merge and split table cells** (all text is kept), cell colours and borders.
- **Superscript** (Ctrl+.), **subscript** (Ctrl+,), **format painter** (Ctrl+Alt+C, Ctrl+Alt+V) and **change case** (Shift+F3).
- **Links, page breaks, horizontal lines, headers and footers.** The toolbar shows the **number of words**.
- **Comments:** add (Ctrl+Alt+M), change, answer, resolve and delete them. They are shown in a panel.
- **Track changes:** your own typing, deleting and formatting are marked as changes. Accept or reject one or all of them.
- Add, change and delete **footnotes and endnotes**.
- Insert, update and delete a **table of contents**. Insert page numbers, the number of pages and today's date.
- **Outline panel:** lists the headings, jumps to them and follows your edits.
- Edit shows **table styles**: header row, bands, first and last column, colours, lines and bold text.
- **Bookmarks:** add, go to and delete a bookmark, and link to a bookmark or a heading in the same document.
- **Page setup:** change the paper size, the orientation and the margins of one section or of the whole document.
- Not possible yet: text in text boxes and content controls; crop or move a
  picture freely. FileStudio keeps these parts as they are. Files with a password, a digital signature, macros or edit
  protection stay view-only.
- New settings **FileStudio > Docx: Editing** (`fileStudio.docx.editing`) and **FileStudio > Docx: Backup On Save**
  (`fileStudio.docx.backupOnSave`), both on by default.

#### PDF (`.pdf`)

- **Edit:** a switch **Preview | Edit** at the top left, a bar with tools, and undo and redo for everything. FileStudio adds
  your changes at the end of the file; the old content is not written again. The first save keeps the original as
  `<name>.pdf.bak`.
- **Fill in forms:** text fields, check boxes, radio buttons, dropdowns and lists. Scripts in a form are not run; FileStudio
  tells you when a form has one, and which fields keep their old value because a script calculates them.
- **Mark text:** highlight, underline and strike through, with the mouse or on a match of Find.
- **Add** text boxes (font, size, colour, alignment, bold with Ctrl+B, italic with Ctrl+I), drawings, pictures, notes and a **signature** that you
  draw, type or take from a picture. The signature is a picture, not a digital signature.
- **Change, move, resize or delete** what you added, also after you closed the file, and most comments of other programs.
- **Shapes** (rectangle, ellipse, line, arrow) and **stamps** (Approved, Draft, Confidential, the date or your own text).
- **Links** to a web address, an e-mail address or a page of the PDF.
- **Page numbers and a text watermark** on all or some pages. You can change or remove them later.
- Add a **blank page** or **duplicate** pages.
- **Pages:** turn, move and delete pages, insert pages from another PDF, and save some pages as a new PDF. The content of a
  deleted page is not shown any more, but it stays inside the file; FileStudio says so before it deletes.
- **Bookmarks:** add, rename, move and delete them in the Outline panel.
- **Comments panel:** all comments in one list. Search, filter, jump to one, and answer it.
- **Merge** several PDFs and pictures into the open file, or **split** it into several new files. New files keep the bookmarks and page
  labels of their pages.
- A new note has your name on it; you can change the name in the note.
- **Crop** pages. What you cut off is hidden, not removed from the file.
- **Make form fields:** text, check box, dropdown and a place for a signature.
- Add a **header and a footer** with page number, date and file name.
- Save a page as a **PNG picture**, or the text as a **.txt** file.
- See and change the title, author, subject and keywords.
- **Highlight all matches** of Find in one step.
- **Flatten** comments and form fields, so that they become a part of the page.
- The printed text of a PDF cannot be changed. Signed, encrypted and damaged files stay view-only, with the reason. See
  **Known limitations** in the README.

#### PowerPoint (`.pptx`)

- **Edit PowerPoint files.** The toolbar has two modes, **Preview** and **Edit**. Undo, redo and save work as in every VS Code
  tab. Only what you edit changes in the file, the new file is checked before it is written, and the first save keeps a copy
  of the original as `<name>.pptx.bak`.
- **Text on the slide:** type in titles, text boxes, shapes and table cells. The text keeps its look while you type. Input
  methods (for example Tamil or Japanese) and emoji work.
- **Text format:** bold, italic, underline, strikethrough, colour, highlight, size, font, clear format, alignment, bullets,
  numbers, levels and line spacing. It works on the selected text or on whole objects.
- **Speaker notes:** click the notes and type, also on a slide that had none.
- **Slides:** add (with a layout of the file), duplicate, delete, hide and move them, by dragging the thumbnails or with the
  keyboard. Change the background colour.
- **Objects:** select, move, resize, turn, align, duplicate and delete them with the mouse or the keyboard. Lines show when an
  object is in line with others.
- **Insert** text boxes, shapes, lines, arrows and pictures. Change the fill, the line and the order. **Replace a picture** and
  keep its place, or write its alternative text.
- **Find and replace** in all slides, tables and notes. **Replace all** is one undo step. Ctrl+F in the Preview opens Edit with
  the find bar.
- **Copy or cut objects and paste them on another slide** of the same file, with their pictures.
- **Group and ungroup** (Ctrl+G, Ctrl+Shift+G), and move or resize one object inside a group.
- Make objects the **same size** as the first one you selected. Put text at the **top, middle or bottom** of a shape. Superscript
  and subscript.
- **Crop a picture** with the mouse or the keyboard, and show the whole picture again at any time.
- **Tables:** insert a table, add and delete rows and columns, merge and split cells (all text is kept), and colour cells.
- **Slide show** with F5 (Shift+F5 from this slide), with keys, a laser pointer, a black screen, and a speaker view with notes and the
  next slide.
- Add, change and remove **links** on text and objects, to a web page, a mail address or a slide.
- Dashed lines, arrow heads, transparency, shadows and many more shapes.
- Insert **slides from another presentation**, with their own look or the look of this one.
- Change the title, type and numbers of simple **charts**; the workbook inside the file changes with them.
- **Sections** are shown beside the slides. Add, rename, move and remove them, or delete one with its slides.
- **Save as picture** saves a slide as a PNG file, in Edit and in the Preview.
- **Comments:** see, add, answer, change and delete the comments of a slide (Ctrl+Alt+M), also those of Microsoft 365.
- **Slide size:** 16:9, 4:3 or your own size. Everything on the slides is scaled to fit, or keeps its size.
- Not possible yet: insert a chart, change SmartArt, equations, fields, animations, layouts
  and masters, and paste an object into another file. FileStudio keeps these parts as they are. Text
  that does not fit its box is not made smaller automatically: PowerPoint does it when you edit the text there. Files
  with a password, a digital signature or macros stay view-only.
- New settings **FileStudio > Pptx: Editing** (`fileStudio.pptx.editing`) and **FileStudio > Pptx: Backup On Save**
  (`fileStudio.pptx.backupOnSave`), both on by default.

### Changed

#### Spreadsheets (`.xlsx`)

- The toolbar and the colour menu use British words, as the other texts do: **Centre** and **Grey**.
- Large sheets written with name prefixes (for example by the Open XML SDK) open much faster.
- Saving is faster on Windows, because the checks of the file run at the same time. Sheets with thousands of empty note shapes are
  also saved faster.

#### Markdown (`.md`)

- Edit shows a table with extra spaces as a table, and writes only the line you change.
- Edit shows notes such as `> [!TIP]` as blocks that you can edit.

### Fixed

#### PowerPoint (`.pptx`)

- Text in placeholders had the wrong size, colour or font in some presentations.
- Space before and after a paragraph was about 80 times too big when the file gives it in percent.
- Superscript and subscript have the smaller size of PowerPoint.
- Presentations without a table style part open now.
- A chart is drawn again when you open the file again after VS Code kept an empty FileStudio program file.

#### Spreadsheets (`.xlsx`)

- Workbooks made by other programs, such as openpyxl and the Open XML SDK, open with their pictures, charts, tables and notes.
  Before, some of them did not open at all.
- Auto Save: letters that you typed while two saves were running could stay out of the file, although the tab looked saved. This
  was also possible in 0.2.4.
- Insert or delete rows or columns: a cell reference used as a limit of a colour scale, data bar or icon set (for example
  `$D$5`) now moves with its cell. Before, Excel used the wrong cell for the colours after a save.
- **Ctrl+V** in the grid did nothing in VS Code when no text was selected in the tab. It pastes now, also in CSV files.
- Links on empty cells are shown, and they no longer stop a sorted sheet from being saved.
- A formula in a cell with a link is shown and calculated.
- A file keeps its Windows permissions and its Hidden flag also when the Windows tools do not answer in time (all formats).
- Sorting a column with links puts dates, `TRUE` / `FALSE` and errors in the right order.
- A workbook whose conditional format points to a missing format opens now.

#### CSV, TSV and other text tables

- Values typed quickly below or beside the data are not lost any more.

#### Markdown (`.md`)

- Edit: a zoom in a short file no longer scrolls the page down to a cursor that you did not place there yourself.
- A very large file that starts in Edit or Text edit shows its first Preview sooner.
- A diagram is drawn again when you open the file again after VS Code kept an empty FileStudio program file.
- Numbered lists: a number of three digits is no longer cut off in a large file when the font has wide letters.
- Keys typed right after a click on **Edit** or **Text edit** go into the text. Before, they were lost.
- Edit: the **Insert** button used right after a click puts the new part at the place you clicked.
- Edit: several lines or cells pasted into one cell of a table no longer split the table.
- Edit: Ctrl+Z in the address field of a link takes back your typing there, and no longer a change of the document.

#### PDF (`.pdf`)

- Ctrl+Z and Ctrl+Y in the find field and the page field work on the letters you typed there.

## [0.2.4] - 2026-12-27

### Added

#### Markdown (`.md`)

- **Edit: you see what you move.** Point at the handle beside a block: a frame shows exactly what will move. A heading moves
  with its whole section, a list item with its sub-items.
- **Edit: a clear line shows where it will land.** Where it cannot go (inside itself, in a table, in a code block, above the
  front matter), there is no line, the pointer says "not allowed", and nothing changes. When a move would change the meaning
  of the file, the page says why it is refused. Escape stops the move.
- Edit: the page scrolls when you hold a part near its top or bottom edge. After the drop the part lights up for a moment,
  and one undo brings it back.
- Edit: **Find** (Ctrl+F) works here too, with the same bar and keys as in the Preview. When you close it, the match is
  selected in the text.
- Edit: **Alt+Up** and **Alt+Down** move the block, the section or the list item of the cursor.
- Edit: a click on the handle of a heading selects its whole section, so you can copy, cut or delete it.
- **Text edit is now part of the FileStudio tab**: Preview, Edit and Text edit are three modes of one panel. Before, Text edit
  closed the tab and opened VS Code's text editor. You see the Markdown source with colours, line numbers and wrapped lines.
- The line at the top and the caret stay at the same place when you switch between the three modes.
- Undo and redo go on over all three modes, and only the characters you change are written: line ends, tabs and spaces of
  the rest of the file stay as they are.
- In Text edit, Enter goes on with a list, Tab and Shift+Tab move a list item in or out, and **Ctrl+B**, **Ctrl+I** and **Ctrl+K**
  set bold, italic and a link. Alt+click adds one more caret. Esc and then Tab leaves the text.
- Text edit has **find and replace** (Ctrl+F, Ctrl+H), the table of contents and Full width.
- In a file that is not UTF-8, a character its encoding cannot hold (for example `→`) is underlined and stays out of the
  file; everything else you type is written, and a save tells you what is missing. Edit leaves such a character out and says so.
- The **More** menu (`…`) has **Open in VS Code text editor**. Ctrl+Shift+V brings you back from there, as before.
- Drag the border of the contents panel to change its width. The arrow keys work too, and a double-click brings the normal
  width back. The width is kept for every Markdown file.
- A **Reset** button beside the zoom tools while the zoom is not 100%.
- The zoom also works in Edit and Text edit, with the same value, buttons and keys as in the Preview.
- Find: buttons for match case (Alt+C) and whole word (Alt+W). Marks beside the scroll bar show where all matches are; click
  one to go there. The text you selected is put into the field, and a small sign shows when the search starts again at the
  top or the bottom.
- **Back to top** shows after two screens. It is beside the text, or in the toolbar when there is no room.
- The toolbar shows the number of words and the reading time, or the number of words in the selected text. In a narrow
  panel they are at the end of the contents.

### Changed

#### Markdown (`.md`)

- Edit: a moved part keeps its own text in the file. Before, it could get other list marks or line breaks. Two lists that
  come together stay two lists: one of them gets another list mark.
- Edit: text with a space at the end of a line, or with a line break written as two spaces, is now normal text that you can
  edit. Before, it was shown as Markdown source. The spaces stay in the file.
- Edit: Ctrl+click on a link to a heading also puts the cursor there.
- When editing is switched off in the settings, or the file has more than 2 million characters, the Text edit button still
  opens VS Code's own text editor.
- The setting **Double Click To Text Edit** opens the new Text edit at the line you click.
- The contents panel has its own quiet look: a light grey background, a thin bar and bold text mark the place you read, also in
  themes with a strong list colour.
- The contents panel marks the entry you chose, also near the end of a file. It shows your reading place again when the
  pointer leaves it. When the part you read is collapsed, its parent has the mark.
- Find: the arrow keys Down and Up go to the next and the previous match.
- Zoom keeps your place better: the mouse wheel keeps the point under the pointer, the keys and buttons keep the line at the top.
- When you copy a link to a heading, "Copied" shows beside the heading or in the contents.

### Fixed

#### All formats

- Files open again after a tab was closed very quickly. VS Code can keep a FileStudio program file cut short, and then every
  file of that type stayed at "Loading…" until VS Code was restarted. FileStudio now sees this and loads the page again.

#### Markdown (`.md`)

- Edit: in a file that is not UTF-8, a character its encoding cannot hold was saved as `?` without a message.
- After a click on Preview or Edit, the keys work in the page at once: you can scroll or type. Before, an arrow key changed the mode.
- After a zoom, the link button of a heading could stay over other text. It is now always beside its heading.
- Edit: the "/" menu that you close with Escape stays closed. Before, it could open again a moment later.
- Edit: when you click **Insert** right after the file opens and then press Escape, no empty line stays in the text.
- A change that you undo or save very quickly no longer locks a normal file with the question "Edit anyway", also in `.csv` files.
- Edit: the handle beside a block does not cover text any more, also in a narrow panel. It stays beside its block when you
  zoom or scroll.
- The toolbar stays in one row in a narrow panel also with the wider letters of other system fonts, for example on Linux.
- Edit: undo and redo put the cursor back where you typed.
- Edit: Enter right after a click works where you clicked. Before, a fast key could work at the old place of the cursor.
- Edit: a heading between two lists can be deleted. Before, the change was refused.
- Edit: Enter, Backspace and moving a list item keep the line breaks and the spaces at line ends of the other lines.

#### Spreadsheets (`.xlsx`)

- Redo works again after you save, undo all your changes and wait a moment. Before, it did nothing.

## [0.2.3] - 2026-12-26

### Changed

#### All formats

- **A new, modern look.** The tools sit in soft groups on one calm surface, without grey bars. Buttons are larger, corners
  are round, and colour marks only what is on.
- Menus, dialogs, the find bar and tooltips have one look in every format, and all icons have the same line width.
- Text in the tools is easier to read in tinted themes, for example Solarized Light.
- The control with the keyboard focus has a clear ring around it, also a link on a PDF page.
- In a low panel the toolbar is smaller, so you see more of the file.
- The loading message comes only when a file needs more than a moment, and nothing jumps when the file is there.
- When a file cannot be shown, you see the reason, what you can do and one button. Files without content say so in the
  same calm way.
- A long message above the file (for example about content that is not shown) uses up to three lines. Before, it was cut
  after one line.

#### Word (`.docx`)

- Easier to read: larger text, clear headings, calm tables, quotes and code blocks, on a page over a soft background. In a
  narrow panel the text uses the full width.
- Text in a code font has the same light grey box as in Markdown.
- The note about formatting that may differ from Word is a small, quiet line above the page. Click it to see the details.

#### PDF (`.pdf`)

- The find button and the zoom tools are now on the right, as in Markdown. The outline has larger rows.
- In a narrow panel the tools stay on one line: zoom and fit move to a **More** menu, which shows the zoom and stays open
  while you zoom in or out. The outline lies over the pages. It closes when you choose an entry, press Escape or click the
  page, and it comes back when the panel is wide.
- A PDF opens at the very top, with a small gap above the first page.
- Find marks the matches in the same colour as in the other formats, and the current match has a frame. Before, they were pink
  and pale green.
- The question for a password is clearer, without tools that do nothing yet, and the pages no longer show a blue
  frame when the file opens.

#### PowerPoint (`.pptx`)

- Rounded thumbnails with a clear mark on the current slide, and larger speaker notes.
- In a narrow panel zoom and speaker notes move to the **More** menu, and the thumbnails lie over the slide.
  They close when you choose a slide (click or Enter), press Escape or click the slide, and come back in a wide panel.

#### Spreadsheets (`.xlsx`, `.csv`, `.tsv`, `.psv`, `.ssv`)

- **Toolbar:** new icons, and always one row. In a narrow panel the tools that do not fit are in a **More** menu (`…`), with
  their names. The toolbar shows the number format, the font colour and the fill colour of the selected cell.
- **Colours:** the font, fill and tab colour menus are now a palette of 40 colours, from light to dark, with the name of
  each colour. The row **In this file** has the other colours of the sheets you opened. The colour in use has a
  frame.
- **Number format:** the menu shows how the number or the date of your cell looks in each format. New: Thousands, Whole number, Euro,
  Pound, Rupee and ISO date. A format of the file that is not in the list is there as **Custom** with its code.
- **Borders:** new **Outside borders** and **Thick outside borders** around the selected cells, and clearer pictures.
- **Sort and filter** has its own toolbar button. A long filter list has a search box: type, then press Enter to see only
  what was found. When you clear the search, your own choice is back. The list says how many values are on. The button
  has a full, coloured funnel while the sheet has a filter.
- **White page:** in a dark theme, the sun button in the status bar shows an `.xlsx` workbook on white, as in Excel. FileStudio
  remembers your choice.
- **Right-click menus** have icons and clearer groups, and start with **Copy** and **Paste**. The menu of a sheet tab opens above the tabs, so you still see the tab.
- **Copy:** a dashed line shows the copied cells until you press Escape or change something.
- **Find:** a new button at the end of the formula bar opens Find (the same as Ctrl+F). All matches have a colour in the grid.
- **Sheet tabs** are larger and round, and they do not move when you open another sheet. A line shows the tab colour.
  When there are too many tabs, a button lists all sheets with their colours. Type the first letters of a name to go to it.
- A `.csv` or other text table has only one sheet, so it has no tab bar now and shows one more row. Its columns have more
  room between them.
- **Status bar:** the size says "61 rows × 7 columns", and the results (Sum, Average and more) are easier to read. Click a
  result to copy it. A filter shows as a button: click it to see all rows again.
- An empty sheet or file says what you can do first.
- A long title in a frozen column is no longer cut at the frozen line.
- The blue frame around the grid shows only when you reach the grid with the keyboard.
- The colours, fonts and sizes of your cells do not change.

#### Markdown (`.md`, `.markdown`)

- **A page that is easy to read.** The text is larger, with more space, in a centred column. Headings are strong and clear.
  If you set `markdown.preview.fontSize`, your size stays, and the column grows with it.
- The new **Full width** button in the toolbar gives the text the whole panel. FileStudio remembers your choice for every
  Markdown file.
- Code blocks, tables, quotes, notes, details and front matter are soft, round cards. A code block shows the name of its
  language, and tags in the front matter are small labels.
- The match that Find is at is easy to read in every theme, and so are the colours of code.
- Diagrams have softer colours and round corners that fit the page.
- **Edit looks the same as the Preview:** the same text, lists, task boxes, tables and code. When you switch, the text stays
  in its place.
- In Edit, a wide table scrolls sideways in its own frame, as in the Preview. The page does not move, and the table stays at
  its place when you select a row or a column.
- In a narrow panel the tools stay on one line: **Text edit**, Find and zoom move to the **More** menu.
- Links are underlined in the high contrast themes. In the other themes, Edit now follows the VS Code setting
  `accessibility.underlineLinks`, as the Preview does.
- In Edit, a block that you edit as Markdown text says what it is, for example **Front matter** or **HTML**.
- The tools for selected text, links, tables and blocks, and the "/" menu, have the look of the other menus.
- The contents panel is calmer, and it marks the heading you read. With 10 or more headings it has a **search field** (or
  type a letter in the list) and a button that **collapses or expands all** parts. In a narrow panel, a click on the page
  closes it.
- **Link to a heading:** point at a heading in the Preview and click the link button, or press Ctrl+C on an entry of the
  contents panel. FileStudio copies a link such as `guide.md#install`.
- **Edit has an Insert button** in the toolbar. It opens the same menu as the "/" key, with lists, code and tables in reach. The
  menu shows what you can type instead, for example `#` for a heading.
- Code blocks keep their colours in Edit. A long code block (more than about 40 lines) has one colour there, so typing stays
  fast. The Preview shows all colours.
- In Edit, the text of selected table cells stays easy to read.
- An empty file has a **Start writing** button in the Preview. A file with only parts that are not shown, for example a
  comment, says so.
- A table with an empty header row no longer shows an empty grey line in the Preview.
- The buttons for tables, blocks and selected text in Edit say what they do when you point at them,
  and a screen reader reads their names.
- A printed page has no toolbar and no panel, and long code lines wrap.

### Fixed

#### Spreadsheets (`.xlsx`)

- You can format a whole column or row: click its header, then choose Bold, a colour or a number format. Before, a small
  workbook refused this with "more than 100,000 cells in use".
- A column that you insert between two columns with the same column format shows this format and width at once. Before,
  you saw them only after you saved and opened the file again.
- The default column width is right in files that set it with `baseColWidth`.
- A damaged file with a very long number format no longer blocks VS Code for many seconds when it opens.
- A click on a sheet tab is no longer lost when your last change (for example a duplicated sheet or a new row) is finished
  while the mouse button is down. Before, the wrong sheet could stay open.

#### Markdown (`.md`, `.markdown`)

- In Edit, the "/" menu closes when you click a tool or a place outside the text. Before, it stayed open and took the next
  Enter, and a block could be added to the file.
- In Edit, a jump with the contents panel also moves the text cursor there, so typing and **Insert** go on at that heading.
- Edit opens again after a tab was closed while its files were loading. VS Code can keep such a file cut short, and then
  FileStudio went back to Preview each time.
- In Edit, the lines break at the same words as in Preview, so the text no longer moves by a line when you switch.
- In a panel of about 500 pixels, the toolbar stays on one line when **Edit anyway** shows.

## [0.2.2] - 2026-12-25

### Added

#### Spreadsheets (`.xlsx`)

- You can now **insert and delete rows and columns** in `.xlsx` workbooks (right-click a cell or a row or column header,
  or use the toolbar) and **sort** all rows by a column (right-click; row 1 is the header and stays on top). Formulas,
  defined names, conditional formats, data validation, merged cells, links, notes, the filter range and frozen panes move
  with the cells, as in Excel. Formulas on other sheets change too.
- A **toolbar** above the grid: bold, italic, underline, font colour, fill colour, borders, alignment, wrap text,
  number formats, merge and unmerge, and insert or delete a row or column. Ctrl+B, Ctrl+I and Ctrl+U work too.
- **Merge cells** (toolbar or right-click). Only the value of the upper-left cell stays, so FileStudio asks first when
  other cells have a value too. The format and the borders of the merged cells are the same as in Excel.
- **Clear formats** and **Clear all** (contents and formats) in the right-click menu. Both also unmerge merged cells.
- **Sheet tabs:** right-click a tab to insert, rename, duplicate, delete, move, colour, hide or unhide a sheet, or drag
  a tab to move it. Formulas that use a renamed sheet get the new name. Deleting a sheet asks first.
- **Row height and column width:** drag the border between two row or column headers, or double-click it to fit the text.
  You can also right-click a header and type the size.
- **Find and Replace** (Ctrl+F, Ctrl+H): search values or formulas, in one sheet or in all sheets, with Excel's wildcards
  `*`, `?` and `~`, or with a regular expression.
- **Column filter:** show only the rows with the values you choose. It changes only your view, never the file.
- Every change is one undo step, and only the changed parts of the file are written when you save.
- If a change cannot be made exactly as Excel makes it, FileStudio does not make it and says why in the status bar.
  For example, it does not delete a row that a formula uses. In a workbook with a very large sheet (more than about 3 MB
  of sheet data), threaded comments, charts or pivot tables, you cannot insert, delete or sort rows and columns, or
  rename, delete or duplicate sheets. See **Known limitations** in the README.

#### Markdown (`.md`, `.markdown`)

- After **Text edit**, an easy way back: press **Ctrl+Shift+V** (**Cmd+Shift+V** on macOS) in the text editor, or click
  **Back to Preview** / **Back to Edit** in the status bar. The file comes back in the same tab, in the mode you left
  (Preview or Edit), at the place you were reading. Unsaved changes and undo are kept. Ctrl+Shift+V works like this only
  in a file that you switched with Text edit; everywhere else it still opens VS Code's own Markdown preview.
- **Find in the Preview:** press Ctrl+F or click the search button. FileStudio marks every match and shows the count (for
  example "3 of 12"). Enter or F3 goes to the next match, Shift+Enter or Shift+F3 to the previous one.
- **Zoom the Preview:** Ctrl+=, Ctrl+- and Ctrl+0 (reset), Ctrl+wheel, or the buttons in the toolbar. The place you read
  stays. Ctrl+wheel over a diagram still zooms only the diagram.
- **Double-click to edit:** the new setting `fileStudio.markdown.doubleClickToTextEdit` (off by default) opens Text edit at
  the line you double-click in the Preview.
- The Preview follows VS Code's settings `markdown.preview.breaks`, `markdown.preview.linkify`,
  `markdown.preview.typographer` and `markdown.preview.lineHeight`, also when you change them while the file is open.
- The Preview and the Edit mode now use your `markdown.preview.fontSize` and `markdown.preview.fontFamily`. If you did not
  set them, the text looks as before. Code keeps the editor font. A change shows at once, and the place you read stays.
- **Images in the Preview:** right-click an image to **copy it as a picture** or **open the image file** in VS Code (a web
  image opens in your browser). With the keyboard: Tab to the image and press Enter or Shift+F10. If a web image cannot be
  copied as a picture, its address is copied.
- **Diagram height:** drag the bottom edge of a diagram to make it higher or lower, or Tab to the edge and press the up and
  down arrow keys. The height stays while you edit the text. It is not saved in the file.
- **Diagram in its own tab:** a new button in the diagram toolbar opens the diagram in a new editor tab, with zoom and pan.
  The tab shows the diagram as it was when you opened it. Click the button again to show the current diagram.
- **Go back after a jump in the Preview:** after a click on a link, a footnote or a contents entry, a **Back** button (or
  Alt+Left; Option+Left on macOS) goes back to where you were. Alt+Right goes forward again. With no place to go back to,
  Alt+Left is still VS Code's own Go Back.
- **See where a link goes:** point at a link in the Preview to see the address it opens. Point at a footnote number to see
  the text of the note.
- **Missing images say which file:** an image that cannot be loaded shows a box with its alt text and its path, not only a
  broken icon.
- **Long tables keep their header row in view:** while you scroll through a table in the Preview, its header row stays at the
  top. Links, Find and the Back button stop below the header, not under it.
- **Images in full screen:** choose **Open full screen** in the menu of an image. Zoom with + and - or Ctrl+wheel, move with
  the mouse or the arrow keys, fit with 0, close with Esc. A click on an image with a link still opens the link.
- **Wrap long lines of a code block:** a new button beside **Copy** wraps or unwraps the lines of one block in the Preview.
  It appears when a line does not fit. The file and the copied text do not change, and the place you read stays.

### Changed

#### Markdown (`.md`, `.markdown`)

- **Text edit** opens the text editor at the place you were reading, with the cursor on that line.
- A link to another Markdown file now opens in the FileStudio Preview, at the linked heading, as in VS Code's own preview.
  Before, it opened in the text editor. To keep that, set `markdown.preview.openMarkdownLinks` to `inEditor`.
- A link in a diagram now opens from the full-screen view too, with the same link rules as in the Preview. Tab reaches the
  links there. A link to a heading closes the full-screen view and shows the heading.
- The **Copy** button of a code block stays in reach while you read a long block. Before, you had to scroll to its top.
- Code blocks and tables have space around them, and code blocks have a thin border, in Preview and Edit. Before, two code
  blocks in a row looked like one block.

#### Delimited text and Markdown

- **Open with FileStudio** on a text tab now shows FileStudio in the same tab, also when the file has unsaved changes.
  Before, a file with unsaved changes got a second tab.

### Fixed

#### Spreadsheets (`.xlsx`)

- A workbook made to do harm can no longer change how FileStudio shows and saves the workbooks you open after it.
- A small file with a name or a merged area over a whole sheet, or with a row number that Excel does not allow, no longer
  stops VS Code's extensions. FileStudio opens it, or says why it cannot.
- On Windows, a hidden file stays hidden after a save when its name has letters such as "ü".
- On Windows, **saving** no longer waits up to 10 seconds when the company network (domain) does not answer, for example
  without VPN. In that case a save could also reset special file permissions. Now they stay.

#### Spreadsheets and delimited text (`.xlsx`, `.csv`, `.tsv`, `.psv`, `.ssv`)

- Ctrl+A and then fast typing in a cell, the name box or the Find bar keeps every letter. Before, a later letter could
  replace the first ones.
- Ctrl+Z in the name box undoes the typing there. Before, it undid the last change of the file.
- In `.csv`, `.tsv`, `.psv` and `.ssv` files, a right click on a row or column header always acts on that row or column.
  Before, it could act on the selected cells instead, for example "Delete 4 columns" when A1:D1 was selected.
- Screen readers no longer announce an editable grid as read-only.
- **Find** with a regular expression that has many optional parts (`?`) says that the pattern is too slow. Before, it could
  block VS Code's extensions.

#### Markdown (`.md`, `.markdown`)

- A switch between **Preview** and **Edit** keeps the place you were reading, also inside a long Markdown table or code
  block. Before, Edit started at the top of the file. Some blocks go to their first line: see **Known limitations** in
  the README.
- If VS Code delivers a part of the Edit mode editor incorrectly, FileStudio loads the page again by itself and opens Edit
  at the same place. Before, it went back to Preview, and Edit did not work in that tab any more.
- When Edit starts at a place in the file, the cursor is there too. Before, the first arrow key jumped to the top.
- In Edit, keys pressed right after the editor gets the focus (for example with Tab) work at the cursor. Before, on a busy
  PC they could change the top of the file.
- In Edit, fast typing right after **Enter** stays in the new paragraph. Before, a part of it could go into the next one.
- The text in **Mermaid** diagram boxes is complete and centred. Before, letters such as "g" and "p" lost their bottom part.
- **Right-to-left text** (`dir="rtl"`): task checkboxes and the bars of quotes and alerts are on the right side of the text.
  Before, the checkbox covered the first word. Code in such text stays left-to-right.
- In the **High Contrast Dark** theme, a done task in the Preview shows its box. Before, it showed only the tick.
- In the **High Contrast Light** theme, the text of code blocks in Edit is dark. Before, it was white on light grey.
- A link to a heading that does not exist now says so in the toolbar. Before, a click did nothing.
- A link or a contents entry to a heading inside a closed `<details>` block opens the block. Before, nothing happened.
- In a very large file, a link to a row far down in a long table goes to that row. Before, it stopped in another place.
- In a very large file, a change in a long table you are reading keeps your place. Before, the Preview could jump to the top.
- The contents panel scrolls to the heading you read and marks it clearly. If the heading is in a collapsed entry, that
  entry is marked. Before, the mark was out of sight in long files.
- In a narrow panel, a short message that has no room in the toolbar is shown at the bottom. Before, it was cut off or not
  shown.

## [0.2.1] - 2026-12-07

### Added

#### Delimited text (`.csv`, `.tsv`, `.psv`, `.ssv`)

- You can now **edit delimited text files in the grid**: type, F2 or double-click, Delete, and paste a block from
  Excel or a text table (one undo step). Right-click a cell, a row header or a column header to **insert or delete
  rows and columns**, clear contents or **sort** (row 1 is the header and stays on top). **Find and Replace**: Ctrl+F,
  Ctrl+H, F3, Enter and Esc. Undo, Redo, Save and Revert work as in any VS Code editor, and several editors of the same
  file (Split Editor, a text editor beside the grid) stay in step.
- Only what you edit changes in the file: other lines, quotes, line endings and a BOM stay as they are. What you type is
  saved as text (`=1+1` stays text).
- A file that VS Code would save differently (for example mixed line endings from Excel) asks first: **Edit anyway**.
  A file with a wrong encoding, a quote that is never closed, or a size over 50 MB is not edited in the grid.
  Columns of a file split on spaces cannot be inserted or deleted.
- New setting **FileStudio > Csv > Editing** (on by default); **FileStudio > Editing: Enabled** turns all editing off.

#### Markdown (`.md`, `.markdown`)

- **Diagram tools**: point at a Mermaid diagram in the Preview (or move the focus to it) to show a small toolbar:
  **zoom in**, **zoom out**, **fit to screen**, **copy** (as a picture, with the Mermaid source as text), **save as SVG
  or PNG** and **full screen**. Drag a zoomed diagram to move it; Ctrl+mouse wheel zooms at the pointer. With the
  keyboard: arrow keys move between the tools, **+**, **-** and **0** zoom, Shift+arrow keys move the diagram, Esc
  closes full screen. The tools never change the Markdown file and do not move the text.

### Changed

#### Spreadsheets (`.xlsx`)

- Big worksheets open fast and use little memory: a sheet of more than 3 MB of XML is read row by row (only the rows
  you scroll to are read). A 100,000 x 50 workbook opens in a few seconds instead of about 35 seconds and 2.5 GB.
- For such sheets the edit limit is now the unpacked size, not 100,000 cells: a workbook whose sheets, strings and
  styles unpack to at most 25 MB can be edited, however many cells it has (measured: 500,000 cells, save about 2
  seconds). Bigger files (for example 190 MB unpacked) still open read-only, as before.
- The size limit for edits counts bytes, not cells: an edit (or a paste of long text) that would push the unpacked size
  over the limit is refused, and undo gives the room back.
- A very large workbook (measured: 200 MB of sheet XML) opens read-only in about 7 to 12 seconds. Short pauses (up
  to about half a second) can happen while it opens.
- A sheet that FileStudio cannot read row by row safely (comments, tables, hyperlinks, array formulas, XML comments)
  is loaded as a whole sheet, as before. A big table of shared strings no longer stops row-by-row reading: only the
  strings of the rows on screen are used.
- While rows of a big sheet are still being read, the grid shows a "Loading rows" placeholder and reads the next rows
  ahead in the direction you scroll.
- An edit that changes more than 400 rows of a big sheet no longer freezes the editor for seconds: the grid reads back
  only the rows it shows.
- A drop-down list that takes its values from a short range (up to 2,000 rows) of a big sheet works. A longer source
  gives no drop-down (never a partial list). All such lists together read at most 2,000 rows when the file opens; the
  other lists give no drop-down.
- Saving a big workbook is faster and no longer makes VS Code stop responding: the new file is built and checked in
  the background. The same safety checks run before the file is written.
- A save that takes longer than 1 second shows its step in the status bar ("FileStudio: Saving ...").
- The first edit of a big workbook no longer makes the editor wait. The copy of your unsaved changes that VS Code
  keeps (for example when you close VS Code without saving) now holds only your edits and a copy of the original file.
  The workbook is built and checked again when VS Code restores the changes.
- A damaged row in a big sheet blocks only edits that write to that row. Before, an edit of the rows above and below
  it (for example two selected cells) was also blocked.
- If FileStudio cannot restore unsaved changes, the message names the file that keeps your edits and says that the
  kept `.xlsx` copy does not contain them.
- Save or discard your workbook changes before you go back to FileStudio 0.2.0: version 0.2.0 cannot restore
  unsaved changes kept by this version.

#### Markdown (`.md`, `.markdown`)

- The toolbar mode **Split** is now **Text edit**. It does not open a split view any more: it switches the same tab to
  VS Code's plain text editor for the file (like Reopen as Text). Use **Open with FileStudio** in the editor title to
  come back. The split scroll sync is removed.
- The toolbar mode **WYSIWYG** is now called **Edit** (toolbar, messages, settings, documentation).
- The setting **FileStudio > Markdown: Default Mode** now has the values `preview` and `edit`. Old values keep working:
  `wysiwyg` opens in Edit, and `split` (the split view no longer exists) opens in Preview. When a setting has an old
  value, FileStudio says so once with an **Update setting** button; your settings file changes only when you click it.
- **Text edit** has its own button look next to the Preview | Edit switch (it is an action, not a mode). On a narrow
  panel the toolbar wraps to a second line, so no button is cut off. A long status message is shortened (…) and
  does not make the toolbar taller.
- The **Preview and Edit modes look the same**: the same fonts, sizes, spacing, colours, code blocks and tables, and
  every block at the same height, so switching modes does not move the text.
- The text caret in **Edit** mode is easy to see: it takes the theme's cursor colour, is 2 px wide (3 px in high
  contrast themes) and shows in empty paragraphs, lists, tables and code. A first click in a table cell now puts the
  caret there.
- The Preview **adapts to the panel width** like VS Code's own Markdown preview: no horizontal scroll of the page, wide
  tables and code scroll inside their block, images scale down, and below 520 px the table of contents floats over
  the text instead of taking its width.
- Edit mode on big documents: a Loading message with a percentage while the editor is built (the page stays
  responsive), a lighter caret above about 1,500 weight points (typing stays under 30 ms up to about 3,000 mixed
  blocks), and a new limit of 10,000 weight points (tables and lists count more than paragraphs) above which Text edit
  is used.
- A big document in Edit mode no longer freezes the page for one to two seconds when the Loading message ends: the
  editor first draws only the blocks on screen, and draws the rest a few at a time while the page is idle.
- Edit mode keeps your typing when it is made right after Ctrl+Z, if it does not touch the text that the undo changed.
  Typing that does touch it is still dropped with a message.
- **Save as PNG** and **Copy** of a large diagram no longer freeze the Preview: the picture is drawn in parts (the
  longest pause for a 24-megapixel picture went from about 0.9 s to about 0.2 s).

### Fixed

#### Delimited text and Markdown

- **Reopen as Text** (and the new **Text edit** button) on a file with unsaved changes now switches the tab in place.
  Before, VS Code asked to save, and **Don't Save** threw the unsaved changes away.

#### Spreadsheets (`.xlsx`)

- A workbook whose `styles.xml` or worksheet head has XML comments or CDATA sections can now be edited and saved (it
  opened read-only before). The comments are kept exactly. A comment that is not closed or not well-formed still opens
  the workbook read-only.
- A workbook with an XML comment or CDATA section inside a font, fill, border or cell-format item of `styles.xml` opens
  read-only at once (it cannot be changed safely), instead of failing when you save.
- Closing a tab with the mouse while a cell is open for typing now asks first (the tab turns unsaved when you type).
  Choose **Save** to save the typed text as well. The tab turns unsaved without adding an undo step, so undo still
  returns it to clean.
- After an auto save while a cell is open for typing, more typing marks the tab unsaved again (closing still asks).
- A slow rejection of an edit no longer moves the focus from the name box back to the cell editor.
- A refused edit text is not opened again when the focus has moved to another control (name box, formula bar, tabs);
  the status line shows the reason and says that the typed text was not kept.
- The first edit in a large workbook is quicker: the safety check starts while you type into the cell.
- An edit, or text typed into a cell, while a save runs now keeps the tab unsaved after the save. Before, the tab
  could show as saved although the edit was not in the file.
- When an edit in a big sheet is refused, the message now says "Your file is not changed." It wrongly said that the
  file is open read-only.

#### Markdown (`.md`, `.markdown`)

- Edit mode no longer adds a blank line next to a heading or a code fence that had none, and a setext heading keeps
  its `=====` / `-----` underline.
- **Save as SVG** of a diagram with a relative link such as `page?a=1&b=2` or `docs/a:b.md` works. Before, it said
  that the image is not valid. Links to other schemes (for example `javascript:`) are still refused.
- **Save as SVG** also refuses a diagram with a script or an event handler hidden behind a namespace prefix with
  non-ASCII letters, or behind a `>` inside an attribute value, and a diagram with animation elements, forms or a
  meta refresh.
- In the High Contrast Light theme, protected blocks in Edit mode (front matter, raw HTML) were white text on light
  grey. They now use the editor text colour.
- With Reduce Motion on, the text caret in Edit mode no longer blinks.
- On a narrow panel, the table of contents stays closed after you jump to a heading from it, also after a reload.

## [0.2.0] - 2026-11-01

### Added

#### General

- New settings to turn editing off: **FileStudio > Editing: Enabled** (all formats), and one each for `.xlsx`
  and Markdown. They are on by default.

#### Spreadsheets (`.xlsx`)

- You can now **edit cells**: type to start, F2 or double-click to edit in the cell, edit in the formula bar,
  Enter / Tab / Esc as in Excel, Delete clears, and paste a block from Excel or a text table. Numbers, dates,
  percentages, `TRUE` / `FALSE` and formulas (`=SUM(A1:A3)`, also newer functions) are understood. One action is one
  undo step; Undo, Redo, Save and Revert work as in any VS Code editor.
- Several editors of the same workbook (Split Editor) stay in step.
- FileStudio does not calculate formulas: a formula you type is saved, but its cell shows no result until the file
  is opened in Excel.
- Cut (Ctrl+X) is not available: use Copy and then Delete.
- The header and totals rows of tables, array formulas, some shared formulas, merged blocks that do not fit, and
  protected sheets are not changed; FileStudio says why. A workbook with content FileStudio cannot update (charts,
  pivot tables, external links and similar) asks **Edit anyway** first and keeps that content as it is.
- Workbooks are saved by changing only the cells that were edited, so charts, pivot tables, comments and other
  content stay exactly as they are. A file is checked before it is written and is never replaced half-written. The
  first save keeps a copy as `<name>.xlsx.bak` (setting **FileStudio > Xlsx: Backup On Save**).
- Known limitation: a workbook with more than about 100,000 cells (used rows x columns of all sheets) or a file
  whose sheets, strings and styles unpack to more than 25 MB opens read-only, with a banner. You can view, scroll
  and copy, but not edit. An edit or paste that would make a workbook larger than this is not applied. Saving very
  large files safely needs a new save method; it is planned for a later version.
- A workbook whose styles or worksheet parts contain XML comments (rare, not written by Excel) opens read-only, because
  FileStudio cannot change it safely.

#### Markdown (`.md`, `.markdown`)

- In the WYSIWYG editor, **Tab** stays in the editor; press **Esc** (or **Shift+Tab**) to move focus out. The editor has an
  accessible name, and the spreadsheet grid tells screen readers whether it can be edited.
- A toolbar with three modes: **Preview**, **Split** and **WYSIWYG**. The setting
  **FileStudio > Markdown: Default Mode** chooses the mode a file opens in.
- **Split** shows the text editor beside the preview. Scrolling in one follows the other.
- **WYSIWYG** lets you edit the formatted document directly: headings, lists, tables, links, images and more.
  Only the parts you change are written to the file. Line endings, spaces and everything you did not touch stay as they were.
- Parts that cannot be edited safely in WYSIWYG (for example raw HTML, front matter and some special blocks) are
  shown as protected blocks. A file that cannot be edited without risk opens read-only with a short reason.
- Undo, Redo and Save work in every mode, also with **Save All**.
- A table of contents panel shows the headings of the document. Click a heading to jump to it.

### Changed

- README: a new **Editing** section (settings, and when a workbook is read-only), new FAQ answers, limitations and
  roadmap.
- Third-party notices list the packages of the new Markdown editor.

## [0.1.2] - 2026-10-11

### Fixed

#### General

- **Open Changes** and other diffs of a `.pdf`, `.docx`, `.xlsx` or `.pptx` file now show FileStudio views,
  not a text diff.
- A file that was deleted can now be shown from Git (for example in **Open Changes**).
- **Open with FileStudio** on a text tab now replaces that tab instead of adding a second one.
  A tab with unsaved changes stays open.
- **Split Editor Right** on an `.xlsx` file now shows the workbook in both groups, not an empty group.
- **Open with FileStudio** no longer shows on folders whose name ends in `.csv` or `.md`.
- In PDF, Word and Markdown views, the arrow keys and Space scroll again after you come back from another
  part of VS Code.

#### Spreadsheets (`.xlsx`)

- A damaged threaded-comment part can no longer freeze VS Code.
- The "not displayed" banner no longer lists threaded comments when they are shown.

#### Delimited text (`.csv`, `.tsv`, `.psv`, `.ssv`)

- A first line with a space, such as `sep= ;`, is also understood.
- In `;` files, numbers are read with one rule: `,` is the decimal mark and `.` groups thousands.
- The formula bar shows the number as written in the file (`007`, long numbers, `1e5`, `50%`), the same as
  the cell and the copy.
- Long numbers (14 digits or more) fit their column and no longer show as `1.23457E+13`.
- Status bar statistics now work for columns after `XFD`.
- Empty lines at the end of the file no longer add empty rows.
- Large files react faster to edits, and a hidden view is updated only when it is shown again.
- Ctrl+PageDown and Ctrl+PageUp switch VS Code editors again.
- The status bar shows the format and delimiter in use (for example `CSV · Semicolon`). The new command
  **FileStudio: Change Delimiter** lets you pick another delimiter for this session.

#### PDF (`.pdf`)

- On a VS Code version that is too old for the PDF engine, the view says so, instead of staying blank.
- A PDF with no pages, or whose first page cannot be read, shows an error instead of a blank grey view.
- A custom zoom (for example 160%) and the position inside a tall page come back after a reload.
- Find: F3 / Shift+F3 and Ctrl+G / Ctrl+Shift+G go to the next or previous match, Alt+C turns on match case,
  and reopening Find after Escape highlights the matches again.
- Page Down / Page Up scroll one screen, and End / Ctrl+End go to the end of the document.
- In a narrow view, the toolbar and the find bar no longer hide buttons.
- Better screen-reader and keyboard support: the toolbar, zoom button and outline have clear names, and the
  outline works with the arrow keys, Home and End.
- pdf.js warnings no longer fill the developer console.

#### PowerPoint (`.pptx`)

- `.pptm`, `.ppsx`, `.ppsm`, `.potx` and `.potm` files can now be opened.
- A missing picture or a damaged slide no longer stops the whole deck from opening; a placeholder is shown.
- Charts: combo charts show every series (with a secondary axis), date axes show dates, and the title,
  legend, number format, gridlines, text size and data labels follow the chart. Horizontal bars are in
  PowerPoint's order, and names with `&` or `<` show correctly.
- Text: line spacing and empty lines for small text, bullets and numbering from the layout or master, soft
  line breaks, vertical text, highlight, double/dotted/wavy underlines, tabs and percent line spacing now
  look like PowerPoint.
- Text inside ellipses, arrows, callouts and other shapes uses the shape's text area.
- Block arrows, callouts and other shapes have the right form, and outlines without a set width are drawn.
- Table cell margins are used, and tint/shade colours (for example in table styles) and gradients match
  PowerPoint.
- Hyperlink text uses the theme's link colour.
- Pictures cropped at the top or bottom are no longer squashed, and SVG-only pictures are shown.
- Embedded objects, linked pictures and SmartArt without a drawing show a box or their preview picture.
- Next/Previous/First/Last slide links work, and links on shapes and pictures work with the keyboard and
  screen readers.
- Screen readers announce each slide thumbnail's real position (for example 220 of 220).

### Changed

- FileStudio now needs VS Code 1.123 or newer (the PDF engine needs it).
- New Marketplace name and description: **FileStudio – Excel, CSV, Word, PDF & PowerPoint Viewer**. The
  extension is also listed under the **Visualization** and **Data Science** categories, with more search keywords.
- Setting descriptions now say that `backupOnSave` and the `split` / `wysiwyg` modes are planned for 0.2.0.
- New README: every supported file type at a glance, a section per format, a short FAQ, and how to reopen a
  file as text. It asks you to uninstall the old "File Viewer" extension.
- The package is smaller: only the `woff2` KaTeX fonts are included.
- The echarts NOTICE text is now included in the third-party notices.

## [0.1.1] - 2026-10-11

### Fixed

#### General

- FileStudio now works in Restricted Mode (untrusted workspaces). Before, it was turned off there.
- VS Code's **Reduce Motion** setting now stops the animations in every view (spinners, loading shimmer, fades,
  turning arrows and smooth scrolling).
- A `.csv`, `.tsv` or `.md` file that VS Code considers binary now reopens in the text editor with a message,
  instead of a generic error.
- Files from Git (for example the left side of **Open Changes**) no longer show as corrupt for `.docx`, `.xlsx`,
  `.pptx` and `.pdf`.
- Links with `#heading` open the heading first; VS Code line links (`#10`, `#L5,3`, `#L2-L3`) open at that line.
- A link to a UNC path (`\\server\share\...`) that VS Code does not allow now shows VS Code's reason,
  not "could not find".
- A file that cannot be read now writes one error to the log, not a new one on every refresh.

#### Spreadsheets (`.xlsx`)

- Date and time formats as other apps save them (`dd.mm.yyyy`, `hh.mm`, `yyyy-mm-ddThh:mm:ss`, `yyyy年m月d日`)
  show the date, not the raw number.
- Scientific formats with a space before the exponent (`0.00 E+00`) no longer show as a date.
- Formats with unit letters (`0.0x`, `0.0 °C`) keep the unit and round like Excel.
- The General format rounds like Excel (`8238230.9475` shows `8238230.948`).
- Dates and times on 31 December 9999, also in elapsed formats like `[h]:mm`, no longer show an empty cell.
- `_x000D_` and other `_xHHHH_` codes in text and formula results are decoded, as in Excel.
- Threaded comments show the conversation, not Excel's "Your version of Excel..." note.
- Dialog sheets and Excel 4.0 macro sheets are now listed in the "not displayed" banner.
- The "not displayed" banner now updates when the workbook changes on disk.
- Copy (Ctrl+C) no longer copies hidden or filtered-out rows and columns.
- Text cells pasted into Excel stay text (`007` no longer becomes `7`, `1-2` no longer becomes a date).
- Status bar: hidden and filtered-out rows are no longer counted, a selection with an error value shows only
  Count, and Sum, Average, Min and Max use the cells' number format (dates, percent, currency), as in Excel.
- The context menu **Copy** now works, and the keyboard keeps working after the menu closes.
  A cell text box stays open on right-click.
- Ctrl+A, a triple-click or a drag no longer highlights the whole page (tabs, status bar).
- F2 opens the cell text box. Ctrl+Backspace, Shift+Backspace and Ctrl+. now work as in Excel.
- A click on a column or row header next to merged cells selects only that column or row.
- Ctrl+Click on a selected cell removes it from the selection, as in Excel.
- Ctrl+Mouse wheel zooms in steps of 15%, as in Excel.
- A click on a disabled sheet-scroll arrow no longer stops the arrow keys.
- In a very narrow editor, the zoom buttons stay visible in the status bar.

#### Delimited text (`.csv`, `.tsv`, `.psv`, `.ssv`)

- A first line `sep=;` (as Excel writes it) sets the delimiter and is not shown as a row.
- The sheet tab name is cut to 31 characters and shows `( )` for `[ ]`, as in Excel.

#### Markdown (`.md`, `.markdown`)

- After a reload, a large document reopens at the same place.
- A jump into a part of a large document that was not shown yet lands at the right place.
- In a read-only document (for example a Git version or `files.readonlyInclude`), task checkboxes are disabled
  and can no longer change the document.
- The code block copy button copies only the code you see. Hidden text or a fake copy button in the document
  can no longer put other text on the clipboard.

#### Markdown and Word documents

- A jump to an empty anchor (`<a name>` in Markdown, a table-of-contents or bookmark link in Word) highlights the
  heading or paragraph it marks, and Tab continues from there.

#### Word documents (`.docx`)

- Links to Windows paths (`C:\...` or `C:/...`) open the file.
- Words in tables are no longer split in the middle when the table fits the page.
- Left-to-right paragraphs that start with a Hebrew or Arabic word are no longer aligned to the right.
- An empty (0-byte) file shows an empty document, as in Word, not an error.

#### PDF (`.pdf`)

- Fit width and the automatic zoom keep the widest page (for example a landscape page) inside the view,
  so Find no longer moves the pages sideways when the outline is open.

## [0.1.0] - 2026-10-08

First public release. This version is **view-only**.

### Added

#### General

- Custom editors for `.xlsx`, `.csv`, `.tsv`, `.psv`, `.ssv`, `.md`, `.markdown`, `.docx`, `.pdf` and `.pptx` files.
  All formats except Markdown open in FileStudio by default; Markdown is available as an option.
- **Open with FileStudio** command in the Explorer context menu, the editor title bar and the Command Palette
  (also for several selected files at once).
- **Reopen as Text** command for CSV, TSV, PSV, SSV and Markdown files.
- Settings `fileStudio.markdown.defaultMode` and `fileStudio.xlsx.backupOnSave` (reserved for editing).
- Views follow the VS Code colour theme, including high contrast themes.
- Strict Content Security Policy for every view and HTML sanitising with DOMPurify.
- Links: `http`, `https` and `mailto` open outside VS Code, local files open in VS Code, other schemes are blocked.
- "FileStudio" output channel for logs, and an error view with **Reopen as Text** or **Reveal in Explorer**.
- No telemetry.

#### Spreadsheets (`.xlsx`)

- Virtual, Excel-like grid that handles large sheets (tested with 100,000 rows × 50 columns).
- Cell styles: fonts, theme and indexed colours, solid, pattern and gradient fills, borders, alignment,
  rotated text and rich text.
- Excel number formats, including dates, currency, percent, fractions and custom formats with colours.
- Merged cells, frozen panes, hidden rows and columns, right-to-left sheets and the saved sheet zoom.
- Embedded images, cell notes on hover, and hyperlinks (Ctrl+Click or Ctrl+Enter), including links to other sheets.
- Sheet tabs with tab colours and a menu to view hidden and very hidden sheets.
- Formula bar with the value or formula of the active cell, and a Name Box to go to a reference (Ctrl+G).
- Status bar with Count, Sum, Average, Min and Max of the selection, the sheet size and zoom controls.
- Copy (Ctrl+C) as tab-separated text plus an HTML table; a single cell is copied as plain text.
- Read-only cell text box on double-click.
- Excel-like keyboard navigation, F6 / Shift+F6 to move between regions, and screen-reader support.
- Banner that lists content the viewer does not show (charts, pivot tables, macros, slicers and more).

#### Delimited text (`.csv`, `.tsv`, `.psv`, `.ssv`)

- Same grid as for workbooks.
- Delimiter detection for `.csv` (comma, semicolon, tab or pipe) and `.ssv` (semicolon or runs of spaces).
- Grid stays in sync with the text document, so edits in the text editor appear right away.
- Files over 50 MB open in the text editor with a message (VS Code limit for extensions).

#### Markdown (`.md`, `.markdown`)

- GitHub-style preview with tables, task lists that can be ticked, footnotes, emoji shortcodes and GitHub alerts.
- YAML front matter shown as a table.
- KaTeX math, Mermaid diagrams (themed) and syntax highlighting with copy buttons on code blocks.
- Heading links, links to other files, local and remote `https:` images.
- Live update while the file is edited, with the scroll position kept.

#### Word documents (`.docx`)

- Page-like view of the document content (headings, formatting, lists, tables, images, links and footnotes),
  converted with mammoth.
- In-document bookmark links and collapsed conversion warnings.

#### PDF (`.pdf`)

- Page view with pdf.js: selectable text, zoom, fit width, fit page and Ctrl+Mouse wheel zoom.
- Page navigation, outline (bookmarks) sidebar and Find (Ctrl+F) with match case.
- Internal and external links, and a password prompt for encrypted files.

#### Presentations (`.pptx`)

- Slide view with zoom and fit, slide thumbnails (hidden slides marked) and a speaker notes pane.
- Text, shapes, connectors, pictures, tables with merged cells, groups, backgrounds and equations.
- Charts with ECharts: bar and column, line, area, pie, doughnut and scatter.
- Links to other slides and to web pages.
- Banner that lists content the viewer does not show (video, audio, embedded objects and more).

[Unreleased]: https://github.com/yokeeswaran-dev/vscode-filestudio/compare/v0.2.5...HEAD
[0.2.5]: https://github.com/yokeeswaran-dev/vscode-filestudio/compare/v0.2.4...v0.2.5
[0.2.4]: https://github.com/yokeeswaran-dev/vscode-filestudio/compare/v0.2.3...v0.2.4
[0.2.3]: https://github.com/yokeeswaran-dev/vscode-filestudio/compare/v0.2.2...v0.2.3
[0.2.2]: https://github.com/yokeeswaran-dev/vscode-filestudio/compare/v0.2.1...v0.2.2
[0.2.1]: https://github.com/yokeeswaran-dev/vscode-filestudio/compare/v0.2.0...v0.2.1
[0.2.0]: https://github.com/yokeeswaran-dev/vscode-filestudio/compare/v0.1.2...v0.2.0
[0.1.2]: https://github.com/yokeeswaran-dev/vscode-filestudio/compare/v0.1.1...v0.1.2
[0.1.1]: https://github.com/yokeeswaran-dev/vscode-filestudio/compare/v0.1.0...v0.1.1
[0.1.0]: https://github.com/yokeeswaran-dev/vscode-filestudio/releases/tag/v0.1.0

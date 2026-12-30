# cf-oracle: what real Excel shows for conditional formats

Made with Excel 16.0 build 20625 (COM) on 2026-12-25; read by `test/unit/sheet-cf.test.js`. Every column holds one data
set (from row 2, name in row 1) with one or a few rules on it. Cells BA1:BA8 hold operands.

- `rules.xlsx` + `rules.json`: cellIs, text rules, top / bottom, duplicates, colour scales, icon sets, data bars, priorities.
- `more.xlsx` + `more.json`: text comparison and duplicate corner cases, data bars with an axis, icon alignment.
- `bars-2007.xlsx`: data bars without the Excel 2010 extension (removed from the XML; Excel then draws 10 % - 90 %).
- `ranges.xlsx` + `ranges.json`: rules whose own ranges overlap, and rules on empty cells outside the used range (raw XML; Excel
  only opened it). `ranges.json` = the fills of A1:I22 of each sheet, row by row.
- `formulas.xlsx` + `formulas.json` (2026-12-30): rules with a formula, and operands, colour scales, icon sets and averages that
  use one. `formulas.json` = per sheet `[rule, column (from 0), looks]`; one look per row from row 1: `R` `G` `B` = #FF0000
  #00FF00 #0000FF, `-` = no fill, a colour for a scale, or the icon number on sheet `icon`. `_xlfn.IFS` is an error in this Excel.

`fill` = `DisplayFormat.Interior.Color` of each cell ('' = no fill), `look` = font colour, bold, italic, strikethrough,
underline, `icons` = the icon number of each cell (from Excel's filter by icon; 0 = none). Excel's object model does not
give the length of a data bar: the expected lengths in the test were read from Excel's PDF export of the same files.

# merge-oracle

What real Excel (Excel 16, build 20625) writes for Merge, Unmerge, Clear Formats and Clear All.

- `*-in.xlsx`: the workbook before the actions, one sheet per case.
- `*-cases.json`: the actions of each sheet: `[kind, r0, c0, r1, c1]` (0-based). `formats` = Clear Formats, `all` = Clear All.
- `*-excel.xlsx`: the same workbook after Excel did the actions (COM) and saved it.

`sheets-*`: common cases and random sheets. `lines-*`: which border line wins on an edge that two cells share.
`test/unit/sheet-save-format.test.js` does the same actions with FileStudio, saves, and compares each sheet.
Sheets where FileStudio refuses an action are not compared.

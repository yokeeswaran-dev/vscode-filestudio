// (0.2.5) The one place that writes a Markdown table cell: "Save a copy as" of CSV, and cells pasted into a Markdown file.
/** A value as the text of a Markdown table cell: it reads the same, whatever marks it holds. */
function mdCell(v: string): string {
  let t = v.trim().replace(/[\\`*[<|~]/g, '\\$&');
  t = t.replace(/(^|[^\p{L}\p{N}])_|_(?=$|[^\p{L}\p{N}])/gu, '$1\\_');
  t = t.replace(/&(?=#?\w+;)/g, '\\&');
  if (t.split('$').length > 2) t = t.replace(/\$/g, '\\$');
  return t.replace(/\r\n?|\n/g, '<br>');
}

/** A row of a table. An empty cell is one space, as Edit writes it: else it would show the table as source. */
export const mdRow = (values: readonly string[]): string => `|${values.map((v) => (v.trim() ? ` ${mdCell(v)} ` : ' ')).join('|')}|`;

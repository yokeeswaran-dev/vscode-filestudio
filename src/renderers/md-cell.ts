// (0.2.5) The one place that writes a Markdown table cell: "Save a copy as" of CSV, and cells pasted into a Markdown file.
/** A bare web address: a backslash in it would become a part of the address. */
const URL_RE = /((?:https?:\/\/|\bwww\.)[\w.~:/?#@!$&'()+,;=%-]*[A-Za-z0-9/])/;

/** A value as the text of a Markdown table cell: it reads the same, whatever marks it holds. */
function mdCell(v: string): string {
  const math = v.split('$').length > 2;
  const plain = (part: string): string => {
    let t = part.replace(/[\\`*[<|~]/g, '\\$&');
    t = t.replace(/(^|[^\p{L}\p{N}])_|_(?=$|[^\p{L}\p{N}])/gu, '$1\\_');
    t = t.replace(/&(?=#?\w+;)/g, '\\&').replace(/:(?=[\w+-]+:)/g, '\\:');
    return math ? t.replace(/\$/g, '\\$') : t;
  };
  return v
    .trim()
    .split(URL_RE)
    .map((part, i) => (i % 2 ? part : plain(part)))
    .join('')
    .replace(/\r\n?|\n/g, '<br>');
}

/** A row of a table. An empty cell is one space, as Edit writes it: else it would show the table as source. */
export const mdRow = (values: readonly string[]): string => `|${values.map((v) => (v.trim() ? ` ${mdCell(v)} ` : ' ')).join('|')}|`;

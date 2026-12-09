// Test-only formula generator + reference model for the reference shifter fuzz (test/unit/sheet-shift.test.js).
// The generator writes formulas from known pieces, so it knows the exact position, sheet and rectangle of every
// reference (an oracle for the fx adapter's reference positions). The model is an own, small implementation of
// Excel's interval rule (SPEC-0.2.2 §3.1, proven by the Excel oracle fixtures) applied piece by piece.
'use strict';

const MAX_ROWS = 1048576;
const MAX_COLS = 16384;

/** mulberry32: small seeded PRNG, returns floats in [0, 1). */
function rng(seed) {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

function colName(index) {
  let n = index + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

/** Prefixes: kind none / sheet (a sheet name, maybe the op sheet) / 3d / ext (never changed). */
const PREFIXES = [
  { w: 40, text: '', kind: 'none' },
  { w: 20, text: 'D!', kind: 'sheet', sheet: 'D' },
  { w: 4, text: 'd!', kind: 'sheet', sheet: 'd' },
  { w: 4, text: "'D'!", kind: 'sheet', sheet: 'D' },
  { w: 8, text: 'F!', kind: 'sheet', sheet: 'F' },
  { w: 5, text: "'My Data'!", kind: 'sheet', sheet: 'My Data' },
  { w: 3, text: "'O''Brien'!", kind: 'sheet', sheet: "O'Brien" },
  { w: 5, text: 'Jan:Mar!', kind: '3d' },
  { w: 3, text: "'D:My Data'!", kind: '3d' },
  { w: 5, text: '[1]D!', kind: 'ext' },
  { w: 3, text: "'[1]My Data'!", kind: 'ext' },
];
const PREFIX_TOTAL = PREFIXES.reduce((s, p) => s + p.w, 0);

function pick(R, list) {
  return list[Math.floor(R() * list.length)];
}

function coord(R, max) {
  const p = R();
  if (p < 0.8) return Math.floor(R() * 30);
  if (p < 0.9) return max - 1 - Math.floor(R() * 4);
  return Math.floor(R() * max);
}

function endText(kind, r, c, $r, $c, lower) {
  const col = ($c ? '$' : '') + (lower ? colName(c).toLowerCase() : colName(c));
  const row = ($r ? '$' : '') + (r + 1);
  if (kind === 'cols') return col;
  if (kind === 'rows') return row;
  return col + row;
}

/** One reference piece with everything the model needs. */
function genRef(R) {
  const p = R();
  const kind = p < 0.6 ? 'cell' : p < 0.85 ? 'area' : p < 0.93 ? 'rows' : 'cols';
  let r0 = coord(R, MAX_ROWS);
  let r1 = kind === 'cell' ? r0 : coord(R, MAX_ROWS);
  let c0 = coord(R, MAX_COLS);
  let c1 = kind === 'cell' ? c0 : coord(R, MAX_COLS);
  if (r1 < r0) [r0, r1] = [r1, r0];
  if (c1 < c0) [c0, c1] = [c1, c0];
  if (kind === 'rows') [c0, c1] = [0, MAX_COLS - 1];
  if (kind === 'cols') [r0, r1] = [0, MAX_ROWS - 1];
  const flag = () => R() < 0.3;
  const $ = { $r0: kind !== 'cols' && flag(), $c0: kind !== 'rows' && flag(), $r1: false, $c1: false };
  if (kind === 'cell') Object.assign($, { $r1: $.$r0, $c1: $.$c0 });
  else Object.assign($, { $r1: kind !== 'cols' && flag(), $c1: kind !== 'rows' && flag() });
  const lower = R() < 0.1;
  let w = R() * PREFIX_TOTAL;
  let prefix = PREFIXES[0];
  for (const x of PREFIXES) {
    if ((w -= x.w) < 0) {
      prefix = x;
      break;
    }
  }
  const ends = [endText(kind, r0, c0, $.$r0, $.$c0, lower)];
  if (kind !== 'cell') ends.push(endText(kind, r1, c1, $.$r1, $.$c1, lower));
  const spill = kind === 'cell' && R() < 0.05;
  const text = prefix.text + ends.join(':') + (spill ? '#' : '');
  return { text, prefix, kind, r0, c0, r1, c1, ...$, ends, spill, lower };
}

const OPERANDS = ['1', '2.5', '1E3', '"A1"', '"D!C5"', '"a""b"', 'TRUE', '#N/A', '#REF!', 'Total', 'my_name', 'D!LocalN', 'Sales[Qty]', 'Sales[[#This Row],[Qty]]', 'D!#REF!'];
const FUNCS = ['SUM', 'IF', 'INDEX', 'OFFSET', 'VLOOKUP', 'ROWS', 'MAX', 'INDIRECT'];
const OPS = ['+', '-', '*', '/', '&', '=', '<>', ',', ' + '];

/** A formula as pieces: { text, pieces: [{ text, ref? }] }. */
function genFormula(R) {
  const pieces = [];
  const lit = (text) => pieces.push({ text });
  const operand = () => {
    if (R() < 0.6) {
      const ref = genRef(R);
      pieces.push({ text: ref.text, ref });
    } else lit(pick(R, OPERANDS));
  };
  const expr = (depth) => {
    const p = R();
    if (depth > 2 || p < 0.4) return operand();
    if (p < 0.7) {
      expr(depth + 1);
      lit(pick(R, OPS.filter((o) => o !== ',')));
      return expr(depth + 1);
    }
    if (p < 0.9) {
      lit(pick(R, FUNCS) + '(');
      const n = 1 + Math.floor(R() * 3);
      for (let i = 0; i < n; i++) {
        if (i) lit(R() < 0.2 ? ', ' : ',');
        expr(depth + 1);
      }
      return lit(')');
    }
    lit('(');
    expr(depth + 1);
    lit(')');
  };
  if (R() < 0.3) lit('=');
  expr(0);
  let pos = 0;
  for (const piece of pieces) {
    piece.start = pos;
    pos += piece.text.length;
  }
  return { text: pieces.map((x) => x.text).join(''), pieces };
}

/** Excel's interval rule on one axis (own implementation): [a', b'] | 'deleted' | 'offSheet'. */
function interval(a, b, op, max, twoEnded) {
  if (twoEnded && a === 0 && b === max - 1) return [a, b]; // the whole axis never changes
  const keep = twoEnded && b === max - 1; // a range ending at the grid end keeps that end
  if (op.insert) {
    const na = a >= op.at ? a + op.count : a;
    const nb = keep ? b : b >= op.at ? b + op.count : b;
    return na > max - 1 || nb > max - 1 ? 'offSheet' : [na, nb];
  }
  const e = op.at + op.count - 1;
  if (a >= op.at && b <= e) return 'deleted';
  const na = a < op.at ? a : a > e ? a - op.count : op.at;
  const nb = keep ? b : b < op.at ? b : b > e ? b - op.count : op.at - 1;
  return [na, nb];
}

/** Expected text of one reference piece after an axis op, or 'block'. */
function modelRef(ref, op, hostSheet) {
  if (ref.prefix.kind === 'ext' || ref.prefix.kind === '3d') return ref.text;
  const target = ref.prefix.kind === 'none' ? hostSheet : ref.prefix.sheet;
  if (target.toLowerCase() !== op.sheet.toLowerCase() || op.count === 0) return ref.text;
  const rows = op.axis === 'row';
  if ((rows && ref.kind === 'cols') || (!rows && ref.kind === 'rows')) return ref.text;
  const a = rows ? ref.r0 : ref.c0;
  const b = rows ? ref.r1 : ref.c1;
  const max = rows ? MAX_ROWS : MAX_COLS;
  const res = interval(a, b, op, max, ref.kind !== 'cell');
  if (typeof res === 'string') return 'block';
  if (res[0] === a && res[1] === b) return ref.text;
  const n = { r0: ref.r0, c0: ref.c0, r1: ref.r1, c1: ref.c1 };
  if (rows) [n.r0, n.r1] = res;
  else [n.c0, n.c1] = res;
  const end = (k) => {
    const [r, c, or, oc, $r, $c] = k === 0 ? [n.r0, n.c0, ref.r0, ref.c0, ref.$r0, ref.$c0] : [n.r1, n.c1, ref.r1, ref.c1, ref.$r1, ref.$c1];
    return r === or && c === oc ? ref.ends[k] : endText(ref.kind, r, c, $r, $c, false);
  };
  let body = ref.kind === 'cell' ? end(0) : `${end(0)}:${end(1)}`;
  // a range that comes to cover the whole sheet is written $1:$1048576 (Excel: D!B:XFD minus column A)
  if (!rows && res[0] === 0 && res[1] === max - 1 && (ref.kind === 'cols' || (ref.kind === 'area' && ref.r0 === 0 && ref.r1 === MAX_ROWS - 1))) {
    body = `$1:$${MAX_ROWS}`;
  } else if (ref.kind === 'area' && res[0] === 0 && res[1] === max - 1) {
    // an area that comes to span the whole axis is written as whole columns / rows (A5:XFD5 -> 5:5)
    body = rows ? `${endText('cols', 0, n.c0, false, ref.$c0)}:${endText('cols', 0, n.c1, false, ref.$c1)}` : `${endText('rows', n.r0, 0, ref.$r0, false)}:${endText('rows', n.r1, 0, ref.$r1, false)}`;
  }
  return ref.prefix.text + body + (ref.spill ? '#' : '');
}

/** Expected formula after an axis op: { text } or 'block'. */
function modelFormula(f, op, hostSheet) {
  let out = '';
  for (const piece of f.pieces) {
    if (!piece.ref) {
      out += piece.text;
      continue;
    }
    const t = modelRef(piece.ref, op, hostSheet);
    if (t === 'block') return 'block';
    out += t;
  }
  return { text: out };
}

/** A random axis op on sheet 'D' (sometimes another sheet), at + count never past the grid end. */
function genOp(R) {
  const axis = R() < 0.5 ? 'row' : 'col';
  const max = axis === 'row' ? MAX_ROWS : MAX_COLS;
  const count = 1 + Math.floor(R() * 5);
  const p = R();
  const at = p < 0.85 ? Math.floor(R() * 30) : max - count - Math.floor(R() * 3);
  return { kind: 'axis', sheet: R() < 0.9 ? 'D' : 'Other', axis, at, count, insert: R() < 0.5 };
}

module.exports = { rng, genFormula, genOp, modelFormula, interval, colName, MAX_ROWS, MAX_COLS };

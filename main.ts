// A tiny spreadsheet: evaluates every formula cell of each workbook in /input/<id>/ and writes
// /output/<id>/values.txt. Implements the formula subset of SPEC.md (make.fun's tiny spreadsheet,
// version 1): references and ranges, arithmetic, percent and comparison, IF, SUM, AVERAGE, MIN, MAX,
// COUNT, VLOOKUP, INDEX, MATCH, CONCAT, LEFT, RIGHT, LEN, DATE/YEAR/MONTH/DAY over Excel serials,
// with its coercions, error codes and circular references. No dependencies; Node 22 runs it as is.
import { mkdirSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
const I = process.env.MAKEFUN_INPUT_DIR ?? '/input', O = process.env.MAKEFUN_OUTPUT_DIR ?? '/output';
// Errors are frozen singleton objects, so a text cell holding "#DIV/0!" is never one.
const E = {};
for (const c of ['#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#N/A', '#NUM!', '#CIRC!']) E[c] = Object.freeze({ e: c });
const isE = (v) => typeof v?.e === 'string';
const TR = /\s*(?:(\d+(?:\.\d+)?)|("(?:[^"]|"")*")|(\$?[A-Z]\$?[1-9]\d{0,2}(?::\$?[A-Z]\$?[1-9]\d{0,2})?)(?![A-Za-z0-9_.(])|([A-Za-z_][A-Za-z0-9_.]*)|(<>|<=|>=|[-+*/^&=<>%(),]))/y;
const cellOf = (s) => [s.charCodeAt(0) - 64, +s.slice(1)];
// A formula's syntax tree: ['l',v] literal, ['g',c1,r1,c2,r2,single] reference or range,
// ['w',name] a bare word, ['n',op,a] a sign, ['p',a] a percent, ['b',op,a,b] a binary, ['f',name,args] a call.
function parse(src) {
  const ts = [];
  TR.lastIndex = 0;
  while (TR.lastIndex < src.length && !/^\s*$/.test(src.slice(TR.lastIndex))) {
    const m = TR.exec(src);
    if (!m) break;
    ts.push(m);
  }
  let i = 0;
  const op = (v) => ts[i]?.[5] === v;
  const bin = (nx, os) => () => {
    let a = nx();
    while (ts[i] && os.includes(ts[i][5])) a = ['b', ts[i++][5], a, nx()];
    return a;
  };
  const prim = () => {
    const t = ts[i++];
    if (t[1]) return ['l', +t[1]];
    if (t[2]) return ['l', t[2].slice(1, -1).replaceAll('""', '"')];
    if (t[3]) {
      const [p, q] = t[3].replaceAll('$', '').split(':'), a = cellOf(p), b = q ? cellOf(q) : a;
      return ['g', Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[0], b[0]), Math.max(a[1], b[1]), q ? 0 : 1];
    }
    if (t[4]) {
      const w = t[4].toUpperCase();
      if (op('(')) {
        i++;
        const as = [];
        if (!op(')')) {
          as.push(cmp());
          while (op(',')) { i++; as.push(cmp()); }
        }
        i++;
        return ['f', w, as];
      }
      return w === 'TRUE' ? ['l', true] : w === 'FALSE' ? ['l', false] : ['w', w];
    }
    const e = cmp();
    i++;
    return e;
  };
  const un = () => (op('-') || op('+') ? ['n', ts[i++][5], un()] : prim());
  const pct = () => {
    let a = un();
    while (op('%')) { i++; a = ['p', a]; }
    return a;
  };
  const cmp = bin(bin(bin(bin(bin(pct, ['^']), ['*', '/']), ['+', '-']), ['&']), ['=', '<>', '<', '>', '<=', '>=']);
  return cmp();
}
// Days from a civil date and back (proleptic Gregorian, day 0 = 1 January 1970).
const fl = Math.floor;
const days = (y, m, d) => {
  y -= m <= 2 ? 1 : 0;
  const e = fl(y / 400), o = y - e * 400;
  return e * 146097 + o * 365 + fl(o / 4) - fl(o / 100) + fl((153 * (m + (m > 2 ? -3 : 9)) + 2) / 5) + d - 1 - 719468;
};
const civil = (z) => {
  z += 719468;
  const e = fl(z / 146097), q = z - e * 146097, o = fl((q - fl(q / 1460) + fl(q / 36524) - fl(q / 146096)) / 365);
  const y = q - 365 * o - fl(o / 4) + fl(o / 100), p = fl((5 * y + 2) / 153), m = p + (p < 10 ? 3 : -9);
  return [o + e * 400 + (m <= 2 ? 1 : 0), m, y - fl((153 * p + 2) / 5) + 1];
};
const EPOCH = days(1899, 12, 30); // serial 0: 30 December 1899, so serial 61 is 1 March 1900
const NR = /^\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?)\s*(%?)\s*$/;
const toNum = (v) => {
  if (typeof v === 'number') return v;
  if (v === null) return 0;
  if (isE(v)) return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  const m = NR.exec(v);
  return m ? (m[2] ? +m[1] / 100 : +m[1]) : E['#VALUE!'];
};
const toText = (v) =>
  typeof v === 'string' ? v : v === null ? '' : isE(v) ? v : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE')
    : v === 0 ? '0' : String(Number(v.toPrecision(15)));
const toBool = (v) =>
  typeof v === 'boolean' ? v : isE(v) ? v : v === null ? false : typeof v === 'number' ? v !== 0
    : v.toUpperCase() === 'TRUE' ? true : v.toUpperCase() === 'FALSE' ? false : E['#VALUE!'];
const rank = (v) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2);
// -1, 0 or 1 in the comparison order: numbers, then text case-folded, then FALSE and TRUE; a blank
// operand takes the other side's type (0, "" or FALSE; two blanks are equal).
const order = (a, b) => {
  if (a === null || b === null) {
    if (a === null && b === null) return 0;
    if (a === null) a = typeof b === 'number' ? 0 : typeof b === 'string' ? '' : false;
    else b = typeof a === 'number' ? 0 : typeof a === 'string' ? '' : false;
  }
  const ra = rank(a), rb = rank(b);
  if (ra !== rb) return ra < rb ? -1 : 1;
  if (ra === 1) {
    const x = a.toLowerCase(), y = b.toLowerCase();
    return x < y ? -1 : x > y ? 1 : 0;
  }
  const x = +a, y = +b;
  return x < y ? -1 : x > y ? 1 : 0;
};
const fin = (x) => (Number.isFinite(x) ? x : E['#NUM!']);
const whole = (v) => (isE(v) ? v : Math.trunc(v));
const cnt = (a, lo, hi) => a.length >= lo && a.length <= hi;
// The position (0-based) MATCH and VLOOKUP find for v in list by type t (0, 1 or -1), -1 when none:
// cells blank, errors or of another type than the value are skipped; the rest compare as above.
const lookup = (v, list, t) => {
  let f = -1;
  for (let k = 0; k < list.length; k++) {
    const x = list[k];
    if (x === null || isE(x) || rank(x) !== rank(v)) continue;
    const o = order(x, v);
    if (t === 0) { if (o === 0) return k; }
    else if (t === 1 ? o <= 0 : o >= 0) f = k;
    else break;
  }
  return f;
};
function binop(op, a, b) {
  if (op === '&') {
    const s = toText(a);
    if (isE(s)) return s;
    const t = toText(b);
    return isE(t) ? t : s + t;
  }
  if (op === '=' || op === '<>' || op === '<' || op === '>' || op === '<=' || op === '>=') {
    if (isE(a)) return a;
    if (isE(b)) return b;
    const o = order(a, b);
    return op === '=' ? o === 0 : op === '<>' ? o !== 0 : op === '<' ? o < 0 : op === '>' ? o > 0 : op === '<=' ? o <= 0 : o >= 0;
  }
  const x = toNum(a);
  if (isE(x)) return x;
  const y = toNum(b);
  if (isE(y)) return y;
  if (op === '+') return fin(x + y);
  if (op === '-') return fin(x - y);
  if (op === '*') return fin(x * y);
  if (op === '/') return y === 0 ? E['#DIV/0!'] : fin(x / y);
  if (x === 0 && y === 0) return E['#NUM!'];
  if (x === 0 && y < 0) return E['#DIV/0!'];
  const p = Math.pow(x, y);
  return Number.isNaN(p) ? E['#NUM!'] : fin(p);
}
const fmt = (v) =>
  isE(v) ? v.e : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : typeof v === 'string' ? JSON.stringify(v)
    : v === null ? '0' : String(v === 0 ? 0 : v);
function workbook(text) {
  const cells = new Map(), forms = [];
  for (const line of text.split('\n')) {
    if (!line) continue;
    const t = line.indexOf('\t'), s = line.slice(t + 1), [c, r] = cellOf(line.slice(0, t));
    if (s[0] === '=') {
      const x = { f: 1, ast: parse(s.slice(1)) };
      cells.set(r * 32 + c, x);
      forms.push([line.slice(0, t), x]);
    } else cells.set(r * 32 + c, { v: s[0] === "'" ? s.slice(1) : s === 'TRUE' ? true : s === 'FALSE' ? false : /^-?\d+(\.\d+)?$/.test(s) ? +s : s });
  }
  // A formula cell's value, computed once; a cell read again while it is being computed is on a
  // circular reference and reads as #CIRC!.
  const val = (x) => {
    if (x.v === undefined) {
      if (x.busy) return E['#CIRC!'];
      x.busy = 1;
      const v = ev(x.ast);
      x.v = v === null ? 0 : v;
      x.busy = 0;
    }
    return x.v;
  };
  const get = (c, r) => {
    const x = cells.get(r * 32 + c);
    return !x ? null : x.f ? val(x) : x.v;
  };
  const cellsOf = (n) => {
    const out = [];
    for (let r = n[2]; r <= n[4]; r++) for (let c = n[1]; c <= n[3]; c++) out.push(get(c, r));
    return out;
  };
  // The numbers SUM, AVERAGE, MIN and MAX read: a reference's numbers (its first error stops them),
  // a value argument coerced to number (its error is the value).
  const numbers = (args) => {
    const out = [];
    for (const a of args) {
      if (a[0] === 'g') {
        for (const v of cellsOf(a)) {
          if (isE(v)) return v;
          if (typeof v === 'number') out.push(v);
        }
      } else {
        const v = toNum(ev(a));
        if (isE(v)) return v;
        out.push(v);
      }
    }
    return out;
  };
  const side = (args, left) => {
    if (!cnt(args, 1, 2)) return E['#VALUE!'];
    const t = toText(ev(args[0]));
    if (isE(t)) return t;
    const n = args.length === 2 ? whole(toNum(ev(args[1]))) : 1;
    if (isE(n)) return n;
    if (n < 0) return E['#VALUE!'];
    return left ? t.slice(0, n) : n === 0 ? '' : t.slice(-n);
  };
  const part = (args, k) => {
    if (!cnt(args, 1, 1)) return E['#VALUE!'];
    let n = toNum(ev(args[0]));
    if (isE(n)) return n;
    n = fl(n);
    return n < 61 || n > 2958465 ? E['#NUM!'] : civil(n + EPOCH)[k];
  };
  const F = {
    SUM: (a) => { const xs = numbers(a); if (isE(xs)) return xs; let s = 0; for (const x of xs) s += x; return fin(s); },
    AVERAGE: (a) => { const xs = numbers(a); if (isE(xs)) return xs; if (!xs.length) return E['#DIV/0!']; let s = 0; for (const x of xs) s += x; return fin(s / xs.length); },
    MIN: (a) => { const xs = numbers(a); if (isE(xs)) return xs; let m = xs.length ? xs[0] : 0; for (const x of xs) if (x < m) m = x; return m; },
    MAX: (a) => { const xs = numbers(a); if (isE(xs)) return xs; let m = xs.length ? xs[0] : 0; for (const x of xs) if (x > m) m = x; return m; },
    COUNT: (a) => {
      let n = 0;
      for (const x of a) {
        if (x[0] === 'g') { for (const v of cellsOf(x)) if (typeof v === 'number') n++; }
        else {
          const v = ev(x);
          if (typeof v === 'number') n++;
          else if (typeof v === 'boolean' || (typeof v === 'string' && !isE(toNum(v)))) n++;
        }
      }
      return n;
    },
    IF: (a) => {
      if (!cnt(a, 2, 3)) return E['#VALUE!'];
      const c = toBool(ev(a[0]));
      if (isE(c)) return c;
      return c ? ev(a[1]) : a.length === 3 ? ev(a[2]) : false;
    },
    VLOOKUP: (a) => {
      if (!cnt(a, 3, 4)) return E['#VALUE!'];
      const v = ev(a[0]);
      if (isE(v)) return v;
      if (v === null) return E['#N/A'];
      const q = a[1][0] === 'g' ? a[1] : null;
      if (!q) return E['#VALUE!'];
      const col = whole(toNum(ev(a[2])));
      if (isE(col)) return col;
      const ap = a.length === 4 ? toBool(ev(a[3])) : true;
      if (isE(ap)) return ap;
      if (col < 1) return E['#VALUE!'];
      if (col > q[3] - q[1] + 1) return E['#REF!'];
      const keys = [];
      for (let r = q[2]; r <= q[4]; r++) keys.push(get(q[1], r));
      const k = lookup(v, keys, ap ? 1 : 0);
      return k < 0 ? E['#N/A'] : get(q[1] + col - 1, q[2] + k);
    },
    INDEX: (a) => {
      if (!cnt(a, 2, 3)) return E['#VALUE!'];
      const q = a[0][0] === 'g' ? a[0] : null;
      if (!q) return E['#VALUE!'];
      let row = whole(toNum(ev(a[1])));
      if (isE(row)) return row;
      let col = 1;
      if (a.length === 3) {
        col = whole(toNum(ev(a[2])));
        if (isE(col)) return col;
      } else if (q[2] === q[4] && q[3] > q[1]) { col = row; row = 1; }
      if (row < 1 || col < 1) return E['#VALUE!'];
      if (row > q[4] - q[2] + 1 || col > q[3] - q[1] + 1) return E['#REF!'];
      return get(q[1] + col - 1, q[2] + row - 1);
    },
    MATCH: (a) => {
      if (!cnt(a, 2, 3)) return E['#VALUE!'];
      const v = ev(a[0]);
      if (isE(v)) return v;
      if (v === null) return E['#N/A'];
      const q = a[1][0] === 'g' ? a[1] : null;
      if (!q) return E['#VALUE!'];
      let t = 1;
      if (a.length === 3) {
        t = whole(toNum(ev(a[2])));
        if (isE(t)) return t;
        t = Math.sign(t);
      }
      if (q[2] !== q[4] && q[1] !== q[3]) return E['#N/A'];
      const k = lookup(v, cellsOf(q), t);
      return k < 0 ? E['#N/A'] : k + 1;
    },
    CONCAT: (a) => {
      let s = '';
      for (const x of a) {
        if (x[0] === 'g') {
          for (const v of cellsOf(x)) {
            const t = toText(v);
            if (isE(t)) return t;
            s += t;
          }
        } else {
          const t = toText(ev(x));
          if (isE(t)) return t;
          s += t;
        }
      }
      return s;
    },
    LEFT: (a) => side(a, true),
    RIGHT: (a) => side(a, false),
    LEN: (a) => {
      if (!cnt(a, 1, 1)) return E['#VALUE!'];
      const t = toText(ev(a[0]));
      return isE(t) ? t : t.length;
    },
    DATE: (a) => {
      if (!cnt(a, 3, 3)) return E['#VALUE!'];
      const p = [];
      for (const x of a) {
        const v = whole(toNum(ev(x)));
        if (isE(v)) return v;
        p.push(v);
      }
      if (p[0] < 1900 || p[0] > 9999) return E['#NUM!'];
      const ms = p[0] * 12 + (p[1] - 1), yy = fl(ms / 12);
      const s = days(yy, ms - yy * 12 + 1, 1) + (p[2] - 1) - EPOCH;
      return s < 61 || s > 2958465 ? E['#NUM!'] : s;
    },
    YEAR: (a) => part(a, 0),
    MONTH: (a) => part(a, 1),
    DAY: (a) => part(a, 2),
  };
  function ev(n) {
    switch (n[0]) {
      case 'l': return n[1];
      case 'w': return E['#NAME?'];
      case 'g': return n[5] ? get(n[1], n[2]) : E['#VALUE!'];
      case 'n': {
        if (n[1] === '+') return ev(n[2]);
        const x = toNum(ev(n[2]));
        return isE(x) ? x : x === 0 ? 0 : -x;
      }
      case 'p': {
        const x = toNum(ev(n[1]));
        return isE(x) ? x : x / 100;
      }
      case 'f': return Object.hasOwn(F, n[1]) ? F[n[1]](n[2]) : E['#NAME?'];
      case 'b': return binop(n[1], ev(n[2]), ev(n[3]));
    }
  }
  return forms.map(([ref, x]) => ref + '\t' + fmt(val(x)) + '\n').join('');
}
for (const id of readdirSync(I).sort()) {
  if (!/^i\d+$/.test(id)) continue;
  mkdirSync(join(O, id), { recursive: true });
  writeFileSync(join(O, id, 'values.txt'), workbook(readFileSync(join(I, id, 'workbook.txt'), 'utf8')));
}

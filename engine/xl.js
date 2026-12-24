// Minimal Excel formula evaluator: runs the workbook's own formulas (IF, AND, SUM, OFFSET, arithmetic, &, comparisons).
// ponytail: only the functions this workbook uses; an unknown function throws so it can never fail silently.

const ERR = (e) => ({ err: e });
const isErr = (v) => v && typeof v === 'object' && 'err' in v;

const colNum = (s) => [...s].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
const colStr = (n) => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - 1 - m) / 26; } return s; };
const addr = (r, c) => colStr(c) + r;
function parseAddr(a) { const m = /^\$?([A-Z]+)\$?(\d+)$/.exec(a); return m && { r: +m[2], c: colNum(m[1]) }; }

// ---------- tokenizer ----------
function tokenize(src) {
  const t = []; let i = 0;
  const re = {
    ws: /^\s+/, num: /^(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?/, str: /^"((?:[^"]|"")*)"/,
    ref: /^(?:('(?:[^']|'')+'|[A-Za-zÀ-ú_][\wÀ-ú.]*)!)?(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)(?![\w(])/,
    sheetName: /^('(?:[^']|'')+'|[A-Za-zÀ-ú_][\wÀ-ú.]*)!([A-Za-z_][\w.]*)/,
    ident: /^[A-Za-z_][\w.]*/, op: /^(<>|<=|>=|[-+*/^&=<>%(),:])/,
  };
  while (i < src.length) {
    const s = src.slice(i); let m;
    if ((m = re.ws.exec(s))) { i += m[0].length; continue; }
    if ((m = re.str.exec(s))) { t.push({ k: 'str', v: m[1].replace(/""/g, '"') }); i += m[0].length; continue; }
    if ((m = re.num.exec(s))) { t.push({ k: 'num', v: parseFloat(m[0]) }); i += m[0].length; continue; }
    if ((m = re.ref.exec(s))) {
      let sheet = m[1] || null; if (sheet && sheet[0] === "'") sheet = sheet.slice(1, -1).replace(/''/g, "'");
      t.push({ k: 'ref', sheet, v: m[2] }); i += m[0].length; continue;
    }
    if ((m = re.sheetName.exec(s))) { // 'Sheet'!Name: a sheet-scoped defined name
      const sheet = m[1][0] === "'" ? m[1].slice(1, -1).replace(/''/g, "'") : m[1];
      t.push({ k: 'name', sheet, v: m[2] }); i += m[0].length; continue;
    }
    if ((m = re.ident.exec(s))) {
      const after = s.slice(m[0].length);
      if (/^\s*\(/.test(after)) t.push({ k: 'fn', v: m[0].toUpperCase() });
      else if (/^(TRUE|FALSE)$/i.test(m[0])) t.push({ k: 'bool', v: m[0].toUpperCase() === 'TRUE' });
      else t.push({ k: 'name', v: m[0] });
      i += m[0].length; continue;
    }
    if ((m = re.op.exec(s))) { t.push({ k: 'op', v: m[0] }); i += m[0].length; continue; }
    throw new Error('Cannot tokenize: ' + s.slice(0, 30));
  }
  return t;
}

// ---------- Pratt parser (Excel precedence: unary- > % > ^ > */ > +- > & > comparison) ----------
const CMP = new Set(['=', '<>', '<', '>', '<=', '>=']);
const BIN = { '=': 1, '<>': 1, '<': 1, '>': 1, '<=': 1, '>=': 1, '&': 2, '+': 3, '-': 3, '*': 4, '/': 4, '^': 5 };
function parse(tokens) {
  let p = 0;
  const peek = () => tokens[p], next = () => tokens[p++];
  function primary() {
    const tk = next();
    if (!tk) throw new Error('Unexpected end');
    if (tk.k === 'num' || tk.k === 'str' || tk.k === 'bool') return { t: 'lit', v: tk.v };
    if (tk.k === 'ref') return { t: 'ref', sheet: tk.sheet, a: tk.v };
    if (tk.k === 'name') return { t: 'name', n: tk.v, sheet: tk.sheet };
    if (tk.k === 'fn') {
      next(); const args = [];
      if (!(peek().k === 'op' && peek().v === ')')) {
        for (;;) {
          if (peek().k === 'op' && (peek().v === ',' || peek().v === ')')) args.push({ t: 'missing' });
          else args.push(expr(0));
          if (peek().k === 'op' && peek().v === ',') { next(); continue; }
          break;
        }
      }
      if (next().v !== ')') throw new Error('Expected )');
      return { t: 'fn', f: tk.v, args };
    }
    if (tk.k === 'op' && tk.v === '(') { const e = expr(0); if (next().v !== ')') throw new Error('Expected )'); return e; }
    if (tk.k === 'op' && (tk.v === '-' || tk.v === '+')) { const e = unary(); return tk.v === '-' ? { t: 'neg', e } : e; }
    throw new Error('Unexpected token ' + JSON.stringify(tk));
  }
  function unary() { let e = primary(); while (peek() && peek().k === 'op' && peek().v === '%') { next(); e = { t: 'pct', e }; } return e; }
  function expr(minPrec) {
    let left = unary();
    for (;;) {
      const tk = peek();
      if (!tk || tk.k !== 'op' || !(tk.v in BIN)) break;
      const prec = BIN[tk.v]; if (prec < minPrec) break;
      next();
      const right = expr(prec + 1); // all Excel binary operators are left-associative, ^ included
      left = { t: 'bin', op: tk.v, l: left, r: right };
    }
    return left;
  }
  const e = expr(0);
  if (p !== tokens.length) throw new Error('Trailing tokens');
  return e;
}

// ---------- coercions ----------
function toNum(v) {
  if (isErr(v)) return v;
  if (v === null || v === undefined || v === '') return 0;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (typeof v === 'number') return v;
  const n = Number(String(v).trim()); return String(v).trim() !== '' && !isNaN(n) ? n : ERR('#VALUE!');
}
function toBool(v) { if (isErr(v)) return v; if (typeof v === 'string') { if (/^true$/i.test(v)) return true; if (/^false$/i.test(v)) return false; return ERR('#VALUE!'); } return !!toNum(v); }
function toStr(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'number') return String(+v.toPrecision(15));
  return String(v);
}
function cmp(a, b) { // Excel ordering: numbers < text < booleans; empty acts as 0 or ""
  if (a === null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
  if (b === null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
  const rank = (x) => (typeof x === 'number' ? 0 : typeof x === 'string' ? 1 : 2);
  if (rank(a) !== rank(b)) return rank(a) - rank(b);
  if (typeof a === 'string') { a = a.toLowerCase(); b = b.toLowerCase(); }
  return a < b ? -1 : a > b ? 1 : 0;
}

// ---------- workbook ----------
export class Book {
  constructor(json) {
    this.sheets = json.sheets; this.names = json.names;
    this.inputs = {}; this.cache = new Map(); this.ast = new Map(); this.stack = new Set();
  }
  set(sheet, a, v) { this.inputs[sheet + '!' + a] = v; this.cache.clear(); }
  reset() { this.inputs = {}; this.cache.clear(); }
  raw(sheet, a) { const k = sheet + '!' + a; if (k in this.inputs) return [this.inputs[k]]; return this.sheets[sheet]?.[a]; }
  get(sheet, a) {
    a = a.replace(/\$/g, '');
    const k = sheet + '!' + a;
    if (this.cache.has(k)) return this.cache.get(k);
    const cell = this.raw(sheet, a);
    let v = null;
    if (cell) {
      const f = cell[0];
      if (typeof f === 'string' && f.startsWith('=')) {
        if (this.stack.has(k)) throw new Error('Circular reference at ' + k);
        this.stack.add(k);
        try { v = this.evalAst(this.compile(f), sheet); } finally { this.stack.delete(k); }
        if (v && v.range) v = this.get(v.sheet, addr(v.r1, v.c1)); // a single-cell reference result
      } else v = f;
    }
    this.cache.set(k, v);
    return v;
  }
  compile(f) { let a = this.ast.get(f); if (!a) { a = parse(tokenize(f.slice(1))); this.ast.set(f, a); } return a; }
  resolveName(n, sheet) {
    const d = this.names[n]; if (!d) return ERR('#NAME?');
    const target = d[sheet] ?? d['']; if (target === undefined) return ERR('#NAME?');
    const tk = tokenize(target)[0];
    return this.rangeOf(tk.sheet || sheet, tk.v);
  }
  rangeOf(sheet, a) {
    const [x, y] = a.split(':'); const p = parseAddr(x), q = y ? parseAddr(y) : p;
    return { range: true, sheet, r1: Math.min(p.r, q.r), c1: Math.min(p.c, q.c), r2: Math.max(p.r, q.r), c2: Math.max(p.c, q.c) };
  }
  values(v) { // flatten a range into its cell values
    if (!(v && v.range)) return [v];
    const out = []; for (let r = v.r1; r <= v.r2; r++) for (let c = v.c1; c <= v.c2; c++) out.push(this.get(v.sheet, addr(r, c)));
    return out;
  }
  scalar(v) { if (v && v.range) return v.r1 === v.r2 && v.c1 === v.c2 ? this.get(v.sheet, addr(v.r1, v.c1)) : ERR('#VALUE!'); return v; }
  evalAst(n, sheet) {
    const ev = (x) => this.scalar(this.evalAst(x, sheet));
    switch (n.t) {
      case 'lit': return n.v;
      case 'missing': return null;
      case 'ref': return this.rangeOf(n.sheet || sheet, n.a);
      case 'name': return this.resolveName(n.n, n.sheet || sheet);
      case 'neg': { const v = toNum(ev(n.e)); return isErr(v) ? v : -v; }
      case 'pct': { const v = toNum(ev(n.e)); return isErr(v) ? v : v / 100; }
      case 'bin': {
        const l = ev(n.l), r = ev(n.r);
        if (isErr(l)) return l; if (isErr(r)) return r;
        if (n.op === '&') return toStr(l) + toStr(r);
        if (CMP.has(n.op)) {
          const c = cmp(l, r);
          return { '=': c === 0, '<>': c !== 0, '<': c < 0, '>': c > 0, '<=': c <= 0, '>=': c >= 0 }[n.op];
        }
        const a = toNum(l), b = toNum(r); if (isErr(a)) return a; if (isErr(b)) return b;
        switch (n.op) {
          case '+': return a + b; case '-': return a - b; case '*': return a * b;
          case '/': return b === 0 ? ERR('#DIV/0!') : a / b;
          case '^': { const v = Math.pow(a, b); return isNaN(v) ? ERR('#NUM!') : v; }
        }
        break;
      }
      case 'fn': return this.fn(n, sheet, ev);
    }
    throw new Error('Bad node ' + n.t);
  }
  fn(n, sheet, ev) {
    const A = n.args;
    switch (n.f) {
      case 'IF': {
        const c = toBool(ev(A[0])); if (isErr(c)) return c;
        if (c) return A[1] && A[1].t !== 'missing' ? ev(A[1]) : (A[1] ? 0 : true);
        return A.length > 2 ? (A[2].t === 'missing' ? 0 : ev(A[2])) : false;
      }
      case 'AND': {
        let all = true;
        for (const a of A) for (const v of this.values(this.evalAst(a, sheet))) {
          if (isErr(v)) return v; if (v === null || typeof v === 'string') continue;
          if (!toBool(v)) all = false;
        }
        return all;
      }
      case 'SUM': {
        let s = 0;
        for (const a of A) {
          const r = this.evalAst(a, sheet);
          if (r && r.range) { for (const v of this.values(r)) { if (isErr(v)) return v; if (typeof v === 'number') s += v; } }
          else { const v = toNum(this.scalar(r)); if (isErr(v)) return v; s += v; }
        }
        return s;
      }
      case 'SUMPRODUCT': {
        const cols = A.map((a) => this.values(this.evalAst(a, sheet)));
        let s = 0;
        for (let i = 0; i < cols[0].length; i++) {
          let p = 1;
          for (const c of cols) { if (isErr(c[i])) return c[i]; p *= typeof c[i] === 'number' ? c[i] : 0; }
          s += p;
        }
        return s;
      }
      case 'OFFSET': {
        const base = this.evalAst(A[0], sheet); const dr = toNum(ev(A[1])), dc = A[2] ? toNum(ev(A[2])) : 0;
        if (isErr(dr)) return dr; if (isErr(dc)) return dc;
        return { ...base, r1: base.r1 + dr, r2: base.r2 + dr, c1: base.c1 + dc, c2: base.c2 + dc };
      }
    }
    throw new Error('Unsupported function ' + n.f);
  }
}
export { addr, parseAddr, colNum, colStr, isErr };

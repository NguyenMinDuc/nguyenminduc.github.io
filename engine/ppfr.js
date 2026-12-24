// PPFR formulation engine: the workbook's own formulas (via xl.js) + the Solver model saved in the workbook, solved with HiGHS.
import { Book, addr, parseAddr, colStr, isErr } from './xl.js?v=20261224e';

const F = 'Formular', ROWS = Array.from({ length: 30 }, (_, i) => 8 + i);

export class PPFR {
  constructor(json, highs) { this.json = json; this.book = new Book(json); this.highs = highs; }

  // --- inputs, mirroring what the workbook's controls and macros write ---
  // Copies a Nutrientes requirement column into column C, the way Macro1..Macro80 do (some skip row 6, consumption).
  useRequirementColumn(col) {
    const m = Object.values(this.json.macros).find((x) => x.col === col);
    if (!m) throw new Error('No macro copies column ' + col);
    for (const [r1, r2] of m.rows) for (let r = r1; r <= r2; r++) {
      const cell = this.json.sheets.Nutrientes[col + r];
      this.book.set('Nutrientes', 'C' + r, cell ? cell[0] : null);
    }
  }
  // Macros EMSuinos / EMPorcas: paste one energy set into Ingredientes H, BG, BH (rows 49..348) and set the radio FY1.
  // The pasted values are taken with no phytase effect (FTU = 0): the saved workbook's H for the phytase rows 333/335/344 matches that.
  useEnergy(kind) {
    const [h, bg, bh] = kind === 'suinos' ? ['FY', 'FZ', 'GA'] : ['GB', 'GC', 'GD'];
    const k = 'Ingredientes!K751', had = k in this.book.inputs, prev = this.book.inputs[k];
    this.book.set('Ingredientes', 'K751', 0);
    const vals = [];
    for (let r = 49; r <= 348; r++) for (const [to, from] of [['H', h], ['BG', bg], ['BH', bh]]) vals.push([to + r, this.book.get('Ingredientes', from + r)]);
    if (had) this.book.inputs[k] = prev; else delete this.book.inputs[k];
    for (const [a, v] of vals) this.book.inputs['Ingredientes!' + a] = v;
    this.book.set('Ingredientes', 'FY1', kind === 'suinos' ? 1 : 2);
  }
  set(sheet, cell, v) { this.book.set(sheet, cell, v); }
  // Up to 30 ingredients: {index (row in library = 47 + index), cost per kg, min g, max g}; unused slots get index 1 (blank row 48).
  useIngredients(list) {
    ROWS.forEach((_, i) => {
      const x = list[i]; const r = 5 + i;
      this.book.set('Ingredientes', 'B' + r, x ? x.index : 1);
      this.book.set('Ingredientes', 'C' + r, x ? x.cost : 0);
      this.book.set('Ingredientes', 'D' + r, x ? x.min ?? 0 : 0);
      this.book.set('Ingredientes', 'E' + r, x ? x.max ?? 10000 : 0);
    });
  }

  // --- the model ---
  num(sheet, a) { const v = this.book.get(sheet, a); if (isErr(v)) throw new Error(`${sheet}!${a} = ${v.err}`); return typeof v === 'number' ? v : Number(v) || 0; }
  coefCol(r) { // J_r's formula: which coefficient column, and how J8 enters it
    const f = String(this.json.sheets[F]['J' + r]?.[0] ?? '');
    const m = /^=\(?SUMPRODUCT\(\$E\$8:\$E\$37,\$?([A-Z]+)\$?7:\$?[A-Z]+\$?36\)(.*)$/.exec(f);
    if (m) {
      const kind = { '': 'sum', '/($J$8/1000)': 'perkg', '*$J$8)/100': 'timesJ8' }[m[2]];
      if (!kind) throw new Error(`Unknown J${r} form: ${f}`);
      return { kind, c: ROWS.map((rr) => this.num(F, m[1] + (rr - 1))) };
    }
    const q = /^=IF\(J(\d+)=0,\s*"0",\s*J(\d+)\/J(\d+)\)$/.exec(f.replace(/\s/g, '').replace('IF(J', 'IF(J'));
    if (q && q[1] === q[3]) return { kind: 'ratio', num: +q[2], den: +q[3] };
    throw new Error(`Unknown J${r} form: ${f}`);
  }
  affineInJ8(col, r) { // I_r or K_r = a + b*J8 (their formulas multiply Nutrientes values by $J$8 or not)
    this.book.set(F, 'J8', 0); const a = this.num(F, col + r);
    this.book.set(F, 'J8', 1000); const b = (this.num(F, col + r) - a) / 1000;
    delete this.book.inputs[F + '!J8']; this.book.cache.clear();
    return { a, b };
  }
  // Linear row  coef·E  (>= or <=)  rhs  for "J_r vs I_r/K_r". With fixed = false it is exact where J8 cancels and
  // otherwise uses the J8 estimate; with fixed = true the LP also holds J8 = J8g, so every row is exact.
  row(part, J8g, z, fixed) {
    const { ab: { a, b }, J, n, d } = part, t = J8g;
    if (J.kind === 'sum') return fixed ? { coef: J.c, rhs: a + b * t } : { coef: J.c.map((c, i) => c - b * z[i]), rhs: a };
    if (J.kind === 'perkg') return fixed ? { coef: J.c.map((c) => 1000 * c), rhs: (a + b * t) * t } : { coef: J.c.map((c, i) => 1000 * c - (a + b * t) * z[i]), rhs: 0 };
    if (J.kind === 'timesJ8') return fixed ? { coef: J.c.map((c) => (c * t) / 100), rhs: a + b * t }
      : Math.abs(a) < 1e-12 ? { coef: J.c.map((c) => c / 100), rhs: b } : { coef: J.c.map((c, i) => (c * t) / 100 - b * z[i]), rhs: a };
    return { coef: n.c.map((c, i) => c - (a + b * t) * d.c[i]), rhs: 0 }; // ratio: J8 cancels when both are per-kg or both plain sums
  }
  pairs() { // expand the saved Solver constraints into cell pairs
    const out = [];
    for (const [l, rel, rr] of this.json.solver.cons) {
      const [l1, l2] = l.split(':'), [r1] = rr.split(':');
      const p = parseAddr(l1), q = parseAddr(l2 || l1), s = parseAddr(r1);
      for (let k = 0; k <= q.r - p.r; k++) out.push([colStr(p.c), p.r + k, rel, colStr(s.c), s.r + k]);
    }
    return out;
  }
  // The model's pieces that do not depend on the J8 estimate (they change only when the amounts change the phytase level).
  parts() {
    const z = this.coefCol(8).c, cost = ROWS.map((r) => this.num(F, 'X' + (r - 1)));
    const lo = ROWS.map(() => 0), hi = ROWS.map(() => Infinity), rows = [];
    const lin = (k) => { const x = this.coefCol(k); if (x.kind === 'ratio') throw new Error('nested ratio'); return x; };
    for (const [lc, lr, rel, rc, rr] of this.pairs()) {
      if (rel !== '<=') throw new Error('Only <= constraints are in this workbook');
      if (lc === 'D' && rc === 'E') lo[lr - 8] = Math.max(lo[lr - 8], this.num(F, 'D' + lr));
      else if (lc === 'E' && rc === 'F') hi[lr - 8] = Math.min(hi[lr - 8], this.num(F, 'F' + lr));
      else if ((lc === 'I' && rc === 'J') || (lc === 'J' && rc === 'K')) {
        const J = this.coefCol(lr), part = { r: lr, sense: lc === 'I' ? '>=' : '<=', J, ab: this.affineInJ8(lc === 'I' ? 'I' : 'K', lr) };
        if (J.kind === 'ratio') { part.n = lin(J.num); part.d = lin(J.den); if (part.n.kind !== part.d.kind) throw new Error(`ratio J${lr}: mixed forms`); }
        rows.push(part);
      } else throw new Error(`Unexpected constraint ${lc}${lr} <= ${rc}${rr}`);
    }
    return { z, cost, lo, hi, rows };
  }
  buildLP(J8g, fixed = false) {
    const P = (this._parts ??= this.parts());
    const cons = P.rows.map((p) => ({ r: p.r, sense: p.sense, ...this.row(p, J8g, P.z, fixed) }));
    if (fixed) cons.push({ r: 8, sense: '=', coef: P.z, rhs: J8g });
    return { cost: P.cost, lo: P.lo, hi: P.hi, cons };
  }
  lpText({ cost, lo, hi, cons }) {
    const term = (c, i) => `${c >= 0 ? '+' : '-'} ${Math.abs(c).toPrecision(17)} x${i}`;
    const expr = (v) => v.map((c, i) => (c ? term(c, i) : '')).filter(Boolean).join(' ') || '0 x0';
    const L = ['Minimize', ' cost: ' + expr(cost), 'Subject To'];
    cons.forEach((c, k) => L.push(` r${c.r}_${k}: ${expr(c.coef)} ${c.sense} ${c.rhs.toPrecision(17)}`));
    L.push('Bounds'); lo.forEach((l, i) => L.push(` ${l} <= x${i} <= ${hi[i] === Infinity ? 'inf' : hi[i]}`));
    L.push('End'); return L.join('\n');
  }
  // Fixed point: amounts change J8 and the phytase level (FTU), which feed back into requirements and the phytase matrix.
  // Where a requirement grows with J8 squared (mEq/kg rows on daily-basis sets) the plain fixed point can alternate
  // between two answers; then J8 itself is searched, with every row exact for each J8 tried (refineJ8).
  solve({ maxIter = 40, tol = 1e-9 } = {}) {
    let E = ROWS.map(() => 0), J8g = this.num(F, 'K8') || 100, res, model, history = [], cycling = false;
    for (let it = 0; it < maxIter; it++) {
      ROWS.forEach((r, i) => this.book.set(F, 'E' + r, E[i]));
      // first pass starts with no phytase effect: FTU = J78*1000/J8 is 0/0 while every amount is 0
      if (it === 0) this.book.set('Ingredientes', 'K751', 0); else if (it === 1) { delete this.book.inputs['Ingredientes!K751']; this.book.cache.clear(); }
      this._parts = null;
      model = this.buildLP(J8g);
      res = this.highs.solve(this.lpText(model), { output_flag: false });
      if (res.Status !== 'Optimal') return { status: res.Status, iterations: it + 1, model };
      const En = ROWS.map((_, i) => res.Columns['x' + i]?.Primal ?? 0);
      const J8n = En.reduce((s, e, i) => s + e * this._parts.z[i], 0);
      const delta = Math.max(...En.map((e, i) => Math.abs(e - E[i])), Math.abs(J8n - J8g));
      history.push({ cost: res.ObjectiveValue, J8: J8n, delta });
      E = En; J8g = J8n;
      if (delta < tol * Math.max(1, J8n)) break;
      const h = history.length;
      if (h >= 6 && Math.abs(history[h - 1].J8 - history[h - 3].J8) < tol * Math.max(1, J8n) && Math.abs(history[h - 2].J8 - history[h - 4].J8) < tol * Math.max(1, J8n)) { cycling = true; break; }
      if (it === maxIter - 1) cycling = true;
    }
    let refined = null;
    if (cycling) { // the J8 search holds the phytase level of the current amounts; repeat until that level settles
      let seen = history.slice(-6).map((x) => x.J8);
      const tried = [];
      for (let k = 0; k < 12; k++) {
        ROWS.forEach((r, i) => this.book.set(F, 'E' + r, E[i])); this._parts = null;
        const ftu0 = this.num('Ingredientes', 'K751'), r = this.refineJ8(seen);
        if (!r) break;
        refined = r; E = r.E; model = r.model; res = r.res; seen = [r.t];
        ROWS.forEach((rr, i) => this.book.set(F, 'E' + rr, E[i]));
        history.push({ cost: r.cost, J8: r.t, delta: Math.abs(this.num('Ingredientes', 'K751') - ftu0), refine: true });
        if (Math.abs(this.num('Ingredientes', 'K751') - ftu0) <= 1e-9 * Math.max(1, ftu0)) break;
        // the phytase level can alternate between two answers too: then keep the cheaper one that the workbook accepts
        tried.push({ r, ok: this.check().length === 0, cost: this.num(F, 'K1') });
        if (k >= 2 && Math.abs(r.t - tried[k - 2].r.t) <= 1e-9 * Math.max(1, r.t)) {
          const pick = tried.slice(-2).filter((x) => x.ok).sort((a, b) => a.cost - b.cost)[0] ?? tried[k];
          ({ E, model, res } = pick.r); refined = pick.r;
          break;
        }
      }
    }
    ROWS.forEach((r, i) => this.book.set(F, 'E' + r, E[i]));
    // rc: HiGHS reduced cost of each amount (cost units per g), used for the price at which an unused ingredient enters
    const rc = ROWS.map((_, i) => res.Columns['x' + i]?.Dual ?? 0);
    return { status: 'Optimal', E, cost: this.num(F, 'K1'), history, refined: !!refined, duals: res.Rows, rc, model, check: this.check() };
  }
  // Minimises cost over J8 near where the fixed point alternated: for each J8 the LP holds J8 fixed, so it is exact.
  refineJ8(seen) {
    const at = (t) => {
      const model = this.buildLP(t, true), res = this.highs.solve(this.lpText(model), { output_flag: false });
      return res.Status === 'Optimal' ? { t, cost: res.ObjectiveValue, model, res, E: ROWS.map((_, i) => res.Columns['x' + i]?.Primal ?? 0) } : { t, cost: Infinity };
    };
    const lo0 = Math.min(...seen), hi0 = Math.max(...seen), w = Math.max(hi0 - lo0, 0.005 * hi0);
    let a = lo0 - 2 * w, b = hi0 + 2 * w, best = { cost: Infinity };
    for (let k = 0; k <= 12; k++) { const x = at(a + ((b - a) * k) / 12); if (x.cost < best.cost) best = x; }
    if (best.cost === Infinity) return null;
    a = Math.max(a, best.t - (b - a) / 12); b = Math.min(b, best.t + (b - a) / 12);
    const g = (Math.sqrt(5) - 1) / 2;
    let x1 = at(b - g * (b - a)), x2 = at(a + g * (b - a));
    for (let k = 0; k < 40 && b - a > 1e-9 * Math.max(1, best.t); k++) {
      if (x1.cost <= x2.cost) { b = x2.t; x2 = x1; x1 = at(b - g * (b - a)); } else { a = x1.t; x1 = x2; x2 = at(a + g * (b - a)); }
      for (const x of [x1, x2]) if (x.cost < best.cost) best = x;
    }
    return best;
  }
  // When no feed meets every constraint: the same model with one slack per nutrient constraint, minimising the
  // (scaled) total violation. The amounts found are written back so Excel's formulas show how close the feed gets.
  diagnose(model) {
    const { lo, hi, cons } = model;
    const bounds = lo.map((l, i) => (l > hi[i] ? i : -1)).filter((i) => i >= 0);
    if (bounds.length) return { bounds };
    const num = (c) => `${c >= 0 ? '+' : '-'} ${Math.abs(c).toPrecision(17)}`;
    const expr = (v) => v.map((c, i) => (c ? `${num(c)} x${i}` : '')).filter(Boolean).join(' ') || '0 x0';
    // each violation relative to its own size: the requirement, or for rows with rhs 0 (ratios) the row at full intake
    const full = this.fullScale();
    const w = cons.map((c) => 1 / Math.max(Math.abs(c.rhs) > 1e-12 ? Math.abs(c.rhs) : Math.max(...c.coef.map(Math.abs)) * full, 1e-9));
    const L = ['Minimize', ' v: ' + w.map((x, k) => `${num(x)} s${k}`).join(' '), 'Subject To'];
    cons.forEach((c, k) => L.push(` d${k}: ${expr(c.coef)} ${c.sense === '>=' ? '+' : '-'} 1 s${k} ${c.sense} ${c.rhs.toPrecision(17)}`));
    L.push('Bounds'); lo.forEach((l, i) => L.push(` ${l} <= x${i} <= ${hi[i] === Infinity ? 'inf' : hi[i]}`));
    L.push('End');
    const res = this.highs.solve(L.join('\n'), { output_flag: false });
    if (res.Status !== 'Optimal') return { status: res.Status };
    const E = ROWS.map((_, i) => res.Columns['x' + i]?.Primal ?? 0);
    ROWS.forEach((r, i) => this.book.set(F, 'E' + r, E[i]));
    const rows = [...new Set(cons.filter((c, k) => (res.Columns['s' + k]?.Primal ?? 0) > 1e-9).map((c) => c.r))];
    return { E, rows };
  }
  fullScale() { return this.num(F, 'K8') || 100; } // the largest feed amount: the intake limit
  // The judge: Excel's own formulas evaluate the answer against every saved Solver constraint.
  check(rtol = 1e-7) {
    const bad = [];
    for (const [lc, lr, , rc, rr] of this.pairs()) {
      const L = this.num(F, lc + lr), R = this.num(F, rc + rr);
      if (L > R + rtol * Math.max(1, Math.abs(R))) bad.push(`${lc}${lr}=${L} > ${rc}${rr}=${R}`);
    }
    return bad;
  }
}

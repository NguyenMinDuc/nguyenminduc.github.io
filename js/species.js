// The two workbooks behind the site: PPFR Suínos (v2.0) and PPFR Frango de corte (v3.0, PNL Custo Mínimo).
// Everything the app does differently per species lives here; the cells named are the workbooks' own.
import { PPFR } from '../engine/ppfr.js?v=20261224f';
import { Frango } from '../engine/frango.js?v=20261224f';
import { colNum, colStr } from '../engine/xl.js?v=20261224f';
import * as SW from './sets.js?v=20261224f';
import * as SHEET_SW from './sheet.js?v=20261224f';
import * as SHEET_FR from './sheet-frango.js?v=20261224f';

const trim = (v) => String(v ?? '').trim();
const num = (v) => (typeof v === 'number' ? v : Number(v) || 0);
const span = (a, b) => Array.from({ length: colNum(b) - colNum(a) + 1 }, (_, i) => colStr(colNum(a) + i));
const okNum = (v, lo = 0, hi = Infinity) => typeof v === 'number' && Number.isFinite(v) && v >= lo && v <= hi;
const okCalc = (calc, c) => calc.fields.every((f) => (f.options ? f.options.some(([v]) => v === c?.[f.id]) : okNum(c?.[f.id], f.min, f.max)));

// ---------- swine ----------
const SW_MINERALS = ['DG69', 'DG70', 'DG71', 'DG72', 'DG73']; // Nutrientes: Cu, Fe, Mn, Se, Zn (1 inorganic, 2 organic)
const suinos = {
  id: 'suinos', Engine: PPFR, book: 'engine/book.json', sheet: SHEET_SW,
  store: 'ppfr-suinos-v1', saved: 'ppfr-suinos-saved',
  GROUPS: SW.GROUPS, CALCS: SW.CALCS, DEFAULT_SET: SW.DEFAULT_SET,
  groupOf: SW.groupOf, familyOf: SW.familyOf, isDaily: SW.isDaily, setLabel: SW.setLabel,
  famTag: { leitoes: 'orange', mc: 'blue', f: 'pink', mi: 'green', gest: 'purple', lac: 'yellow' },
  source: () => 'Rostagno et al., 2017',
  unit: 'g', defMax: 10000, priceScale: 1000, // amounts in g (per 100 g or per day); LP cost per g
  lib: () => Array.from({ length: 300 }, (_, i) => i + 2), // dropdown index 2..301 = library rows 49..348
  ingName(get, index, lang) {
    const r = 47 + index, pt = trim(get('Ingredientes', 'B' + r));
    if (lang === 'pt') return pt;
    return trim(get('Ingredientes', (lang === 'en' ? 'G' : 'C') + (r + 743))) || pt;
  },
  libMax: (get, index) => get('Ingredientes', 'E' + (47 + index)) ?? 10000,
  nutName(get, fr, lang) { // the workbook's translation table sits 1719 rows below Nutrientes
    const pt = trim(get('Formular', 'H' + fr));
    if (lang === 'pt') return pt;
    return trim(get('Nutrientes', (lang === 'en' ? 'E' : 'D') + (fr - 2 + 1719))) || pt;
  },
  total: (get) => num(get('Formular', 'J8')), // intake: the sum of the amounts
  nutRows: [8, 168], perKgFeed: true, skipCost: [8],
  // Gráficos: P = Q / R * 100, Formular row = Gráficos row + 4; row 4 is intake against its maximum.
  chartRows: [[4, 13], [14, 27], [28, 39], [40, 57], [58, 74], [75, 87], [88, 116], [117, 140], [141, 164]], chartOff: 4, chartMaxRow: 4,
  minerals: SW_MINERALS,
  defaults(get) {
    return {
      energy: get('Ingredientes', 'FY1') === 1 ? 'suinos' : 'porcas',
      minerals: SW_MINERALS.map((a) => get('Nutrientes', a)),
      maxIntake: get('Nutrientes', 'DD2'),
    };
  },
  configure(p, st) { // the app's choices written into a fresh copy of the workbook, the way its buttons and controls do
    p.useRequirementColumn(st.set);
    const calc = SW.CALCS[st.set];
    if (calc) for (const f of calc.fields) p.set(calc.sheet, f.cell, st.calc[st.set][f.id]);
    p.useEnergy(st.energy);
    st.minerals.forEach((v, i) => p.set('Nutrientes', SW_MINERALS[i], v));
    if (SW.isDaily(st.set)) p.set('Nutrientes', 'DD2', st.maxIntake);
    p.useIngredients(st.ingredients);
  },
  encode: (st) => ({ e: st.energy === 'suinos' ? 1 : 2, ...(SW.isDaily(st.set) ? { x: st.maxIntake } : {}) }),
  decode(d) { // the settings part of a share link; false if damaged
    if (![1, 2].includes(d.e)) return false;
    const st = { energy: d.e === 1 ? 'suinos' : 'porcas' };
    if (SW.isDaily(d.s)) { if (!okNum(d.x, 200, 20000)) return false; st.maxIntake = d.x; }
    return st;
  },
};

// ---------- broilers ----------
const FR_MINERALS = ['CI61', 'CI62', 'CI63', 'CI64', 'CI65']; // Nutrientes: Cu, Fe, Mn, Se, Zn (1 inorganic, 2 organic)
const FR_PROB = ['J563', 'R563', 'Z563']; // Ingredientes: probability of success of the Z-score corn, soybean meal, corn gluten
const FR_GROUPS = [
  { id: 'm_hi', fam: 'm', cols: span('G', 'L') }, { id: 'm_hi26', fam: 'm', cols: span('M', 'P') }, { id: 'm_st', fam: 'm', cols: span('Q', 'V') },
  { id: 'f_hi', fam: 'f', cols: span('W', 'AB') }, { id: 'f_hi26', fam: 'f', cols: span('AC', 'AF') }, { id: 'f_st', fam: 'f', cols: span('AG', 'AL') },
  { id: 'a_hi', fam: 'a', cols: span('AM', 'AR') }, { id: 'a_hi26', fam: 'a', cols: span('AS', 'AV') }, { id: 'a_st', fam: 'a', cols: span('AW', 'BB') },
  { id: 'calc', fam: null, cols: span('BC', 'BF') }, // Macro49..52: columns fed by the 1-56 day calculator sheets
  { id: 'nrc', fam: 'nrc', cols: span('BG', 'BK') },
];
const FR_CALC_FAM = { BC: 'f', BD: 'f', BE: 'm', BF: 'm' };
// The four "1-56 dias" sheets: an age button per day (dia1FM..dia56MS), the temperature correction (AG25, its drop-down)
// and the temperature (AF28, its scroll bar 16..28).
const frCalc = (kind, sheet) => ({ kind, sheet, fields: [
  { id: 'c_day', cell: 'C4', min: 1, max: 56, step: 1, unit: 'days' },
  { id: 'c_corr', cell: 'AG25', options: [[1, 'no'], [2, 'yes']] },
  { id: 'c_temp', cell: 'AF28', min: 16, max: 28, step: 1, unit: '°C' },
] });
const FR_CALCS = {
  BC: frCalc('FM', '1-56 dias id. Fêmeas Des. Médio'), BD: frCalc('FS', '1-56 dias id. Fêmeas Des. Super'),
  BE: frCalc('MM', '1-56 dias id. Machos Des. Médio'), BF: frCalc('MS', '1-56 dias id. Machos Des. Super'),
};
const frGroupOf = (col) => FR_GROUPS.find((g) => g.cols.includes(col));
const nums = (s) => trim(s).match(/\d+(?:[.,]\d+)*/g) || [];
const frango = {
  id: 'frango', Engine: Frango, book: 'engine/frango.json', sheet: SHEET_FR,
  store: 'ppfr-frango-v1', saved: 'ppfr-frango-saved',
  GROUPS: FR_GROUPS, CALCS: FR_CALCS, DEFAULT_SET: 'L', // the column the saved workbook was formulated with
  groupOf: frGroupOf, familyOf: (col) => frGroupOf(col).fam ?? FR_CALC_FAM[col], isDaily: () => false,
  // Header text: Nutrientes row 3 (title, with the average weight) and row 4 (age, or the weight range for NRC).
  setLabel(col, get, t, locale) {
    const g = frGroupOf(col);
    if (g.id === 'calc') return t.calcNames[col];
    const age = trim(get(col + 4)), n = nums(age);
    if (g.id === 'nrc') { // "1.601 to 2.800 g": the dot groups thousands
      const v = n.map((x) => Number(x.replace(/[.,]/g, '')).toLocaleString(locale));
      return v.length >= 2 ? `${v[0]}–${v[1]} g` : age;
    }
    // "1,260 kg" in one header means 1.260 kg, and "0375 kg" (column AH) 0.375 kg
    const w = /Weight\s+([\d.,]+)\s*kg/i.exec(trim(get(col + 3)))?.[1];
    const kg = w && Number(w.replace(',', '.').replace(/^0(\d)/, '0.$1')).toLocaleString(locale, { minimumFractionDigits: 3, maximumFractionDigits: 3 });
    return [n.length >= 2 && `${n[0]}–${n[1]} ${t.days}`, kg && t.avgWeight.replace('{v}', kg)].filter(Boolean).join(' · ');
  },
  famTag: { m: 'blue', f: 'pink', a: 'green', nrc: 'orange' },
  source: (get, col) => (frGroupOf(col).id === 'nrc' ? (/NRC\s*\d{4}/.exec(trim(get(col + 3)))?.[0] ?? 'NRC') : 'Rostagno et al., 2024'),
  unit: '%', defMax: 100, priceScale: 1, // amounts in % of the diet; LP cost per kg
  lib(get) { // drop-down $B$45:$B$554 (index 1 = row 45): the named rows, less the Z-score SD helper rows
    const out = [];
    for (let i = 2; i <= 510; i++) { const b = trim(get('Ingredientes', 'B' + (44 + i))); if (b && !b.startsWith('SD_')) out.push(i); }
    return out;
  },
  ingName(get, index, lang) { // translations sit 544 rows below, for the library rows up to 342
    const r = 44 + index, pt = trim(get('Ingredientes', 'B' + r));
    if (lang === 'pt' || r > 342) return pt;
    return trim(get('Ingredientes', (lang === 'en' ? 'D' : 'C') + (r + 544))) || pt;
  },
  libMax: (get, index) => get('Ingredientes', 'E' + (44 + index)) ?? 100,
  nutName(get, fr, lang) { // Nutrientes row fr - 2; its translations 182 rows below (B pt, C es, D en)
    const pt = trim(get('Formular', 'H' + fr));
    if (lang === 'pt') return pt;
    return trim(get('Nutrientes', (lang === 'en' ? 'D' : 'C') + (fr - 2 + 182))) || pt;
  },
  total: () => 100, // Solver: Y38 = 100
  nutRows: [8, 173], perKgFeed: false, skipCost: [],
  chartRows: [[5, 13], [14, 27], [28, 44], [45, 70], [71, 83], [84, 104], [105, 128], [129, 152], [153, 170]], chartOff: 3, chartMaxRow: null,
  minerals: FR_MINERALS,
  defaults(get) {
    return {
      minerals: FR_MINERALS.map((a) => get('Nutrientes', a)),
      phytase: get('Ingredientes', 'FQ325'),
      prob: FR_PROB.map((a) => get('Ingredientes', a)),
      skin: null, // CorPele: off until chosen (the saved Q10 only feeds a lookup in Excel)
    };
  },
  configure(p, st) {
    p.useRequirementColumn(st.set);
    const calc = FR_CALCS[st.set];
    if (calc) {
      const c = st.calc[st.set];
      p.useCalcDay(calc.kind, c.c_day);
      p.set(calc.sheet, 'AG25', c.c_corr);
      p.set(calc.sheet, 'AF28', c.c_temp);
    }
    st.minerals.forEach((v, i) => p.set('Nutrientes', FR_MINERALS[i], v));
    p.set('Ingredientes', 'FQ325', st.phytase);
    st.prob.forEach((v, i) => p.set('Ingredientes', FR_PROB[i], v));
    p.useIngredients(st.ingredients);
    p.skin = st.skin || null;
  },
  skins: ['Low1', 'Low2', 'Medium1', 'Medium2', 'High1', 'High2'], // CorPele Q10 drop-down: A11:A16
  // Carotenoid supplements on the list: yellow (Ingredientes CU) and red (CV) pigment, rows 44 + index.
  skinMissing: (get, ings) => ['CU', 'CV'].filter((c) => !ings.some((x) => num(get('Ingredientes', c + (44 + x.index))) > 0)),
  phytaseRange: [1, 100000], probRange: [1, 99],
  encode: (st) => ({ p: st.phytase, z: st.prob, ...(st.skin ? { k: st.skin } : {}) }),
  decode(d) {
    if (!okNum(d.p, 1, 100000) || !Array.isArray(d.z) || d.z.length !== 3 || !d.z.every((v) => okNum(v, 1, 99))) return false;
    if (d.k != null && !frango.skins.includes(d.k)) return false;
    return { phytase: d.p, prob: d.z, skin: d.k ?? null };
  },
};
export const SPECIES = { suinos, frango };
export { okNum, okCalc };

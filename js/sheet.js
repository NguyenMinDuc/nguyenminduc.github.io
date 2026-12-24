// Reads the author's Google Sheet "PPFR Suínos - Base de dados" and writes its values over the workbook copy (book.json).
// Only literal cells are replaced: the workbook's formulas always stay as the author wrote them.
// Read path verified against Excel (see tests/test_sheet.mjs): gviz JSON with header and data rows fetched apart,
// because gviz drops cells whose type differs from the column's majority; CSV export for the small mixed tab.
import { colNum, colStr } from '../engine/xl.js?v=20261224f';

export const SHEET_ID = '1Akdu47L_n8nq4_z7n4GW9hgTZZgR1aoHb6U4tRFpVbw';
export const SHEET_URL = `https://docs.google.com/spreadsheets/d/${SHEET_ID}/edit`;
const base = `https://docs.google.com/spreadsheets/d/${SHEET_ID}`;
const MICRO_GID = 1639620387;

export async function gviz(sheet, range, row0, fetchFn, from = base) {
  const url = `${from}/gviz/tq?tqx=out:json&headers=0&sheet=${encodeURIComponent(sheet)}&range=${range}`;
  const res = await fetchFn(url);
  if (!res.ok) throw new Error(`${sheet} ${range}: HTTP ${res.status}`);
  const s = await res.text();
  const j = JSON.parse(s.slice(s.indexOf('(') + 1, s.lastIndexOf(')')));
  if (j.status !== 'ok') throw new Error(`${sheet} ${range}: ${j.status}`);
  const out = {};
  j.table.rows.forEach((row, i) => row.c.forEach((c, k) => { if (c && c.v !== null && c.v !== undefined) out[colStr(k + 1) + (row0 + i)] = c.v; }));
  return out;
}

function parseCSV(text) { // RFC 4180: quoted fields may hold commas, quotes ("") and newlines
  const rows = []; let row = [], f = '', q = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (q) { if (ch === '"') { if (text[i + 1] === '"') { f += '"'; i++; } else q = false; } else f += ch; }
    else if (ch === '"') q = true;
    else if (ch === ',') { row.push(f); f = ''; }
    else if (ch === '\n' || ch === '\r') { if (ch === '\r' && text[i + 1] === '\n') i++; row.push(f); rows.push(row); row = []; f = ''; }
    else f += ch;
  }
  if (f !== '' || row.length) { row.push(f); rows.push(row); }
  return rows;
}
const ptNumber = (s) => (/^-?\d+(,\d+)?(E[-+]?\d+)?$/.test(s) ? Number(s.replace(',', '.')) : s); // the sheet's locale is pt_BR

export async function csv(gid, fetchFn, from = base) {
  const res = await fetchFn(`${from}/export?format=csv&gid=${gid}`);
  if (!res.ok) throw new Error(`gid ${gid}: HTTP ${res.status}`);
  const out = {};
  parseCSV(await res.text()).forEach((r, i) => r.forEach((v, k) => { if (v !== '') out[colStr(k + 1) + (i + 1)] = ptNumber(v); }));
  return out;
}

export async function readSheet(fetchFn = fetch) {
  const [ih, id, eh, ed, mi] = await Promise.all([
    gviz('Ingredientes', 'A1:FJ3', 1, fetchFn), gviz('Ingredientes', 'A4:FJ303', 4, fetchFn),
    gviz('Exigências', 'A1:BJ5', 1, fetchFn), gviz('Exigências', 'A6:BJ166', 6, fetchFn), csv(MICRO_GID, fetchFn),
  ]);
  return { ing: { ...ih, ...id }, req: { ...eh, ...ed }, micro: mi };
}

// Sheet cells -> workbook cells: [[sheet, address, value]]. Throws if the layout is not the one the app was built for.
export function mapToWorkbook({ ing, req, micro }) {
  const out = [];
  // Ingredientes: row 3 = Excel column code, last column "Linha no Excel"; EN and ES names live in the workbook 743 rows lower.
  const lineKey = Object.keys(ing).find((a) => /^[A-Z]+1$/.test(a) && ing[a] === 'Linha no Excel');
  if (!lineKey || ing.B1 !== 'Ingrediente') throw new Error('Ingredientes: layout changed');
  const lineCol = lineKey.slice(0, -1), lastCol = colNum(lineCol);
  for (let sr = 4; sr <= 303; sr++) {
    const r = ing[lineCol + sr];
    if (r !== sr + 45) throw new Error(`Ingredientes row ${sr}: expected Excel row ${sr + 45}, found ${r}`);
    for (let c = 1; c < lastCol; c++) {
      const L = colStr(c), v = ing[L + sr] ?? null;
      if (L === 'C') out.push(['Ingredientes', 'G' + (r + 743), v]);
      else if (L === 'D') out.push(['Ingredientes', 'C' + (r + 743), v]);
      else if (/^[A-Z]{1,3}$/.test(ing[L + '3'] ?? '')) out.push(['Ingredientes', ing[L + '3'] + r, v]);
    }
  }
  // Exigências: sheet row = Nutrientes row; row 4 holds the Nutrientes column; A = row, B = name, C = unit (E), D = maximum.
  if (req.B5 !== 'Nutriente' || req.D5 !== 'Máximo') throw new Error('Exigências: layout changed');
  for (let r = 6; r <= 166; r++) {
    if (req['A' + r] !== r) throw new Error(`Exigências row ${r}: column A says ${req['A' + r]}`);
    out.push(['Nutrientes', 'B' + r, req['B' + r] ?? null], ['Nutrientes', 'E' + r, req['C' + r] ?? null], ['Nutrientes', 'D' + r, req['D' + r] ?? null]);
  }
  for (let c = colNum('E'); c <= colNum('BJ'); c++) {
    const code = req[colStr(c) + '4'];
    if (!code) throw new Error(`Exigências column ${colStr(c)}: no Excel column code`);
    for (let r = 2; r <= 166; r++) if (r !== 4) { // header rows 1..3 = Nutrientes rows 2..4; row 5 = Minimum
      const sr = r <= 4 ? r - 1 : r;
      out.push(['Nutrientes', code + r, req[colStr(c) + sr] ?? null]);
    }
    out.push(['Nutrientes', code + '4', req[colStr(c) + '3'] ?? null]);
  }
  // Microminerais: Nutrientes DE66:DP80 placed at A1.
  for (let i = 1; i <= 15; i++) for (let k = 1; k <= 12; k++) out.push(['Nutrientes', colStr(colNum('DE') + k - 1) + (65 + i), micro[colStr(k) + i] ?? null]);
  return out;
}

const blank = (v) => v === null || v === undefined || (typeof v === 'string' && v.trim() === '');
const same = (a, b) => (blank(a) && blank(b)) || a === b
  || (typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) <= 1e-12 * Math.max(1, Math.abs(b)))
  || (typeof a === 'string' && typeof b === 'string' && a.replace(/\s+/g, ' ').trim() === b.replace(/\s+/g, ' ').trim());

// Writes the sheet's values into json.sheets (formula cells untouched). Returns the cells whose value changed.
export function applyToBook(json, cells) {
  const changed = [];
  for (const [s, a, v] of cells) {
    const cell = json.sheets[s][a];
    if (cell && typeof cell[0] === 'string' && cell[0].startsWith('=') && cell[0].length > 1) continue;
    const old = cell ? cell[0] : null;
    if (same(old, v)) continue;
    changed.push({ sheet: s, cell: a, from: old, to: v });
    if (blank(v)) delete json.sheets[s][a]; else json.sheets[s][a] = [v];
  }
  return changed;
}

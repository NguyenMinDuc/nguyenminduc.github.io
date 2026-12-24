// Reads the author's Google Sheet "PPFR Frango de corte - Base de dados" and maps it onto the broiler workbook (frango.json).
// As for swine (sheet.js): only literal cells are replaced; the workbook's formulas always stay as the author wrote them.
import { colNum, colStr } from '../engine/xl.js?v=20261224f';
import { gviz, csv } from './sheet.js?v=20261224f';

export const SHEET_ID = '1vHkvbd4PpXM1akde5rw5RmRV1RV-01GRZmpP_myNBlA';
const base = `https://docs.google.com/spreadsheets/d/${SHEET_ID}`;
const GID = { micro: 193000583, skin: 887621317 };

export async function readSheet(fetchFn = fetch) {
  const [ih, id, eh, ed, mi, sk] = await Promise.all([
    gviz('Ingredientes', 'A1:FS3', 1, fetchFn, base), gviz('Ingredientes', 'A4:FS513', 4, fetchFn, base),
    gviz('Exigências', 'A1:BG5', 1, fetchFn, base), gviz('Exigências', 'A6:BG171', 6, fetchFn, base),
    csv(GID.micro, fetchFn, base), csv(GID.skin, fetchFn, base),
  ]);
  return { ing: { ...ih, ...id }, req: { ...eh, ...ed }, micro: mi, skin: sk };
}

// Sheet cells -> workbook cells: [[sheet, address, value]]. Throws if the layout is not the one the app was built for.
export function mapToWorkbook({ ing, req, micro, skin }) {
  const out = [];
  // Ingredientes: sheet row = Excel row - 41 (Excel 45..554); row 3 = Excel column; EN and ES names 544 rows lower (D, C).
  const lineKey = Object.keys(ing).find((a) => /^[A-Z]+1$/.test(a) && ing[a] === 'Linha no Excel');
  if (!lineKey || ing.B1 !== 'Ingrediente') throw new Error('Ingredientes: layout changed');
  const lineCol = lineKey.slice(0, -1), lastCol = colNum(lineCol);
  for (let sr = 4; sr <= 513; sr++) {
    const r = ing[lineCol + sr];
    if (r !== sr + 41) throw new Error(`Ingredientes row ${sr}: expected Excel row ${sr + 41}, found ${r}`);
    for (let c = 1; c < lastCol; c++) {
      const L = colStr(c), v = ing[L + sr] ?? null, head = ing[L + '1'];
      if (head === 'Ingredient (EN)') out.push(['Ingredientes', 'D' + (r + 544), v]);
      else if (head === 'Ingrediente (ES)') out.push(['Ingredientes', 'C' + (r + 544), v]);
      else if (/^[A-Z]{1,3}$/.test(ing[L + '3'] ?? '')) out.push(['Ingredientes', ing[L + '3'] + r, v]);
    }
  }
  // Exigências: sheet row = Nutrientes row from 6 on; A row, B name, C EN and D ES names (182 rows lower), E unit, F maximum.
  // Requirement columns from G: row 4 holds the Nutrientes column; rows 1..3 = Nutrientes rows 3..5.
  if (req.B5 !== 'Nutriente' || req.F5 !== 'Máximo') throw new Error('Exigências: layout changed');
  for (let r = 6; r <= 171; r++) {
    if (req['A' + r] !== r) throw new Error(`Exigências row ${r}: column A says ${req['A' + r]}`);
    out.push(['Nutrientes', 'B' + r, req['B' + r] ?? null], ['Nutrientes', 'D' + (r + 182), req['C' + r] ?? null], ['Nutrientes', 'C' + (r + 182), req['D' + r] ?? null],
      ['Nutrientes', 'E' + r, req['E' + r] ?? null], ['Nutrientes', 'D' + r, req['F' + r] ?? null]);
  }
  for (let c = colNum('G'); c <= colNum('BG'); c++) {
    const code = req[colStr(c) + '4'];
    if (!code) throw new Error(`Exigências column ${colStr(c)}: no Excel column code`);
    for (let r = 1; r <= 171; r++) if (r !== 4 && r !== 5) out.push(['Nutrientes', code + (r <= 3 ? r + 2 : r), req[colStr(c) + r] ?? null]);
  }
  // Microminerais: Nutrientes BU55:CI66 placed at A1. Cor da pele: CorPele A1:X4 at the same place.
  for (let i = 1; i <= 12; i++) for (let k = 1; k <= 15; k++) out.push(['Nutrientes', colStr(colNum('BU') + k - 1) + (54 + i), micro[colStr(k) + i] ?? null]);
  for (let i = 1; i <= 4; i++) for (let k = 1; k <= colNum('X'); k++) out.push(['CorPele', colStr(k) + i, skin[colStr(k) + i] ?? null]);
  return out;
}

// The live broiler Google Sheet, read the app's way, must hold the workbook's values: every mapped cell is compared.
import { readFileSync } from 'fs';
import { readSheet, mapToWorkbook } from '../js/sheet-frango.js';
import { applyToBook } from '../js/sheet.js';
const json = JSON.parse(readFileSync(new URL('../engine/frango.json', import.meta.url)));
const t = Date.now();
const cells = mapToWorkbook(await readSheet());
const formulas = cells.filter(([s, a]) => String(json.sheets[s][a]?.[0] ?? '').startsWith('=')).length;
const changed = applyToBook(json, cells);
console.log(`read in ${Date.now() - t} ms; mapped ${cells.length} cells (${formulas} are workbook formulas, kept); values that differ from the workbook: ${changed.length}`);
changed.slice(0, 20).forEach((c) => console.log(' ', c));
process.exit(changed.length ? 1 : 0);

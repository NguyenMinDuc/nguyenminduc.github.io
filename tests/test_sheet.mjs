// The live Google Sheet, read the app's way, must hold the workbook's values: every mapped cell is compared.
import { readFileSync } from 'fs';
import { readSheet, mapToWorkbook, applyToBook } from '../js/sheet.js';
const json = JSON.parse(readFileSync(new URL('../engine/book.json', import.meta.url)));
const t = Date.now();
const cells = mapToWorkbook(await readSheet());
const formulas = cells.filter(([s, a]) => String(json.sheets[s][a]?.[0] ?? '').startsWith('=')).length;
const changed = applyToBook(json, cells);
console.log(`read in ${Date.now() - t} ms; mapped ${cells.length} cells (${formulas} are workbook formulas, kept); values that differ from the workbook: ${changed.length}`);
changed.slice(0, 15).forEach((c) => console.log(' ', c));
const cols = new Set(cells.filter(([s]) => s === 'Nutrientes').map(([, a]) => a.match(/^[A-Z]+/)[0]));
console.log('Nutrientes columns covered:', [...cols].length, [...cols].slice(0, 4).join(','), '...', [...cols].slice(-4).join(','));
process.exit(changed.length ? 1 : 0);

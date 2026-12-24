import loadHighs from '../vendor/highs.mjs?v=20261224e';
import { readSheet, mapToWorkbook, applyToBook } from './sheet.js?v=20261224e';
import { tr, LANGS, LOCALE, fill } from './i18n.js?v=20261224e';
import { SPECIES, okNum, okCalc } from './species.js?v=20261224e';
import { run, stricter, enteringPrice, guessPrice, costOf } from './run.js?v=20261224e';

const $ = (s, el = document) => el.querySelector(s);
const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
const MINERALS = ['cu', 'fe', 'mn', 'se', 'zn']; // the species' mineral source cells, in this order (see species.js)
const LANG = 'ppfr-lang';

// SP: the species on this page (?a=suinos or ?a=frango; none: the choice screen). Its groups, cells and names: species.js.
let SP = null, LIB = [], GROUPS, CALCS, groupOf, familyOf, isDaily, setLabel;
let json, highs, book, state, last = null, stale = true, lang;
const t = () => tr(lang, SP?.id);
const loc = () => LOCALE[lang];
function useSpecies(id) {
  SP = SPECIES[id];
  ({ GROUPS, CALCS, groupOf, familyOf, isDaily, setLabel } = SP);
}

// ---------- numbers ----------
function parseNum(s) {
  s = String(s ?? '').trim().replace(/\s/g, '');
  if (s === '') return null;
  const c = s.lastIndexOf(','), d = s.lastIndexOf('.');
  if (c >= 0 && d >= 0) s = c > d ? s.replace(/\./g, '').replace(',', '.') : s.replace(/,/g, '');
  else if (c >= 0) s = s.replace(',', '.');
  const n = Number(s);
  return Number.isFinite(n) ? n : NaN;
}
const fmt = (v, d) => (typeof v === 'number' && Number.isFinite(v) ? v.toLocaleString(loc(), { minimumFractionDigits: d, maximumFractionDigits: d }) : '');
function auto(v) { // table figures: digits by magnitude, like the workbook's display
  if (typeof v !== 'number' || !Number.isFinite(v)) return v == null ? '' : String(v);
  const a = Math.abs(v);
  return fmt(v, a === 0 ? 0 : a >= 1000 ? 0 : a >= 100 ? 1 : a >= 1 ? 2 : a >= 0.01 ? 3 : 4);
}
const plain = (v) => (v == null || Number.isNaN(v) ? '' : v.toLocaleString(loc(), { useGrouping: false, maximumFractionDigits: 6 }));

// ---------- workbook lookups ----------
const cell = (s, a) => book.get(s, a);
const trim = (v) => String(v ?? '').trim();
const ingName = (index, l = lang) => SP.ingName(cell, index, l);
const nutName = (fr) => SP.nutName(cell, fr, lang);
const fold = (s) => s.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();

// ---------- state ----------
function defaults() { // always from the workbook as saved, never from a solved copy
  const pristine = new SP.Engine(json, null).book, cell = (s, a) => pristine.get(s, a), ings = [];
  for (let r = 5; r <= 34; r++) {
    const index = cell('Ingredientes', 'B' + r);
    if (index > 1) ings.push({ index, cost: cell('Ingredientes', 'C' + r), min: cell('Ingredientes', 'D' + r) ?? 0, max: cell('Ingredientes', 'E' + r) ?? SP.defMax });
  }
  const calc = {};
  for (const [col, c] of Object.entries(CALCS)) calc[col] = Object.fromEntries(c.fields.map((f) => [f.id, cell(c.sheet, f.cell)]));
  return {
    v: 1, species: SP.id, set: SP.DEFAULT_SET, calc, ingredients: ings,
    ...SP.defaults(cell), batch: cell('Ficha de Mistura', 'D5') ?? 1000,
  };
}
function load() {
  const d = defaults();
  try {
    const s = JSON.parse(localStorage.getItem(SP.store));
    if (s && s.v === 1) { delete s.lang; return { ...d, ...s, species: SP.id, calc: { ...d.calc, ...s.calc } }; }
  } catch {}
  return d;
}
function loadLang() { // one language for the whole site; older visits kept it in the swine state
  let l = null;
  try { l = localStorage.getItem(LANG) || JSON.parse(localStorage.getItem(SPECIES.suinos.store))?.lang; } catch {}
  return LANGS[l] ? l : navigator.language?.startsWith('es') ? 'es' : navigator.language?.startsWith('en') ? 'en' : 'pt';
}
const save = () => { try { localStorage.setItem(SP.store, JSON.stringify(state)); } catch {} };
function touch() { save(); if (!stale) { stale = true; markStale(); } }

// ---------- formulate ----------
function validate() {
  const noPrice = state.ingredients.filter((x) => x.cost == null || Number.isNaN(x.cost));
  if (noPrice.length) return fill(t().noPrice, { x: noPrice.map((x) => ingName(x.index)).join(', ') });
  const miss = state.skin ? SP.skinMissing(cell, state.ingredients) : [];
  if (miss.length) return t().skinMissing[miss.length === 2 ? 'both' : miss[0]];
  return null;
}
function formulate() {
  const err = validate();
  if (err) { renderResult({ error: err }); return; }
  const st = structuredClone(state); // the inputs this result belongs to: saving, sharing and the Costs tab use them
  const { p, s } = run(json, highs, st);
  book = p.book; // the result screens read the workbook in its solved state
  const out = { s, p, st, set: st.set, daily: isDaily(st.set), total: SP.total(p.book.get.bind(p.book)) };
  if (s.status !== 'Optimal') out.diag = p.diagnose(s.model);
  last = out; stale = false;
  renderResult(out);
}

// ---------- share link: the inputs travel in the URL hash, nothing is sent anywhere ----------
function shareURL() {
  const st = last.st, d = { ...(SP.id === 'frango' ? { a: 'f' } : {}), s: st.set, m: st.minerals, b: st.batch, i: st.ingredients.map((x) => [x.index, x.cost, x.min, x.max]), ...SP.encode(st) };
  if (CALCS[st.set]) d.c = st.calc[st.set];
  return location.href.split('#')[0] + '#f=' + btoa(JSON.stringify(d)).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}
function readHash() { // the link's data, or null (no link) or false (damaged); links without "a" are swine links
  const m = /^#f=([\w-]+)$/.exec(location.hash);
  if (!m) return null;
  try { const d = JSON.parse(atob(m[1].replace(/-/g, '+').replace(/_/g, '/'))); return d && typeof d === 'object' ? d : false; } catch { return false; }
}
const hashSpecies = (d) => (d ? (d.a === 'f' ? 'frango' : 'suinos') : null);
function fromHash() { // null: no link; false: a damaged link; else the inputs it carries, checked like typed ones
  const d = readHash();
  if (d === null) return null;
  history.replaceState(null, '', location.pathname + location.search);
  if (!d || hashSpecies(d) !== SP.id) return false;
  const ok = groupOf(d.s) && Array.isArray(d.m) && d.m.length === 5 && d.m.every((v) => v === 1 || v === 2)
    && Array.isArray(d.i) && d.i.length <= 30 && d.i.every((x) => Array.isArray(x) && LIB.includes(x[0]) && okNum(x[1]) && okNum(x[2]) && okNum(x[3]) && x[3] >= x[2]);
  const extra = ok && SP.decode(d);
  if (!extra) return false;
  const st = { set: d.s, minerals: d.m, ingredients: d.i.map(([index, cost, min, max]) => ({ index, cost, min, max })), ...extra };
  if (okNum(d.b, 1e-9, 1e9)) st.batch = d.b;
  const calc = CALCS[d.s];
  if (calc) {
    if (!okCalc(calc, d.c)) return false;
    st.calc = { ...state.calc, [d.s]: Object.fromEntries(calc.fields.map((f) => [f.id, d.c[f.id]])) };
  }
  return st;
}
async function copyLink() {
  const url = shareURL();
  try { await navigator.clipboard.writeText(url); toast(t().linkCopied); } catch { prompt(t().linkShow, url); }
}
let toastTimer;
function toast(msg) {
  const el = $('#toast'); el.hidden = false; el.textContent = msg;
  clearTimeout(toastTimer); toastTimer = setTimeout(() => { el.hidden = true; }, 4500);
}

// ---------- saved formulas (this browser only) ----------
function readSaved() { try { const a = JSON.parse(localStorage.getItem(SP.saved)); return Array.isArray(a) ? a.filter((f) => groupOf(f.set)) : []; } catch { return []; } }
function writeSaved(a) { try { localStorage.setItem(SP.saved, JSON.stringify(a)); } catch {} }
function saveFormula() {
  const { s, st, p, total } = last, L = t();
  const items = st.ingredients.map((x, i) => [x.index, (s.E[i] / total) * 100]).filter(([, pct]) => pct > 1e-9);
  const inputs = st;
  const list = readSaved();
  list.unshift({ id: Date.now().toString(36), name: setLabel(st.set, (a) => p.book.get('Nutrientes', a), L, loc()), date: Date.now(), set: st.set, per100: num(p.book.get('Formular', 'I1')), items, st: inputs });
  writeSaved(list); renderSaved(); refreshCompare(); toast(L.savedOk);
}
function renderSaved() {
  const L = t(), list = readSaved();
  $('#saved').hidden = !list.length;
  $('#saved-count').textContent = list.length ? String(list.length) : '';
  $('#saved-list').innerHTML = list.map((f) => `<li data-id="${esc(f.id)}">
      <input class="saved-name" value="${esc(f.name)}" maxlength="80" aria-label="${esc(L.nameLabel)}">
      <span class="saved-meta">${esc(L.g[groupOf(f.set).id])} · <span class="fig">${fmt(f.per100, 2)}</span> ${esc(L.costPer100)} · ${esc(new Date(f.date).toLocaleDateString(loc()))}</span>
      <span class="saved-act"><button type="button" class="link" data-open>${esc(L.open)}</button><button type="button" class="link" data-del>${esc(L.del)}</button></span></li>`).join('');
}

// ---------- rendering: setup column ----------
const segs = (name, opts, cur, attrs = '') => opts.map(([v, txt]) => `<label><input type="radio" name="${name}" value="${v}"${cur === v ? ' checked' : ''}${attrs}><span>${esc(txt)}</span></label>`).join('');
function numField(id, label, v, [min, max], unit, attrs = '') {
  return `<div class="field"><label class="label" for="${id}">${esc(label)}</label><div class="num"><input id="${id}" inputmode="decimal" value="${esc(plain(v))}" aria-describedby="${id}-r" data-min="${min}" data-max="${max}"${attrs}><span class="unit">${esc(unit)}</span></div><span class="range" id="${id}-r">${fmt(min, 0)}–${fmt(max, 0)}</span></div>`;
}
function renderAnimal() {
  const L = t(), get = (a) => cell('Nutrientes', a);
  const opts = GROUPS.map((g) => `<optgroup label="${esc(L.g[g.id])}">${g.cols.map((c) =>
    `<option value="${c}"${c === state.set ? ' selected' : ''}>${esc(setLabel(c, get, L, loc()))}</option>`).join('')}</optgroup>`).join('');
  const daily = isDaily(state.set), calc = CALCS[state.set];
  const fields = calc ? calc.fields.map((f) => {
    const v = state.calc[state.set][f.id], id = 'f-' + f.id;
    if (f.options) return `<div class="field"><span class="label" id="${id}">${esc(L[f.id])}</span><div class="seg" role="radiogroup" aria-labelledby="${id}">${f.options.map(([val, k]) =>
      `<label><input type="radio" name="${id}" data-calc="${f.id}" value="${val}"${v === val ? ' checked' : ''}><span>${esc(L[k])}</span></label>`).join('')}</div></div>`;
    const sc = f.scale || 1, shown = v / sc, dec = sc === 100 ? 2 : sc === 10 ? 1 : 0;
    return `<div class="field"><label class="label" for="${id}">${esc(L[f.id])}</label><div class="num"><input id="${id}" inputmode="decimal" data-calc="${f.id}" value="${esc(plain(shown))}" aria-describedby="${id}-r"><span class="unit">${esc(f.unit === 'days' ? L.days : f.unit)}</span></div><span class="range" id="${id}-r">${fmt(f.min / sc, dec)}–${fmt(f.max / sc, dec)}</span></div>`;
  }).join('') : '';
  const ref = get(state.set + '6');
  const minerals = `<table class="minerals"><caption>${esc(L.minerals)}</caption><tbody>${MINERALS.map((m, i) => `<tr><th scope="row">${esc(L[m])}</th><td><div class="seg" role="radiogroup" aria-label="${esc(L[m])}">
        ${segs('min-' + m, [[1, L.inorganic], [2, L.organic]], state.minerals[i], ` data-mineral="${i}"`)}</div></td></tr>`).join('')}</tbody></table>`;
  const settings = SP.id === 'suinos'
    ? `<div class="field"><span class="label" id="en-l">${esc(L.energy)}</span><div class="seg" role="radiogroup" aria-labelledby="en-l">
        ${segs('energy', [['suinos', L.energySwine], ['porcas', L.energySows]], state.energy)}</div></div>${minerals}`
    : `${minerals}<div class="grid">${numField('phytase', L.phytase, state.phytase, SP.phytaseRange, 'FTU/g')}</div>
      <fieldset class="calc"><legend>${esc(L.prob)}</legend><div class="grid">${L.probNames.map((n, i) => numField('prob-' + i, n, state.prob[i], SP.probRange, '%', ` data-prob="${i}"`)).join('')}</div>
      <p class="note">${esc(L.probNote)}</p></fieldset>`;
  $('#animal').innerHTML = `
    <div class="field wide"><label class="label" for="set">${esc(L.requirement)}</label>
      <select id="set">${opts}</select>
      <p class="meta">${esc(daily ? L.basisDaily : L.basisDiet)} · ${esc(L.source)}: ${esc(SP.source(get, state.set))} · Excel <span class="code">Nutrientes!${state.set}</span></p></div>
    ${calc ? `<fieldset class="calc"><legend>${esc(L.calcInputs)}</legend><div class="grid">${fields}</div></fieldset>` : ''}
    ${SP.skins ? `<div class="field wide"><label class="label" for="skin">${esc(L.skin)}</label>
      <select id="skin"><option value="">${esc(L.skinOff)}</option>${SP.skins.map((k) => `<option value="${k}"${state.skin === k ? ' selected' : ''}>${esc(L.skinNames[k])}</option>`).join('')}</select>
      <p class="meta">${esc(L.skinNote)}</p></div>` : ''}
    ${daily ? `<div class="field"><label class="label" for="maxIntake">${esc(L.maxIntake)}</label><div class="num"><input id="maxIntake" inputmode="decimal" value="${esc(plain(state.maxIntake))}" aria-describedby="maxIntake-r"><span class="unit">${esc(L.amountUnitDay)}</span></div><span class="range" id="maxIntake-r">${fmt(200, 0)}–${fmt(20000, 0)} · ${esc(fill(L.maxIntakeHint, { v: fmt(ref, 0) }))}</span></div>` : ''}
    <details class="settings"><summary>${esc(L.settings)}</summary>${settings}</details>`;
  checkFields();
}

function rangeError(input, min, max) {
  const v = parseNum(input.value), bad = v === null || Number.isNaN(v) || v < min || v > max;
  input.setAttribute('aria-invalid', bad);
  const r = input.closest('.field')?.querySelector('.range');
  if (r) r.dataset.err = bad ? fill(t().outOfRange, { a: fmt(min, 0), b: fmt(max, 0) }) : '';
  return bad;
}
function checkFields() {
  const calc = CALCS[state.set];
  if (calc) for (const f of calc.fields) if (!f.options) { const el = $('#f-' + f.id); if (el) rangeError(el, f.min / (f.scale || 1), f.max / (f.scale || 1)); }
  const mi = $('#maxIntake'); if (mi) rangeError(mi, 200, 20000);
  document.querySelectorAll('#animal [data-min]').forEach((el) => rangeError(el, +el.dataset.min, +el.dataset.max));
}
function fieldsOk() { return !document.querySelector('#animal [aria-invalid="true"]'); }

function renderIngredients() {
  const L = t(), n = state.ingredients.length;
  $('#ing-count').textContent = fill(L.of30, { n });
  $('#ing-body').innerHTML = state.ingredients.map((x, i) => {
    const name = ingName(x.index);
    return `<tr data-i="${i}">
      <th scope="row"><span class="ing-name">${esc(name)}</span></th>
      <td><input inputmode="decimal" data-k="cost" value="${esc(plain(x.cost))}" aria-label="${esc(L.price + ' ' + L.perKg + ': ' + name)}" placeholder="0,00"></td>
      <td><input inputmode="decimal" data-k="min" value="${esc(plain(x.min))}" aria-label="${esc(`${L.min} ${SP.unit}: ${name}`)}"></td>
      <td><input inputmode="decimal" data-k="max" value="${esc(plain(x.max))}" aria-label="${esc(`${L.max} ${SP.unit}: ${name}`)}"></td>
      <td><button class="icon" data-remove="${i}" aria-label="${esc(fill(L.remove, { x: name }))}"><svg viewBox="0 0 16 16" aria-hidden="true"><path d="M4 4l8 8M12 4l-8 8"/></svg></button></td></tr>`;
  }).join('');
  const add = $('#add');
  add.disabled = n >= 30; add.placeholder = n >= 30 ? L.full : fill(L.searchPh, { n: LIB.length });
}

// ---------- ingredient search (combobox) ----------
let matches = [], active = -1;
function search(q) {
  const f = fold(q.trim());
  matches = f ? LIB.filter((i) => ['pt', 'en', 'es'].some((l) => fold(ingName(i, l)).includes(f))).slice(0, 40) : [];
  active = matches.length ? 0 : -1;
  const list = $('#add-list'), add = $('#add');
  list.innerHTML = matches.length ? matches.map((i, k) => `<li role="option" id="opt-${i}" data-index="${i}" aria-selected="${k === active}">${esc(ingName(i))}</li>`).join('')
    : f ? `<li class="none" role="presentation">${esc(t().noMatch)}</li>` : '';
  list.hidden = !f; add.setAttribute('aria-expanded', !!f);
  add.setAttribute('aria-activedescendant', active >= 0 ? 'opt-' + matches[active] : '');
}
function pick(index) {
  if (state.ingredients.length >= 30) return;
  state.ingredients.push({ index, cost: null, min: 0, max: SP.libMax(cell, index) });
  $('#add').value = ''; search(''); renderIngredients(); touch();
  const rows = document.querySelectorAll('#ing-body tr'); rows[rows.length - 1]?.querySelector('input')?.focus();
}

// ---------- rendering: result column ----------
function tagSVG() { // a panel ear tag: neck with the stud through its hole, rounded body
  return `<svg class="tag-shape" viewBox="0 0 360 240" aria-hidden="true" preserveAspectRatio="none"><path fill-rule="evenodd" d="M180 0A30 30 0 0 1 210 30V40H322A38 38 0 0 1 360 78V202A38 38 0 0 1 322 240H38A38 38 0 0 1 0 202V78A38 38 0 0 1 38 40H150V30A30 30 0 0 1 180 0Z"/><path class="rim" fill="none" d="M42 50H318A30 30 0 0 1 348 80V200A30 30 0 0 1 318 228H42A30 30 0 0 1 12 200V80A30 30 0 0 1 42 50Z"/><circle class="stud" cx="180" cy="28" r="15"/><circle class="stud-core" cx="180" cy="28" r="7"/></svg>`;
}
function constraintRows(p) {
  const m = new Map();
  for (const [lc, lr, , rc] of p.pairs()) {
    if (lc === 'I' && rc === 'J') (m.get(lr) || m.set(lr, {}).get(lr)).min = true;
    if (lc === 'J' && rc === 'K') (m.get(lr) || m.set(lr, {}).get(lr)).max = true;
  }
  return m;
}
const near = (a, b) => Math.abs(a - b) <= 1e-6 * Math.max(1, Math.abs(b));
const num = (v) => (typeof v === 'number' ? v : Number(v) || 0);

function renderResult(r) {
  const L = t(), box = $('#result');
  box.classList.remove('is-stale');
  if (r.error) { box.innerHTML = `<div class="alert" role="alert"><p>${esc(r.error)}</p></div>`; return; }
  const { s, p, set, daily } = r, fam = familyOf(set);
  const label = setLabel(set, (a) => cell('Nutrientes', a), L, loc());
  const J8 = r.total;
  const optimal = s.status === 'Optimal';
  const tag = optimal ? `
    <figure class="tag tag--${SP.famTag[fam]}" aria-label="${esc(L.costPer100)}: ${esc(fmt(num(cell('Formular', 'I1')), 2))}">
      ${tagSVG()}
      <div class="tag-ink">
        <span class="tag-fam">${esc(L.tagShort[fam])}</span>
        <span class="tag-num">${fmt(num(cell('Formular', 'I1')), 2)}</span>
        <span class="tag-unit">${esc(L.costPer100)}</span>
      </div>
    </figure>` : '';
  const facts = optimal ? `<dl class="facts">
      <div><dt>${esc(L.requirement)}</dt><dd>${esc(L.g[groupOf(set).id])}<br>${esc(label)}</dd></div>
      ${daily ? `<div><dt>${esc(L.intake)}</dt><dd class="fig">${fmt(J8, 0)} <small>${esc(L.intakeDay)}</small></dd></div>
      <div><dt>${esc(L.costDay)}</dt><dd class="fig">${fmt(s.cost, 2)}</dd></div>` :
      `<div><dt>${esc(L.costPerKg)}</dt><dd class="fig">${fmt(num(cell('Formular', 'I1')) / 100, 4)}</dd></div>`}
      ${s.skin ? `<div><dt>${esc(L.skin)}</dt><dd>${esc(L.skinNames[s.skin.color])}<br>${esc(fill(L.skinSupp, { y: fmt(s.skin.yellow, 0), r: fmt(s.skin.red, 0), f: fmt(s.skin.feed, 1) }))}</dd></div>` : ''}
    </dl>` : '';
  let body = '';
  if (!optimal) body = diagnosis(r);
  else body = `
    <div class="tabs" role="tablist" aria-label="${esc(L.result)}">
      ${[['formula', L.tabFormula], ['mix', L.tabMix], ['nutrients', L.tabNutrients], ['charts', L.tabCharts], ['costs', L.tabCosts]].map(([id, s], k) =>
        `<button role="tab" id="tab-${id}" aria-controls="panel-${id}" aria-selected="${k === 0}" tabindex="${k === 0 ? 0 : -1}">${esc(s)}</button>`).join('')}
    </div>
    <section role="tabpanel" id="panel-formula" aria-labelledby="tab-formula">${formulaTable(r)}</section>
    <section role="tabpanel" id="panel-mix" aria-labelledby="tab-mix" hidden>${mixTable(r)}</section>
    <section role="tabpanel" id="panel-nutrients" aria-labelledby="tab-nutrients" hidden>${nutrientTable(r)}</section>
    <section role="tabpanel" id="panel-charts" aria-labelledby="tab-charts" hidden>${charts(r)}</section>
    <section role="tabpanel" id="panel-costs" aria-labelledby="tab-costs" hidden${r.costs ? '' : ' data-pending'}>${costsPanel(r)}</section>`;
  const actions = optimal ? `<div class="actions">
      <button type="button" class="act" id="save"><svg viewBox="0 0 16 16" aria-hidden="true"><path d="M4 1.8h8v12.4l-4-3-4 3z"/></svg><span class="act-t">${esc(L.save)}</span></button>
      <button type="button" class="act" id="share"><svg viewBox="0 0 16 16" aria-hidden="true"><path d="M6.6 9.4l2.8-2.8M7.2 4.4l1-1a2.6 2.6 0 0 1 3.7 3.7l-1 1M8.8 11.6l-1 1a2.6 2.6 0 0 1-3.7-3.7l1-1"/></svg><span class="act-t">${esc(L.share)}</span></button>
      <button type="button" class="act" id="print"><svg viewBox="0 0 16 16" aria-hidden="true"><path d="M4 6V1.5h8V6M4 12H2.5V6.5h11V12H12M4.5 9.5h7v5h-7z"/></svg><span class="act-t">${esc(L.print)}</span></button></div>` : '';
  box.innerHTML = `${actions}<div class="result-head">${tag}${facts}</div><p class="stale-note" aria-live="polite">${esc(L.stale)}</p>${body}
    <p class="print-only print-id">${esc(L.identification)}: ${esc(L.g[groupOf(set).id])} · ${esc(label)} · ${esc(fill(L.printedOn, { d: new Date().toLocaleString(loc()) }))}</p>`;
  if (optimal) {
    const tg = $('.tag', box);
    if (!matchMedia('(prefers-reduced-motion: reduce)').matches) { tg.classList.add('is-applied'); tg.addEventListener('animationend', () => tg.classList.remove('is-applied'), { once: true }); }
  }
}

let compareId = null;
const signed = (v, d) => (Math.abs(v) < 0.5 * 10 ** -d ? fmt(0, d) : (v > 0 ? '+' : '−') + fmt(Math.abs(v), d));
function formulaTable({ s, st, daily, total }) {
  const L = t(), J8 = total, saved = readSaved(), cmp = saved.find((f) => f.id === compareId), amt = SP.unit !== '%'; // broilers: amounts are already %
  const rows = st.ingredients.map((x, i) => ({ x, i, e: s.E[i] })).filter((o) => o.e > 1e-9).sort((a, b) => b.e - a.e);
  const lo = s.model.lo, hi = s.model.hi;
  const maxPct = Math.max(...rows.map((o) => o.e / J8 * 100), 1);
  const was = new Map(); for (const [index, pct] of cmp?.items ?? []) was.set(index, (was.get(index) ?? 0) + pct);
  const gone = cmp ? [...was].filter(([index]) => !rows.some((o) => o.x.index === index)).sort((a, b) => b[1] - a[1]) : [];
  const cmpCells = (index, pct) => (cmp ? `<td class="n fig was">${fmt(was.get(index) ?? 0, 3)}</td><td class="n fig diff${Math.abs(pct - (was.get(index) ?? 0)) < 5e-4 ? ' zero' : ''}">${signed(pct - (was.get(index) ?? 0), 3)}</td>` : '');
  const select = saved.length ? `<div class="field inline compare"><label class="label" for="compare">${esc(L.compareWith)}</label>
      <select id="compare"><option value="">${esc(L.compareNone)}</option>${saved.map((f) => `<option value="${esc(f.id)}"${f.id === compareId ? ' selected' : ''}>${esc(f.name)}</option>`).join('')}</select></div>` : '';
  const per100 = num(cell('Formular', 'I1'));
  return `${select}<table class="data formula${cmp ? ' cmp' : ''}"><thead><tr><th scope="col">${esc(L.ingredient)}</th><th scope="col" class="n">${esc(L.inclusion)}</th>
    ${amt ? `<th scope="col" class="n opt">${esc(L.amount)} <small>${esc(daily ? L.amountUnitDay : L.amountUnitDiet)}</small></th>` : ''}<th scope="col" class="n opt">${esc(L.perKg)}</th>
    ${cmp ? `<th scope="col" class="n">${esc(L.savedCol)} <small>%</small></th><th scope="col" class="n">${esc(L.diffCol)}</th>` : ''}</tr></thead>
    <tbody>${rows.map(({ x, i, e }) => {
      const pct = e / J8 * 100, bound = hi[i] < Infinity && near(e, hi[i]) ? L.atMax : lo[i] > 0 && near(e, lo[i]) ? L.atMin : '';
      return `<tr><th scope="row">${esc(ingName(x.index))}${bound ? ` <span class="chip">${esc(bound)}</span>` : ''}<span class="incl" style="--w:${(pct / maxPct * 100).toFixed(2)}" aria-hidden="true"></span></th>
        <td class="n fig">${fmt(pct, 3)}</td>${amt ? `<td class="n fig opt">${auto(e)}</td>` : ''}<td class="n fig opt">${fmt(x.cost, 2)}</td>${cmpCells(x.index, pct)}</tr>`;
    }).join('')}${gone.map(([index]) => `<tr class="gone"><th scope="row">${esc(ingName(index))}</th><td class="n fig">${fmt(0, 3)}</td>${amt ? '<td class="opt"></td>' : ''}<td class="opt"></td>${cmpCells(index, 0)}</tr>`).join('')}</tbody>
    <tfoot><tr><th scope="row">${esc(L.total)}</th><td class="n fig">${fmt(100, 3)}</td>${amt ? `<td class="n fig opt">${auto(J8)}</td>` : ''}<td class="opt"></td>${cmp ? `<td class="n fig">${fmt(100, 3)}</td><td></td>` : ''}</tr></tfoot></table>
    ${cmp ? `<p class="legend cost-vs">${esc(fill(L.costVs, { a: fmt(per100, 2), b: fmt(cmp.per100, 2), n: cmp.name, d: signed(per100 - cmp.per100, 2) }))}</p>` : ''}`;
}
function refreshCompare() { // the saved list changed: redraw the Formula tab if a result is showing
  if (!readSaved().some((f) => f.id === compareId)) compareId = null;
  const panel = $('#panel-formula');
  if (panel && last?.s.status === 'Optimal') { book = last.p.book; panel.innerHTML = formulaTable(last); }
}

function mixTable({ s, st }) {
  const L = t(), total = s.E.reduce((a, b) => a + b, 0), B = state.batch;
  const rows = st.ingredients.map((x, i) => ({ x, e: s.E[i] })).filter((o) => o.e > 1e-9).sort((a, b) => b.e - a.e);
  return `<div class="field inline"><label class="label" for="batch">${esc(L.batch)}</label><div class="num"><input id="batch" inputmode="decimal" value="${esc(plain(B))}"><span class="unit">kg</span></div></div>
    <table class="data mix"><thead><tr><th scope="col">${esc(L.ingredient)}</th><th scope="col" class="n">kg</th><th scope="col" class="n">g</th><th scope="col" class="n">%</th></tr></thead>
    <tbody>${rows.map(({ x, e }) => { const kg = B * e / total; return `<tr><th scope="row">${esc(ingName(x.index))}</th><td class="n fig">${fmt(kg, 3)}</td><td class="n fig">${kg <= 1 ? fmt(kg * 1000, 1) : ''}</td><td class="n fig">${fmt(e * 100 / total, 3)}</td></tr>`; }).join('')}</tbody>
    <tfoot><tr><th scope="row">${esc(L.total)}</th><td class="n fig">${fmt(B, 3)}</td><td></td><td class="n fig">${fmt(100, 3)}</td></tr></tfoot></table>`;
}

let onlyActive = false;
function nutrientTable({ p }) {
  const L = t(), cons = constraintRows(p), rows = [];
  for (let fr = SP.nutRows[0]; fr <= SP.nutRows[1]; fr++) {
    const name = nutName(fr);
    if (!name || /^Nutriente?\s*-?$/i.test(name)) continue; // the workbooks' unused placeholder rows
    const I = cell('Formular', 'I' + fr), J = cell('Formular', 'J' + fr), K = cell('Formular', 'K' + fr), c = cons.get(fr) || {};
    const bindMin = c.min && near(num(J), num(I)), bindMax = c.max && near(num(J), num(K));
    const stars = trim(cell('Formular', 'M' + fr));
    const active = bindMin || bindMax || !!stars;
    const N = SP.perKgFeed && cell('Especif. Ração', 'N' + (fr + 2)), O = SP.perKgFeed && trim(cell('Especif. Ração', 'O' + (fr + 2)));
    rows.push(`<tr class="${active ? 'is-active' : ''}"${!active ? ' data-quiet' : ''}><th scope="row">${esc(name)}</th><td class="u">${esc(trim(cell('Formular', 'L' + fr)))}</td>
      <td class="n fig ${c.min ? '' : 'info'}">${auto(num(I))}</td><td class="n fig prov">${auto(num(J))}${bindMin || bindMax ? `<span class="mark" title="${esc(L.binding)}"><span class="sr">${esc(L.binding)}</span></span>` : ''}</td>
      <td class="n fig ${c.max ? '' : 'info'}">${auto(num(K))}</td><td class="n stars">${esc(stars)}</td>
      ${SP.perKgFeed ? `<td class="n fig per">${typeof N === 'number' ? `${auto(N)} <small>${esc(O === '-' ? '' : O)}</small>` : ''}</td>` : ''}</tr>`);
  }
  return `<div class="filter seg" role="radiogroup" aria-label="${esc(L.tabNutrients)}">
      <label><input type="radio" name="nf" value="all"${onlyActive ? '' : ' checked'}><span>${esc(L.all)}</span></label>
      <label><input type="radio" name="nf" value="active"${onlyActive ? ' checked' : ''}><span>${esc(L.onlyActive)}</span></label></div>
    <table class="data nutrients${onlyActive ? ' only-active' : ''}"><thead><tr><th scope="col">${esc(L.nutrient)}</th><th scope="col">${esc(L.unit)}</th><th scope="col" class="n">${esc(L.requirementCol)}</th>
      <th scope="col" class="n">${esc(L.provided)}</th><th scope="col" class="n">${esc(L.maximum)}</th><th scope="col"><span class="sr">*</span></th>${SP.perKgFeed ? `<th scope="col" class="n per">${esc(L.perKgFeed)}</th>` : ''}</tr></thead>
    <tbody>${rows.join('')}</tbody></table><p class="legend">${esc(L.legend)}</p>`;
}

// The workbook's Gráficos sheet: P = Q / R * 100 (provided over requirement; swine intake over its maximum), 9 charts by row range.
const CHART_MAX = 200;
function charts({ p }) {
  const L = t(), cons = constraintRows(p);
  const groups = SP.chartRows.map(([a, b], g) => {
    const rows = [];
    for (let gr = a; gr <= b; gr++) {
      const P = cell('Gráficos', 'P' + gr);
      if (typeof P !== 'number' || !Number.isFinite(P)) continue; // #DIV/0!: no requirement, as in Excel
      const fr = gr + SP.chartOff, Q = num(cell('Gráficos', 'Q' + gr)), R = num(cell('Gráficos', 'R' + gr)), c = cons.get(fr) || {};
      const stars = trim(cell('Formular', 'M' + fr));
      const bound = (c.min && near(Q, num(cell('Formular', 'I' + fr)))) || (c.max && near(Q, num(cell('Formular', 'K' + fr))));
      const state = stars ? 'short' : bound ? 'bound' : 'ok', u = trim(cell('Formular', 'L' + fr)).replace(/^-$/, '');
      const w = Math.min(P, CHART_MAX) / CHART_MAX * 100;
      const status = state === 'short' ? `${stars} ${L.chartShort}` : state === 'bound' ? L.chartBound : '';
      rows.push(`<li class="cbar is-${state}" tabindex="0">
        <span class="cname">${esc(nutName(fr))}</span>
        <span class="ctrack"><span class="cfill" style="width:${w.toFixed(2)}%"></span>${P > CHART_MAX ? '<span class="cover" aria-hidden="true">›</span>' : ''}</span>
        <span class="cval fig">${fmt(P, 1)}%${gr === SP.chartMaxRow ? ` <small>${esc(L.ofMax)}</small>` : ''}${status ? ` <span class="cstate">${esc(status)}</span>` : ''}</span>
        <span class="ctip" role="tooltip">${esc(L.provided)} ${auto(Q)} ${esc(u)} · ${esc(gr === SP.chartMaxRow ? L.maximum : L.requirementCol)} ${auto(R)} ${esc(u)}</span></li>`);
    }
    return rows.length ? `<figure class="chart"><figcaption>${esc(L.chartGroups[g])}</figcaption>
      <div class="cplot"><span class="cref" aria-hidden="true"><span>100%</span></span><ul>${rows.join('')}</ul></div></figure>` : '';
  }).join('');
  return `<p class="legend chart-note">${esc(L.chartNote)}</p><div class="charts">${groups}</div>`;
}

// The Costs tab: every figure is a new formulation from the same inputs (js/run.js), worked out when the tab opens.
function costsPanel(r) {
  const L = t(), c = r.costs;
  if (!c) return `<p class="legend costs-wait" id="costs-progress" role="status">${esc(fill(L.computing, { n: 0, t: '…' }))}</p>`;
  const unit = r.daily ? L.costDay : L.costPer100, dd = r.daily ? 4 : 3;
  const top = Math.max(...c.rows.map((x) => x.delta ?? 0), 1e-12);
  const pf = (v) => fmt(v, v < 1 ? 3 : 2);
  const drivers = c.rows.length ? `<table class="data costs"><thead><tr><th scope="col">${esc(L.nutrient)}</th><th scope="col" class="opt">${esc(L.limitCol)}</th><th scope="col" class="n">${esc(L.requirementCol)}</th>
      <th scope="col" class="n opt">${esc(L.costUp)} <small>${esc(unit)}</small></th><th scope="col" class="n">${esc(L.ofCost)}</th></tr></thead>
    <tbody>${c.rows.map((x) => `<tr><th scope="row">${esc(nutName(x.fr))}<span class="incl" style="--w:${x.delta == null ? 100 : Math.max(0, (x.delta / top) * 100).toFixed(2)}" aria-hidden="true"></span></th>
      <td class="opt">${esc(x.side === 'min' ? L.minShort : L.maxShort)}</td><td class="n fig">${auto(x.limit)} <small>${esc(x.unit)}</small></td>
      <td class="n fig opt">${x.delta == null ? esc(L.noFeed) : signed(x.delta, dd)}</td><td class="n fig">${x.delta == null ? esc(L.noFeed) : signed((x.delta / c.base) * 100, 2) + '%'}</td></tr>`).join('')}</tbody></table>`
    : `<p class="legend">${esc(L.noneBinding)}</p>`;
  const out = c.out.length ? `<table class="data costs"><thead><tr><th scope="col">${esc(L.ingredient)}</th><th scope="col" class="n">${esc(L.priceNow)} <small>${esc(L.perKg)}</small></th>
      <th scope="col" class="n">${esc(L.entersBelow)} <small>${esc(L.perKg)}</small></th><th scope="col" class="n opt">${esc(L.cutCol)}</th></tr></thead>
    <tbody>${c.out.map((x) => `<tr><th scope="row">${esc(ingName(x.index))}</th><td class="n fig">${fmt(x.cost, 2)}</td>
      ${x.price == null ? `<td class="n never" colspan="2">${esc(L.neverFree)}</td>` : `<td class="n fig prov">${fmt(x.price, 2)}</td><td class="n fig opt">${x.cost > 0 ? '−' + fmt((1 - x.price / x.cost) * 100, 1) + '%' : ''}</td>`}</tr>`).join('')}</tbody></table>`
    : `<p class="legend">${esc(L.noneOut)}</p>`;
  return `<h3 class="costs-h">${esc(L.drivers)}</h3><p class="legend lead">${esc(L.driversNote)}</p>${drivers}
    <h3 class="costs-h">${esc(L.outTitle)}</h3><p class="legend lead">${esc(L.outNote)}</p>${out}`;
}
async function computeCosts(r) {
  if (r.costs || r.busy) return;
  r.busy = true;
  const { p, s, st } = r, g = (sh, a) => num(p.book.get(sh, a)), jobs = [];
  for (const [fr, c] of constraintRows(p)) {
    if (SP.skipCost.includes(fr)) continue; // swine intake: its limits come from the requirement table's consumption row
    if (st.skin && (fr === 100 || fr === 101)) continue; // pigment minimums come from the skin colour lookup, not the table
    const J = g('Formular', 'J' + fr), unit = trim(p.book.get('Formular', 'L' + fr)).replace(/^-$/, '');
    for (const side of ['min', 'max']) {
      const lim = g('Formular', (side === 'min' ? 'I' : 'K') + fr);
      if (c[side] && near(J, lim) && g('Nutrientes', (side === 'min' ? 'C' : 'D') + (fr - 2)) !== 0) jobs.push({ fr, side, limit: lim, unit });
    }
  }
  const outs = st.ingredients.map((x, i) => ({ i, index: x.index, cost: x.cost })).filter(({ i }) => s.E[i] <= 1e-9 && s.model.lo[i] === 0 && s.model.hi[i] > 0);
  const total = jobs.length + outs.length, base = costOf(r, st), tick = () => new Promise((res) => setTimeout(res));
  let n = 0;
  const progress = () => { const el = $('#costs-progress'); if (el && last === r) el.textContent = fill(t().computing, { n: ++n, t: total }); };
  for (const j of jobs) { progress(); await tick(); if (last !== r) return; const v = stricter(json, highs, st, j.fr, j.side); j.delta = v == null ? null : v - base; }
  for (const o of outs) {
    progress();
    const gen = enteringPrice(json, highs, st, o.i, guessPrice(s, o.i, st));
    let step;
    do { await tick(); if (last !== r) return; step = gen.next(); } while (!step.done);
    o.price = step.value;
  }
  jobs.sort((a, b) => (b.delta ?? Infinity) - (a.delta ?? Infinity));
  outs.sort((a, b) => (a.price == null) - (b.price == null) || (b.price ?? 0) / b.cost - (a.price ?? 0) / a.cost);
  r.costs = { base, rows: jobs, out: outs };
  const panel = $('#panel-costs');
  if (panel && last === r) { book = r.p.book; panel.innerHTML = costsPanel(r); panel.removeAttribute('data-pending'); }
}

function diagnosis({ diag }) {
  const L = t();
  let items = '';
  if (diag?.bounds) items = `<p>${esc(fill(L.boundsBad, { x: diag.bounds.map((i) => ingName(last.st.ingredients[i].index)).join(', ') }))}</p>`;
  else if (diag?.rows) {
    const all = diag.rows.map((fr) => {
      const I = num(cell('Formular', 'I' + fr)), J = num(cell('Formular', 'J' + fr)), K = num(cell('Formular', 'K' + fr)), u = trim(cell('Formular', 'L' + fr)).replace(/^-$/, '');
      const low = J < I, rel = low ? (I - J) / Math.max(Math.abs(I), 1e-9) : (J - K) / Math.max(Math.abs(K), 1e-9);
      const txt = low ? fill(L.needs, { a: `${auto(I)} ${u}`, b: `${auto(J)} ${u}` }) : fill(L.exceeds, { a: `${auto(K)} ${u}`, b: `${auto(J)} ${u}` });
      return { rel, html: `<li><strong>${esc(nutName(fr))}</strong>: ${esc(txt)}</li>` };
    }).sort((a, b) => b.rel - a.rel); // worst first
    const more = all.length - 10;
    items = `<p>${esc(L.closest)}</p><ul>${all.slice(0, 10).map((x) => x.html).join('')}</ul>${more > 0 ? `<p class="more">${esc(fill(L.more, { n: more }))}</p>` : ''}<p>${esc(L.tryFix)}</p>`;
  }
  return `<div class="alert" role="alert"><p class="alert-title">${esc(L.infeasible)}</p>${items}</div>`;
}

function markStale() {
  const box = $('#result');
  if (last) box.classList.add('is-stale');
}

// ---------- chrome ----------
function renderChrome() {
  const L = t();
  document.documentElement.lang = loc();
  document.querySelectorAll('[data-t]').forEach((el) => { el.textContent = fill(L[el.dataset.t], { x: '', n: '' }).trim(); });
  $('#langs').innerHTML = Object.entries(LANGS).map(([k, name]) => `<button lang="${LOCALE[k]}" aria-pressed="${k === lang}" data-lang="${k}" title="${name}">${k.toUpperCase()}</button>`).join('');
  $('#tagline').textContent = SP ? L.tagline : L.taglineAll;
  $('#species').innerHTML = SP ? Object.keys(SPECIES).map((id) => `<a href="?a=${id}"${id === SP.id ? ' aria-current="page"' : ''}>${esc(id === 'suinos' ? L.spSuinos : L.spFrango)}</a>`).join('') : '';
  $('#species').hidden = !SP;
  document.querySelectorAll('[data-unit]').forEach((el) => { el.textContent = SP?.unit ?? ''; });
  document.title = SP ? `PPFR ${id2name(L)}: ${L.tagline.toLowerCase()}` : `PPFR: ${L.taglineAll.toLowerCase()}`;
  if (SP) setBusy(!highs);
}
const id2name = (L) => (SP.id === 'suinos' ? L.spSuinos : L.spFrango);
function renderPick() { // the first screen: choose the animal
  const L = t();
  $('#pick').innerHTML = `<h1 class="pick-title">${esc(L.pickTitle)}</h1><p class="pick-lead">${esc(L.pickLead)}</p>
    <ul class="pick-list">${[['suinos', L.spSuinos, L.pickSuinos, 'yellow'], ['frango', L.spFrango, L.pickFrango, 'orange']].map(([id, name, note, c]) => `
      <li><a class="pick-card tag--${c}" href="?a=${id}">${tagSVG()}<span class="pick-ink"><span class="pick-name">${esc(name)}</span><span class="pick-note">${esc(note)}</span><span class="pick-go">${esc(L.pickGo)} <span aria-hidden="true">→</span></span></span></a></li>`).join('')}</ul>`;
}
function setBusy(loading, working) {
  const b = $('#formulate');
  b.disabled = loading || working;
  b.querySelector('span').textContent = loading ? t().loadingSolver : working ? t().formulating : t().formulate;
}
function renderAll() { renderChrome(); if (!SP) { renderPick(); return; } renderAnimal(); renderIngredients(); renderSaved(); if (last) { book = last.p.book; renderResult(last); if (stale) markStale(); } }

// ---------- events ----------
function bind() {
  document.addEventListener('click', (e) => {
    const lg = e.target.closest('[data-lang]');
    if (lg) { lang = lg.dataset.lang; try { localStorage.setItem(LANG, lang); } catch {} renderAll(); return; }
    const rm = e.target.closest('[data-remove]');
    if (rm) { state.ingredients.splice(+rm.dataset.remove, 1); renderIngredients(); touch(); $('#add').focus(); return; }
    const opt = e.target.closest('#add-list [data-index]');
    if (opt) { pick(+opt.dataset.index); return; }
    const tab = e.target.closest('[role="tab"]');
    if (tab) { selectTab(tab); return; }
    if (e.target.closest('#save')) { saveFormula(); return; }
    if (e.target.closest('#share')) { copyLink(); return; }
    const item = e.target.closest('#saved-list li');
    if (item && e.target.closest('[data-open]')) { openSaved(item.dataset.id); return; }
    if (item && e.target.closest('[data-del]')) {
      const list = readSaved(), f = list.find((x) => x.id === item.dataset.id);
      if (f && confirm(fill(t().delAsk, { x: f.name }))) { writeSaved(list.filter((x) => x !== f)); renderSaved(); refreshCompare(); }
      return;
    }
    if (e.target.closest('#print')) { document.querySelectorAll('[role="tabpanel"]').forEach((p) => (p.hidden = false)); print(); return; }
    if (e.target.closest('#reset')) { const d = defaults(); state.ingredients = d.ingredients; renderIngredients(); touch(); return; }
    if (!e.target.closest('.combo')) $('#add-list').hidden = true;
  });
  addEventListener('afterprint', () => { const sel = document.querySelector('[role="tab"][aria-selected="true"]'); if (sel) selectTab(sel); });
  document.addEventListener('change', (e) => {
    const el = e.target;
    if (el.id === 'set') { state.set = el.value; renderAnimal(); touch(); return; }
    if (el.id === 'skin') { state.skin = el.value || null; touch(); return; }
    if (el.name === 'energy') { state.energy = el.value; touch(); return; }
    if (el.dataset.mineral) { state.minerals[+el.dataset.mineral] = +el.value; touch(); return; }
    if (el.dataset.calc && el.type === 'radio') { state.calc[state.set][el.dataset.calc] = +el.value; touch(); return; }
    if (el.id === 'compare') { compareId = el.value || null; refreshCompare(); $('#compare')?.focus(); return; }
    if (el.classList.contains('saved-name')) {
      const list = readSaved(), f = list.find((x) => x.id === el.closest('li').dataset.id);
      if (f) { f.name = el.value.trim() || f.name; writeSaved(list); refreshCompare(); }
      return;
    }
    if (el.name === 'nf') { onlyActive = el.value === 'active'; $('table.nutrients')?.classList.toggle('only-active', onlyActive); }
  });
  document.addEventListener('input', (e) => {
    const el = e.target, v = parseNum(el.value);
    const row = el.closest('#ing-body tr');
    if (row) {
      const x = state.ingredients[+row.dataset.i], k = el.dataset.k;
      const bad = v === null ? k === 'cost' : Number.isNaN(v) || v < 0 || (k === 'max' && v < (x.min ?? 0));
      el.setAttribute('aria-invalid', bad);
      x[k] = v === null ? (k === 'cost' ? null : k === 'min' ? 0 : SP.defMax) : v;
      touch(); return;
    }
    if (el.dataset.calc) {
      const f = CALCS[state.set].fields.find((q) => q.id === el.dataset.calc), sc = f.scale || 1;
      if (!rangeError(el, f.min / sc, f.max / sc)) { state.calc[state.set][f.id] = Math.round(v * sc); touch(); }
      return;
    }
    if (el.id === 'maxIntake') { if (!rangeError(el, 200, 20000)) { state.maxIntake = v; touch(); } return; }
    if (el.id === 'phytase') { if (!rangeError(el, +el.dataset.min, +el.dataset.max)) { state.phytase = v; touch(); } return; }
    if (el.dataset.prob) { if (!rangeError(el, +el.dataset.min, +el.dataset.max)) { state.prob[+el.dataset.prob] = v; touch(); } return; }
    if (el.id === 'batch') { if (v > 0) { state.batch = v; save(); const p = $('#panel-mix'); if (p && last) { const keep = el.selectionStart; p.innerHTML = mixTable(last); const b = $('#batch'); b.focus(); b.setSelectionRange(keep, keep); } } return; }
    if (el.id === 'add') search(el.value);
  });
  $('#saved-list').addEventListener('keydown', (e) => { if (e.key === 'Enter' && e.target.matches('.saved-name')) { e.preventDefault(); e.target.blur(); } });
  $('#add').addEventListener('keydown', (e) => {
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      if (!matches.length) return; e.preventDefault();
      active = (active + (e.key === 'ArrowDown' ? 1 : -1) + matches.length) % matches.length;
      document.querySelectorAll('#add-list [role="option"]').forEach((o, k) => o.setAttribute('aria-selected', k === active));
      $('#add').setAttribute('aria-activedescendant', 'opt-' + matches[active]);
      $('#opt-' + matches[active])?.scrollIntoView({ block: 'nearest' });
    } else if (e.key === 'Enter') { if (active >= 0) { e.preventDefault(); pick(matches[active]); } }
    else if (e.key === 'Escape') { e.target.value = ''; search(''); }
  });
  $('#result').addEventListener('keydown', (e) => {
    const tab = e.target.closest('[role="tab"]'); if (!tab || !['ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(e.key)) return;
    const tabs = [...document.querySelectorAll('[role="tab"]')], i = tabs.indexOf(tab);
    const j = e.key === 'Home' ? 0 : e.key === 'End' ? tabs.length - 1 : (i + (e.key === 'ArrowRight' ? 1 : -1) + tabs.length) % tabs.length;
    e.preventDefault(); selectTab(tabs[j]); tabs[j].focus();
  });
  $('#setup').addEventListener('submit', async (e) => {
    e.preventDefault();
    if (!highs) return;
    if (!fieldsOk()) { document.querySelector('#animal [aria-invalid="true"]')?.focus(); return; }
    setBusy(false, true);
    await new Promise((r) => requestAnimationFrame(() => setTimeout(r)));
    try { formulate(); } catch (err) { console.error(err); renderResult({ error: String(err.message || err) }); }
    setBusy(false, false);
    if (matchMedia('(max-width: 899px)').matches) $('#result').scrollIntoView({ behavior: 'smooth', block: 'start' });
  });
}
function selectTab(tab) {
  document.querySelectorAll('[role="tab"]').forEach((b) => { const on = b === tab; b.setAttribute('aria-selected', on); b.tabIndex = on ? 0 : -1; $('#' + b.getAttribute('aria-controls')).hidden = !on; });
  if (tab.id === 'tab-costs' && last) computeCosts(last);
}
function openSaved(id) {
  const f = readSaved().find((x) => x.id === id);
  if (!f) return;
  Object.assign(state, structuredClone(f.st), { species: SP.id });
  save(); renderAnimal(); renderIngredients(); touch();
  if (highs) $('#setup').requestSubmit();
}

// ---------- start ----------
async function start() {
  lang = loadLang();
  const link = readHash(), id = hashSpecies(link) ?? new URLSearchParams(location.search).get('a');
  if (!SPECIES[id]) { // no animal chosen yet: the choice screen
    if (link === false) history.replaceState(null, '', location.pathname);
    $('#pick').hidden = false; $('.work').hidden = true;
    renderAll();
    document.addEventListener('click', (e) => {
      const lg = e.target.closest('[data-lang]');
      if (lg) { lang = lg.dataset.lang; try { localStorage.setItem(LANG, lang); } catch {} renderAll(); }
    });
    return;
  }
  useSpecies(id);
  if (new URLSearchParams(location.search).get('a') !== id) history.replaceState(null, '', `?a=${id}${location.hash}`);
  json = await (await fetch(SP.book + '?v=20261224e')).json();
  book = new SP.Engine(json, null).book;
  LIB = SP.lib(cell);
  state = load();
  const shared = fromHash();
  if (shared) { Object.assign(state, shared); save(); }
  renderAll(); bind();
  if (shared !== null) toast(shared ? t().fromLink : t().linkBad);
  addEventListener('hashchange', () => { // a link pasted into a tab that already has the app open
    const d = readHash();
    if (d && hashSpecies(d) !== SP.id) { location.replace(`?a=${hashSpecies(d)}${location.hash}`); return; } // the other animal: its own page
    const st = fromHash();
    if (st === null) return;
    toast(st ? t().fromLink : t().linkBad);
    if (!st) return;
    Object.assign(state, st); save(); renderAnimal(); renderIngredients(); touch();
    if (highs) $('#setup').requestSubmit();
  });
  // Swine: the author's Google Sheet, read silently over the embedded Excel copy. Broilers: the Excel copy (sheet to come).
  const sheet = !SP.sheet ? Promise.resolve() : Promise.race([readSheet(), new Promise((_, rej) => setTimeout(() => rej(new Error('timeout')), 10000))])
    .then((d) => { const ch = applyToBook(json, mapToWorkbook(d)); if (ch.length) console.info('Sheet values that differ from the Excel copy:', ch); })
    .catch((err) => { console.warn('Google Sheet not read, using the embedded Excel copy:', err); });
  const solver = loadHighs().then((h) => { highs = h; });
  await Promise.allSettled([sheet, solver]);
  book = new SP.Engine(json, null).book; // names and defaults now come from the sheet
  LIB = SP.lib(cell);
  renderChrome(); renderAnimal(); renderIngredients();
  if (highs) { formulate(); stale = false; }
  setBusy(!highs, false);
}
start();

// One formulation from the app's state, and the "what if" re-solves behind the Costs tab. Shared by the app and the tests.
// Every figure here comes from solving again with the workbook's own formulas; nothing is estimated from the LP alone.
import { PPFR } from '../engine/ppfr.js?v=20261224b';
import { CALCS, isDaily } from './sets.js?v=20261224b';

const MIN_STEP = 0.01; // requirement change tried: 1%

// The app's choices written into a fresh copy of the workbook, the way its buttons and controls do.
export function configure(p, st) {
  p.useRequirementColumn(st.set);
  const calc = CALCS[st.set];
  if (calc) for (const f of calc.fields) p.set(calc.sheet, f.cell, st.calc[st.set][f.id]);
  p.useEnergy(st.energy);
  st.minerals.forEach((v, i) => p.set('Nutrientes', 'DG' + (69 + i), v));
  if (isDaily(st.set)) p.set('Nutrientes', 'DD2', st.maxIntake);
  p.useIngredients(st.ingredients);
}
export function run(json, highs, st, tweak) {
  const p = new PPFR(json, highs);
  configure(p, st);
  tweak?.(p);
  return { p, s: p.solve() };
}
// The cost the Solver minimises: per day (Formular K1) on daily-basis sets, else per 100 kg of feed (Formular I1).
export const costOf = ({ p, s }, st) => (s.status !== 'Optimal' ? null : Number(p.book.get('Formular', isDaily(st.set) ? 'K1' : 'I1')));

// The cost (see costOf) when one binding requirement is made 1% stricter: a minimum raised, a maximum lowered.
// Formular I_r / K_r read Nutrientes C / D of row r - 2 (some times J8), so scaling that cell scales the limit.
export function stricter(json, highs, st, fr, side) {
  const a = (side === 'min' ? 'C' : 'D') + (fr - 2);
  return costOf(run(json, highs, st, (p) => {
    const v = Number(p.book.get('Nutrientes', a)) || 0;
    p.set('Nutrientes', a, v * (side === 'min' ? 1 + MIN_STEP : 1 - MIN_STEP));
  }), st);
}

// The price per kg below which an ingredient that the formula left out starts to enter, found by re-solving.
// A generator: it yields after each solve so the page stays responsive. The LP's reduced cost gives a first guess,
// a bracket is grown around it, then halved until the price is known within 0.5% (or half a cent).
// Returns null when the ingredient does not enter even at price 0.
export function* enteringPrice(json, highs, st, i, guess) {
  const price = st.ingredients[i].cost, tol = (x) => Math.max(0.005, 0.005 * x);
  function* enters(c) {
    const { s } = run(json, highs, { ...st, ingredients: st.ingredients.map((x, k) => (k === i ? { ...x, cost: c } : x)) });
    yield;
    return s.status === 'Optimal' && s.E[i] > 1e-6 * Math.max(1, s.E.reduce((a, b) => a + b, 0));
  }
  let lo = null, hi = price; // it enters at lo; at hi (to begin with, the current price) it does not
  if (guess > 0 && guess < price) {
    let d = tol(guess) / 2;
    if (yield* enters(guess - d)) {
      lo = guess - d;
      for (let x = guess + d; x < price; d *= 4, x = guess + d) { if (!(yield* enters(x))) { hi = x; break; } lo = x; }
    } else {
      hi = guess - d;
      for (d *= 4; guess - d > 0; d *= 4) { const x = guess - d; if (yield* enters(x)) { lo = x; break; } hi = x; }
    }
  }
  if (lo === null) { if (!(yield* enters(0))) return null; lo = 0; }
  while (hi - lo > tol(hi)) { const m = (lo + hi) / 2; if (yield* enters(m)) lo = m; else hi = m; }
  return (lo + hi) / 2;
}
// First guess from the solved LP: objective coefficient (price / 1000 per g) less the reduced cost, back to price per kg.
export const guessPrice = (s, i) => (s.model.cost[i] - s.rc[i]) * 1000;

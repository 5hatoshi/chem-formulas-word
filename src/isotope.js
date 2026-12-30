/**
 * Recognizes isotopes: "^13C" anywhere, and a few well-known ones without the caret.
 *
 * @typedef {import('./formula.js').Mode} Mode
 */
import { ELEMENTS } from './elements.js';

const ATOMIC_NUMBERS = new Map([...ELEMENTS].map((symbol, index) => [symbol, index + 1]));
const MAX_MASS_PER_PROTON = 3;
const MARKED_MASS = /^\^(\d{1,3}m?)(?=[A-Z])/;
const BARE_ISOTOPE = /^(\d{1,3}m?)([A-Z][a-z]?)(?![\p{L}\p{N}_])/u;

/** Isotopes safe to convert in prose; "13C" may be a room and "40K" forty thousand. */
const WELL_KNOWN_ISOTOPES = new Set(
  ('14C 60Co 90Sr 99Tc 99mTc 131I 134Cs 137Cs 210Po 222Rn 226Ra 232Th 233U 234U 235U 238U 238Pu ' +
    '239Pu 240Pu 241Am').split(' '),
);

/**
 * Rules out powers such as the one in "W/m^2K": no potassium nucleus weighs 2.
 * @param {string} mass @param {string} symbol @returns {boolean}
 */
export function hasPlausibleMass(mass, symbol) {
  const protons = ATOMIC_NUMBERS.get(symbol);
  const nucleons = Number.parseInt(mass, 10);
  return protons !== undefined && nucleons >= protons && nucleons <= protons * MAX_MASS_PER_PROTON;
}

/**
 * Reads a mass number marked with a caret, as in "^14C".
 * @param {string} text @param {number} pos @returns {string} Empty when there is none.
 */
export function readMarkedMass(text, pos) {
  return MARKED_MASS.exec(text.slice(pos))?.[1] ?? '';
}

/**
 * Reads an isotope without a caret. One the user selected on its own only has to be possible.
 * @param {string} text @param {number} pos @param {Mode} mode
 * @returns {{ mass: string, symbol: string, source: string } | null}
 */
export function readBareIsotope(text, pos, mode) {
  const match = BARE_ISOTOPE.exec(text.slice(pos));
  if (match === null) return null;
  const [source, mass, symbol] = match;
  const isSelectedAlone = mode === 'lenient' && text.trim() === source;
  const isAccepted = WELL_KNOWN_ISOTOPES.has(source) || (isSelectedAlone && hasPlausibleMass(mass, symbol));
  return isAccepted ? { mass, symbol, source } : null;
}

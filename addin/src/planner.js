/**
 * Decides what to convert, independently of the Word API.
 *
 * @typedef {import('./formula.js').FormulaHit} FormulaHit
 * @typedef {import('./formula.js').Mode} Mode
 */
import { findFormulas } from './formula.js';

const WORD_CHAR = /[\p{L}\p{N}_]/u;
// What a formula can look like once written, even in a paragraph not seen before.
const MAYBE_WRITTEN = /[→⇌↔]|[\p{L}\p{N}()[\]·]*\d[\p{L}\p{N}()[\]·↑↓+−]*/gu;
const NO_EXCEPTIONS = new Set();

/**
 * Word's search returns every raw match, so "H2" also matches inside "H2O".
 * This gives the position of the wanted match among those results.
 * @param {string} text @param {string} token @param {number} offset
 * @returns {number}
 */
export function occurrenceIndex(text, token, offset) {
  let count = 0;
  for (let at = text.indexOf(token); at !== -1 && at < offset; at = text.indexOf(token, at + token.length)) {
    count += 1;
  }
  return count;
}

/**
 * One selected token is an explicit request; a longer selection is mostly prose.
 * @param {string} selectedText @returns {Mode}
 */
export function chooseMode(selectedText) {
  return /\s/.test(selectedText.trim()) ? 'strict' : 'lenient';
}

/**
 * Identifies a formula however it was typed, so "." and "·" count as the same one.
 * @param {FormulaHit} hit @returns {string}
 */
export function formulaKey(hit) {
  return hit.segments.map((segment) => segment.text).join('');
}

/**
 * Finds formulas, leaving out the user's exceptions. A single selected token is an
 * explicit request, so exceptions do not apply to it.
 * @param {string} text @param {Mode} mode @param {ReadonlySet<string>} [exceptions]
 * @returns {FormulaHit[]}
 */
export function findWantedFormulas(text, mode, exceptions = NO_EXCEPTIONS) {
  const hits = findFormulas(text, mode);
  return mode === 'lenient' ? hits : hits.filter((hit) => !exceptions.has(hit.source));
}

/**
 * Tells whether writing a hit would change anything; "HCl↑" is already as it should be.
 * @param {FormulaHit} hit @returns {boolean}
 */
export function wouldChange(hit) {
  return formulaKey(hit) !== hit.source || hit.segments.some(({ style }) => style !== 'normal');
}

/**
 * @param {FormulaHit[]} copies @param {number} caretOffset @param {number} amount
 * @returns {FormulaHit[]} The copies closest to the caret, which are the ones just typed.
 */
const closestToCaret = (copies, caretOffset, amount) =>
  [...copies]
    .sort((a, b) => Math.abs(caretOffset - a.end) - Math.abs(caretOffset - b.end))
    .slice(0, Math.max(amount, 0));

/**
 * Counts copies already written whose text no longer reads as a formula, such as an
 * arrow or "13C" made from "^13C", so undoing one does not look like a new formula.
 * @param {string} text @param {string} key @param {FormulaHit[]} hits @returns {number}
 */
const countWritten = (text, key, hits) => {
  const isWord = WORD_CHAR.test(key[0]);
  let count = 0;
  for (let at = text.indexOf(key); at !== -1; at = text.indexOf(key, at + key.length)) {
    const end = at + key.length;
    const isInsideWord = isWord && (WORD_CHAR.test(text[at - 1] ?? '') || WORD_CHAR.test(text[end] ?? ''));
    const isInsideHit = hits.some((hit) => at < hit.end && end > hit.start);
    if (!isInsideWord && !isInsideHit) count += 1;
  }
  return count;
};

/**
 * Picks formulas to convert in a paragraph. Only as many copies convert as were
 * added since last time, so undoing a conversion is not reversed again.
 * @param {string} text
 * @param {ReadonlyMap<string, number>} previous Copies per formula at the last check.
 * @param {number} [caretOffset] Where the caret is in the text.
 * @param {ReadonlySet<string>} [exceptions]
 * @returns {{ toConvert: FormulaHit[], seen: Map<string, number> }}
 */
export function planAutoConversion(text, previous, caretOffset = text.length, exceptions = NO_EXCEPTIONS) {
  const hits = findWantedFormulas(text, 'strict', exceptions);
  const hitKeys = hits.map(formulaKey);
  const seen = new Map(
    [...new Set([...hitKeys, ...previous.keys(), ...(text.match(MAYBE_WRITTEN) ?? [])])]
      .map((key) => [key, hitKeys.filter((other) => other === key).length + countWritten(text, key, hits)])
      .filter(([, count]) => count > 0),
  );
  const added = new Set(
    [...seen].flatMap(([key, count]) =>
      closestToCaret(
        hits.filter((hit) => formulaKey(hit) === key),
        caretOffset,
        count - (previous.get(key) ?? 0),
      ),
    ),
  );
  return { toConvert: hits.filter((hit) => added.has(hit) && wouldChange(hit)), seen };
}

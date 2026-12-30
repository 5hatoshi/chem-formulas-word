/** Words the user never wants converted automatically. */

const SEPARATORS = /[\s,;]+/;

/**
 * Reads the words as typed in the task pane, separated by spaces, commas or lines.
 * @param {string} text @returns {Set<string>}
 */
export function parseExceptions(text) {
  return new Set(text.split(SEPARATORS).filter((word) => word !== ''));
}

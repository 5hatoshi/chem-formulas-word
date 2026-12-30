import { describe, expect, test } from 'vitest';
import { parseExceptions } from '../addin/src/exceptions.js';
import { findWantedFormulas, wouldChange } from '../addin/src/planner.js';

const sources = (text, mode, exceptions) =>
  findWantedFormulas(text, mode, exceptions).map((hit) => hit.source);

describe('parseExceptions', () => {
  test('accepts spaces, commas, semicolons and lines', () => {
    expect([...parseExceptions(' CS2, HB2;BO3\nPF2  ')]).toEqual(['CS2', 'HB2', 'BO3', 'PF2']);
  });

  test('is empty for blank text', () => {
    expect(parseExceptions(' \n ').size).toBe(0);
  });
});

describe('findWantedFormulas', () => {
  const exceptions = new Set(['CS2']);

  test('leaves out an exception but not a formula containing it', () => {
    expect(sources('CS2 a KCS2 a H2O', 'strict', exceptions)).toEqual(['KCS2', 'H2O']);
  });

  test('converts an exception the user selected on its own', () => {
    expect(sources('CS2', 'lenient', exceptions)).toEqual(['CS2']);
  });
});

describe('wouldChange', () => {
  test('is false for a finished formula with an arrow and no index', () => {
    expect(findWantedFormulas('HCl↑', 'strict').some(wouldChange)).toBe(false);
    expect(findWantedFormulas('HCl^', 'strict').every(wouldChange)).toBe(true);
  });
});

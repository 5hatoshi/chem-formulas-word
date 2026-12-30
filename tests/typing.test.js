import { describe, expect, test } from 'vitest';
import { convertParagraph } from '../addin/src/word.js';
import { createFakeDocument } from './fake-document.js';

const PARAGRAPH = 'p1';

/** Checks the paragraph after every change, the way the add-in does while typing. */
const createTyping = () => {
  const doc = createFakeDocument();
  let seen = new Map();
  const check = async () => {
    const result = await doc.edit((context) => convertParagraph(context, PARAGRAPH, seen));
    seen = result.seen;
    return result.converted;
  };
  return {
    doc,
    check,
    async type(text) {
      for (const char of text) {
        doc.type(char);
        await check();
      }
      await check();
    },
  };
};

describe('typing a line letter by letter', () => {
  test.each([
    ['H2SO4 ', 'H_2_SO_4_ '],
    ['A -> B ', 'A → B '],
    ['CO2^ ', 'CO_2_↑ '],
    ['CO2^ a text ', 'CO_2_↑ a text '],
    ['BaSO4v ', 'BaSO_4_↓ '],
    ['CuSO4.5H2O ', 'CuSO_4_·5H_2_O '],
    ['CaCO3 -> CaO + CO2^ ', 'CaCO_3_ → CaO + CO_2_↑ '],
    ['Fe3+ + 3e- -> Fe ', 'Fe^3+^ + 3e^−^ → Fe '],
    ['SO42- a Ca2+ ', 'SO_4_^2−^ a Ca^2+^ '],
    ['H2O a H2 a H2O ', 'H_2_O a H_2_ a H_2_O '],
    ['FFP2 a IP65 ', 'FFP2 a IP65 '],
    ['235U a ^13C ', '^235^U a ^13^C '],
    ['H2^18O a ^14CO2 ', 'H_2_^18^O a ^14^CO_2_ '],
  ])('"%s"', async (typed, expected) => {
    const typing = createTyping();
    await typing.type(typed);
    expect(typing.doc.render()).toBe(expected);
  });
});

describe('undo after typing', () => {
  test.each(['H2O ', 'A -> B', 'A <=> B', 'CO2^ ', 'BaSO4v ', 'SO42- ', '235U ', '^13C ', '^14CO2 ', 'H2^18O '])(
    'leaves "%s" as typed',
    async (typed) => {
      const typing = createTyping();
      await typing.type(typed);
      const converted = typing.doc.render();
      typing.doc.undo();
      const undone = typing.doc.render();

      const count = await typing.check();

      expect(converted).not.toBe(undone);
      expect(count).toBe(0);
      expect(typing.doc.render()).toBe(undone);
    },
  );
});

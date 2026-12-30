import { describe, expect, test } from 'vitest';
import { findFormulas, renderPlain } from '../addin/src/formula.js';
import { convertDocument, convertSelection } from '../addin/src/word.js';
import { createFakeDocument } from './fake-document.js';

const render = (text, mode) =>
  findFormulas(text, mode)
    .map((hit) => renderPlain(hit.segments))
    .join(' | ');

describe('isotopes', () => {
  test.each([
    ['235U', '^235^U'],
    ['datování pomocí 14C.', '^14^C'],
    ['99mTc', '^99m^Tc'],
    ['^13C', '^13^C'],
    ['^2H2O', '^2^H_2_O'],
    ['H2^18O', 'H_2_^18^O'],
    ['CH3^13COOH', 'CH_3_^13^COOH'],
    ['^14CO2^', '^14^CO_2_↑'],
    ['^40K+', '^40^K^+^'],
  ])('%s', (text, expected) => {
    expect(render(text)).toBe(expected);
  });

  test.each(['učebna 13C', '40K', '230V', '100W', '20C', '2H', 'W/m^2K', '10^12C', 'x^2', 'm^3', '^500C'])(
    'leaves "%s" alone',
    (text) => {
      expect(render(text)).toBe('');
    },
  );

  test('converts a possible isotope selected on its own', () => {
    expect(render('13C', 'lenient')).toBe('^13^C');
    expect(render('2Na', 'lenient')).toBe('');
  });

  test('still reads a coefficient', () => {
    expect(render('14CO2')).toBe('14CO_2_');
    expect(render('SO4^2-')).toBe('SO_4_^2−^');
  });
});

describe('states of matter', () => {
  test.each([
    ['H2O(l)', 'H_2_O'],
    ['CO2(g)', 'CO_2_'],
    ['BaSO4(s)', 'BaSO_4_'],
    ['Na+(aq)', 'Na^+^'],
    ['SO42-(aq)', 'SO_4_^2−^'],
    ['NaCl(aq)', ''],
  ])('%s keeps its state in plain type', (text, expected) => {
    expect(render(text)).toBe(expected);
  });
});

describe('converting again', () => {
  test.each(['^14CO2 a H2O', '235U a ^13C', 'H2^18O a 14CO2'])('keeps the isotopes in "%s"', async (text) => {
    const doc = createFakeDocument();
    doc.type(text);
    await doc.edit((context) => convertDocument(context));
    const once = doc.render();

    expect(await doc.edit((context) => convertDocument(context))).toBe(0);
    await doc.edit((context) => convertSelection(context));

    expect(once).toContain('^');
    expect(doc.render()).toBe(once);
  });
});

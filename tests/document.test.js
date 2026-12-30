import { describe, expect, test, vi } from 'vitest';
import { convertDocument, convertParagraph } from '../addin/src/word.js';
import { createFakeDocument } from './fake-document.js';

/** A document of several paragraphs, each kept by its own one-paragraph fake. */
const createDocument = (texts) => {
  const docs = texts.map((text) => {
    const doc = createFakeDocument();
    doc.type(text);
    return doc;
  });
  const context = {
    sync: vi.fn(async () => {}),
    document: {
      body: {
        paragraphs: {
          load() {},
          get items() {
            return docs.flatMap((doc) => doc.context.document.body.paragraphs.items);
          },
        },
      },
    },
  };
  return { docs, context, render: () => docs.map((doc) => doc.render()) };
};

describe('convertDocument', () => {
  test('converts every paragraph and leaves prose alone', async () => {
    const { context, render } = createDocument([
      'Voda H2O a CO2',
      'Formát A4',
      'CaCO3 -> CaO + CO2^',
      '',
    ]);

    expect(await convertDocument(context)).toBe(5);
    expect(render()).toEqual(['Voda H_2_O a CO_2_', 'Formát A4', 'CaCO_3_ → CaO + CO_2_↑', '']);
  });

  test('changes nothing when run again', async () => {
    const { context, render } = createDocument(['H2O a SO42- a HCl^ a CuSO4.5H2O']);
    await convertDocument(context);
    const once = render();

    expect(await convertDocument(context)).toBe(0);
    expect(render()).toEqual(once);
  });

  test('respects exceptions', async () => {
    const { context, render } = createDocument(['CS2 a H2O']);

    expect(await convertDocument(context, new Set(['CS2']))).toBe(1);
    expect(render()).toEqual(['CS2 a H_2_O']);
  });

  test('converts a long document in a few exchanges with Word', async () => {
    const { context, render } = createDocument(Array.from({ length: 120 }, () => 'H2O a Ca2+'));

    expect(await convertDocument(context)).toBe(240);
    expect(new Set(render())).toEqual(new Set(['H_2_O a Ca^2+^']));
    expect(context.sync.mock.calls.length).toBeLessThan(10);
  });
});

describe('automatic conversion after the whole document was converted', () => {
  test.each(['H2O a CO2^ -> HCl ', '^13C a H2^18O a 235U '])('leaves "%s" alone, also after undo', async (typed) => {
    const doc = createFakeDocument();
    doc.type(typed);
    await doc.edit((context) => convertDocument(context));
    const converted = doc.render();

    const first = await convertParagraph(doc.context, 'p1', new Map(), { isFirstLook: true });
    expect(first.converted).toBe(0);
    expect(doc.render()).toBe(converted);

    doc.undo();
    const afterUndo = await convertParagraph(doc.context, 'p1', first.seen);
    expect(afterUndo.converted).toBe(0);
    expect(doc.render()).toBe(typed);
  });

  test('leaves exceptions alone while typing', async () => {
    const doc = createFakeDocument();
    doc.type('CS2 a H2O ');
    await convertParagraph(doc.context, 'p1', new Map(), { exceptions: new Set(['CS2']) });
    expect(doc.render()).toBe('CS2 a H_2_O ');
  });
});

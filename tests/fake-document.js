/**
 * A one-paragraph Word document kept in memory, with real text, styles, a caret and
 * undo. Lets a test type a line and see what the user would see.
 */
const POSITIONS = { subscript: 'sub', superscript: 'sup' };
const MARKS = { baseline: '', sub: '_', sup: '^' };

const createFont = (getChars, setPosition) =>
  Object.defineProperties(
    { name: 'Aptos' },
    Object.fromEntries(
      Object.entries(POSITIONS).map(([flag, position]) => [
        flag,
        {
          get: () => {
            const values = new Set(getChars().map((char) => char.position === position));
            return values.size === 1 ? [...values][0] : null;
          },
          // Real Word links the flags: clearing either returns the text to the baseline.
          set: (isOn) => setPosition(isOn ? position : 'baseline'),
        },
      ]),
    ),
  );

export const createFakeDocument = () => {
  let chars = [];
  let caret = 0;
  let undoStack = [];

  const textOf = (from, to) => chars.slice(from, to).map((char) => char.text).join('');

  const replace = (from, to, text) => {
    const inserted = [...text].map((char) => ({ text: char, position: 'baseline' }));
    chars = [...chars.slice(0, from), ...inserted, ...chars.slice(to)];
    if (caret >= to) caret += inserted.length - (to - from);
  };

  const createRange = (from, to) => ({
    from,
    to,
    text: textOf(from, to),
    load() {},
    font: createFont(
      () => chars.slice(from, to),
      (position) => {
        chars = chars.map((char, index) => (index >= from && index < to ? { ...char, position } : char));
      },
    ),
    insertText(text, location) {
      const start = location === 'After' ? to : from;
      replace(start, to, text);
      return createRange(start, start + text.length);
    },
    search: (query) => search(query, from, to),
    getRange: (location) => (location === 'Start' ? createRange(from, from) : createRange(from, to)),
    expandTo: (other) => createRange(Math.min(from, other.from), Math.max(to, other.to)),
  });

  const search = (query, from = 0, to = chars.length) => {
    const wanted = query.replaceAll('^^', '^');
    const text = textOf(from, to);
    let items = [];
    for (let at = text.indexOf(wanted); at !== -1; at = text.indexOf(wanted, at + wanted.length)) {
      items = [...items, createRange(from + at, from + at + wanted.length)];
    }
    return { items, load() {} };
  };

  // Not spread, because that would read the font once instead of keeping it live.
  const paragraph = () => createRange(0, chars.length);

  const context = {
    sync: async () => {},
    document: {
      body: { paragraphs: { load() {}, get items() { return [paragraph()]; } } },
      getSelection: () => ({
        ...createRange(caret, caret),
        paragraphs: { getFirst: paragraph },
        compareLocationWith: () => ({ value: 'Inside' }),
      }),
      getParagraphByUniqueLocalId: () => paragraph(),
    },
  };

  return {
    context,
    type(text) {
      replace(caret, caret, text);
    },
    /** Runs an add-in edit as one step that undo can take back. */
    async edit(task) {
      const before = { chars, caret };
      const result = await task(context);
      if (chars !== before.chars) undoStack = [...undoStack, before];
      return result;
    },
    undo() {
      const last = undoStack.at(-1);
      if (last === undefined) throw new Error('Nothing to undo');
      undoStack = undoStack.slice(0, -1);
      ({ chars, caret } = last);
    },
    /** The text with subscript as _x_ and superscript as ^x^. */
    render() {
      return chars
        .map((char, index) => {
          const opens = char.position !== (chars[index - 1]?.position ?? 'baseline');
          const closes = char.position !== (chars[index + 1]?.position ?? 'baseline');
          const mark = MARKS[char.position];
          return (opens ? mark : '') + char.text + (closes ? mark : '');
        })
        .join('');
    },
  };
};

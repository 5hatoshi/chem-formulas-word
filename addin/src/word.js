/**
 * Applies converted formulas to a Word document.
 *
 * @typedef {import('./formula.js').FormulaHit} FormulaHit
 * @typedef {import('./formula.js').Segment} Segment
 * @typedef {{ hit: FormulaHit, range: any }} LocatedHit
 * @typedef {{ scope: any, text: string, hits: FormulaHit[] }} Job Formulas to find in one part of the document.
 */
import {
  chooseMode,
  findWantedFormulas,
  formulaKey,
  occurrenceIndex,
  planAutoConversion,
  wouldChange,
} from './planner.js';

const CARET_OUTSIDE_PARAGRAPH = new Set(['Before', 'After', 'AdjacentBefore', 'AdjacentAfter']);
const DEFAULT_DELAY_MS = 0;
// Word reports changes only every second or two, so typing is also checked directly.
const DEFAULT_POLL_INTERVAL_MS = 0;
const POLL_QUIET_MS = 3000;
const ITEM_NOT_FOUND = 'ItemNotFound';
const CARET = '^';
const LEADING_NUMBER = /^\d+m?/;
// Keeps one exchange with Word small enough in a long document.
const PARAGRAPHS_PER_BATCH = 50;
const RANGE_PROPERTIES = ['text', 'font/name', 'font/subscript', 'font/superscript'];
export const ADDIN_VERSION = '1.2.0';

let reportSkipped = () => {};

/**
 * Sets who hears about a formula left unwritten because Word returned other text.
 * @param {(source: string, found: string | null) => void} listener Null means not found.
 */
export const onFormulaSkipped = (listener) => {
  reportSkipped = listener;
};

/**
 * Finds the Word range of each hit, with its font, in one round trip for all jobs. A caret is
 * written as "^^", because it is special in a Word search. A token whose match count
 * differs from the text (fields, hidden text) is skipped, because its matches can't
 * be told apart.
 * @param {any} context @param {Job[]} jobs
 * @returns {Promise<LocatedHit[][]>} The hits found, for each job.
 */
async function locateBySearch(context, jobs) {
  const searchesPerJob = jobs.map(({ scope, hits }) => {
    const sources = [...new Set(hits.map((hit) => hit.source))];
    return new Map(
      sources.map((source) => [source, scope.search(source.replaceAll(CARET, '^^'), { matchCase: true })]),
    );
  });
  const properties = RANGE_PROPERTIES.map((name) => `items/${name}`).join(',');
  searchesPerJob.forEach((searches) => searches.forEach((results) => results.load(properties)));
  await context.sync();

  return jobs.map(({ text, hits }, index) =>
    hits.flatMap((hit) => {
      const { items } = searchesPerJob[index].get(hit.source);
      if (items.length !== occurrenceIndex(text, hit.source, text.length)) return [];
      return [{ hit, range: items[occurrenceIndex(text, hit.source, hit.start)] }];
    }),
  );
}

/**
 * Prepares the searches around a hit's caret, for when the escaped search finds nothing.
 * The text is split at each caret, where it is taken literally.
 * @param {any[]} pieces Parts of the text, each ending with a caret except the last.
 * @param {string} text @param {FormulaHit} hit
 * @returns {{ hit: FormulaHit, mark: any, heads: any, tails: any } | null} Null when
 *   Word split the text differently from what the text says.
 */
const searchAroundCaret = (pieces, text, hit) => {
  const caretAt = text.indexOf(CARET, hit.start);
  const pieceIndex = text.slice(0, caretAt).split(CARET).length - 1;
  const mark = pieces[pieceIndex];
  const tail = hit.source.slice(caretAt - hit.start + 1);
  const tailPiece = tail ? pieces[pieceIndex + 1] : mark;
  // A leading caret, as in "^14C", leaves no text before it to search for.
  if (!mark || !tailPiece || caretAt === hit.start) return null;

  const heads = mark.search(hit.source.slice(0, caretAt - hit.start), { matchCase: true });
  const tails = tail ? tailPiece.search(tail, { matchCase: true }) : null;
  heads.load('items');
  tails?.load('items');
  return { hit, mark, heads, tails };
};

/**
 * Finds the Word range of each hit with a caret, with its font.
 * @param {any} context @param {any} scope @param {string} text @param {FormulaHit[]} hits
 * @returns {Promise<LocatedHit[]>}
 */
async function locateCaretHits(context, scope, text, hits) {
  const pieces = scope.getTextRanges([CARET], false);
  pieces.load('items');
  await context.sync();

  const found = hits.flatMap((hit) => searchAroundCaret(pieces.items, text, hit) ?? []);
  await context.sync();

  const located = found.flatMap(({ hit, mark, heads, tails }) => {
    const start = heads.items.at(-1);
    // expandTo covers both ranges, so it must not get the piece, which holds earlier text.
    const end = tails ? tails.items[0] : mark.getRange('End');
    return start && end ? [{ hit, range: start.expandTo(end) }] : [];
  });
  located.forEach(({ range }) => range.load(RANGE_PROPERTIES.join(',')));
  await context.sync();
  return located;
}

/**
 * Tries the hits a search missed in another way and drops the unusable ones.
 * A range holding anything but the formula is dropped, because writing would erase it.
 * @param {any} context @param {Job} job @param {LocatedHit[]} bySearch
 * @returns {Promise<LocatedHit[]>} In the order of the text.
 */
async function completeJob(context, { scope, text, hits }, bySearch) {
  const isFound = (hit) => bySearch.some((entry) => entry.hit === hit);
  const missing = hits.filter((hit) => !isFound(hit) && hit.source.includes(CARET));
  const located = [
    ...bySearch,
    ...(missing.length > 0 ? await locateCaretHits(context, scope, text, missing) : []),
  ];
  hits
    .filter((hit) => !located.some((entry) => entry.hit === hit))
    .forEach((hit) => reportSkipped(hit.source, null));
  const isExact = ({ hit, range }) => range.text === hit.source;
  located
    .filter((entry) => !isExact(entry))
    .forEach(({ hit, range }) => reportSkipped(hit.source, range.text));
  return located.filter(isExact).sort((a, b) => a.hit.start - b.hit.start);
}

/**
 * @param {any} context @param {Job[]} jobs In the order of the document.
 * @returns {Promise<LocatedHit[]>} The hits Word could find, in the order of the document.
 */
async function locateHits(context, jobs) {
  const wanted = jobs.filter(({ hits }) => hits.length > 0);
  if (wanted.length === 0) return [];
  const bySearch = await locateBySearch(context, wanted);
  let located = [];
  for (const [index, job] of wanted.entries()) {
    located = [...located, ...(await completeJob(context, job, bySearch[index]))];
  }
  return located;
}

/**
 * Word reports null for mixed text. A new formula can be mixed when an earlier part
 * was converted before the rest was typed, as with CuSO4 and then CuSO4.5H2O.
 * @param {any} range @returns {boolean} False only when all of the text is raised.
 */
const isNotFullyRaised = (range) => range.font.subscript !== true && range.font.superscript !== true;

/**
 * Tells untouched text from text that holds an index already, so a finished formula
 * is not written again.
 * @param {any} range @returns {boolean}
 */
const isPlain = (range) => range.font.subscript === false && range.font.superscript === false;

/**
 * Drops finished formulas starting with an isotope. Without its caret, "14CO2" reads as
 * fourteen molecules, so writing it again would lower the mass number.
 * @param {any} context @param {LocatedHit[]} located @returns {Promise<LocatedHit[]>}
 */
async function dropWrittenIsotopes(context, located) {
  const checks = located
    .filter(({ hit, range }) => LEADING_NUMBER.test(hit.source) && !isPlain(range))
    .map((entry) => ({
      entry,
      numbers: entry.range.search(LEADING_NUMBER.exec(entry.hit.source)[0], { matchCase: true }),
    }));
  if (checks.length === 0) return located;
  checks.forEach(({ numbers }) => numbers.load('items/font/superscript'));
  await context.sync();
  const written = new Set(
    checks.filter(({ numbers }) => numbers.items[0]?.font.superscript === true).map(({ entry }) => entry),
  );
  return located.filter((entry) => !written.has(entry));
}

/**
 * Word links the two flags: clearing either one returns the text to the baseline,
 * so the flag being switched on has to be set last.
 * @param {any} range @param {Segment['style']} style
 */
const applyStyle = (range, style) => {
  if (style === 'sup') {
    range.font.subscript = false;
    range.font.superscript = true;
    return;
  }
  range.font.superscript = false;
  range.font.subscript = style === 'sub';
};

/**
 * Word can give inserted symbols such as arrows a fallback font, which later typing
 * then inherits, so the original font is set again. Mixed fonts have no single name.
 * @param {any} range @param {Segment[]} segments
 */
const writeSegments = (range, segments) => {
  const fontName = range.font.name;
  segments.reduce((previous, { text, style }, index) => {
    const written = index === 0 ? previous.insertText(text, 'Replace') : previous.insertText(text, 'After');
    if (fontName) written.font.name = fontName;
    applyStyle(written, style);
    return written;
  }, range);
};

/**
 * Writes from the end backwards so earlier ranges stay valid.
 * @param {any} context @param {LocatedHit[]} located @returns {Promise<number>}
 */
async function writeHits(context, located) {
  [...located].reverse().forEach(({ hit, range }) => writeSegments(range, hit.segments));
  await context.sync();
  return located.length;
}

/**
 * Converts the selection, or the current paragraph when nothing is selected.
 * @param {any} context @param {ReadonlySet<string>} [exceptions]
 * @returns {Promise<number>} How many formulas changed.
 */
export async function convertSelection(context, exceptions) {
  const selection = context.document.getSelection();
  selection.load('text');
  await context.sync();

  const isEmpty = selection.text.trim() === '';
  const scope = isEmpty ? selection.paragraphs.getFirst() : selection;
  if (isEmpty) {
    scope.load('text');
    await context.sync();
  }

  const mode = isEmpty ? 'strict' : chooseMode(selection.text);
  const hits = findWantedFormulas(scope.text, mode, exceptions).filter(wouldChange);
  if (hits.length === 0) return 0;

  const located = await locateHits(context, [{ scope, text: scope.text, hits }]);
  const unfinished = located.filter(({ range }) => isNotFullyRaised(range));
  return writeHits(context, await dropWrittenIsotopes(context, unfinished));
}

/**
 * Converts the whole document body, tables included. Formulas that already hold an
 * index are left alone, so running it again changes nothing.
 * @param {any} context @param {ReadonlySet<string>} [exceptions]
 * @returns {Promise<number>} How many formulas changed.
 */
export async function convertDocument(context, exceptions) {
  const { paragraphs } = context.document.body;
  paragraphs.load('items/text');
  await context.sync();

  const jobs = paragraphs.items
    .map((scope) => {
      const hits = findWantedFormulas(scope.text, 'strict', exceptions).filter(wouldChange);
      return { scope, text: scope.text, hits };
    })
    .filter(({ hits }) => hits.length > 0);

  let converted = 0;
  for (let start = 0; start < jobs.length; start += PARAGRAPHS_PER_BATCH) {
    const located = await locateHits(context, jobs.slice(start, start + PARAGRAPHS_PER_BATCH));
    converted += await writeHits(context, located.filter(({ range }) => isPlain(range)));
  }
  return converted;
}

/**
 * Converts formulas typed in a paragraph, leaving any the caret is still touching.
 * @param {any} context @param {string} paragraphId
 * @param {ReadonlyMap<string, number>} previousSeen
 * @param {{ exceptions?: ReadonlySet<string>, isFirstLook?: boolean }} [options] On the first
 *   look at a paragraph, partly raised formulas are finished ones, not ones being typed.
 * @returns {Promise<{ converted: number, seen: Map<string, number> }>}
 */
export async function convertParagraph(
  context,
  paragraphId,
  previousSeen,
  { exceptions, isFirstLook = false } = {},
) {
  const paragraph = context.document.getParagraphByUniqueLocalId(paragraphId);
  const selection = context.document.getSelection();
  const caretVsParagraph = selection.compareLocationWith(paragraph.getRange('Whole'));
  const textBeforeCaret = paragraph.getRange('Start').expandTo(selection.getRange('Start'));
  textBeforeCaret.load('text');
  paragraph.load('text');
  await context.sync();

  const { text } = paragraph;
  const isCaretOutside = CARET_OUTSIDE_PARAGRAPH.has(caretVsParagraph.value);
  const caretOffset = isCaretOutside ? text.length : textBeforeCaret.text.length;
  const { toConvert, seen } = planAutoConversion(text, previousSeen, caretOffset, exceptions);
  if (toConvert.length === 0) return { converted: 0, seen };

  const isCaretTouching = (hit) =>
    !isCaretOutside && caretOffset >= hit.start && caretOffset <= hit.end;

  const located = await locateHits(context, [
    { scope: paragraph, text, hits: toConvert.filter((hit) => !isCaretTouching(hit)) },
  ]);
  const isUnfinished = isFirstLook ? isPlain : isNotFullyRaised;
  const ready = located.filter(({ range }) => isUnfinished(range));
  // Fast typing can change the text before Word searches it, so a formula that was not
  // found is tried again. One with a written copy is not: each write raises an event,
  // which would write that copy again without end.
  const readyKeys = new Set(ready.map(({ hit }) => formulaKey(hit)));
  const isLost = (hit) =>
    !located.some((entry) => entry.hit === hit) && !readyKeys.has(formulaKey(hit));
  const waitingKeys = new Set(
    toConvert.filter((hit) => isCaretTouching(hit) || isLost(hit)).map(formulaKey),
  );

  const nextSeen = new Map(
    [...seen]
      .map(([key, count]) => [key, waitingKeys.has(key) ? previousSeen.get(key) : count])
      .filter(([, count]) => count !== undefined),
  );
  return { converted: await writeHits(context, ready), seen: nextSeen };
}

/**
 * Reads the paragraph holding the caret.
 * @param {any} context @returns {Promise<{ id: string, text: string }>}
 */
export async function readActiveParagraph(context) {
  const paragraph = context.document.getSelection().paragraphs.getFirst();
  paragraph.load('uniqueLocalId,text');
  await context.sync();
  return { id: paragraph.uniqueLocalId, text: paragraph.text };
}

/**
 * Debounces paragraph-change events and converts the affected paragraphs. An event
 * also starts direct checks of the caret's paragraph, which end after a quiet period.
 * The add-in's own edits raise events too; they find nothing left to do.
 * @param {{ runWord: (task: (context: any) => Promise<void>) => Promise<void>,
 *   readActive: () => Promise<{ id: string, text: string }>,
 *   onError: (error: unknown) => void, onConverted: (count: number) => void,
 *   getExceptions?: () => ReadonlySet<string>, delayMs?: number, pollIntervalMs?: number }} options
 */
export function createAutoConverter({
  runWord,
  readActive,
  onError,
  onConverted,
  getExceptions = () => new Set(),
  delayMs = DEFAULT_DELAY_MS,
  pollIntervalMs = DEFAULT_POLL_INTERVAL_MS,
}) {
  let pendingIds = new Set();
  let seenByParagraph = new Map();
  let timer = null;
  let isRunning = false;
  let pollTimer = null;
  let lastActive = null;
  let lastChangeAt = 0;

  const convertOne = async (id) => {
    try {
      await runWord(async (context) => {
        const previous = seenByParagraph.get(id) ?? new Map();
        const { converted, seen } = await convertParagraph(context, id, previous, {
          exceptions: getExceptions(),
          isFirstLook: !seenByParagraph.has(id),
        });
        seenByParagraph = new Map(seenByParagraph).set(id, seen);
        if (converted > 0) onConverted(converted);
      });
    } catch (error) {
      if (error?.code !== ITEM_NOT_FOUND) onError(error);
    }
  };

  const schedule = () => {
    clearTimeout(timer);
    timer = setTimeout(flush, delayMs);
  };

  async function flush() {
    if (isRunning) return;
    isRunning = true;
    const ids = [...pendingIds];
    pendingIds = new Set();
    for (const id of ids) {
      await convertOne(id);
    }
    isRunning = false;
    if (pendingIds.size > 0) schedule();
  }

  const stopPolling = () => {
    clearTimeout(pollTimer);
    pollTimer = null;
    lastActive = null;
  };

  const noteActive = (active) => {
    const previous = lastActive;
    lastActive = active;
    if (!previous || (previous.id === active.id && previous.text === active.text)) return;
    lastChangeAt = Date.now();
    pendingIds = new Set([...pendingIds, previous.id, active.id]);
    clearTimeout(timer);
    flush();
  };

  async function poll() {
    try {
      const active = await readActive();
      if (pollTimer === null) return;
      noteActive(active);
    } catch (error) {
      stopPolling();
      if (error?.code !== ITEM_NOT_FOUND) onError(error);
      return;
    }
    if (Date.now() - lastChangeAt >= POLL_QUIET_MS) {
      // lastActive stays, so the next change can still convert the paragraph left behind.
      clearTimeout(pollTimer);
      pollTimer = null;
      return;
    }
    pollTimer = setTimeout(poll, pollIntervalMs);
  }

  const startPolling = () => {
    lastChangeAt = Date.now();
    if (pollTimer === null) pollTimer = setTimeout(poll, pollIntervalMs);
  };

  return {
    /** @param {{ source?: string, uniqueLocalIds?: string[] }} event */
    handleEvent(event) {
      if (event.source === 'Remote') return;
      pendingIds = new Set([...pendingIds, ...(event.uniqueLocalIds ?? [])]);
      schedule();
      startPolling();
    },
    stop() {
      clearTimeout(timer);
      stopPolling();
      pendingIds = new Set();
    },
  };
}

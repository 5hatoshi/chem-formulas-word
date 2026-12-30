/* global Office, Word */
import { parseExceptions } from './src/exceptions.js';
import {
  ADDIN_VERSION,
  convertDocument,
  convertSelection,
  createAutoConverter,
  onFormulaSkipped,
  readActiveParagraph,
} from './src/word.js';

const AUTO_SETTING_KEY = 'chem-vzorce.auto';
const EXCEPTIONS_KEY = 'chem-vzorce.vyjimky';
const MIN_EVENT_API_VERSION = '1.6';
const SHORTCUT_MAC = '⌘⇧⌥H';
const SHORTCUT_OTHER = 'Ctrl+Alt+Shift+H';

const readAutoSetting = () => {
  try {
    return localStorage.getItem(AUTO_SETTING_KEY) !== 'off';
  } catch {
    return true;
  }
};

const saveSetting = (key, value) => {
  try {
    localStorage.setItem(key, value);
  } catch (error) {
    console.error('Nastavení se nepodařilo uložit', error);
  }
};

const readExceptionsText = () => {
  try {
    return localStorage.getItem(EXCEPTIONS_KEY) ?? '';
  } catch {
    return '';
  }
};

let exceptions = parseExceptions(readExceptionsText());

const setStatus = (message, kind = 'info') => {
  const status = document.getElementById('status');
  if (!status) return;
  status.textContent = message;
  status.dataset.kind = kind;
};

const reportError = (error) => {
  console.error('Úprava vzorců selhala', error);
  setStatus('Vzorce se nepodařilo upravit. Zkus to prosím znovu.', 'error');
};

const clearSkipped = () => {
  document.getElementById('skipped').textContent = '';
};

const reportConverted = (count) => {
  setStatus(count > 0 ? `Upraveno vzorců: ${count}` : 'Nenašel jsem žádný vzorec k úpravě.');
};

const runConversion = async (convert) => {
  clearSkipped();
  try {
    await Word.run(async (context) => reportConverted(await convert(context, exceptions)));
  } catch (error) {
    reportError(error);
  }
};

const convertNow = () => runConversion(convertSelection);

const convertWholeDocument = async () => {
  const button = document.getElementById('convert-document-button');
  button.disabled = true;
  setStatus('Procházím dokument…');
  await runConversion(convertDocument);
  button.disabled = false;
};

const converter = createAutoConverter({
  runWord: (task) => Word.run(task),
  readActive: () => Word.run(readActiveParagraph),
  onError: reportError,
  onConverted: (count) => {
    clearSkipped();
    reportConverted(count);
  },
  getExceptions: () => exceptions,
});

let eventHandlers = [];

const startAutoConversion = async () => {
  await Word.run(async (context) => {
    const onChange = (event) => converter.handleEvent(event);
    eventHandlers = [
      context.document.onParagraphChanged.add(onChange),
      context.document.onParagraphAdded.add(onChange),
    ];
    await context.sync();
  });
};

const stopAutoConversion = async () => {
  converter.stop();
  if (eventHandlers.length === 0) return;
  const handlers = eventHandlers;
  await Word.run(handlers[0].context, async (context) => {
    handlers.forEach((handler) => handler.remove());
    await context.sync();
  });
  eventHandlers = [];
};

const setAutoConversion = async (isEnabled) => {
  try {
    await (isEnabled ? startAutoConversion() : stopAutoConversion());
    saveSetting(AUTO_SETTING_KEY, isEnabled ? 'on' : 'off');
    setStatus(isEnabled ? 'Automatická úprava je zapnutá.' : 'Automatická úprava je vypnutá.');
  } catch (error) {
    console.error('Automatickou úpravu se nepodařilo přepnout', error);
    document.getElementById('auto-toggle').checked = !isEnabled;
    setStatus('Automatickou úpravu se nepodařilo přepnout.', 'error');
  }
};

/** Loads the add-in with each document, so automatic conversion needs no extra click. */
const loadWithDocuments = async () => {
  try {
    await Office.addin.setStartupBehavior(Office.StartupBehavior.load);
  } catch (error) {
    console.error('Automatické načítání doplňku není k dispozici', error);
  }
};

Office.onReady(async () => {
  Office.actions.associate('ConvertFormulas', async (event) => {
    await convertNow();
    event?.completed?.();
  });

  const isMac = Office.context.platform === Office.PlatformType.Mac;
  document.getElementById('shortcut-hint').textContent = isMac ? SHORTCUT_MAC : SHORTCUT_OTHER;
  document.getElementById('convert-button').addEventListener('click', convertNow);
  document.getElementById('convert-document-button').addEventListener('click', convertWholeDocument);

  const exceptionsInput = document.getElementById('exceptions');
  exceptionsInput.value = readExceptionsText();
  exceptionsInput.addEventListener('input', () => {
    exceptions = parseExceptions(exceptionsInput.value);
    saveSetting(EXCEPTIONS_KEY, exceptionsInput.value);
  });

  document.getElementById('version').textContent = `Verze ${ADDIN_VERSION}`;
  onFormulaSkipped((source, found) => {
    document.getElementById('skipped').textContent =
      found === null
        ? `Vzorec ${source} jsem nechal být, Word ho v textu nenašel.`
        : `Vzorec ${source} jsem nechal být, Word na jeho místě vrátil ${JSON.stringify(found)}.`;
  });

  const toggle = document.getElementById('auto-toggle');
  const canRunAuto = Office.context.requirements.isSetSupported('WordApi', MIN_EVENT_API_VERSION);
  if (!canRunAuto) {
    toggle.disabled = true;
    setStatus('Tato verze Wordu automatickou úpravu nepodporuje. Zkratka funguje dál.');
    return;
  }

  toggle.checked = readAutoSetting();
  toggle.addEventListener('change', () => setAutoConversion(toggle.checked));
  if (toggle.checked) await setAutoConversion(true);
  await loadWithDocuments();
});

// The newest Excel 365 functions, and the ones that lean on Microsoft's
// online services. DETECTLANGUAGE works offline (writing system first, then
// common words and letters for languages that share the Latin alphabet).
// Those that truly need Microsoft's cloud (TRANSLATE, COPILOT, FIELDVALUE
// of linked data types) return #N/A with a note saying what to use
// instead.

import { type Value } from '../types';
import { pyCellFunction } from '../pyCells';
import { err, scalar, type FnImpl, type Result, type EvalContext, type FunctionRegistry } from './evaluator';
import { markUnavailable, UNAVAILABLE } from './unavailable';

interface Helpers {
  eager: (f: (args: Result[], ctx: EvalContext) => Result) => FnImpl;
  txt: (v: Value) => string;
  registry: () => FunctionRegistry;
}

// writing systems that point to one language (or a main one)
const SCRIPTS: [RegExp, string][] = [
  [/[぀-ヿ]/, 'ja'], [/[가-힯ᄀ-ᇿ]/, 'ko'], [/[一-鿿]/, 'zh-Hans'],
  [/[֐-׿]/, 'he'], [/[฀-๿]/, 'th'], [/[Ͱ-Ͽ]/, 'el'], [/[԰-֏]/, 'hy'], [/[Ⴀ-ჿ]/, 'ka'],
  [/[ঀ-৿]/, 'bn'], [/[਀-੿]/, 'pa'], [/[઀-૿]/, 'gu'], [/[஀-௿]/, 'ta'], [/[ఀ-౿]/, 'te'],
  [/[ಀ-೿]/, 'kn'], [/[ഀ-ൿ]/, 'ml'], [/[ऀ-ॿ]/, 'hi'],
];

// common short words per language (Latin alphabet)
const WORDS: Record<string, string> = {
  en: 'the and of to is in that it for you was with on are this be have not but they at what your from or by can will an my we there',
  fr: 'le la les et est des une un du que pour dans pas qui sur avec il elle je vous nous ce cette au aux sont mais ou très',
  de: 'der die das und ist nicht ein eine ich sie es mit auf den dem für von zu sich auch wir ist sind war wie aber oder nicht',
  es: 'el la los las y es en que de un una por con para no se del al lo como más pero sus muy está son hola gracias',
  it: 'il la le e è di che un una per non con sono del della gli ma come anche questo sei molto ciao grazie',
  pt: 'o a os as e é de que um uma para com não em do da no na por mais mas como são você muito obrigado olá',
  nl: 'de het een en is van dat niet ik je in op met voor zijn er maar ook als dit wat hoe bij nog',
  sv: 'och att det är som en på av för inte med jag har till den om de var ett men så hej tack',
  da: 'og at det er en på af for ikke med jeg har til den de var et men så hej tak hvad',
  no: 'og at det er en på av for ikke med jeg har til den de var et men så hei takk hva',
  fi: 'ja on ei se että hän oli ovat mutta kun tai olen minä sinä me te he kiitos moi',
  pl: 'i w nie na jest to się że z do jak co ale tak czy jestem dziękuję cześć',
  tr: 've bir bu da de için ile ne çok ama gibi daha var yok evet hayır merhaba teşekkür',
  id: 'dan yang di ini itu dengan untuk tidak ada dari ke saya kamu kami akan terima kasih',
  ro: 'și în este nu cu o un pe la că de mai sunt pentru dar foarte bună mulțumesc',
  cs: 'a je to že na se v s jsem není jak ale co by tak ano děkuji ahoj',
  hu: 'a az és hogy nem van egy ez de is meg már csak mint köszönöm szia',
  vi: 'và là của có không được trong một những cho với người này đã tôi bạn cảm ơn xin chào',
  sw: 'na ya wa kwa ni la za katika hii yeye mimi wewe sisi asante habari',
};
const WORD_SETS = Object.fromEntries(Object.entries(WORDS).map(([k, v]) => [k, new Set(v.split(' '))]));
// letters only one or two of these languages use
const LETTERS: [RegExp, string, number][] = [
  [/[ñ¿¡]/, 'es', 3], [/[ãõ]/, 'pt', 3], [/ç/, 'pt', 1], [/ç/, 'fr', 1], [/[ß]/, 'de', 3], [/[äöü]/, 'de', 1], [/[œêèàù]/, 'fr', 1],
  [/[å]/, 'sv', 1], [/[øæ]/, 'da', 1], [/[øæ]/, 'no', 1], [/[łąęśźżń]/, 'pl', 3], [/[ğşı]/, 'tr', 3], [/[őű]/, 'hu', 3],
  [/[řůě]/, 'cs', 3], [/[ășțş]/, 'ro', 2], [/[đơưạảấầẩẫậắằẳẵặẹẻẽếềểễệỉịọỏốồổỗộớờởỡợụủứừửữựỳỵỷỹ]/, 'vi', 3], [/[äö]/, 'fi', 1],
];

/** Language code of a piece of text, worked out offline. */
export function detectLanguage(text: string): string | null {
  const t = text.trim();
  if (!/\p{L}/u.test(t)) return null;
  for (const [re, code] of SCRIPTS) if (re.test(t)) return code;
  if (/[؀-ۿ]/.test(t)) return /[ٹڈڑںے]/.test(t) ? 'ur' : /[پچژگ]/.test(t) ? 'fa' : 'ar';
  if (/[Ѐ-ӿ]/.test(t)) return /[іїєґ]/i.test(t) ? 'uk' : /[ў]/i.test(t) ? 'be' : 'ru';
  const lower = t.toLowerCase();
  const score: Record<string, number> = {};
  for (const w of lower.split(/[^\p{L}']+/u)) if (w) for (const [k, set] of Object.entries(WORD_SETS)) if (set.has(w)) score[k] = (score[k] ?? 0) + 1;
  for (const [re, code, n] of LETTERS) if (re.test(lower)) score[code] = (score[code] ?? 0) + n;
  const best = Object.entries(score).sort((a, b) => b[1] - a[1])[0];
  return best ? best[0] : 'en';
}

export function register365(def: (names: string | string[], impl: FnImpl) => void, h: Helpers) {
  const { eager, txt } = h;
  const offline = (names: string[], why: string) => { markUnavailable(names, why); def(names, () => err('#N/A', why)); };
  def('DETECTLANGUAGE', eager(args => {
    const code = detectLanguage(txt(scalar(args[0] ?? null)));
    return code ?? err('#VALUE!', 'There is no text to look at');
  }));
  // registered after the general list, which marked it unavailable: it works offline here
  UNAVAILABLE.delete('DETECTLANGUAGE');
  // ECMA.CEILING is the old CEILING kept for files from Excel 2010
  def('ECMA.CEILING', (nodes, ev, ctx) => h.registry().get('CEILING')!(nodes, ev, ctx));
  offline(['TRANSLATE'], 'TRANSLATE needs an online translation service, which MeeBI does not call. DETECTLANGUAGE works offline.');
  offline(['COPILOT'], 'COPILOT sends your prompt to Microsoft\'s online AI. In MeeBI ask in plain English with Auto > Ask a question instead.');
  offline(['FIELDVALUE'], 'FIELDVALUE reads Stocks and Geography data types, which come from Microsoft\'s online service. Import the figures as a table instead.');
  // Python in a cell runs on this computer, in the background Python worker
  def('PY', pyCellFunction);
  offline(['IMPORTCSV', 'IMPORTTEXT'], 'A formula cannot read files from your disk in MeeBI. Use Data > Get data to load the file; it refreshes when you ask.');
}

export const HELP_365: [string, string, string, string][] = [
  ['ECMA.CEILING', 'ECMA.CEILING(number, significance)', 'Rounds up to a multiple of significance (the Excel 2010 version of CEILING).', 'Compatibility'],
  ['FIELDVALUE', 'FIELDVALUE(value, field_name)', 'In Excel, a field of a Stocks or Geography data type. Those need Microsoft\'s online service, so MeeBI returns #N/A.', 'Lookup'],
  ['COPILOT', 'COPILOT(prompt, [context], ...)', 'In Excel, asks Microsoft\'s online AI. MeeBI never sends data away, so it returns #N/A: use Auto > Ask a question.', 'Text'],
  ['PY', 'PY(code, [return_type])', 'Runs Python on this computer. xl("A1:B10", headers=True) reads a range (a pandas DataFrame when pandas is bundled, else a list of rows); the last line is the result and spills into the grid. Shows #BUSY! while it runs and #PYTHON! with the message when it fails. return_type 0 shows a Python object\'s description instead of its values.', 'Add-in'],
  ['IMPORTCSV', 'IMPORTCSV(path, [skip_rows], [take_rows], [locale])', 'In Excel, reads a CSV file into the grid. In MeeBI use Data > Get data, which refreshes only when you ask.', 'Web'],
  ['IMPORTTEXT', 'IMPORTTEXT(path, [delimiter], [skip_rows], [take_rows], [encoding], [locale])', 'In Excel, reads a text file into the grid. In MeeBI use Data > Get data, which refreshes only when you ask.', 'Web'],
];

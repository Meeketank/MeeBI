// Currencies: the full ISO 4217 list with symbols, currency number formats,
// and exchange rates that are fetched only when the person asks.

import type { FxRates } from './types';

export interface Currency { code: string; symbol: string; name: string; decimals?: number }

// code, symbol, name[, decimals]
const RAW: [string, string, string, number?][] = [
  ['INR', '₹', 'Indian rupee'], ['USD', '$', 'US dollar'], ['EUR', '€', 'Euro'], ['GBP', '£', 'British pound'], ['JPY', '¥', 'Japanese yen', 0],
  ['CNY', 'CN¥', 'Chinese yuan'], ['AUD', 'A$', 'Australian dollar'], ['CAD', 'C$', 'Canadian dollar'], ['CHF', 'CHF ', 'Swiss franc'], ['SGD', 'S$', 'Singapore dollar'],
  ['AED', 'AED ', 'UAE dirham'], ['SAR', 'SAR ', 'Saudi riyal'], ['HKD', 'HK$', 'Hong Kong dollar'], ['NZD', 'NZ$', 'New Zealand dollar'], ['ZAR', 'R ', 'South African rand'],
  ['KRW', '₩', 'South Korean won', 0], ['BRL', 'R$', 'Brazilian real'], ['MXN', 'MX$', 'Mexican peso'], ['RUB', '₽', 'Russian ruble'], ['TRY', '₺', 'Turkish lira'],
  ['SEK', 'kr ', 'Swedish krona'], ['NOK', 'kr ', 'Norwegian krone'], ['DKK', 'kr ', 'Danish krone'], ['PLN', 'zł ', 'Polish złoty'], ['THB', '฿', 'Thai baht'],
  ['IDR', 'Rp ', 'Indonesian rupiah', 0], ['MYR', 'RM ', 'Malaysian ringgit'], ['PHP', '₱', 'Philippine peso'], ['VND', '₫', 'Vietnamese đồng', 0], ['PKR', 'Rs ', 'Pakistani rupee'],
  ['BDT', '৳', 'Bangladeshi taka'], ['LKR', 'Rs ', 'Sri Lankan rupee'], ['NPR', 'रू ', 'Nepalese rupee'], ['BTN', 'Nu. ', 'Bhutanese ngultrum'], ['MVR', 'Rf ', 'Maldivian rufiyaa'],
  ['AFN', '؋', 'Afghan afghani'], ['ALL', 'L ', 'Albanian lek'], ['AMD', '֏', 'Armenian dram'], ['ANG', 'ƒ', 'Netherlands Antillean guilder'], ['AOA', 'Kz ', 'Angolan kwanza'],
  ['ARS', 'AR$', 'Argentine peso'], ['AWG', 'Afl. ', 'Aruban florin'], ['AZN', '₼', 'Azerbaijani manat'], ['BAM', 'KM ', 'Bosnia-Herzegovina mark'], ['BBD', 'Bds$', 'Barbadian dollar'],
  ['BGN', 'лв ', 'Bulgarian lev'], ['BHD', 'BD ', 'Bahraini dinar', 3], ['BIF', 'FBu ', 'Burundian franc', 0], ['BMD', 'BD$', 'Bermudian dollar'], ['BND', 'B$', 'Brunei dollar'],
  ['BOB', 'Bs ', 'Bolivian boliviano'], ['BSD', 'B$', 'Bahamian dollar'], ['BWP', 'P ', 'Botswana pula'], ['BYN', 'Br ', 'Belarusian ruble'], ['BZD', 'BZ$', 'Belize dollar'],
  ['CDF', 'FC ', 'Congolese franc'], ['CLP', 'CLP$', 'Chilean peso', 0], ['COP', 'COL$', 'Colombian peso'], ['CRC', '₡', 'Costa Rican colón'], ['CUP', '$MN ', 'Cuban peso'],
  ['CVE', 'Esc ', 'Cape Verdean escudo'], ['CZK', 'Kč ', 'Czech koruna'], ['DJF', 'Fdj ', 'Djiboutian franc', 0], ['DOP', 'RD$', 'Dominican peso'], ['DZD', 'DA ', 'Algerian dinar'],
  ['EGP', 'E£', 'Egyptian pound'], ['ERN', 'Nfk ', 'Eritrean nakfa'], ['ETB', 'Br ', 'Ethiopian birr'], ['FJD', 'FJ$', 'Fijian dollar'], ['FKP', 'FK£', 'Falkland Islands pound'],
  ['GEL', '₾', 'Georgian lari'], ['GHS', 'GH₵', 'Ghanaian cedi'], ['GIP', '£', 'Gibraltar pound'], ['GMD', 'D ', 'Gambian dalasi'], ['GNF', 'FG ', 'Guinean franc', 0],
  ['GTQ', 'Q ', 'Guatemalan quetzal'], ['GYD', 'G$', 'Guyanese dollar'], ['HNL', 'L ', 'Honduran lempira'], ['HTG', 'G ', 'Haitian gourde'], ['HUF', 'Ft ', 'Hungarian forint'],
  ['ILS', '₪', 'Israeli new shekel'], ['IQD', 'IQD ', 'Iraqi dinar', 0], ['IRR', '﷼', 'Iranian rial', 0], ['ISK', 'kr ', 'Icelandic króna', 0], ['JMD', 'J$', 'Jamaican dollar'],
  ['JOD', 'JD ', 'Jordanian dinar', 3], ['KES', 'KSh ', 'Kenyan shilling'], ['KGS', 'som ', 'Kyrgyzstani som'], ['KHR', '៛', 'Cambodian riel'], ['KMF', 'CF ', 'Comorian franc', 0],
  ['KWD', 'KD ', 'Kuwaiti dinar', 3], ['KYD', 'CI$', 'Cayman Islands dollar'], ['KZT', '₸', 'Kazakhstani tenge'], ['LAK', '₭', 'Lao kip', 0], ['LBP', 'L£', 'Lebanese pound', 0],
  ['LRD', 'L$', 'Liberian dollar'], ['LSL', 'L ', 'Lesotho loti'], ['LYD', 'LD ', 'Libyan dinar', 3], ['MAD', 'MAD ', 'Moroccan dirham'], ['MDL', 'L ', 'Moldovan leu'],
  ['MGA', 'Ar ', 'Malagasy ariary', 0], ['MKD', 'ден ', 'Macedonian denar'], ['MMK', 'K ', 'Myanmar kyat', 0], ['MNT', '₮', 'Mongolian tögrög'], ['MOP', 'MOP$', 'Macanese pataca'],
  ['MRU', 'UM ', 'Mauritanian ouguiya'], ['MUR', 'Rs ', 'Mauritian rupee'], ['MWK', 'MK ', 'Malawian kwacha'], ['MZN', 'MT ', 'Mozambican metical'], ['NAD', 'N$', 'Namibian dollar'],
  ['NGN', '₦', 'Nigerian naira'], ['NIO', 'C$', 'Nicaraguan córdoba'], ['OMR', 'OMR ', 'Omani rial', 3], ['PAB', 'B/. ', 'Panamanian balboa'], ['PEN', 'S/ ', 'Peruvian sol'],
  ['PGK', 'K ', 'Papua New Guinean kina'], ['PYG', '₲', 'Paraguayan guaraní', 0], ['QAR', 'QR ', 'Qatari riyal'], ['RON', 'lei ', 'Romanian leu'], ['RSD', 'din ', 'Serbian dinar', 0],
  ['RWF', 'FRw ', 'Rwandan franc', 0], ['SBD', 'SI$', 'Solomon Islands dollar'], ['SCR', 'SR ', 'Seychellois rupee'], ['SDG', 'SDG ', 'Sudanese pound'], ['SHP', '£', 'Saint Helena pound'],
  ['SLE', 'Le ', 'Sierra Leonean leone'], ['SOS', 'Sh ', 'Somali shilling'], ['SRD', 'Sr$', 'Surinamese dollar'], ['SSP', 'SS£', 'South Sudanese pound'], ['STN', 'Db ', 'São Tomé dobra'],
  ['SYP', 'LS ', 'Syrian pound', 0], ['SZL', 'E ', 'Swazi lilangeni'], ['TJS', 'SM ', 'Tajikistani somoni'], ['TMT', 'm ', 'Turkmenistani manat'], ['TND', 'DT ', 'Tunisian dinar', 3],
  ['TOP', 'T$', 'Tongan paʻanga'], ['TTD', 'TT$', 'Trinidad and Tobago dollar'], ['TWD', 'NT$', 'New Taiwan dollar'], ['TZS', 'TSh ', 'Tanzanian shilling'], ['UAH', '₴', 'Ukrainian hryvnia'],
  ['UGX', 'USh ', 'Ugandan shilling', 0], ['UYU', '$U ', 'Uruguayan peso'], ['UZS', 'soʻm ', 'Uzbekistani soʻm'], ['VES', 'Bs.S ', 'Venezuelan bolívar'], ['VUV', 'VT ', 'Vanuatu vatu', 0],
  ['WST', 'WS$', 'Samoan tālā'], ['XAF', 'FCFA ', 'Central African CFA franc', 0], ['XCD', 'EC$', 'East Caribbean dollar'], ['XOF', 'CFA ', 'West African CFA franc', 0], ['XPF', 'CFPF ', 'CFP franc', 0],
  ['YER', 'YR ', 'Yemeni rial'], ['ZMW', 'ZK ', 'Zambian kwacha'], ['ZWL', 'Z$', 'Zimbabwean dollar'],
  ['BTC', '₿', 'Bitcoin', 8], ['XAU', 'XAU ', 'Gold (troy ounce)', 4], ['XAG', 'XAG ', 'Silver (troy ounce)', 4],
];

export const CURRENCIES: Currency[] = RAW.map(([code, symbol, name, decimals]) => ({ code, symbol, name, decimals }));
const BY_CODE = new Map(CURRENCIES.map(c => [c.code, c]));
/** The currencies most people pick, shown first in menus. */
export const COMMON_CURRENCIES = ['INR', 'USD', 'EUR', 'GBP', 'JPY', 'CNY', 'AUD', 'CAD', 'AED', 'SGD', 'CHF'];

export const currencyByCode = (code: string): Currency | undefined => BY_CODE.get(code.toUpperCase());

/** Best currency for a symbol ("₹" → INR, "$" → USD). */
export function currencyForSymbol(sym: string): Currency | undefined {
  const s = sym.trim();
  if (!s) return undefined;
  const pref: Record<string, string> = { '$': 'USD', '¥': 'JPY', '£': 'GBP', 'kr': 'SEK', 'Rs': 'INR', 'Rs.': 'INR', 'R': 'ZAR', 'C$': 'CAD', 'L': 'ALL' };
  if (pref[s]) return BY_CODE.get(pref[s]);
  return BY_CODE.get(s.toUpperCase()) ?? CURRENCIES.find(c => c.symbol.trim() === s);
}

export interface CurrencyFormatOptions {
  code: string;
  decimals?: number;
  /** show "$" (symbol) or "USD" (code) */
  display?: 'symbol' | 'code';
  negative?: 'minus' | 'red' | 'parens' | 'redParens';
  /** Indian lakh/crore grouping: 12,34,567 */
  lakh?: boolean;
  accounting?: boolean;
}

const quote = (s: string) => `"${s.replace(/"/g, '')}"`;

/** An Excel number format code for a currency. */
export function currencyFormat(o: CurrencyFormatOptions): string {
  const cur = currencyByCode(o.code);
  const label = o.display === 'code' ? `${o.code.toUpperCase()} ` : cur?.symbol ?? `${o.code.toUpperCase()} `;
  const dp = o.decimals ?? cur?.decimals ?? 2;
  const num = (o.lakh ? '#,##,##0' : '#,##0') + (dp > 0 ? '.' + '0'.repeat(dp) : '');
  const sym = quote(label);
  if (o.accounting) {
    const zero = dp > 0 ? `"-"${'?'.repeat(dp)}` : '"-"';
    return `_(${sym}* ${num}_);_(${sym}* (${num});_(${sym}* ${zero}_);_(@_)`;
  }
  const pos = `${sym}${num}`;
  switch (o.negative) {
    case 'red': return `${pos};[Red]-${pos}`;
    case 'parens': return `${pos}_);(${pos})`;
    case 'redParens': return `${pos}_);[Red](${pos})`;
    default: return pos;
  }
}

/** Reads a currency format code back into options (for the Format Cells dialog). */
export function parseCurrencyFormat(code?: string): CurrencyFormatOptions | null {
  if (!code) return null;
  const first = code.split(';')[0];
  const m = /"([^"]+)"/.exec(first);
  if (!m) return null;
  const label = m[1];
  const byCode = /^([A-Z]{3}) ?$/.exec(label);
  const cur = byCode ? currencyByCode(byCode[1]) : CURRENCIES.find(c => c.symbol === label) ?? currencyForSymbol(label);
  if (!cur) return null;
  const plain = first.replace(/"[^"]*"/g, '');
  if (!/[#0]/.test(plain)) return null;
  const dp = /\.(0+)/.exec(plain)?.[1].length ?? 0;
  const secs = code.split(';');
  const accounting = /^_\(/.test(first) && /\*/.test(first);
  const neg = secs[1] ?? '';
  const negative = !neg ? 'minus' : /\[Red\]/i.test(neg) ? (/\(/.test(neg) ? 'redParens' : 'red') : /\(/.test(neg) ? 'parens' : 'minus';
  return { code: cur.code, decimals: dp, display: byCode ? 'code' : 'symbol', negative, lakh: /#,##,##0/.test(plain), accounting };
}

// ── exchange rates ───────────────────────────────────────────────────────

export const CURRENCY_ALIASES: Record<string, string> = {
  // Indian Rupee
  'RUPEE': 'INR', 'RUPEES': 'INR', 'RUPPEE': 'INR', 'RUPPEES': 'INR',
  'INR': 'INR', 'RS': 'INR', 'RS.': 'INR', '₹': 'INR', 'INDIAN RUPEE': 'INR',
  // US Dollar
  'DOLLAR': 'USD', 'DOLLARS': 'USD', 'USD': 'USD', '$': 'USD', 'US DOLLAR': 'USD', 'BUCKS': 'USD',
  // Euro
  'EURO': 'EUR', 'EUROS': 'EUR', 'EUR': 'EUR', '€': 'EUR',
  // British Pound
  'POUND': 'GBP', 'POUNDS': 'GBP', 'GBP': 'GBP', '£': 'GBP', 'STERLING': 'GBP', 'QUID': 'GBP',
  // Japanese Yen
  'YEN': 'JPY', 'JPY': 'JPY', '¥': 'JPY', 'JAPANESE YEN': 'JPY',
  // Chinese Yuan
  'YUAN': 'CNY', 'CNY': 'CNY', 'RMB': 'CNY', 'RENMINBI': 'CNY',
  // Canadian Dollar
  'CAD': 'CAD', 'C$': 'CAD', 'CANADIAN DOLLAR': 'CAD',
  // Australian Dollar
  'AUD': 'AUD', 'A$': 'AUD', 'AUSTRALIAN DOLLAR': 'AUD',
  // Swiss Franc
  'CHF': 'CHF', 'FRANC': 'CHF', 'SWISS FRANC': 'CHF',
  // UAE Dirham
  'AED': 'AED', 'DIRHAM': 'AED', 'DIRHAMS': 'AED', 'UAE DIRHAM': 'AED',
  // Saudi Riyal
  'SAR': 'SAR', 'RIYAL': 'SAR', 'RIYALS': 'SAR', 'SAUDI RIYAL': 'SAR',
  // Singapore Dollar
  'SGD': 'SGD', 'S$': 'SGD', 'SINGAPORE DOLLAR': 'SGD',
  // Russian Ruble
  'RUB': 'RUB', 'RUBLE': 'RUB', 'RUBLES': 'RUB', '₽': 'RUB',
  // Kuwaiti Dinar
  'KWD': 'KWD', 'DINAR': 'KWD', 'KUWAITI DINAR': 'KWD',
  // Brazilian Real
  'BRL': 'BRL', 'REAL': 'BRL', 'R$': 'BRL',
};

export const DEFAULT_BASELINE_RATES: Record<string, number> = {
  USD: 1,
  INR: 84.07,
  EUR: 0.92,
  GBP: 0.77,
  JPY: 152.1,
  AED: 3.67,
  SAR: 3.75,
  CAD: 1.38,
  AUD: 1.51,
  CHF: 0.86,
  CNY: 7.12,
  SGD: 1.32,
  NZD: 1.66,
  ZAR: 17.65,
  BRL: 5.70,
  RUB: 96.5,
  TRY: 34.2,
  KWD: 0.31,
};

export function normalizeCurrencyCode(input: unknown): string {
  if (input == null) return '';
  if (typeof input === 'object' && input && 'eta' in (input as any)) {
    input = (input as any).eta;
  }
  const str = typeof input === 'string' ? input : typeof input === 'number' ? String(input) : (input as any)?.toString ? String(input) : '';
  const clean = str.trim().replace(/^['"]|['"]$/g, '').toUpperCase();
  if (!clean) return '';
  if (CURRENCY_ALIASES[clean]) return CURRENCY_ALIASES[clean];
  const byCode = currencyByCode(clean);
  if (byCode) return byCode.code;
  const bySym = currencyForSymbol(clean);
  if (bySym) return bySym.code;
  const byName = CURRENCIES.find(c => c.name.toUpperCase() === clean || c.name.toUpperCase().startsWith(clean));
  if (byName) return byName.code;
  return clean;
}

export function isCurrencyName(input: unknown): boolean {
  if (input == null) return false;
  const str = typeof input === 'string' ? input : typeof input === 'number' ? String(input) : '';
  if (!str) return false;
  const clean = str.trim().replace(/^['"]|['"]$/g, '').toUpperCase();
  if (!clean) return false;
  return Boolean(
    CURRENCY_ALIASES[clean] ||
    currencyByCode(clean) ||
    currencyForSymbol(clean) ||
    CURRENCIES.some(c => c.name.toUpperCase() === clean)
  );
}

/** Cross rate between two currencies from a rates table (units of `to` per 1 `from`). */
export function crossRate(fx: FxRates | undefined, from: unknown, to: unknown, allowFallback = false): number | null {
  const f = normalizeCurrencyCode(from);
  const t = normalizeCurrencyCode(to);
  if (!f || !t) return null;
  if (f === t) return 1;

  if (fx && fx.rates) {
    const rf = f === fx.base ? 1 : fx.rates[f];
    const rt = t === fx.base ? 1 : fx.rates[t];
    if (rf && rt) return rt / rf;
  }

  // Fallback to baseline default rates if permitted or if rates haven't been fetched yet
  if (allowFallback) {
    const baseF = DEFAULT_BASELINE_RATES[f];
    const baseT = DEFAULT_BASELINE_RATES[t];
    if (baseF && baseT) {
      return baseT / baseF;
    }
  }

  return null;
}

const SOURCES: { name: string; url: (base: string) => string; read: (j: Record<string, unknown>) => Record<string, number> | null }[] = [
  { name: 'open.er-api.com', url: b => `https://open.er-api.com/v6/latest/${b}`, read: j => (j.result === 'success' ? (j.rates as Record<string, number>) : null) },
  { name: 'frankfurter.app (ECB)', url: b => `https://api.frankfurter.app/latest?from=${b}`, read: j => (j.rates ? { ...(j.rates as Record<string, number>) } : null) },
];

/**
 * Downloads current exchange rates. Called only when the person asks (a Refresh
 * button or command); formulas read the stored table and never fetch by themselves.
 */
export async function fetchFxRates(base = 'USD', fetchFn: typeof fetch = fetch): Promise<FxRates> {
  const errors: string[] = [];
  for (const src of SOURCES) {
    try {
      const res = await fetchFn(src.url(base));
      if (!res.ok) { errors.push(`${src.name}: HTTP ${res.status}`); continue; }
      const rates = src.read(await res.json());
      if (!rates || !Object.keys(rates).length) { errors.push(`${src.name}: no rates`); continue; }
      rates[base] = 1;
      return { base, rates, at: new Date().toISOString(), source: src.name };
    } catch (e) {
      errors.push(`${src.name}: ${(e as Error).message}`);
    }
  }
  throw new Error(`Couldn't download exchange rates (${errors.join('; ')}). Check the internet connection, or type rates in by hand.`);
}

/** ISO code of the workbook's default currency. */
export function defaultCurrencyCode(settings: { currency: string; currencyCode?: string }): string {
  return settings.currencyCode ?? currencyForSymbol(settings.currency)?.code ?? 'INR';
}

// ── switching the workbook's currency ────────────────────────────────────

const BARE_SYMBOLS = /[₹$€£¥₩₽₺₦₱₫₪৳₴₸₿]/;
const isCurrencyLabel = (label: string): boolean => {
  const t = label.trim();
  if (!t) return false;
  if (/^[A-Z]{3}$/.test(t)) return !!currencyByCode(t);
  return CURRENCIES.some(c => c.symbol.trim() === t) || BARE_SYMBOLS.test(t) && t.length <= 4;
};

/** A number format code with every currency label in it changed to `symbol`.
 *  Codes with no currency come back unchanged. */
export function swapFormatCurrency(fmt: string, symbol: string): string {
  if (!fmt || !/[#0?]/.test(fmt)) return fmt;
  const q = quote(symbol);
  let out = '';
  let i = 0;
  while (i < fmt.length) {
    const ch = fmt[i];
    if (ch === '"') {
      const end = fmt.indexOf('"', i + 1);
      const seg = end < 0 ? fmt.slice(i) : fmt.slice(i, end + 1);
      const inner = seg.replace(/^"|"$/g, '');
      out += isCurrencyLabel(inner) ? q : seg;
      i += seg.length;
    } else if (ch === '[' && fmt[i + 1] === '$') {
      const end = fmt.indexOf(']', i);
      const seg = end < 0 ? fmt.slice(i) : fmt.slice(i, end + 1);
      const label = seg.slice(2).replace(/[-\]].*$/, '');
      out += label && isCurrencyLabel(label) ? q : seg;
      i += seg.length;
    } else if (ch === '\\') {
      const next = fmt[i + 1] ?? '';
      out += BARE_SYMBOLS.test(next) ? q : ch + next;
      i += 2;
    } else if (BARE_SYMBOLS.test(ch)) {
      out += q; i++;
    } else { out += ch; i++; }
  }
  return out;
}

const FORMAT_KEYS = new Set(['nf', 'format', 'numberFormat', 'fmt', 'formatString']);

/** Deep copy of `obj` with every number format (keys nf, format, numberFormat...) switched
 *  to `symbol`. Unchanged branches keep their identity. */
export function swapFormatsDeep<T>(obj: T, symbol: string): T {
  const walk = (v: unknown, depth: number): unknown => {
    if (depth > 12 || v === null || typeof v !== 'object') return v;
    if (Array.isArray(v)) {
      if (v.length && typeof v[0] !== 'object') return v;
      let changed = false;
      const next = v.map(x => { const y = walk(x, depth + 1); if (y !== x) changed = true; return y; });
      return changed ? next : v;
    }
    let copy: Record<string, unknown> | null = null;
    for (const [k, x] of Object.entries(v as Record<string, unknown>)) {
      let y: unknown = x;
      if (typeof x === 'string') { if (FORMAT_KEYS.has(k)) y = swapFormatCurrency(x, symbol); }
      else if (x && typeof x === 'object') y = walk(x, depth + 1);
      if (y !== x) { copy ??= { ...(v as Record<string, unknown>) }; copy[k] = y; }
    }
    return copy ?? v;
  };
  return walk(obj, 0) as T;
}

/** The workbook with its default currency set to `code` and every currency number format
 *  (cells, columns, measures, calculation items, visuals) showing that currency. */
export function swapCurrency<W extends { settings: { currency: string; currencyCode?: string } }>(wb: W, code: string): W {
  const cur = currencyByCode(code);
  const symbol = cur?.symbol ?? `${code.toUpperCase()} `;
  const { settings, ...rest } = wb;
  const swapped = swapFormatsDeep(rest, symbol);
  return { ...swapped, settings: { ...settings, currency: symbol.trim(), currencyCode: cur?.code ?? code.toUpperCase() } } as unknown as W;
}

/** The currency a number format shows ("USD" for "$"#,##0.00), or null when it shows none. */
export function formatCurrencyCode(fmt?: string): string | null {
  if (!fmt) return null;
  const parsed = parseCurrencyFormat(fmt);
  if (parsed) return parsed.code;
  const bare = /\[\$([^\]-]+)|(?<!\\)([₹$€£¥₩₽₺₦₱₫₪৳₴₸₿])/.exec(fmt.split(';')[0].replace(/"[^"]*"/g, ''));
  const sym = bare?.[1] ?? bare?.[2];
  return sym ? currencyForSymbol(sym)?.code ?? null : null;
}

/** Column references in a DAX formula, as "table|column" (table is '' when not named). */
function columnRefs(formula: string): string[] {
  const out: string[] = [];
  const re = /('(?:[^']|'')+'|[A-Za-z_][\w.]*)?\[([^\]]+)\]/g;
  for (let m; (m = re.exec(formula)); ) out.push(`${(m[1] ?? '').replace(/^'|'$/g, '').replace(/''/g, "'").toLowerCase()}|${m[2].toLowerCase()}`);
  return out;
}

/** Does a measure only add up one column (SUM(Orders[Sales]))? Then it shows that column's currency. */
export function measureOfColumn(formula: string, table: string, column: string): boolean {
  const refs = columnRefs(formula);
  return refs.length > 0 && refs.every(r => r === `${table.toLowerCase()}|${column.toLowerCase()}`);
}

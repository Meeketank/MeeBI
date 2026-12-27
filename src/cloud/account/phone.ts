// Country calling codes for the profile's phone field. The list and the stored format match MeeForms
// (packages/form-renderer/src/countries.ts): the shared MeeBuilds profile keeps "+91 98765 43210", the
// calling code, one space, then the number as typed, so both apps read the same value.

const DIAL: Record<string, string> = Object.fromEntries(('IN:91 US:1 CA:1 GB:44 AU:61 NZ:64 AE:971 SA:966 QA:974 KW:965 OM:968 BH:973 SG:65 MY:60 ID:62 TH:66 VN:84 PH:63 JP:81 KR:82 CN:86 HK:852 TW:886 MO:853 PK:92 BD:880 LK:94 NP:977 BT:975 MV:960 AF:93 IR:98 IQ:964 IL:972 JO:962 LB:961 SY:963 TR:90 EG:20 ZA:27 NG:234 KE:254 GH:233 ET:251 TZ:255 UG:256 DZ:213 MA:212 TN:216 LY:218 SD:249 AO:244 MZ:258 ZW:263 ZM:260 RW:250 SN:221 CI:225 CM:237 DE:49 FR:33 IT:39 ES:34 PT:351 NL:31 BE:32 LU:352 CH:41 AT:43 IE:353 IS:354 DK:45 SE:46 NO:47 FI:358 PL:48 CZ:420 SK:421 HU:36 RO:40 BG:359 GR:30 HR:385 RS:381 SI:386 BA:387 AL:355 MK:389 UA:380 BY:375 RU:7 KZ:7 UZ:998 GE:995 AM:374 AZ:994 MX:52 BR:55 AR:54 CL:56 CO:57 PE:51 VE:58 EC:593 UY:598 PY:595 BO:591 CR:506 PA:507 GT:502 SV:503 HN:504 NI:505 CU:53 DO:1 JM:1 TT:1 PR:1 MM:95 KH:855 LA:856 MN:976 FJ:679 PG:675 MU:230 CY:357 MT:356 EE:372 LV:371 LT:370').split(' ').map(x => x.split(':')));

/** Where a shared calling code (+1, +7) is read back without other hints. */
const PRIMARY: Record<string, string> = { '1': 'US', '7': 'RU' };

const flag = (c: string) => String.fromCodePoint(...[...c].map(ch => 127397 + ch.charCodeAt(0)));

export interface DialCountry { code: string; name: string; dial: string; flag: string }

let cache: DialCountry[] | null = null;
/** Countries with a calling code, sorted by name: { code: "IN", name: "India", dial: "+91", flag }. */
export function dialCountries(): DialCountry[] {
  if (cache) return cache;
  let dn: Intl.DisplayNames | null = null;
  try { dn = new Intl.DisplayNames(['en'], { type: 'region' }); } catch { dn = null; }
  cache = Object.keys(DIAL).map(code => ({ code, name: dn?.of(code) ?? code, dial: `+${DIAL[code]}`, flag: flag(code) }))
    .sort((a, b) => a.name.localeCompare(b.name));
  return cache;
}

export const dialOf = (code: string) => (DIAL[code] ? `+${DIAL[code]}` : '');

/** Split a saved "+91 98765 43210" into its country and the rest. `preferred` wins when it shares the
 *  calling code (a Canadian number stays Canadian), and is used when there is no calling code at all. */
export function splitPhone(value: string, preferred = 'IN'): { country: string; national: string } {
  const v = (value || '').trim();
  const m = v.match(/^\+(\d+)\s*(.*)$/);
  if (m) {
    for (let len = Math.min(3, m[1].length); len >= 1; len--) {
      const dial = m[1].slice(0, len);
      const code = DIAL[preferred] === dial ? preferred : PRIMARY[dial] ?? Object.keys(DIAL).find(k => DIAL[k] === dial);
      if (code) return { country: code, national: `${m[1].slice(len)}${m[2] ? ` ${m[2]}` : ''}`.trim() };
    }
  }
  return { country: DIAL[preferred] ? preferred : 'IN', national: v.replace(/^\+/, '') };
}

/** The stored form: "+91 98765 43210", or '' when no number was typed (the field is optional). */
export function joinPhone(country: string, national: string): string {
  const n = national.trim();
  return n ? `${dialOf(country) || dialOf('IN')} ${n}` : '';
}

/** A sensible starting country for someone with no saved number: India for an Indian time zone, else the
 *  browser's region when we know its calling code, else India. */
export function defaultCountry(langs: readonly string[] = typeof navigator !== 'undefined' ? navigator.languages ?? [navigator.language] : [], timeZone = guessTimeZone()): string {
  if (/^Asia\/(Kolkata|Calcutta)$/.test(timeZone)) return 'IN';
  for (const l of langs) {
    const region = l?.split(/[-_]/)[1]?.toUpperCase();
    if (region && region.length === 2 && DIAL[region]) return region;
  }
  return 'IN';
}

function guessTimeZone() {
  try { return Intl.DateTimeFormat().resolvedOptions().timeZone || ''; } catch { return ''; }
}

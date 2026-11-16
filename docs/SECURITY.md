# MeeBI security: what is protected, and what is not

MeeBI keeps work on your device, but that alone doesn't make files, scripts, browser storage or
app updates safe. This page says what MeeBI does about each, and where the limits are. None of
this has had an independent security review yet; treat it as defence in depth, not a guarantee.

## Encrypted files

Used by **File > Save copy with a password** (.meebi), **Save to Google Drive encrypted**, **Backups > Back up with a password**
(.meebibackup) and **Export encrypted (.tank)** for custom formulas. Code: `src/security/seal.ts`.

| Part | Choice |
|---|---|
| Cipher | AES-256-GCM (WebCrypto), 128-bit tag |
| Key | PBKDF2-SHA-256, 600,000 rounds, random 16-byte salt per file |
| Nonce | random 12 bytes per file |
| Header | magic, format version, key method, rounds, salt, nonce, kind of file; bound to the content as additional authenticated data |
| Tampering | any change to header or content fails to open ("wrong password, or the file was changed") |
| Crafted headers | rounds outside 100,000 to 10,000,000 are refused before any work is done |
| Built-in keys | none. A lost password cannot be recovered by anyone, MeeBI included |

Formats:

* `.meebi`: plain files are gzip JSON, as before. Encrypted files start with `\x89MBSEAL\n`, and hold the gzip bytes sealed as above.
* `.tank` format 2 (`\x89TANK\x02\xFE\xFD`): formulas sealed as above.
* `.tank` format 1 (`\x89TANK\x01\xFE\xFD`, written when no password is given, and by older versions): **scrambled, not encrypted**. The key is built into MeeBI, so anyone with MeeBI or this source can read it. It still opens, and the app labels it as not encrypted.
* `.meebibackup`: a plain zip of .meebi files, or the zip sealed as above.

## Device encryption (autosaved work)

Turned on in **Trust & security > Work saved on this device**. Code: `src/security/vault.ts` (crypto)
and `src/io/persist.ts` (storage). Works the same on the website and in the desktop app, which keeps
its autosave in the same storage.

| Part | Choice |
|---|---|
| What is encrypted | every workbook record, every row chunk, version snapshots, the version list, the recent list and the last-opened id |
| Data key | one random AES-256-GCM key per device, made by WebCrypto |
| Records | AES-256-GCM, a random 12-byte nonce per write; the record's storage key (`wb:…`, `rows:…`) is bound as additional data, so a record moved under another name or edited outside MeeBI is refused |
| Passcode | PBKDF2-SHA-256, 600,000 rounds, random 16-byte salt; wraps the data key (AES-GCM) |
| Recovery code | 160 random bits shown once (Crockford base32, 8 groups of 4); wraps the data key separately (PBKDF2, 100,000 rounds) |
| In memory | the unwrapped data key is a non-extractable `CryptoKey` in that tab only; locking drops it, and every file password kept for Drive sync |
| Changing the passcode | re-wraps the data key; nothing is re-encrypted, and the recovery code keeps working |
| Auto-lock | after 5 minutes to 4 hours without use (15 by default), or never; **Lock now** locks every open tab |
| Wrong guesses | each one costs the 600,000 rounds; after three, the lock screen waits longer each time (up to 5 minutes) |
| Turning on / off | existing records are re-encrypted (or decrypted) in the background, queued with autosave so nothing is overwritten; a change cut short by closing the tab is finished at the next unlock |

Not covered: settings kept in `localStorage` (trusted-workbook fingerprints, trained formulas, Drive
file links, the short-lived Google access token), and file handles for the daily backup folder. A
workbook that is open stays readable in that tab's memory while unlocked. Browsers may keep deleted
plain copies on disk until they compact their storage, so turn encryption on before storing sensitive
work, not after.

## Encrypted Google Drive workbooks

**Google Drive > Save to Google Drive encrypted…** (or saving to Drive a workbook opened from an encrypted
file) encrypts the .meebi file on the device, as in *Encrypted files* above, before it is uploaded:
Google, and anyone the file reaches without the password, see only the sealed bytes. Live sync keeps
working: the password is kept in that tab's memory (never stored) until the tab closes or the device
locks, and the key made from it is reused for that visit so saving every few seconds stays fast (one
salt per password per visit, a fresh nonce for every save). People you share it with need the password.

## Workbook trust mode

A workbook from a file (opened, or restored from a backup) may carry code and connections someone
else wrote. Until the person trusts it, MeeBI does not run or connect any of these
(`src/security/trust.ts`):

* JavaScript and Python macros, Python in cells (`=PY`), Python visuals, Code studio Python
* automations, including ones that run when the workbook opens or on a timer
* refreshing data connections (web files, REST, GraphQL, OData, databases, M with web sources) and web-linked tables
* pictures loaded from web addresses (`=IMAGE("https://…")`), which tell their server the file was opened

Data, formulas, pivots and reports work as usual. A bar at the top says what is off; **Trust & security**
lists every item, what its code reaches for (data, changes, network, files, storage, the page) and the
hosts it contacts.

Trust is remembered on the device for the workbook id **and** a SHA-512 fingerprint of all its code and
connections, so a changed file (or a crafted one reusing a trusted workbook's id) is asked about again.
Workbooks made on the device, and workbooks without code, are never restricted. Code made just now from
what the person typed (English commands) runs without a prompt.

### How isolated scripts are

* **Macro time limit.** Every `while`, `do…while` and `for(;;)` loop, and every item a `for…of` walks,
  checks a 30-second limit, so an endless loop stops instead of freezing the tab. Strings, comments,
  regular expressions and template text are left exactly as written; code inside a template's `${…}` is
  checked too. Code a macro builds at run time (`new Function`, `eval`) is not checked: trusted macros
  run with the page's own privileges.
* **JavaScript macros run in the page** with the same access as MeeBI. The capability list comes from
  reading the code; code written to hide what it does can still do anything MeeBI can. Trust is the
  protection here, not a sandbox.
* **Python runs in a separate worker**. Before any script runs, the worker removes cross-origin `fetch`
  and `XMLHttpRequest`, WebSocket, WebTransport, EventSource, IndexedDB, Cache Storage, BroadcastChannel
  and nested workers, on the global and its prototypes (`src/python/worker.ts`). Python can read only
  MeeBI's own files. This has been tested against the obvious escapes, not audited.

## Malicious files

`src/security/limits.ts`, checked before anything is unpacked:

* archives (.xlsx, .xlsm, .ods, .pbix, .pbit, .twbx, backups): at most 20,000 entries, 1.5 GB per entry,
  3 GB in total, and no entry over 50 MB packed more than 1,000 to 1; an archive inside a package is checked again
* compressed .meebi files stop once they unpack past 3 GB (counted while decompressing, not trusted from the header)
* pictures inserted into a sheet: at most 16,384 pixels a side
* the sizes checked are the ones the archive declares; a file that lies about them is still bounded by the unpackers' own buffers, but not as cleanly

## Safe rendering

* Cell text, labels and imported content are rendered as text by React; MeeBI uses no `innerHTML` for workbook content.
* Links from cells, report buttons and chart points open only `http`, `https`, `mailto` and `tel`, in a new tab with `noopener,noreferrer` (`src/security/links.ts`). `javascript:`, `data:`, `file:` and the rest are refused, including with hidden tabs or line breaks.

## Browser hardening (website)

`vercel.json` sends a Content Security Policy and related headers:

* scripts only from MeeBI's own origin, plus the one inline script in `index.html` by its hash (a test keeps the hash in step); no `unsafe-inline` scripts
* `'unsafe-eval'` and `'wasm-unsafe-eval'` are allowed because macros, DuckDB and Python need them
* `frame-ancestors 'none'` and `X-Frame-Options: DENY` (no framing), `object-src 'none'`, `base-uri 'self'`, `form-action 'self'`
* `connect-src` allows `https:` (and `localhost` for a local AI model) because data connections go wherever the person points them; that is also why trust mode, not the CSP, is what keeps a workbook's code from sending data out
* `X-Content-Type-Options: nosniff`, `Referrer-Policy: strict-origin-when-cross-origin`, a `Permissions-Policy` that allows the camera only for MeeBI itself (for Image to Excel) and turns off microphone, location, payment and USB

The desktop app does not use these headers yet (its webview CSP is still unset).

## Safe CSV exports

Text that starts with `=`, `+`, `-`, `@`, tab or carriage return runs as a formula when a CSV opens in a
spreadsheet app. The default **Protect** mode writes such text with a leading `'` (numbers, including
negative ones, are left alone) and says how many cells it changed. **Exact** mode writes values as they
are. The mode is set in Trust & security and applies to sheet, visual and automation CSV exports. Big
DuckDB tables are written exactly as they are.

## Network activity

Shown in Trust & security:

* MeeBI's own files load from the website (or from inside the desktop app). Workbooks are never uploaded.
* The website uses Vercel Analytics and Speed Insights (page views, loading speed, browser, device, country).
* The English helper (website only) sends a sentence the built-in reader can't follow, plus sheet and column names (no cell values), to MeeBI's server, which asks Google's Gemini model to rephrase it. It can be turned off.
  The server checks Origin/Referer, which only turns away other websites' pages (a script can send any
  header). What protects the shared model quota is rate limiting: 12 requests a minute and 300 a day per
  address, and a total daily cap (`ASSIST_DAILY_CAP`, default 5,000). Without a shared store these counts
  are kept per server instance; set `UPSTASH_REDIS_REST_URL` and `UPSTASH_REDIS_REST_TOKEN` (or Vercel KV's
  `KV_REST_API_URL`/`KV_REST_API_TOKEN`) and they hold across every instance. When the store is missing,
  down, slow (over 1.5 seconds) or out of its own monthly allowance, the helper keeps working under much
  lower limits each instance keeps itself: 3 a minute and 30 a day per address, 200 a day per instance
  (`ASSIST_FALLBACK_DAILY_CAP`; `0` pauses the helper instead). Limits the store did count are never
  bypassed. Ask's built-in reader never depends on any of this: totals, counts, averages, rankings and
  charts are answered on the device whether Gemini and the store work or not, and after a failure the
  app stops asking the helper for one to two minutes so no question waits on it.
* Data connections, currency rates, `=IMAGE` pictures and a local AI model contact their addresses only when used.

## Limits to keep in mind

* A workbook password, sheet protection, hidden sheets or hidden columns are **not access control** against someone who has the file or the device.
* Browser storage is **not encrypted unless device encryption is on**, and it is **not a backup**: clearing site data or losing the device removes it.
* Releases are not code-signed with a commercial certificate. Install only from GitHub Releases. MeeBI no longer suggests adding a self-made certificate to Windows' trusted roots, which weakened the whole computer without verifying MeeBI.

## Not done yet

Signed desktop updates, OS keychain unlock (Windows Hello, Touch ID) for the desktop app, a desktop webview CSP, per-connector permission
prompts, sensitive-field masking, a dependency inventory and vulnerability review, parser fuzzing, and an
independent review of all of the above.

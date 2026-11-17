# Final QA findings: what changed and how to check it

QA's verdict on 988be12 was NO-GO, with four P1 and two P2 findings. Each one is fixed on this
branch and has an automated test that fails on 988be12 and passes now. GitHub Actions is not
running checks on this repository at the moment, so these results come from local runs.

| Finding | What changed | Automated test |
| --- | --- | --- |
| P1 Drive save reported success before verifying recovery | After an upload, MeeBI confirms that its upload shows in Drive's version list and that no other save was replaced. A list that is behind, repeated API errors, or a failed pin or download leaves the save as **Checking Drive save…** (kept on the device across a reload, checked again with back-off). The app says **Saved to Drive** only once that check passes, or once the other person's version is pinned and kept (merged in, or saved as its own Drive file). | `src/cloud/google/__tests__/qa-save-verification.test.ts` |
| P1 Ask changed what was counted after a join | "count gift messages by product category" keeps counting filled-in messages through the order lines (1), "count orders" and "count distinct orders" count different orders (2). Only a count of the rows themselves, or of their key, moves to the lines. | `src/engine/__tests__/qa-ask-join-counts.test.ts` |
| P1 Auto-build removed distinct charts | A chart's meaning now includes the table its number comes from and the table its grouping comes from: Actuals and Budget by Region both stay, billing and shipping regions stay apart, a real repeat is still removed. | `src/engine/__tests__/qa-report-dedupe-identity.test.ts` |
| P1 Shared Ask learning could keep sensitive values | Typed values become `{vN}` slots in both the pattern and the plan, also when they hold punctuation (emails, O'Brien-Smith). A record is shared only when it holds approved template fields alone. Shared learning is **off** unless the build sets `VITE_SHARED_LEARNING=on` and the server sets `LEARN_SHARING=on`. | `src/engine/__tests__/qa-shared-learning.test.ts` |
| P2 Offline cache version missed content changes | `precache.json`'s version is a hash of every cached file's name and content, the start page included. | `src/io/__tests__/qa-precache-version.test.ts` |
| P2 CSV guard missed prefixes | A leading tab, carriage return or line feed, `= + - @` after leading spaces, and the full-width `＝ ＋ － ＠` are protected in sheet, chart/table and large-table (DuckDB) exports. Plain numbers and phone numbers are still written as they are. | `src/engine/__tests__/qa-csv-prefixes.test.ts` |

## Existing shared-learning records

The `learning/ask-corpus` branch was checked on 2026-11-17: it holds the 35 seed entries and one
learned entry ("what is total {c1} by all orders"), with no typed values. Nothing needs removing.

## Still to verify by hand on the release candidate

- Two real Google accounts saving the same file at the same moment, including a save made while
  offline and a reload during "Checking Drive save…".
- Opening the exported CSV fixtures in Excel (Windows and Mac, an East Asian locale for the
  full-width signs), Google Sheets and LibreOffice.
- An HTML-only release in a real browser: update, go offline, reopen, and see the new page.
- Production Ask settings: confirm `LEARN_SHARING` is not set on Vercel for the launch.

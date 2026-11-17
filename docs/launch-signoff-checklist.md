# Launch sign-off: manual end-to-end checks

The automated fixes for the senior QA report (two-tab corruption, joined-table counts, offline
update, shared learning) are covered by tests in the repository. The checks below need real
browsers, accounts, a deployment or another operating system, so they have to be done by a person
**on the exact commit proposed for launch**, after it is deployed. GitHub Actions is billing-blocked,
so record the local `npm test`, `npm run typecheck` and `npm run build` results with the commit hash.

Skip a section only if that feature is not part of this launch, and write "not shipped" next to it.

## 1. Two-tab autosave (blocker 1)

1. Import or open a workbook with **more than 2,000 rows** (for example 4,500), wait for "Saved".
2. Open the same workbook in a **second tab** (Recents, same browser).
3. Tab A: edit a cell in row 10. Tab B: edit a cell in row 2,500. Wait a few seconds in each.
4. Expected: one tab shows "was just saved from another tab… stopped saving" with **Load the newer
   copy** / **Keep this tab's copy**. No tab reports a damaged workbook.
5. Close both tabs, reopen the workbook in a new tab. Expected: it opens, all rows present, with the
   edit of the tab that saved first (or both edits after choosing "Load the newer copy" and redoing).
6. Repeat, choosing **Keep this tab's copy** in the second tab, then reopen. Expected: it opens with
   that tab's copy; the other tab now shows the conflict message instead of saving over it.
- [ ] Passed (browser and version: ______)

## 2. Two-account Google Drive collaboration

1. Account A shares a .meebi file on Drive with account B (editor), each in its own browser profile.
2. Both open it. A edits and saves; then B edits and saves.
3. Expected: B gets "This workbook changed on Google Drive" with Save mine as a new file / Load their
   version / Keep mine and overwrite. Each choice does what it says; nothing is lost silently.
4. Repeat with B as a viewer: B cannot overwrite, and is offered a copy.
- [ ] Passed

## 3. Deployed offline update (finding 3)

1. Install the deployed app (Add to Home Screen / Install app) and open it once online.
2. Deploy a release that changes **only `index.html`** (for example the page title).
3. Open the installed app online once, wait ~10 seconds, close it.
4. Go offline (airplane mode or DevTools > Network > Offline) and open the app.
   Expected: the **updated** app opens. In DevTools > Application > Cache Storage there is one
   `meebi-<version>` cache for the new release (and at most one previous one).
5. Interrupted update: deploy another release, open the app online and go offline **while it
   downloads** (DevTools throttling helps). Reopen offline. Expected: the last working version opens.
   Back online, reopen: the new version installs.
- [ ] Passed (device/browser: ______)

## 4. XLSX in Microsoft Excel

1. Export a workbook with formulas, long text IDs (e.g. `000123456789012`), dates, a table, a chart
   and conditional formatting to .xlsx.
2. Open in desktop Excel (Windows or Mac) and Excel on the web.
   Expected: no repair prompt; IDs keep their leading zeros; formulas recalculate to the same
   results; charts and formatting show.
- [ ] Passed (Excel version: ______)

## 5. PBIT in Power BI Desktop

1. Export a model with at least three related tables and measures (COUNTROWS, COUNTA,
   DISTINCTCOUNT, SUM) as .pbit.
2. Open in Power BI Desktop, point it at the data, refresh.
   Expected: opens without errors; relationships and measures are there; a card of each measure
   matches MeeBI. Note: for a measure on a table that a category only reaches through a lines table
   (Orders counted by Products[Category]), MeeBI counts each order under every category it has a
   line in. Power BI does that only when that relationship filters both ways, so set the lines-to-Orders
   relationship's cross-filter direction to "Both" in Power BI before comparing those measures.
- [ ] Passed (Power BI Desktop version: ______)

## 6. Windows desktop install and update (only if desktop ships)

1. Install the Windows build on a clean Windows 10/11 machine; open, import a file, save, reopen.
2. Install the next build over it. Expected: the update applies, saved work is still there.
3. Uninstall. Expected: no errors; saved work location is as documented.
- [ ] Passed / not shipped

## 7. Shared-learning setting on the launch deployment (finding 4)

Sharing is off unless **both** `VITE_SHARED_LEARNING=on` (build) and `LEARN_SHARING=on` plus
`LEARN_GITHUB_TOKEN` (server) are set. Neither is set anywhere in the repository.

1. In Vercel > Project > Settings > Environment Variables (Production), confirm `LEARN_SHARING` and
   `VITE_SHARED_LEARNING` are **absent** (or not `on`).
2. `curl https://<launch-domain>/api/learn` returns `{"version":1,"entries":[]}`.
3. A POST from the app's origin returns `{"accepted":[],"error":"shared learning is off on this server"}`.
4. If you intend to ship it **on**: set both, redeploy, POST an entry whose `id` is `4111111111111`
   and confirm `{"accepted":[]}` and no commit on the `learning/ask-corpus` branch.
- [ ] Off on launch deployment confirmed / on and numeric-ID rejection verified

## Sign-off

| Check | Result | Who | Date |
|---|---|---|---|
| Full test suite, typecheck, production build on launch commit `________` | | | |
| 1 Two-tab autosave | | | |
| 2 Two-account Drive | | | |
| 3 Deployed offline update | | | |
| 4 Excel | | | |
| 5 Power BI Desktop | | | |
| 6 Windows desktop | | | |
| 7 Shared-learning setting | | | |

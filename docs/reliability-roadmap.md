# MeeBI reliability and capability roadmap

Inspected source revision: 22c1ea1747df59c99c07b4caf5d4a778b6d90cfd.
This is a development backlog based on source inspection, not a claim of complete compatibility with Excel, Sheets, Power BI or Tableau. A feature name or an implemented function is not evidence of full behavioral compatibility.

## First increment: grounded blank-value explanations

The screenshot asks what an empty Churn Date means, but receives a leaver count. A subsequent question naming Churn Rate receives a rate filtered on Churn Date. The blank detector did not recognize "what does ... show/showcase", and an unmatched field could fall back to the column with the most blanks.

Changes in this increment:

- Route explanatory missing-value questions before metric interpretation and chart decoration.
- Match actual field names using word boundaries, separator normalization and conservative typo handling. Do not silently substitute Date for Rate.
- Offer table-qualified choices for ambiguous fields and choices for unresolved fields.
- Report blank counts and separate status-field evidence; distinguish missing dates from proof of active/churned status.
- Avoid advice to fill all missing values with zero or a made-up category.
- Label large-table preview results, rather than claiming to inspect every record.
- Keep row listing/counting and edit commands out of the diagnostic intent.
- Reduce generic blank discovery to one count pass per column followed by one detailed diagnosis.
- Add regression tests and a pull-request quality workflow.

Current limitations: this is a deterministic diagnostic intent, not general language understanding. Blank explanations still use heuristic suggestions. Preview diagnostics are not full DuckDB profiles. Diagnostic scope is the table data, not automatically report/page filters. The original workbook from the screenshot is not bundled with this regression fixture.

## Source findings and next work

| Area | Evidence in source | Work and acceptance criteria |
| --- | --- | --- |
| Shared language interpretation | `engine/assistant/index.ts`, `macros/english.ts`, `engine/vocabulary.ts`, `api/understand.ts` | Introduce one typed intent/plan contract for questions, explanations, edits, calculations and builds. Resolve tables, fields, dates, entities and units before execution. Ambiguity must produce a choice; unsupported requests must not become plausible unrelated answers. |
| Optional language models | `api/understand.ts` rewrites sentences; `engine/localModel.ts` explains formulas | Use an optional model for structured proposals, then validate against the schema and supported operations. Keep calculations deterministic. Add timeout/cancellation, prompt-injection tests and explicit data-sharing controls. Do not treat generated prose or SQL as verified results. |
| Semantic definitions | `engine/assistant/metrics.ts`, `engine/assistant/measureAsk.ts`, `engine/analyst/blanks.ts` | Add workbook-owned definitions for measures, aliases, units, currency, grain, keys and null meaning, with provenance. Integrate Data Dictionary tables through a user-reviewed mapping. Churn must specify denominator, observation date, cancellation rule and entity grain. |
| Missingness and scope | `engine/model.ts::dataset`, `io/bigTables.ts`, `engine/assistant/blanks.ts` | Run profiles in DuckDB for big tables. Make table/page/filter/role scope explicit and enforced. Compare identical results across in-memory and DuckDB paths; never silently mix preview and full-table totals. |
| Task execution | `macros/runtime.ts`, `store/askBuild.ts`, `ui/insights/AskChat.tsx` | Shared preflight, typed steps, dependencies, effects, undo/checkpoints and postconditions. Preview multi-step edits; report partial failure precisely. Test retries, rollback, stale workbook state and idempotency. |
| Formula compatibility | `engine/formula/*`, `engine/dax*.ts`, `engine/m*.ts`, `io/*` | Build a compatibility ledger per function/feature: supported, partial, unsupported, verified fixtures. Add reference cases for blanks/errors, dates, array spill, locale parsing, context transition and relationship propagation. Import/export must report losses. |
| Reproducible analysis | `engine/analyst/*`, `engine/query.ts`, report modules | Attach source fields, filters, formula, grouping, row/entity counts and assumptions to answers. Add subscription-grain cohort/retention fixtures, correct unobserved-month handling, and distinct-count checks. Validate numerical output before offering a chart. |
| Automation reliability | `macros/automate.ts`, `macros/automationWatch.ts`, `ui/insights/AutomationsManager.tsx` | Document trigger/runtime requirements. Add execution history, retry policy, cancellation, duplicate-trigger protection and recovery tests. Verify refresh → transform → measure → dashboard → export as one workflow. |
| Keyboard and accessibility | `ui/grid/appKeys.ts`, `ui/shell/CommandPalette.tsx`, `engine/accessibility.ts` | Audit existing shortcuts before adding more. Test grid/editor/modal focus, selection, undo/redo, clipboard, Escape and Enter/Shift+Enter, IME and screen-reader paths. Expose a searchable shortcut reference from one registry. |
| Collaboration and connectors | Existing connector and desktop bridge modules | Verify each connector's authentication, refresh, permissions and error recovery. Treat shared editing, identity, access control and conflict resolution as separate architectural work, not assumed consequences of workbook export. |

Measured limits and the tested compatibility status of each area are kept in [compatibility-and-limits.md](compatibility-and-limits.md).

## Delivery order

1. Merge verified diagnostic fixes and establish CI. Record failures with reproductions.
2. Ship semantic definitions and scoped data profiling, plus a language evaluation corpus.
3. Ship the shared typed plan and recoverable execution path for a small set of real workflows.
4. Expand spreadsheet, modelling, reporting and connector coverage according to the compatibility ledger.
5. Add collaboration architecture if required, then scale/performance and accessibility release gates.

For each increment: define examples and non-examples, capture the failing behavior, test numerical correctness and workflow effects, verify the browser UI, and document remaining limits. Keep cross-product feature claims tied to tested capabilities. There is no finite "everything is perfect" release gate; use reproducible acceptance criteria instead.

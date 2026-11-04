# MeeBI plug-ins

A plug-in is one JavaScript file that adds worksheet functions, MeeLabs models and report visuals. Install it from **MeeLabs → Plug-ins**, or search the command palette for "plug-ins". Installed plug-ins are kept in this browser (or the desktop app) and work in every workbook.

```js
meebi.plugin({
  name: 'Acme tools', version: '1.0', author: 'Acme', description: 'What it adds',
  functions: [ /* worksheet functions */ ],
  labs: [ /* MeeLabs models */ ],
  visuals: [ /* report visuals */ ],
});
```

## Functions

```js
{ name: 'ACME.TAX', args: ['amount', 'rate'], description: 'Tax on an amount', run: (amount, rate) => amount * rate }
```

- A single cell comes in as a number, text, `true`/`false` or `null`. A range comes in as an array of rows.
- Return a value, or an array of rows to spill. A flat array spills down one column.
- A thrown error shows as `#VALUE!` with your message. A function can't take the name of a built-in.

## MeeLabs models

```js
{
  id: 'markup', name: 'Markup', classic: 'Price from cost and markup',
  inputs: [{ kind: 'number', key: 'cost', label: 'Cost' }],
  example: () => ({ cost: '80' }),
  run: v => ({ headline: 'Price: ' + meebi.need(meebi.str(v, 'cost'), 'the cost') * 1.25, notes: [], tables: [] }),
}
```

- Inputs use the same kinds as the built-in models: `number`, `select`, `text`, `textarea` and `grid`.
- A result can have a `headline`, `notes`, `tables` and a `chart` (`line` or `bar`).
- The helpers `meebi.grid`, `meebi.matrix`, `meebi.need`, `meebi.maybe`, `meebi.str`, `meebi.rowNames`, `meebi.liveRows`, `meebi.mk` and `meebi.fail` read tables the way the built-in models do.

## Report visuals

```js
{ id: 'bars', name: 'Simple bars', render: ({ headers, rows, width, height, dark }) => '<svg ...>...</svg>' }
```

- The visual's fields come in as `headers` and `rows`, one row per category, the same shape as a Python visual's `dataset`.
- Return an SVG string. `meebi.esc()` escapes text for it.
- The SVG is shown in a sandboxed frame. No script runs there, and it can't load anything from outside.
- The visual appears in the report's Visualizations pane under **Plug-ins**.

## Safety

- A plug-in runs on the page with the same access as MeeBI itself, like a macro, so installing one asks first.
- Loops in plug-in code stop after 5 seconds.
- The browser's saved-workbook stores (`localStorage`, `indexedDB` and so on) are hidden from plug-in code by name. That only slows code down; it is not a sandbox.

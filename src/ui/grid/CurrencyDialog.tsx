// Exchange rates: download on request (never automatically), type rates by
// hand, convert amounts, and insert FXCONVERT / FXRATE formulas.

import { useMemo, useState } from 'react';
import { RefreshCw, ArrowRightLeft, Trash2 } from 'lucide-react';
import { useStore } from '../../store/store';
import { Modal, Btn, TextInput, Field } from '../common';
import { CURRENCIES, COMMON_CURRENCIES, currencyByCode, crossRate, currencyFormat, defaultCurrencyCode } from '../../engine/currency';
import { formatValue } from '../../engine/format';
import { addrToA1 } from '../../engine/address';
import { CurrencySelect } from './CurrencyPicker';

export function ExchangeRatesDialog({ onClose }: { onClose: () => void }) {
  const fx = useStore(s => s.wb.fx);
  const settings = useStore(s => s.wb.settings);
  const home = defaultCurrencyCode(settings);
  const [busy, setBusy] = useState(false);
  const [amount, setAmount] = useState('1');
  const [from, setFrom] = useState(home === 'USD' ? 'EUR' : 'USD');
  const [to, setTo] = useState(home);
  const [q, setQ] = useState('');
  const rate = crossRate(fx, from, to);
  const amt = Number(amount.replace(/,/g, ''));
  const result = rate !== null && Number.isFinite(amt) ? amt * rate : null;

  const refresh = async () => { setBusy(true); await useStore.getState().refreshFxRates(fx?.base ?? 'USD'); setBusy(false); };
  const setManual = (code: string, v: string) => {
    const n = Number(v);
    if (!Number.isFinite(n) || n <= 0) return;
    // with no table yet, typed rates start one based on the home currency
    const base = fx?.base ?? home;
    // typed as "1 <code> = n <home>": store as units of code per base
    const homeRate = home === base ? 1 : crossRate(fx, base, home);
    if (homeRate === null) { useStore.getState().toast(`Add a rate for ${home} first.`, 'error'); return; }
    const next = { base, rates: { ...(fx?.rates ?? { [base]: 1 }), [code]: homeRate / n }, at: new Date().toISOString(), source: 'typed by hand' };
    useStore.getState().setFxRates(next);
  };
  const insert = (formula: string) => {
    const s = useStore.getState();
    const sel = s.selectedRange();
    const err = s.setCellInput(s.activeSheetId, sel.r1, sel.c1, formula);
    if (err) { s.toast(err, 'error'); return; }
    if (formula.startsWith('=FXCONVERT')) s.styleRange(s.activeSheetId, { r1: sel.r1, c1: sel.c1, r2: sel.r1, c2: sel.c1 }, { nf: currencyFormat({ code: to }) });
    s.toast(`Inserted ${formula} in ${addrToA1(sel.r1, sel.c1)}.`, 'success');
    onClose();
  };

  const rows = useMemo(() => {
    const needle = q.trim().toLowerCase();
    const list = CURRENCIES.filter(c => c.code !== home && (!needle || c.code.toLowerCase().includes(needle) || c.name.toLowerCase().includes(needle)));
    list.sort((a, b) => (COMMON_CURRENCIES.indexOf(b.code) >= 0 ? 1 : 0) - (COMMON_CURRENCIES.indexOf(a.code) >= 0 ? 1 : 0) || a.name.localeCompare(b.name));
    return list.slice(0, needle ? 60 : 24);
  }, [q, home]);

  const fmt = (n: number) => formatValue(n, n >= 100 ? '#,##0.00' : n >= 1 ? '#,##0.0000' : '0.000000').text;
  const when = fx ? new Date(fx.at).toLocaleString() : null;

  return (
    <Modal title={<span className="flex items-center gap-2"><ArrowRightLeft className="h-4 w-4 text-blue-600" />Exchange rates</span>} onClose={onClose} width={640}
      footer={<><Btn onClick={onClose}>Close</Btn></>}>
      <div className="space-y-4">
        <div className="flex flex-wrap items-center gap-2 rounded-lg border border-slate-200 bg-slate-50 px-3 py-2 text-sm">
          <div className="min-w-0 flex-1">
            {fx
              ? <><b>{Object.keys(fx.rates).length}</b> currencies, as of <b>{when}</b> <span className="text-slate-500">({fx.source})</span></>
              : <span className="text-slate-600">No rates yet. Download them once, or type the ones you need below.</span>}
            <div className="text-xs text-slate-500">Rates are saved with the workbook and only change when you press Refresh.</div>
          </div>
          <Btn variant="primary" size="sm" disabled={busy} onClick={refresh}><RefreshCw className={busy ? 'h-3.5 w-3.5 animate-spin' : 'h-3.5 w-3.5'} />{fx ? 'Refresh now' : 'Download rates'}</Btn>
          {fx && <Btn size="sm" variant="ghost" title="Remove the stored rates" onClick={() => useStore.getState().setFxRates(undefined)}><Trash2 className="h-3.5 w-3.5" /></Btn>}
        </div>

        <div className="rounded-lg border border-slate-200 p-3">
          <div className="mb-2 text-sm font-semibold text-slate-800">Convert</div>
          <div className="grid grid-cols-[1fr_1fr_auto_1fr] items-end gap-2">
            <Field label="Amount"><TextInput value={amount} onChange={e => setAmount(e.target.value)} inputMode="decimal" /></Field>
            <Field label="From"><CurrencySelect value={from} onChange={setFrom} /></Field>
            <button type="button" title="Swap" aria-label="Swap currencies" className="mb-1 rounded p-1.5 text-slate-500 hover:bg-slate-100" onClick={() => { setFrom(to); setTo(from); }}><ArrowRightLeft className="h-4 w-4" /></button>
            <Field label="To"><CurrencySelect value={to} onChange={setTo} /></Field>
          </div>
          <div className="mt-2 flex flex-wrap items-center gap-2 text-sm">
            {result !== null
              ? <span className="text-lg font-semibold text-slate-900">{formatValue(result, currencyFormat({ code: to })).text}</span>
              : <span className="text-slate-500">{fx ? `No rate from ${from} to ${to}.` : 'Download rates to convert.'}</span>}
            {rate !== null && <span className="text-xs text-slate-500">1 {from} = {fmt(rate)} {to}</span>}
            <span className="ml-auto flex gap-1.5">
              <Btn size="sm" onClick={() => insert(`=FXCONVERT(${Number.isFinite(amt) ? amt : 1}, "${from}", "${to}")`)}>Insert FXCONVERT</Btn>
              <Btn size="sm" onClick={() => insert(`=FXRATE("${from}", "${to}")`)}>Insert FXRATE</Btn>
            </span>
          </div>
        </div>

        <div>
          <div className="mb-1 flex items-center gap-2">
            <span className="shrink-0 whitespace-nowrap text-sm font-semibold text-slate-800">Rates in {currencyByCode(home)?.name ?? home}</span>
            <TextInput value={q} onChange={e => setQ(e.target.value)} placeholder="Search currency…" className="ml-auto w-44" />
          </div>
          <div className="max-h-56 overflow-auto rounded-lg border border-slate-200">
            <table className="w-full text-sm">
              <thead className="sticky top-0 bg-slate-50 text-left text-xs uppercase text-slate-500"><tr><th className="px-3 py-1.5">Currency</th><th className="px-3 py-1.5 text-right">1 unit = {home}</th></tr></thead>
              <tbody>
                {rows.map(c => {
                  const r = crossRate(fx, c.code, home);
                  return (
                    <tr key={c.code} className="border-t border-slate-100">
                      <td className="px-3 py-1"><b className="mr-2 font-mono text-xs">{c.code}</b>{c.name}</td>
                      <td className="px-3 py-0.5 text-right">
                        <input key={`${c.code}:${fx?.at}`} aria-label={`${c.code} in ${home}`} defaultValue={r === null ? '' : String(+r.toPrecision(8))} placeholder="type a rate"
                          onBlur={e => { if (e.target.value && e.target.value !== (r === null ? '' : String(+r.toPrecision(8)))) setManual(c.code, e.target.value); }}
                          onKeyDown={e => { if (e.key === 'Enter') (e.target as HTMLInputElement).blur(); }}
                          className="w-32 rounded border border-transparent px-1 text-right font-mono text-xs hover:border-slate-300 focus:border-blue-500 focus:outline-none" />
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>

        <div className="rounded-lg bg-slate-50 p-3 text-xs leading-5 text-slate-600">
          <div className="mb-1 font-semibold text-slate-700">Currency formulas</div>
          <div><code>=FXCONVERT(B2, "USD", "{home}")</code> converts an amount (works on whole ranges too).</div>
          <div><code>=FXRATE("EUR", "{home}")</code> is the rate for 1 EUR.</div>
          <div><code>=FXDATE()</code> is when the rates were downloaded, for an "as of" label.</div>
          <div className="mt-1">Shortcuts: <b>Ctrl+Shift+$</b> applies your default currency; the dropdown next to Home &gt; Number switches any cell to another currency.</div>
        </div>
      </div>
    </Modal>
  );
}

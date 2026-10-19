import { CURRENCIES, COMMON_CURRENCIES, currencyByCode } from '../../engine/currency';
import { cx } from '../common';

const COMMON = COMMON_CURRENCIES.map(c => currencyByCode(c)!).filter(Boolean);
const REST = CURRENCIES.filter(c => !COMMON_CURRENCIES.includes(c.code)).sort((a, b) => a.name.localeCompare(b.name));
const label = (c: { code: string; symbol: string; name: string }) => `${c.code}  ${c.symbol.trim()}  ${c.name}`;

/** Dropdown of every currency (common ones first). Type a code such as "EUR" to jump to it. */
export function CurrencySelect({ value, onChange, className, compact, none, label: aria = 'Currency' }: { value: string; onChange: (code: string) => void; className?: string; compact?: boolean; /** an entry for no currency (value '') */ none?: string; label?: string }) {
  return (
    <select aria-label={aria} title={aria} value={value} onChange={e => onChange(e.target.value)}
      className={cx('rounded border border-slate-300 bg-white px-1 text-xs text-slate-700 focus:border-blue-500 focus:outline-none', compact ? 'h-7 w-[92px]' : 'h-8 w-full', className)}>
      {none && <option value="">{none}</option>}
      <optgroup label="Common">
        {COMMON.map(c => <option key={c.code} value={c.code}>{compact ? `${c.code} ${c.symbol.trim()}` : label(c)}</option>)}
      </optgroup>
      <optgroup label={`All currencies (${CURRENCIES.length})`}>
        {REST.map(c => <option key={c.code} value={c.code}>{compact ? `${c.code} ${c.symbol.trim()}` : label(c)}</option>)}
      </optgroup>
    </select>
  );
}

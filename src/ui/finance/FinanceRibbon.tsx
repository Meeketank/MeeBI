// The Finance tab: what-if analysis, statement formatting, auditing, calculation
// settings and ready-made models.

import type { ReactNode } from 'react';
import { Target, SlidersHorizontal, Table2, GitBranch, Scale, Parentheses, BadgeDollarSign, Minus, Equal, Underline, Crosshair, Eraser, Repeat, CalendarRange, Library, Puzzle } from 'lucide-react';
import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { Menu, MenuTrigger, type MenuItem } from '../common';
import { trace } from '../grid/actions';
import { SCALE_UNITS, NEGATIVE_STYLES } from '../../engine/finance/formats';
import { TEMPLATES, type TemplateKind } from '../../engine/finance/templates';
import { useAddons } from '../../store/addons';
import { TEMPLATE_ICON } from './templateIcons';
import { applyScale, applyNegatives, applyAccounting, statementLine, accountingUnderline, insertTemplate, currentScale, scenariosOf, showScenario, MONTHS } from './actions';

type GroupC = (p: { label: string; children: ReactNode }) => JSX.Element;
type BigC = (p: { icon: ReactNode; label: string; onClick: () => void; active?: boolean; disabled?: boolean; title?: string }) => JSX.Element;

/** a sheet from a button: an add-on still loading says so instead of failing silently */
export function tryInsert(kind: TemplateKind) {
  try { insertTemplate(kind); } catch (e) { useStore.getState().toast((e as Error).message, 'info'); }
}


export function FinanceRibbon({ Group, Big }: { Group: GroupC; Big: BigC }) {
  const ui = useUi();
  const sheetId = useStore(s => s.activeSheetId);
  const settings = useStore(s => s.wb.settings);
  useStore(s => s.gen);
  const scale = currentScale();
  const scenarios = scenariosOf(sheetId);
  const scenarioItems: MenuItem[] = [
    { label: 'Scenario manager…', onClick: () => ui.open('scenarios') },
    ...(scenarios.length ? [{ header: 'Show a scenario' } as MenuItem, ...scenarios.map(sc => ({ label: sc.name, onClick: () => { showScenario(sc.id); } }))] : []),
  ];
  const fy = settings.fiscalYearStart ?? 1;
  // treasury is an add-on: its group shows once it is installed
  const treasury = useAddons(s => s.installed.includes('treasury'));
  return (
    <>
      <Group label="What-if analysis">
        <Big icon={<Target className="h-4 w-4" />} label="Goal seek" title="Find the input value that makes a formula reach a target" onClick={() => ui.open('goalSeek')} />
        <Big icon={<SlidersHorizontal className="h-4 w-4" />} label="Solver" title="Maximise, minimise or hit a target by changing several cells, with constraints (linear, nonlinear and whole-number models)" onClick={() => ui.open('solver')} />
        <Big icon={<Table2 className="h-4 w-4" />} label="Data table" title="Sensitivity table: one formula worked out for a list of inputs, or for two inputs at once" onClick={() => ui.open('dataTable')} />
        <Menu trigger={o => <MenuTrigger open={o} icon={<GitBranch className="h-4 w-4" />} label="Scenarios" />} items={scenarioItems} />
      </Group>
      <Group label="Number display">
        <Menu trigger={o => <MenuTrigger open={o} icon={<Scale className="h-4 w-4" />} label={scale === 'units' ? 'Units' : SCALE_UNITS.find(u => u.unit === scale)!.label.replace(/ \(.*/, '')} />} items={[
          { header: 'Show values in (numbers stay the same)' },
          ...SCALE_UNITS.map(u => ({ label: u.label, checked: scale === u.unit, onClick: () => { applyScale(u.unit); } })),
          { divider: true },
          { label: 'Whole sheet in…', submenu: SCALE_UNITS.map(u => ({ label: u.label, onClick: () => { applyScale(u.unit, true); } })) },
        ]} />
        <Menu trigger={o => <MenuTrigger open={o} icon={<Parentheses className="h-4 w-4" />} label="Negatives" />} items={[
          { header: 'Show negative numbers as' },
          ...NEGATIVE_STYLES.map(n => ({ label: n.label, onClick: () => { applyNegatives(n.style); } })),
          { divider: true },
          { header: 'With zero shown as a dash' },
          ...NEGATIVE_STYLES.map(n => ({ label: `${n.label}, zero as -`, onClick: () => { applyNegatives(n.style, true); } })),
        ]} />
        <Big icon={<BadgeDollarSign className="h-4 w-4" />} label="Accounting" title="Figures lined up, negatives in brackets, zero as a dash" onClick={() => { applyAccounting(); }} />
      </Group>
      <Group label="Statement lines">
        <Big icon={<Minus className="h-4 w-4" />} label="Single top" title="A single line above the selection (a subtotal)" onClick={() => statementLine('top')} />
        <Big icon={<Equal className="h-4 w-4" />} label="Double bottom" title="A double line under the selection" onClick={() => statementLine('double')} />
        <Big icon={<Equal className="h-4 w-4 text-blue-700" />} label="Total line" title="Bold, single line above and double line below (a grand total)" onClick={() => statementLine('total')} />
        <Menu trigger={o => <MenuTrigger open={o} icon={<Underline className="h-4 w-4" />} label="Underline" compact />} items={[
          { label: 'Single accounting underline', onClick: () => accountingUnderline(false) },
          { label: 'Double accounting underline', onClick: () => accountingUnderline(true) },
          { divider: true },
          { label: 'Remove statement lines', onClick: () => statementLine('none') },
        ]} />
      </Group>
      <Group label="Audit">
        <Big icon={<Crosshair className="h-4 w-4" />} label="Precedents" title="Arrows from the cells this formula reads (Ctrl+[). Press again for the next level." onClick={() => trace('pre')} />
        <Big icon={<Crosshair className="h-4 w-4 rotate-45" />} label="Dependents" title="Arrows to the formulas that read this cell (Ctrl+]). Press again for the next level." onClick={() => trace('dep')} />
        <Big icon={<Eraser className="h-4 w-4" />} label="Remove arrows" disabled={!ui.arrows && !ui.traceCells} onClick={() => ui.setTrace(null)} />
      </Group>
      <Group label="Calculation">
        <Big icon={<Repeat className="h-4 w-4" />} label="Iterative calculation" active={!!settings.calc?.iterate} title="Let circular models (like interest on average debt) settle over several passes" onClick={() => ui.open('iterative')} />
        <Big icon={<CalendarRange className="h-4 w-4" />} label={fy === 1 ? 'Fiscal year' : `FY ${MONTHS[fy - 1].slice(0, 3)} to ${MONTHS[(fy + 10) % 12].slice(0, 3)}`} title="The month the fiscal year starts (April for India and the UK, July for Australia, October for the US federal year)" onClick={() => ui.open('fiscalYear')} />
      </Group>
      <Group label="Models">
        <Big icon={<Library className="h-4 w-4" />} label="Templates" title="Ready-made financial models built from live formulas" onClick={() => ui.open('templates')} />
        {TEMPLATES.filter(t => t.group === 'model').map(t => <Big key={t.kind} icon={TEMPLATE_ICON[t.kind]} label={t.name.replace(' Valuation', '').replace(' Schedule', '')} title={`${t.title}: ${t.about}`} onClick={() => { insertTemplate(t.kind); }} />)}
      </Group>
      <Group label="Analysis tools">
        {TEMPLATES.filter(t => t.group === 'analysis').map(t => <Big key={t.kind} icon={TEMPLATE_ICON[t.kind]} label={t.name} title={`${t.title}: ${t.about}`} onClick={() => { insertTemplate(t.kind); }} />)}
      </Group>
      {treasury && (
        <Group label="Treasury and close">
          {TEMPLATES.filter(t => t.group === 'treasury').map(t => <Big key={t.kind} icon={TEMPLATE_ICON[t.kind]} label={t.name} title={`${t.title}: ${t.about}`} onClick={() => { tryInsert(t.kind); }} />)}
        </Group>
      )}
      <Group label="Add-ons">
        <Big icon={<Puzzle className="h-4 w-4" />} label="Add-ons" title="Install toolkits for treasury, HR, sales, marketing, operations and projects. Only what you install is loaded." onClick={() => ui.open('addons')} />
      </Group>
    </>
  );
}

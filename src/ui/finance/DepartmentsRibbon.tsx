// The Departments tab: ready-made, live-formula sheets for HR, sales, marketing,
// operations, procurement and project teams. Each department is an add-on: the tab
// shows only once one is installed, and only the installed departments' groups.
// Each one lands on a new sheet, so Ask, charts, PivotTables, dashboards and macros
// all work on it straight away.

import type { ReactNode } from 'react';
import { Library, Puzzle } from 'lucide-react';
import { useUi } from '../../store/ui';
import { useAddons } from '../../store/addons';
import { ADDONS } from '../../engine/finance/addonRegistry';
import { TEMPLATES } from '../../engine/finance/templates';
import { TEMPLATE_ICON } from './templateIcons';
import { tryInsert } from './FinanceRibbon';

type GroupC = (p: { label: string; children: ReactNode }) => JSX.Element;
type BigC = (p: { icon: ReactNode; label: string; onClick: () => void; active?: boolean; disabled?: boolean; title?: string }) => JSX.Element;

export function DepartmentsRibbon({ Group, Big }: { Group: GroupC; Big: BigC }) {
  const ui = useUi();
  const installed = useAddons(s => s.installed);
  const first = TEMPLATES.find(t => ADDONS.some(a => a.tab === 'Departments' && a.group === t.group && installed.includes(a.id)));
  return (
    <>
      <Group label="All tools">
        <Big icon={<Library className="h-4 w-4" />} label="Toolkits" title="Every ready-made sheet you have, with what each one does" onClick={() => ui.open('templates', first ? { kind: first.kind } : undefined)} />
        <Big icon={<Puzzle className="h-4 w-4" />} label="Add-ons" title="Install or uninstall department toolkits" onClick={() => ui.open('addons')} />
      </Group>
      {ADDONS.filter(a => a.tab === 'Departments' && installed.includes(a.id)).map(a => (
        <Group key={a.id} label={a.name}>
          {TEMPLATES.filter(t => t.group === a.group).map(t => <Big key={t.kind} icon={TEMPLATE_ICON[t.kind]} label={t.name} title={`${t.title}: ${t.about}`} onClick={() => { tryInsert(t.kind); }} />)}
        </Group>
      ))}
    </>
  );
}

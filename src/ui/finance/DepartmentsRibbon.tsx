// A department's tab (HR, Sales, Marketing, Operations, Projects): ready-made, live-formula sheets for that
// team. Each department is installed from the Plug-ins panel ("HR Department", "Marketing Department"…),
// and installing one adds its tab; uninstalling takes the tab away. Each sheet lands on a new sheet, so Ask,
// charts, PivotTables, dashboards and macros all work on it straight away.

import type { ReactNode } from 'react';
import { Library, Puzzle } from 'lucide-react';
import { useUi } from '../../store/ui';
import { useAddons } from '../../store/addons';
import { ADDONS, type AddonId } from '../../engine/finance/addonRegistry';
import { TEMPLATES } from '../../engine/finance/templates';
import { TEMPLATE_ICON } from './templateIcons';
import { tryInsert } from './FinanceRibbon';

type GroupC = (p: { label: string; children: ReactNode }) => JSX.Element;
type BigC = (p: { icon: ReactNode; label: string; onClick: () => void; active?: boolean; disabled?: boolean; title?: string }) => JSX.Element;

export function DepartmentsRibbon({ Group, Big, only }: { Group: GroupC; Big: BigC; only?: AddonId }) {
  const ui = useUi();
  const installed = useAddons(s => s.installed);
  const shown = ADDONS.filter(a => a.tab === 'Departments' && installed.includes(a.id) && (!only || a.id === only));
  const first = TEMPLATES.find(t => shown.some(a => a.group === t.group));
  return (
    <>
      {shown.map(a => (
        <Group key={a.id} label={a.name}>
          {TEMPLATES.filter(t => t.group === a.group).map(t => <Big key={t.kind} icon={TEMPLATE_ICON[t.kind]} label={t.name} title={`${t.title}: ${t.about}`} onClick={() => { tryInsert(t.kind); }} />)}
        </Group>
      ))}
      <Group label="Toolkits">
        <Big icon={<Library className="h-4 w-4" />} label="All toolkits" title="Every ready-made sheet you have, with what each one does" onClick={() => ui.open('templates', first ? { kind: first.kind } : undefined)} />
        <Big icon={<Puzzle className="h-4 w-4" />} label="Plug-ins" title="Install or uninstall departments in the Plug-ins panel" onClick={() => ui.open('plugins')} />
      </Group>
    </>
  );
}

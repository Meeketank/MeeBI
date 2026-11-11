// The Departments tab: ready-made, live-formula sheets for HR, sales, marketing,
// operations, procurement and project teams. Each one lands on a new sheet, so
// Ask, charts, PivotTables, dashboards and macros all work on it straight away.

import type { ReactNode } from 'react';
import { Library } from 'lucide-react';
import { useUi } from '../../store/ui';
import { TEMPLATES, TEMPLATE_GROUPS } from '../../engine/finance/templates';
import { TEMPLATE_ICON } from './templateIcons';
import { insertTemplate } from './actions';

type GroupC = (p: { label: string; children: ReactNode }) => JSX.Element;
type BigC = (p: { icon: ReactNode; label: string; onClick: () => void; active?: boolean; disabled?: boolean; title?: string }) => JSX.Element;

export function DepartmentsRibbon({ Group, Big }: { Group: GroupC; Big: BigC }) {
  const ui = useUi();
  return (
    <>
      <Group label="All tools">
        <Big icon={<Library className="h-4 w-4" />} label="Toolkits" title="Every ready-made sheet for finance and the other departments, with what each one does" onClick={() => ui.open('templates', { kind: 'headcount' })} />
      </Group>
      {TEMPLATE_GROUPS.filter(g => !g.finance).map(g => (
        <Group key={g.group} label={g.label}>
          {TEMPLATES.filter(t => t.group === g.group).map(t => <Big key={t.kind} icon={TEMPLATE_ICON[t.kind]} label={t.name} title={`${t.title}: ${t.about}`} onClick={() => { insertTemplate(t.kind); }} />)}
        </Group>
      ))}
    </>
  );
}

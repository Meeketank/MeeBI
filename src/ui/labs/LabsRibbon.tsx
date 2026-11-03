// The MeeLabs ribbon tab: the free add-ins, grouped as on the hub, one click from the sheet.

import type { ReactNode } from 'react';
import { Calculator, FlaskConical, Gauge, Sigma, Truck, Users, Clock, Package, GitBranch, Scale, TrendingUp, Network, QrCode, Copy, Mail, LineChart, BarChart3, Puzzle } from 'lucide-react';
import { useUi } from '../../store/ui';
import { Menu, MenuTrigger, type MenuItem } from '../common';
import { LAB_MODULES } from '../../engine/labs';
import { MEE_VISUALS } from '../report/meeVisualInfo';
import { useStore } from '../../store/store';
import { ADD_VISUAL_EVENT, type AddVisualDetail } from '../report/visualGallery';

type GroupC = (p: { label: string; children: ReactNode }) => JSX.Element;
type BigC = (p: { icon: ReactNode; label: string; onClick: () => void; active?: boolean; disabled?: boolean; title?: string }) => JSX.Element;

const ic = 'h-4 w-4';
const open = (lab: string) => useUi.getState().open('meeLabs', { lab });
const items = (group: string): MenuItem[] => LAB_MODULES.filter(m => m.group === group).map(m => ({ label: `${m.name}: ${m.classic}`, onClick: () => open(m.id) }));

export function LabsRibbon({ Group, Big }: { Group: GroupC; Big: BigC }) {
  const big = (id: string, icon: ReactNode) => { const m = LAB_MODULES.find(x => x.id === id)!; return <Big key={id} icon={icon} label={m.name} title={`${m.classic}: ${m.blurb}`} onClick={() => open(id)} />; };
  const addVisual = (type: AddVisualDetail['type']) => {
    const s = useStore.getState();
    s.setView('report');
    setTimeout(() => window.dispatchEvent(new CustomEvent<AddVisualDetail>(ADD_VISUAL_EVENT, { detail: { type } })), 120);
  };
  return (
    <>
      <Group label="MeeLabs">
        <Big icon={<FlaskConical className={ic} />} label="All add-ins" title="Every free MeeLabs add-in: models, statistics, everyday tools and report visuals" onClick={() => open('optima')} />
        <Big icon={<Puzzle className={ic} />} label="Plug-ins" title="Install plug-ins that add your own functions, MeeLabs models and report visuals" onClick={() => useUi.getState().open('plugins')} />
      </Group>
      <Group label="MeeQuant Lab">
        {big('optima', <Calculator className={ic} />)}
        {big('route', <Truck className={ic} />)}
        {big('match', <Users className={ic} />)}
        {big('queue', <Clock className={ic} />)}
        {big('stock', <Package className={ic} />)}
        {big('path', <GitBranch className={ic} />)}
        {big('decide', <Scale className={ic} />)}
        {big('trend', <TrendingUp className={ic} />)}
        {big('net', <Network className={ic} />)}
        <Menu trigger={o => <MenuTrigger open={o} icon={<Calculator className={ic} />} label="More models" />} items={items('quant')} />
      </Group>
      <Group label="MeeStats Pack">
        <Menu trigger={o => <MenuTrigger open={o} icon={<Sigma className={ic} />} label="Statistics" />} items={items('stats')} />
        {big('regression', <LineChart className={ic} />)}
      </Group>
      <Group label="MeeKit">
        {big('twins', <Copy className={ic} />)}
        {big('code', <QrCode className={ic} />)}
        {big('merge', <Mail className={ic} />)}
      </Group>
      <Group label="MeeVisuals">
        <Menu trigger={o => <MenuTrigger open={o} icon={<Gauge className={ic} />} label="Report visuals" />} items={[
          { header: 'Add to the report page' },
          ...MEE_VISUALS.map(v => ({ label: `${v.name}: ${v.classic}`, onClick: () => addVisual(v.type) })),
          { divider: true },
          { label: 'About MeeVisuals…', icon: <BarChart3 className={ic} />, onClick: () => open('visuals') },
        ]} />
        <Big icon={<Gauge className={ic} />} label="MeeDial" title="Speedometer gauge with a needle and coloured bands" onClick={() => addVisual('dial')} />
      </Group>
    </>
  );
}

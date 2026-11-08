// Cloud services in the File menu. Each service (Google today; OneDrive or Dropbox can be added
// later) gives the menu its own section with an Open and a Save submenu, so adding one is a new
// entry in the list below and nothing else in the menu changes.

import type { ReactNode } from 'react';
import type { MenuItem } from '../ui/common';

export interface CloudService {
  id: string;
  /** the section's heading, e.g. "Google services" */
  title: string;
  icon: ReactNode;
  /** false when the service can't be used here (the reason is shown on the greyed-out items) */
  available(): boolean;
  unavailableReason: string;
  open(): MenuItem[];
  save(): MenuItem[];
  /** anything else the service offers (sharing, for example), after Open and Save */
  more?(): MenuItem[];
}

const services: CloudService[] = [];

/** Add a cloud service to the File menu (called once, where the service is defined). */
export function registerCloudService(s: CloudService): void {
  const at = services.findIndex(x => x.id === s.id);
  if (at >= 0) services[at] = s; else services.push(s);
}

export const cloudServices = (): readonly CloudService[] => services;

/** The File menu's cloud sections: a heading per service, then its Open and Save submenus. */
export function cloudMenuItems(): MenuItem[] {
  const out: MenuItem[] = [];
  for (const s of services) {
    const ok = s.available();
    out.push({ header: s.title });
    if (!ok) {
      out.push({ label: 'Open', icon: s.icon, disabled: true, title: s.unavailableReason });
      out.push({ label: 'Save', icon: s.icon, disabled: true, title: s.unavailableReason });
      continue;
    }
    out.push({ label: 'Open', icon: s.icon, submenu: s.open() });
    out.push({ label: 'Save', icon: s.icon, submenu: s.save() });
    out.push(...(s.more?.() ?? []));
  }
  return out;
}

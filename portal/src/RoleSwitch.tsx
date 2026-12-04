import { useState } from 'react';

export type RoleId = 'rr' | 'lead' | 'member' | 'all';
export interface RoleSwitchOptions {
  current: RoleId;
  school?: string;
  onSwitch: (role: RoleId) => void | Promise<void>;
}

export function RoleSwitch({ options }: { options: RoleSwitchOptions }) {
  const [busy, setBusy] = useState<RoleId | null>(null);
  const roles: { id: RoleId; label: string }[] = [
    { id: 'rr', label: 'RR' }, { id: 'lead', label: 'Lead' }, { id: 'member', label: 'Member' }
  ];
  if (options.current === 'all') roles.push({ id: 'all', label: 'All' });
  async function switchTo(id: RoleId) {
    if (id === options.current || busy) return;
    setBusy(id);
    try { await options.onSwitch(id); } finally { setBusy(null); }
  }
  return <div className="rolebar"><div className="rolechip" role="group" aria-label="Switch role">
    {roles.map(({ id, label }) => <button key={id} type="button" aria-pressed={options.current === id}
      title={id === 'rr' ? 'Back to your RR view' : `Use START as ${label} (practice)`}
      disabled={!!busy} onClick={() => void switchTo(id)}><span>{busy === id ? 'Opening…' : label}</span></button>)}
  </div>{options.current !== 'rr' && <span className="rolewho">As you · {options.school || ''} · practice</span>}</div>;
}

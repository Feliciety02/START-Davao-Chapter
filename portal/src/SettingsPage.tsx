import { useEffect, useRef, useState } from 'react';
import { invoke } from './api';

export interface Setting {
  key: string;
  label: string;
  help: string;
  value: string | number | boolean;
  type: 'check' | 'date' | 'number' | 'text';
  options: string[];
  readonly: boolean;
}
export interface SettingsData {
  token: string;
  settings: Setting[];
  roleChipHtml: string;
  lastDayCheckIn: boolean;
}
const groups: [string, string[]][] = [
  ['Region and reports', ['region','rrName','recipients','replyTo','day','hour','quietDays','tFocal','tReeng','tRate','dFocal','dReeng','termStart']],
  ['Weekly check-in and emails', ['autoWeekly','dueDay','mOpenDay','remDay','fuDay','remHour','mDueDay','autoClose','missedAlert','selfCheck']],
  ['Programs and events', ['dcStart','dcEnd','eventRemind','monthlyReport','backups']],
  ['Website and access', ['portalNote','portalMembers','portalScholars','autoApprove']]
];

function SettingRow({ setting, token, onSaved }: { setting: Setting; token: string; onSaved: (message: string) => void }) {
  const [value, setValue] = useState(setting.value);
  const [saving, setSaving] = useState(false);
  const [message, setMessage] = useState('');
  const inFlight = useRef(false);
  useEffect(() => { setValue(setting.value); setMessage(''); }, [setting.value]);
  async function save() {
    if (inFlight.current || setting.readonly) return;
    inFlight.current = true;
    setSaving(true); setMessage('Saving…');
    try {
      const next = setting.type === 'check' ? value === true : String(value).trim();
      const result = await invoke('webAdminAction', token, 'setting-save', { key: setting.key, previous: setting.value, value: next });
      if (!result.ok) { setMessage(result.msg || 'Could not save setting.'); return; }
      setMessage(result.msg || 'Saved.');
      onSaved(result.msg || 'Saved.');
    } catch { setMessage('Could not reach START. Try again.'); }
    finally { inFlight.current = false; setSaving(false); }
  }
  const id = `set-${setting.key}`;
  const disabled = setting.readonly || saving;
  return <div className="rrdb-setting"><label htmlFor={id}><b>{setting.label}</b><small>{setting.help}</small></label>
    <div className="rrdb-value">
      {setting.type === 'check' ? <label className="swt"><input id={id} type="checkbox" checked={value === true} disabled={disabled}
        onChange={event => setValue(event.target.checked)} /><span className="swt-track"><i /></span><span className="swt-text" /></label>
        : setting.options.length ? <select id={id} value={String(value)} disabled={disabled} onChange={event => setValue(event.target.value)}>
          {setting.options.map(option => <option key={option} value={option}>{option}</option>)}</select>
          : <input id={id} type={setting.type === 'date' ? 'date' : setting.type === 'number' ? 'number' : 'text'}
            value={String(value ?? '')} disabled={disabled} min={setting.type === 'number' ? 1 : undefined}
            max={setting.type === 'number' ? 365 : undefined} step={setting.type === 'number' ? 1 : undefined}
            onChange={event => setValue(event.target.value)} />}
      {setting.readonly ? <span className="muted sm">Follows the deadline</span>
        : <button className="pillbtn light sm" type="button" disabled={saving} onClick={save}>{saving ? 'Saving…' : 'Save'}</button>}
    </div><div className="rrdb-msg" role="status" aria-live="polite">{message}</div>
  </div>;
}

export function SettingsPage({ data, onSaved, onCheckIn }: {
  data: SettingsData; onSaved: (message: string) => void; onCheckIn: () => void;
}) {
  return <div className="react-page">
    {data.roleChipHtml && <div dangerouslySetInnerHTML={{ __html: data.roleChipHtml }} />}
    <div className="ph"><div className="pagehero"><div className="grow"><h1>Settings</h1><p className="herosub">Manage your region, reminders and website</p></div></div></div>
    {data.lastDayCheckIn && <div className="card" role="status" style={{ background: '#FFF6BF', border: '2px solid #E0B800' }}>
      <b>Last day: check-in closes at 11:59 PM.</b> <button className="pillbtn sm" type="button" onClick={onCheckIn}>Check in now</button>
    </div>}
    {groups.map(([title, keys]) => {
      const rows = data.settings.filter(setting => keys.includes(setting.key));
      return rows.length ? <div key={title} className="card rrdb-settings"><h2>{title}</h2>{rows.map(setting =>
        <SettingRow key={setting.key} setting={setting} token={data.token} onSaved={onSaved} />)}</div> : null;
    })}
  </div>;
}

import { useEffect, useRef, useState } from 'react';
import { invoke } from './api';

export interface SchoolRecord {
  row: number;
  name: string;
  province: string;
  lead: string;
  inactive: boolean;
  info: string[];
  badgeHtml: string;
  answered: number;
  members: number;
}
export interface SchoolsData {
  token: string;
  records: SchoolRecord[];
  infoHeaders: string[];
  roleChipHtml: string;
  lastDayCheckIn: boolean;
  plusIconHtml: string;
}
type FormState = Pick<SchoolRecord, 'name' | 'province' | 'lead' | 'inactive' | 'info'>;
const blank = (headers: string[]): FormState => ({ name: '', province: '', lead: '', inactive: false, info: headers.map(() => '') });

function SchoolEditor({ data, record, onClose, onSaved }: {
  data: SchoolsData; record: SchoolRecord | null; onClose: () => void; onSaved: (message: string) => void;
}) {
  const [form, setForm] = useState<FormState>(() => record ? { name: record.name, province: record.province,
    lead: record.lead, inactive: record.inactive, info: [...record.info] } : blank(data.infoHeaders));
  const [error, setError] = useState('');
  const [renameConfirm, setRenameConfirm] = useState(false);
  const [busy, setBusy] = useState(false);
  const inFlight = useRef(false);
  const nameRef = useRef<HTMLInputElement>(null);
  useEffect(() => { nameRef.current?.focus(); }, []);
  useEffect(() => {
    const keydown = (event: KeyboardEvent) => { if (event.key === 'Escape' && !busy) onClose(); };
    document.addEventListener('keydown', keydown);
    return () => document.removeEventListener('keydown', keydown);
  }, [busy, onClose]);
  async function save(event: { preventDefault(): void }, confirmed = false) {
    event.preventDefault();
    if (inFlight.current) return;
    if (!form.name.trim()) { setError('Enter a short school name.'); nameRef.current?.focus(); return; }
    if (record && form.name.trim() !== record.name && !confirmed) { setRenameConfirm(true); return; }
    inFlight.current = true; setBusy(true); setError('');
    try {
      const result = await invoke('webAdminAction', data.token, 'school-save', {
        row: record?.row || 0, original: record?.name || '', name: form.name.trim(),
        province: form.province.trim(), lead: form.lead.trim(), inactive: form.inactive,
        info: form.info.map(value => value.trim())
      });
      if (!result.ok) { setError(result.msg || 'Could not save school.'); return; }
      onSaved(result.msg || 'School saved.');
    } catch { setError('Could not reach START. Try again.'); }
    finally { inFlight.current = false; setBusy(false); }
  }
  const textField = (id: 'name' | 'province' | 'lead', label: string, wide = false) => <label className={wide ? 'wide' : undefined}>{label}
    <input id={`sc-${id}`} ref={id === 'name' ? nameRef : undefined} type="text" maxLength={250} value={form[id]}
      onChange={event => { setForm(previous => ({ ...previous, [id]: event.target.value })); setRenameConfirm(false); setError(''); }} /></label>;
  return <div className="overlay" data-react-school-editor onMouseDown={event => {
    if (event.target === event.currentTarget && !busy) onClose();
  }}><div className="scholar-dialog" role="dialog" aria-modal="true" aria-labelledby="sc-title">
    <h2 id="sc-title">{record ? 'Edit school' : 'Add school'}</h2>
    <p className="muted">The short school name is used across the tracker.</p>
    <form id="sc-form" onSubmit={save}><div className="scholar-form">
      {textField('name', 'Short school name')}{textField('province', 'Province')}{textField('lead', 'START Campus Lead', true)}
      {data.infoHeaders.map((header, index) => <label key={`${header}-${index}`} className={[0, 3, 6].includes(index) ? 'wide' : undefined}>{header}
        <input id={`sc-info${index}`} type="text" maxLength={250} value={form.info[index] || ''}
          onChange={event => setForm(previous => ({ ...previous, info: previous.info.map((value, i) => i === index ? event.target.value : value) }))} /></label>)}
      <label className="wide rrdb-check"><input id="sc-inactive" type="checkbox" checked={form.inactive}
        onChange={event => setForm(previous => ({ ...previous, inactive: event.target.checked }))} /> Inactive last term</label>
    </div>
      {renameConfirm && <div className="reward-confirm" role="group" aria-label="Confirm school rename"><p>Rename {record?.name} to {form.name.trim()}? Linked scholars, check-ins, events and outreach records will be updated.</p>
        <div className="actions"><button type="button" className="pillbtn light" onClick={() => setRenameConfirm(false)}>Keep name</button>
          <button type="button" className="pillbtn" disabled={busy} onClick={event => save(event, true)}>Save and rename</button></div></div>}
      {error && <div className="scholar-edit-error" id="sc-error" role="alert">{error}</div>}
      <div className="actions"><button type="button" className="pillbtn light" id="sc-cancel" disabled={busy} onClick={onClose}>Cancel</button>
        <button type="submit" className="pillbtn" id="sc-save" disabled={busy}>{busy ? 'Saving…' : 'Save school'}</button></div>
    </form>
  </div></div>;
}

export function SchoolsPage({ data, onSaved, onCheckIn }: {
  data: SchoolsData; onSaved: (message: string) => void; onCheckIn: () => void;
}) {
  const [editing, setEditing] = useState<SchoolRecord | null | undefined>(undefined);
  const [confirmImport, setConfirmImport] = useState(false);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');
  const inFlight = useRef(false);
  async function importRegion() {
    if (inFlight.current) return;
    inFlight.current = true; setBusy(true); setError('');
    try {
      const result = await invoke('webAdminAction', data.token, 'school-import', {});
      if (!result.ok) { setError(result.msg || 'Could not load schools.'); return; }
      setConfirmImport(false);
      onSaved(result.msg || 'Schools loaded.');
    } catch { setError('Could not reach START. Try again.'); }
    finally { inFlight.current = false; setBusy(false); }
  }
  return <div className="react-page">
    {data.roleChipHtml && <div dangerouslySetInnerHTML={{ __html: data.roleChipHtml }} />}
    <div className="ph"><div className="pagehero"><div className="grow"><h1>Schools</h1><p className="herosub">Manage schools and Campus Leads across the region</p></div></div></div>
    {data.lastDayCheckIn && <div className="card" role="status" style={{ background: '#FFF6BF', border: '2px solid #E0B800' }}>
      <b>Last day: check-in closes at 11:59 PM.</b> <button className="pillbtn sm" type="button" onClick={onCheckIn}>Check in now</button>
    </div>}
    <div className="card"><div className="rrdb-head"><h2>School records</h2><div className="qa">
      <button className="pillbtn light sm" type="button" disabled={busy} onClick={() => setConfirmImport(true)}>Load region list</button>
      <button className="pillbtn sm" type="button" onClick={() => setEditing(null)}><span dangerouslySetInnerHTML={{ __html: data.plusIconHtml }} /> Add school</button>
    </div></div><p className="muted sm">Renaming a school updates linked scholars, check-ins, events and outreach records.</p>
      <div className="tablebox"><table className="stack"><thead><tr><th>School</th><th>Province</th><th>Campus Lead</th><th>Check-ins</th><th>Status</th><th></th></tr></thead><tbody>
        {[...data.records].sort((a, b) => a.name.localeCompare(b.name)).map(school => <tr key={school.row}>
          <td><span className="sline"><span dangerouslySetInnerHTML={{ __html: school.badgeHtml }} /><b>{school.name}</b></span></td>
          <td data-l="Province">{school.province || '—'}</td><td data-l="Campus Lead">{school.lead || 'Not assigned'}</td>
          <td data-l="Check-ins">{school.answered} / {school.members}</td>
          <td data-l="Status"><span className={`pill p-${school.inactive ? 'yellow' : 'green'}`}>{school.inactive ? 'Inactive last term' : 'Active'}</span></td>
          <td data-l="Manage"><button className="pillbtn light sm" type="button" onClick={() => setEditing(school)}>Edit</button></td>
        </tr>)}</tbody></table></div>
    </div>
    {confirmImport && <div className="overlay" role="presentation"><div className="sure" role="dialog" aria-modal="true" aria-labelledby="import-title">
      <h2 id="import-title">Load region schools?</h2><p className="muted">This adds the ready-made school list and refreshes its public school details. Existing Campus Lead assignments stay in place.</p>
      {error && <p role="alert">{error}</p>}
      <div className="actions"><button className="pillbtn light" type="button" disabled={busy} onClick={() => setConfirmImport(false)}>Cancel</button>
        <button className="pillbtn" type="button" disabled={busy} onClick={importRegion}>{busy ? 'Loading…' : 'Load schools'}</button></div>
    </div></div>}
    {editing !== undefined && <SchoolEditor key={editing?.row || 'new'} data={data} record={editing}
      onClose={() => setEditing(undefined)} onSaved={message => { setEditing(undefined); onSaved(message); }} />}
  </div>;
}

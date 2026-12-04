import { useRef, useState, type FormEvent } from 'react';
import { invoke } from './api';

export interface OutreachRecord {
  row: number;
  date: string;
  school: string;
  person: string;
  channel: string;
  outcome: string;
  next: string;
  follow: string;
}
export interface OutreachData {
  token: string;
  records: OutreachRecord[];
  schools: string[];
  channels: string[];
  outcomes: string[];
  roleChipHtml: string;
  lastDayCheckIn: boolean;
}
function todayKey() {
  const date = new Date();
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}-${String(date.getDate()).padStart(2, '0')}`;
}
function niceDate(value: string) {
  const match = value.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return match ? new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3]))
    .toLocaleDateString('en-US', { weekday: 'short', month: 'short', day: 'numeric' }) : value;
}
const empty = (data: OutreachData): Omit<OutreachRecord, 'row'> => ({
  school: data.schools[0] || '', date: todayKey(), person: '', channel: data.channels[0] || '',
  outcome: data.outcomes[0] || '', next: '', follow: ''
});

export function OutreachPage({ data, onSaved, onCheckIn }: {
  data: OutreachData; onSaved: (message: string) => void; onCheckIn: () => void;
}) {
  const [form, setForm] = useState(() => empty(data));
  const [busy, setBusy] = useState(false);
  const [message, setMessage] = useState('');
  const inFlight = useRef(false);
  function update(key: keyof typeof form, value: string) {
    setForm(previous => ({ ...previous, [key]: value }));
    setMessage('');
  }
  async function save(event: FormEvent) {
    event.preventDefault();
    if (inFlight.current) return;
    if (!form.school || !form.date || !form.channel || !form.outcome) {
      setMessage('Choose a school, date, channel and outcome.'); return;
    }
    inFlight.current = true; setBusy(true); setMessage('Saving…');
    try {
      const result = await invoke('webAdminAction', data.token, 'outreach-save', {
        ...form, person: form.person.trim(), next: form.next.trim()
      });
      if (!result.ok) { setMessage(result.msg || 'Could not save contact.'); return; }
      setForm(empty(data));
      setMessage(result.msg || 'Contact recorded.');
      onSaved(result.msg || 'Contact recorded.');
    } catch { setMessage('Could not reach START. Try again.'); }
    finally { inFlight.current = false; setBusy(false); }
  }
  return <div className="react-page">
    {data.roleChipHtml && <div dangerouslySetInnerHTML={{ __html: data.roleChipHtml }} />}
    <div className="ph"><div className="pagehero"><div className="grow"><h1>Outreach</h1><p className="herosub">Record calls, messages and follow-ups</p></div></div></div>
    {data.lastDayCheckIn && <div className="card" role="status" style={{ background: '#FFF6BF', border: '2px solid #E0B800' }}>
      <b>Last day: check-in closes at 11:59 PM.</b> <button className="pillbtn sm" type="button" onClick={onCheckIn}>Check in now</button>
    </div>}
    <div className="card"><h2>Record a contact</h2><form className="scholar-form" onSubmit={save}>
      <label>School<select id="or-school" value={form.school} onChange={event => update('school', event.target.value)}>
        {data.schools.map(school => <option key={school} value={school}>{school}</option>)}</select></label>
      <label>Date<input id="or-date" type="date" required value={form.date} onChange={event => update('date', event.target.value)} /></label>
      <label>Person contacted<input id="or-person" maxLength={180} value={form.person} onChange={event => update('person', event.target.value)} /></label>
      <label>Channel<select id="or-channel" value={form.channel} onChange={event => update('channel', event.target.value)}>
        {data.channels.map(channel => <option key={channel} value={channel}>{channel}</option>)}</select></label>
      <label>Outcome<select id="or-outcome" value={form.outcome} onChange={event => update('outcome', event.target.value)}>
        {data.outcomes.map(outcome => <option key={outcome} value={outcome}>{outcome}</option>)}</select></label>
      <label>Follow up on<input id="or-follow" type="date" value={form.follow} onChange={event => update('follow', event.target.value)} /></label>
      <label className="wide">Next step<input id="or-next" maxLength={500} value={form.next} onChange={event => update('next', event.target.value)} /></label>
      <div className="wide"><button className="pillbtn" type="submit" disabled={busy || !data.schools.length}>{busy ? 'Saving…' : 'Save contact'}</button>
        <span role="status" aria-live="polite">{message}</span></div>
    </form></div>
    <div className="card"><h2>Recent contacts</h2>{data.records.length ? <div className="tablebox"><table className="stack"><thead>
      <tr><th>Date</th><th>School</th><th>Person</th><th>Channel</th><th>Outcome</th><th>Next step</th><th>Follow up</th></tr></thead>
      <tbody>{data.records.map(record => <tr key={record.row}><td data-l="Date">{niceDate(record.date)}</td><td data-l="School">{record.school}</td>
        <td data-l="Person">{record.person}</td><td data-l="Channel">{record.channel}</td><td data-l="Outcome">{record.outcome}</td>
        <td data-l="Next step">{record.next}</td><td data-l="Follow up">{record.follow}</td></tr>)}</tbody></table></div>
      : <p className="muted">No outreach recorded yet.</p>}</div>
  </div>;
}

import { useRef, useState } from 'react';
import { WeeklyChart } from './OverviewPage';

export interface LeadSchool {
  school: string; badgeHtml: string; heroBadgeHtml: string; done: boolean; due: string; streak: number;
  active: number; answers: boolean; answered: number; members: number; link: string;
  todo: { key?: string; tone: string; text: string; copy?: string; last?: boolean }[];
  cols: string[];
  rows: { cells: string[]; tone: string; me: boolean; email: string; account: string; contacted: string }[];
  joins: { row: number; name: string; program: string; year: string; awarded: string; when: string;
    check?: { value: string; at: string } }[];
  attend: { title: string; when: string; date: string; present: string[] }[];
  note?: { text: string; when: string };
  weekly: { label: string; rate: number; answered: number; members: number; now: boolean; estimated: boolean }[];
}
export interface LeadData {
  schools: { school: string; badgeHtml: string }[];
  selected: number; school: LeadSchool; roleChipHtml: string; lastDayCheckIn: boolean; practice: boolean;
  memberCanCheckIn: boolean; icons: { flame: string; user: string; check: string; clock: string };
}
type LeadAction = (action: string, payload: Record<string, unknown>) => Promise<void>;
function Icon({ html }: { html: string }) { return <span dangerouslySetInnerHTML={{ __html: html }} />; }

export function LeadPage({ data, onSelect, onAction, onCheckIn }: {
  data: LeadData; onSelect: (index: number) => void; onAction: LeadAction; onCheckIn: () => void;
}) {
  const school = data.school;
  const [note, setNote] = useState(school.note?.text || '');
  const [attendance, setAttendance] = useState<LeadSchool['attend'][number] | null>(null);
  const [present, setPresent] = useState<string[]>([]);
  const [confirmJoin, setConfirmJoin] = useState<number | null>(null);
  const [busy, setBusy] = useState(false);
  const [message, setMessage] = useState('');
  const inFlight = useRef(false);
  async function act(action: string, payload: Record<string, unknown>) {
    if (inFlight.current) return;
    inFlight.current = true; setBusy(true); setMessage('Working…');
    try { await onAction(action, payload); if (data.practice && action === 'note') setNote(school.note?.text || ''); setMessage(''); }
    catch { setMessage('Could not reach START. Try again.'); }
    finally { inFlight.current = false; setBusy(false); }
  }
  async function copy(value: string) {
    try { await navigator.clipboard.writeText(value); setMessage('Message copied.'); }
    catch { setMessage('Could not copy. Select the message and copy it manually.'); }
  }
  function editAttendance(event: LeadSchool['attend'][number]) { setAttendance(event); setPresent(event.present.slice()); }
  function toggle(email: string) { setPresent(previous => previous.includes(email) ? previous.filter(item => item !== email) : [...previous, email]); }
  const todo = school.todo.filter(item => !/^Answer your check-in/.test(item.text));
  const firstName = (row: LeadSchool['rows'][number]) => row.cells[0] || row.email;
  return <div className="react-page">
    {data.roleChipHtml && <div dangerouslySetInnerHTML={{ __html: data.roleChipHtml }} />}
    <div className="ph"><div className="pagehero"><div className="grow"><h1 className="h1s"><span dangerouslySetInnerHTML={{ __html: school.heroBadgeHtml }} />
      <span>{school.school}</span></h1><p className="psch"><em>Campus Lead</em></p></div></div></div>
    {data.lastDayCheckIn && <div className="card" role="status" style={{ background: '#FFF6BF', border: '2px solid #E0B800' }}>
      <b>Last day: check-in closes at 11:59 PM.</b> <button className="pillbtn sm" type="button" onClick={onCheckIn}>Check in now</button></div>}
    {data.schools.length > 1 && <div className="pick">{data.schools.map((item, index) => <button key={item.school} type="button"
      aria-pressed={index === data.selected} onClick={() => onSelect(index)}><span dangerouslySetInnerHTML={{ __html: item.badgeHtml }} /> {item.school}</button>)}</div>}
    {!school.done && (data.memberCanCheckIn ? <div className="heroc"><h3>Your check-in</h3><p>It counts for {school.school}. Due {school.due}.</p>
      <button className="pillbtn" type="button" onClick={onCheckIn}>Start check-in</button></div>
      : school.link && <div className="heroc"><h3>Your check-in</h3><p>Due {school.due}.</p>
        <a className="pillbtn" href={school.link} target="_blank" rel="noopener">Open →</a></div>)}
    <div className="kgrid c3">
      <div className="mk k-navy"><i><Icon html={data.icons.flame} /></i><b>{school.streak}</b><small>Week streak</small></div>
      <div className="mk k-sky"><i><Icon html={data.icons.user} /></i><b>{school.answers ? <>{school.answered} <small>of {school.members}</small></> : school.active}</b>
        <small>{school.answers ? 'Answered' : 'Scholars'}</small></div>
      {(school.done || (!data.memberCanCheckIn && !school.link)) && <div className="mk k-sun"><i><Icon html={school.done ? data.icons.check : data.icons.clock} /></i>
        <b>{school.done ? 'Done' : school.due}</b><small>{school.done ? 'Your check-in' : 'Due'}</small></div>}
    </div>
    <WeeklyChart weeks={school.weekly} title={`Weekly check-in rate · ${school.school}`} />
    {todo.length > 0 && <div className="card"><h2>To do</h2><ul className="list todo">{todo.map((item, index) => <li key={`${item.key || item.text}-${index}`}
      className={`t-${item.tone}${item.last ? ' lastcall' : ''}`}>
      {item.last && <span className="lastchip">Last reminder · closes 11:59 PM</span>}{item.text}
      {item.copy && <div className="copybox">{item.copy}</div>}
      {(item.copy || item.key) && <div className="tdrow">{item.copy && <button className="pillbtn sm" type="button" onClick={() => copy(item.copy || '')}>Copy message</button>}
        {item.key && <label className="tdone"><input type="checkbox" disabled={busy} onChange={() => act('todo-done', { key: item.key })} />
          <span className="tbox">✓</span>{item.copy ? 'Sent it' : item.key.startsWith('help|') ? 'Messaged them' : 'Done'}</label>}</div>}</li>)}</ul></div>}
    {school.cols.length > 0 && <div className="card"><h2>Members</h2>{school.rows.length ? <div className="tablebox"><table className="stack"><thead><tr>
      {school.cols.map((col, index) => <th key={`${col}-${index}`}>{col}</th>)}</tr></thead><tbody>
      {school.rows.map((row, index) => <tr key={`${row.email}-${index}`} className={row.me ? 'me' : ''}>{row.cells.map((cell, cellIndex) => <td key={cellIndex}
        className={!cell ? 'empty' : cell.length > 28 ? 'wide' : ''} data-l={cellIndex ? school.cols[cellIndex] : undefined}>
        {cellIndex === 1 && school.answers && cell ? <span className={`pill p-${row.tone}`}>{cell}</span> : cell || <span className="muted">—</span>}
        {cellIndex === 0 && <div className="ltools">{row.account === 'setup' && <span className="ltag warn">No password yet</span>}
          {row.email && (row.tone === 'red' || row.tone === 'yellow' || row.contacted) && <button
            className={`lcontact${row.contacted ? ' on' : ''}`} type="button" disabled={busy}
            title={row.contacted ? 'Tap to undo' : 'Mark that you messaged them'}
            onClick={() => act('contacted', { email: row.email, kind: row.tone === 'red' ? 'help' : 'reminder' })}>
            {row.contacted ? `Contacted ${row.contacted}` : 'Mark contacted'}</button>}</div>}</td>)}</tr>)}</tbody></table></div>
        : <p className="muted">No members listed yet.</p>}</div>}
    {school.joins.length > 0 && <div className="card"><h2>Join requests for {school.school} <span className="cnt">{school.joins.length}</span></h2>
      <p className="muted sm">Do you know them as a DOST scholar at your school? Your answer goes to your Regional Representative, who makes the final decision.</p>
      <ul className="list ljoins">{school.joins.map(item => <li key={item.row}><div className="grow"><b>{item.name}</b>
        <div className="muted sm">{[item.program, item.year, item.awarded && `Awarded ${item.awarded}`].filter(Boolean).join(' · ')} · sent {item.when}</div>
        {item.check && <span className={`ltag ${item.check.value === 'yes' ? 'ok' : 'warn'}`}>
          {item.check.value === 'yes' ? 'You confirmed them' : 'You said not from your school'} · {item.check.at}</span>}</div>
        <div className="ljbtn"><button className="pillbtn sm" type="button" disabled={busy} onClick={() => act('join-check', { row: item.row, value: 'yes' })}>Yes, a scholar here</button>
          <button className="pillbtn light sm" type="button" disabled={busy} onClick={() => setConfirmJoin(item.row)}>Not from our school</button></div></li>)}</ul></div>}
    {school.attend.length > 0 && <div className="card"><h2>Event attendance</h2><p className="muted sm">Mark who really came. It decides event XP for your members.</p>
      <ul className="list lattend">{school.attend.map((event, index) => <li key={`${event.title}-${event.date}-${index}`}><div className="grow"><b>{event.title}</b>
        <div className="muted sm">{event.when} · {event.present.length ? `${event.present.length} marked present` : 'not taken yet'}</div></div>
        <button className="pillbtn light sm" type="button" onClick={() => editAttendance(event)}>{event.present.length ? 'Edit' : 'Take attendance'}</button></li>)}</ul></div>}
    <div className="card"><h2>Note to your members</h2><p className="muted sm">Shown on your members’ Home page for 3 weeks. Keep it short and friendly.</p>
      <textarea className="ta lnote" maxLength={300} value={note} onChange={event => setNote(event.target.value)}
        placeholder="e.g. Study jam this Friday, 4 PM at the library!" />
      {school.note && <p className="muted sm">Posted {school.note.when}</p>}
      <div className="qa"><button className="pillbtn sm" type="button" disabled={busy} onClick={() => act('note', { text: note })}>Post note</button>
        {school.note && <button className="pillbtn light sm" type="button" disabled={busy} onClick={() => { setNote(''); void act('note', { text: '' }); }}>Remove</button>}</div></div>
    <div role="status" aria-live="polite">{message}</div>
    {attendance && <div className="overlay" onClick={event => { if (event.target === event.currentTarget) setAttendance(null); }}>
      <div className="scholar-dialog" role="dialog" aria-modal="true" aria-label="Who came?"><h2>Who came?</h2>
        <p className="muted">{attendance.title} · {attendance.when}</p><div className="atlist">
          {school.rows.filter(row => row.email).map(row => <label className="atrow" key={row.email}>
            <input type="checkbox" checked={present.includes(row.email)} onChange={() => toggle(row.email)} /><span>{firstName(row)}</span></label>)}</div>
        <div className="actions"><button className="pillbtn light" type="button" onClick={() => setPresent(school.rows.filter(row => row.email).map(row => row.email))}>Select all</button>
          <button className="pillbtn light" type="button" onClick={() => setAttendance(null)}>Cancel</button>
          <button className="pillbtn" type="button" disabled={busy} onClick={() => { void act('attendance', { title: attendance.title, date: attendance.date, emails: present }); setAttendance(null); }}>Save attendance</button>
        </div></div></div>}
    {confirmJoin !== null && <div className="overlay" role="dialog" aria-modal="true" aria-label="Not from your school?">
      <div className="sure"><h2>Not from your school?</h2><p className="muted">Your Regional Representative will see this before deciding.</p>
        <div className="actions" style={{ justifyContent: 'center' }}><button className="pillbtn light" type="button" onClick={() => setConfirmJoin(null)}>Cancel</button>
          <button className="pillbtn" type="button" onClick={() => { const row = confirmJoin; setConfirmJoin(null); void act('join-check', { row, value: 'no' }); }}>Send</button></div></div></div>}
  </div>;
}

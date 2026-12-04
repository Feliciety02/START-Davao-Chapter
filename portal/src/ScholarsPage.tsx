import { useEffect, useMemo, useRef, useState, type FormEvent } from 'react';
import { invoke } from './api';

export interface ScholarRecord {
  row: number; name: string; email: string; school: string; status: string; program: string;
  awarded: string; yearLevel: string; scholarship: string; contact: string; campus: string;
  hometown: string; role: string; otherEmails: string; checkin: string; verified: boolean; needsHelp: boolean;
  badgeHtml: string;
}
export interface JoinRecord {
  row: number; name: string; email: string; school: string; schoolLabel: string; typed: boolean;
  elig: string; program: string; year: string; awarded: string; kind: string; hometown: string;
  when: string; campus: string; why: string; old: string; note: string; status: string;
  rrNote: string; plan: string; leadCheck?: { value: string; at: string }; badgeHtml: string;
}
export interface ScholarsData {
  token: string; roleChipHtml: string; lastDayCheckIn: boolean;
  dataQuality: { count: number; issues: string[] };
  joins: JoinRecord[]; autoApprove: boolean;
  scholars: ScholarRecord[]; memberCheckins: boolean;
  choices: { schools: string[]; programs: string[]; scholarships: string[] };
  joinHistory: JoinRecord[]; joinHistoryTotal: { Approved: number; Declined: number };
}

const statusNames = ['All', 'Active', 'On leave', 'Suspended', 'Graduated', 'Dropped', 'Other'];
const editFields = ['name', 'school', 'program', 'contact', 'awarded', 'status', 'yearLevel', 'campus', 'hometown', 'scholarship', 'role', 'otherEmails'] as const;
type EditField = typeof editFields[number];
type EditForm = Pick<ScholarRecord, EditField>;
type Confirm = { title: string; detail: string; label: string; run: () => void };
let savedFilters = { search: '', status: 'All', school: 'All', checkin: 'All', page: 0 };

function SelectField({ id, label, value, options, optional, onChange }: {
  id: string; label: string; value: string; options: string[]; optional?: boolean; onChange: (value: string) => void;
}) {
  const all = value && !options.includes(value) ? [value, ...options] : options;
  return <label>{label}<select id={id} value={value} onChange={event => onChange(event.target.value)}>
    {optional && <option value="">Not set</option>}{all.map(option => <option key={option} value={option}>
      {option === '⭐ START Campus Lead' ? 'Campus Lead' : option}</option>)}
  </select></label>;
}

export function ScholarsPage({ data, onRefresh, onCheckIn }: {
  data: ScholarsData; onRefresh: (message: string) => void; onCheckIn: () => void;
}) {
  const [filters, setFilters] = useState(savedFilters);
  const [edit, setEdit] = useState<ScholarRecord | null>(null);
  const [form, setForm] = useState<EditForm | null>(null);
  const [confirm, setConfirm] = useState<Confirm | null>(null);
  const [busy, setBusy] = useState(false);
  const [message, setMessage] = useState('');
  const [editError, setEditError] = useState('');
  const [askRow, setAskRow] = useState<number | null>(null);
  const [askNotes, setAskNotes] = useState<Record<number, string>>({});
  const [matchedSchools, setMatchedSchools] = useState<Record<number, string>>({});
  const [history, setHistory] = useState(data.joinHistory);
  const [historyTotals, setHistoryTotals] = useState(data.joinHistoryTotal);
  const inFlight = useRef(false);
  useEffect(() => { setHistory(data.joinHistory); setHistoryTotals(data.joinHistoryTotal); }, [data.joinHistory, data.joinHistoryTotal]);
  function setFilter(patch: Partial<typeof filters>) {
    const next = { ...filters, ...patch }; savedFilters = next; setFilters(next);
  }
  async function adminAction(action: string, payload: unknown, success = 'Saved.') {
    if (inFlight.current) return false;
    inFlight.current = true; setBusy(true); setMessage('Working…');
    try {
      const result = await invoke('webAdminAction', data.token, action, payload);
      if (!result.ok) { setMessage(result.msg || 'Could not save. Try again.'); return false; }
      setMessage(result.msg || success);
      setEdit(null); setForm(null);
      onRefresh(result.msg || success);
      return true;
    } catch { setMessage('Could not reach START. Try again.'); return false; }
    finally { inFlight.current = false; setBusy(false); }
  }
  function chooseAuto() {
    const value = data.autoApprove ? 'off' : 'on';
    const run = () => { setConfirm(null); void adminAction('auto-approve', value); };
    if (value === 'on') setConfirm({ title: 'Turn on auto-approve?',
      detail: 'Everyone who registers from a listed school will be added at once, with no masterlist check. Requests already waiting are approved now too. Only clashes with an existing record wait for you. Each scholar confirms their email before setting a password.',
      label: 'Confirm', run });
    else run();
  }
  function joinAction(action: 'join-add' | 'join-decline' | 'join-clarify', item: JoinRecord) {
    const payload: { row: number; school?: string; note?: string } = { row: item.row };
    if (matchedSchools[item.row]) payload.school = matchedSchools[item.row];
    if (action === 'join-clarify') payload.note = askNotes[item.row] || '';
    void adminAction(action, payload);
  }
  function changeStatus(person: ScholarRecord) {
    const status = person.status === 'Active' ? 'Suspended' : 'Active';
    setConfirm({ title: status === 'Suspended' ? 'Suspend scholar?' : 'Reactivate scholar?',
      detail: status === 'Suspended' ? 'This ends active logins until reactivated. Records remain.' : 'This restores access.',
      label: status === 'Suspended' ? 'Suspend scholar' : 'Reactivate scholar',
      run: () => { setConfirm(null); void adminAction('scholar-status', { row: person.row, email: person.email, status }); } });
  }
  function openEdit(person: ScholarRecord) {
    setEdit(person);
    setForm(Object.fromEntries(editFields.map(key => [key, person[key] || ''])) as EditForm);
    setEditError('');
  }
  function updateEdit(key: EditField, value: string) {
    setForm(previous => previous ? { ...previous, [key]: value } : previous);
    setEditError('');
  }
  async function saveEdit(event: FormEvent) {
    event.preventDefault();
    if (!edit || !form || inFlight.current) return;
    inFlight.current = true; setBusy(true); setEditError('');
    try {
      const payload = { row: edit.row, email: edit.email, ...Object.fromEntries(editFields.map(key => [key, String(form[key] || '').trim()])) };
      const result = await invoke('webAdminAction', data.token, 'scholar-update', payload);
      if (!result.ok) { setEditError(result.msg || 'Could not save. Try again.'); return; }
      setEdit(null); setForm(null); onRefresh(result.msg || 'Scholar saved.');
    } catch { setEditError('Could not reach START. Try again.'); }
    finally { inFlight.current = false; setBusy(false); }
  }
  async function showMore(kind: 'Approved' | 'Declined') {
    if (inFlight.current) return;
    inFlight.current = true; setBusy(true);
    const offset = history.filter(item => kind === 'Approved' ? /^Added/.test(item.status) : /^Declined/.test(item.status)).length;
    try {
      const result = await invoke('webJoinHistory', data.token, kind, offset);
      if (!result.ok) { setMessage(result.msg || 'Could not load history.'); return; }
      setHistory(previous => previous.concat((result.rows || []) as JoinRecord[]));
      setHistoryTotals(previous => ({ ...previous, [kind]: Number(result.total) || 0 }));
    } catch { setMessage('Could not reach START. Try again.'); }
    finally { inFlight.current = false; setBusy(false); }
  }
  const ordered = useMemo(() => data.scholars.slice().sort((a, b) => a.name.localeCompare(b.name)), [data.scholars]);
  const counts = useMemo(() => { const tally: Record<string, number> = {};
    ordered.forEach(person => { const status = statusNames.includes(person.status) ? person.status : 'Other'; tally[status] = (tally[status] || 0) + 1; });
    return tally; }, [ordered]);
  const filtered = ordered.filter(person => {
    const term = filters.search.toLowerCase().trim();
    return (!term || [person.name, person.email, person.school, person.program, person.awarded, person.yearLevel, person.scholarship]
      .join(' ').toLowerCase().includes(term)) &&
      (filters.status === 'All' || (statusNames.includes(person.status) ? person.status : 'Other') === filters.status) &&
      (filters.school === 'All' || person.school === filters.school) &&
      (filters.checkin === 'All' || person.checkin === filters.checkin);
  });
  const pages = Math.max(1, Math.ceil(filtered.length / 50));
  const page = Math.min(filters.page, pages - 1);
  const visible = filtered.slice(page * 50, (page + 1) * 50);
  const joins = data.joins.slice().sort((a, b) => {
    const order: Record<string, number> = { Eligible: 0, 'Needs review': 1, 'Not eligible': 2 };
    return (order[a.elig] ?? 1) - (order[b.elig] ?? 1);
  });
  return <div className="react-page">
    {data.roleChipHtml && <div dangerouslySetInnerHTML={{ __html: data.roleChipHtml }} />}
    <div className="ph"><div className="pagehero"><div className="grow"><h1>Scholars</h1><p className="herosub">Manage accounts and see who has checked in</p></div></div></div>
    {data.lastDayCheckIn && <div className="card" role="status" style={{ background: '#FFF6BF', border: '2px solid #E0B800' }}>
      <b>Last day: check-in closes at 11:59 PM.</b> <button className="pillbtn sm" type="button" onClick={onCheckIn}>Check in now</button></div>}
    <div className="card"><h2>Data quality <span className="cnt">{data.dataQuality.count}</span></h2>
      {data.dataQuality.count ? <><p className="muted sm">Fix these source rows in the tracker or use Edit in Scholars, then refresh.</p>
        <ul className="list todo">{data.dataQuality.issues.map((issue, index) => <li className="t-yellow" key={index}>{issue}</li>)}</ul></>
        : <p className="muted sm">No missing required scholar fields, duplicate emails, broken school counts, or calendar sync errors found.</p>}</div>
    <div className={`card joinfirst ${joins.length ? '' : 'none'}`}><div className="joinhero"><h2>Join requests <span className="cnt">{joins.length}</span></h2>
      <button className="aaswitch" type="button" aria-pressed={data.autoApprove} disabled={busy} onClick={chooseAuto} title="Auto-approve valid sign-ups">
        <span className="sw"><i /></span><span>Auto-approve {data.autoApprove ? 'ON' : 'OFF'}</span></button></div>
      {joins.length ? <><div className="joinhint"><b>{data.autoApprove ? 'Auto-approve is on.' : 'What to do here:'}</b> {data.autoApprove
        ? 'Everyone who registers from a listed school is added automatically. The requests below clash with an existing record or a school that is not listed, so they need your review.'
        : 'Review each new sign-up here, then approve, ask for details, or decline.'}</div>
        <ul className="list joins">{joins.map(item => {
          const facts = [['School', `${item.schoolLabel}${item.typed ? ' (typed, not on the list)' : ''}`], ['Program', item.program],
            ['Year', item.year], ['Awarded', item.awarded], ['Scholarship', item.kind === 'Not sure' ? '' : item.kind],
            ['Hometown', item.hometown], ['Submitted', item.when], ['Campus', item.campus]].filter(fact => fact[1]);
          return <li className="joinitem" key={item.row}><span className="bubble" dangerouslySetInnerHTML={{ __html: item.badgeHtml }} />
            <div className="grow"><div className="jtop"><div><b>{item.name}</b><div className="muted sm jmail">{item.email}</div></div>
              <span className={`jel ${item.elig === 'Eligible' ? 'ok' : item.elig === 'Not eligible' ? 'no' : 'rev'}`}>{item.elig}</span></div>
              <div className="joingrid">{facts.map(([label, value]) => <span key={label}><b>{label}</b>{value}</span>)}</div>
              {item.why && <div className="plan">{item.why}</div>}{item.old && <div className="plan">{item.old}</div>}
              {item.note && <div className="jnote"><b>Scholar note:</b> {item.note}</div>}
              {/^Asked/.test(item.status) && <div className="plan">{item.status}{item.rrNote && `: “${item.rrNote}”`}</div>}
              <div className="plan">{item.plan}</div>
              {item.leadCheck && <div className={`plan leadchk ${item.leadCheck.value === 'yes' ? 'ok' : 'no'}`}>
                Campus Lead {item.leadCheck.value === 'yes' ? 'confirmed this scholar' : 'says they are not from this school'} · {item.leadCheck.at}</div>}
              <div className="jtools">{item.typed && <select aria-label={`Match ${item.name} to a school`} value={matchedSchools[item.row] || ''}
                onChange={event => setMatchedSchools(previous => ({ ...previous, [item.row]: event.target.value }))}>
                <option value="">Match to a school…</option>{data.choices.schools.map(school => <option key={school}>{school}</option>)}</select>}
                <button className="pillbtn sm" type="button" disabled={busy} onClick={() => joinAction('join-add', item)}>Approve</button>
                <button className="pillbtn light sm" type="button" disabled={busy} onClick={() => setAskRow(askRow === item.row ? null : item.row)}>Ask for details</button>
                <button className="pillbtn light sm" type="button" disabled={busy} onClick={() => joinAction('join-decline', item)}>Decline</button></div>
              {askRow === item.row && <div className="jtools"><input maxLength={300} aria-label={`Question for ${item.name}`} placeholder="What do you need to know?"
                value={askNotes[item.row] || ''} onChange={event => setAskNotes(previous => ({ ...previous, [item.row]: event.target.value }))} />
                <button className="pillbtn sm" type="button" disabled={busy} onClick={() => joinAction('join-clarify', item)}>Send</button></div>}
            </div></li>;
        })}</ul><p className="muted sm">Tip: check the ONSSE masterlist first. Requests marked “Not eligible” stay visible so you can still approve a real scholar if needed.</p></>
        : <div className="joinempty"><b>No scholars are waiting right now.</b><span className="muted sm">{data.autoApprove
          ? 'Auto-approve is on, so valid sign-ups from listed schools are added automatically. Requests with record conflicts will still appear here.'
          : 'When a scholar requests to join START, the request will appear here for your decision.'}</span></div>}
      <div className="qamsg" role="status" aria-live="polite">{message}</div></div>
    <div className="card rrroster"><h2>Scholar roster</h2><div className="rrtools">
      <input id="rrsearch" className="rrsearch" type="search" value={filters.search} placeholder="Search name, email, school, or program"
        aria-label="Search scholars" onChange={event => setFilter({ search: event.target.value, page: 0 })} />
      <select id="rrschool" aria-label="Filter by school" value={filters.school} onChange={event => setFilter({ school: event.target.value, page: 0 })}>
        <option value="All">All schools</option>{data.choices.schools.slice().sort().map(school => <option key={school}>{school}</option>)}</select>
      {data.memberCheckins ? <select id="rrcheckin" aria-label="Filter by check-in" value={filters.checkin}
        onChange={event => setFilter({ checkin: event.target.value, page: 0 })}>
        <option value="All">All check-ins</option><option value="Pending">Not checked in</option><option value="Submitted">Checked in</option></select> : <span />}</div>
      <div className="rrfilters" role="group" aria-label="Filter by status">{statusNames.filter(status => status === 'All' || counts[status])
        .map(status => <button key={status} type="button" aria-pressed={filters.status === status}
          onClick={() => setFilter({ status, page: 0 })}>{status} ({status === 'All' ? ordered.length : counts[status]})</button>)}</div>
      <div className="rrmeta"><span>Showing <b>{filtered.length ? page * 50 + 1 : 0}-{page * 50 + visible.length}</b> of {filtered.length} matches ({ordered.length} total)</span></div>
      <div className="rrlist">{visible.map(person => {
        const target = person.status === 'Active' ? 'Suspended' : person.status === 'Suspended' ? 'Active' : '';
        return <div className="rrsch" key={person.row}><span dangerouslySetInnerHTML={{ __html: person.badgeHtml }} />
          <div className="grow"><div className="topline"><div className="who"><div className="name"><b>{person.name}</b>
            <span className={`rrstatus ${person.status === 'Active' ? 'active' : person.status === 'Suspended' ? 'suspended' : 'other'}`}>
              {person.status || 'No status'}</span></div><div className="rrsub"><b>{person.school}</b>{person.program && ` · ${person.program}`}</div>
            <div className="rrmail"><a href={`mailto:${person.email}`}>{person.email}</a></div></div>
            <div className="rraction"><button className="pillbtn light sm" type="button" onClick={() => openEdit(person)}>Edit</button>
              {target && <button className="pillbtn light sm" type="button" disabled={busy} onClick={() => changeStatus(person)}>
                {target === 'Suspended' ? 'Suspend' : 'Reactivate'}</button>}</div></div>
            <div className="rrfoot">{person.yearLevel && <span className="rrtag">{person.yearLevel}</span>}
              {person.awarded && <span className="rrtag">Awarded {person.awarded}</span>}
              {person.role === '⭐ START Campus Lead' && <span className="rrtag">Campus Lead</span>}
              <span className={`rrtag ${person.verified ? 'submitted' : 'pending'}`}>{person.verified ? 'Email verified' : 'Password setup pending'}</span>
              {person.checkin && <span className={`rrtag ${person.checkin === 'Submitted' ? 'submitted' : 'pending'}`}>
                {person.checkin === 'Submitted' ? 'Checked in' : 'Check-in pending'}</span>}
              {person.needsHelp && <span className="rrtag help">Asked for help</span>}</div></div></div>;
      })}</div>{!filtered.length && <div className="rr-empty">No scholars match these filters.</div>}
      {pages > 1 && <div className="qa"><button className="pillbtn light sm" type="button" disabled={page === 0}
        onClick={() => setFilter({ page: page - 1 })}>Previous</button><span className="muted sm">Page {page + 1} of {pages}</span>
        <button className="pillbtn light sm" type="button" disabled={page >= pages - 1} onClick={() => setFilter({ page: page + 1 })}>Next</button></div>}</div>
    <div className="card jhistory"><h2>Decision history</h2>{history.length ? <div className="jhistorygroups">
      {(['Approved', 'Declined'] as const).map(kind => {
        const rows = history.filter(item => kind === 'Approved' ? /^Added/.test(item.status) : /^Declined/.test(item.status));
        return <section className="jhistgroup" key={kind}><div className="jhisthead"><h3>{kind}</h3><b className="jhistcount">{historyTotals[kind] ?? rows.length}</b></div>
          {rows.length ? <ul className="jhistlist">{rows.map(item => <li className="jhistrow" key={item.row}>
            <span dangerouslySetInnerHTML={{ __html: item.badgeHtml || data.scholars.find(person => person.school === item.school)?.badgeHtml || '' }} /><div className="jhistbody"><div className="jhisttop"><b>{item.name}</b>
              <span className="jhiststatus">{item.status}</span></div><div className="jhistmail">{item.email}</div>
              <div className="jhistmeta">{[item.schoolLabel || item.school, item.program, item.when && `Submitted ${item.when}`].filter(Boolean).join(' · ')}</div></div></li>)}</ul>
            : <p className="muted sm jhistempty">No {kind.toLowerCase()} requests yet.</p>}
          {historyTotals[kind] > rows.length && <button className="pillbtn light sm" type="button" disabled={busy} onClick={() => showMore(kind)}>Show more</button>}
        </section>;
      })}</div> : <p className="muted sm jhistempty">Decisions will appear here after you review a join request.</p>}</div>
    {edit && form && <div className="overlay" role="presentation" onClick={event => { if (event.target === event.currentTarget) setEdit(null); }}>
      <div className="scholar-dialog" role="dialog" aria-modal="true" aria-label="Edit scholar" onKeyDown={event => { if (event.key === 'Escape') setEdit(null); }}>
        <h2>Edit scholar</h2><p className="muted">Update the Scholars record for {edit.name}.</p><form id="se-form" onSubmit={saveEdit}>
          <div className="scholar-form"><label className="wide">Name<input id="se-name" maxLength={180} value={form.name} onChange={event => updateEdit('name', event.target.value)} /></label>
            <SelectField id="se-school" label="School" value={form.school} options={data.choices.schools} onChange={value => updateEdit('school', value)} />
            <SelectField id="se-status" label="Status" value={form.status} options={statusNames.slice(1, -1)} onChange={value => updateEdit('status', value)} />
            <SelectField id="se-program" label="Degree program" value={form.program} options={data.choices.programs} optional onChange={value => updateEdit('program', value)} />
            <label className="wide">Contact email<input id="se-contact" maxLength={180} value={form.contact} onChange={event => updateEdit('contact', event.target.value)} /></label>
            <label>Year awarded<input id="se-awarded" type="number" value={form.awarded} onChange={event => updateEdit('awarded', event.target.value)} /></label>
            <SelectField id="se-yearLevel" label="Year level" value={form.yearLevel} options={['1st Year', '2nd Year', '3rd Year', '4th Year', '5th Year']} optional onChange={value => updateEdit('yearLevel', value)} />
            <label>Campus / branch<input id="se-campus" maxLength={180} value={form.campus} onChange={event => updateEdit('campus', event.target.value)} /></label>
            <label>Hometown<input id="se-hometown" maxLength={180} value={form.hometown} onChange={event => updateEdit('hometown', event.target.value)} /></label>
            <SelectField id="se-scholarship" label="DOST scholarship" value={form.scholarship} options={data.choices.scholarships} optional onChange={value => updateEdit('scholarship', value)} />
            <SelectField id="se-role" label="START role" value={form.role} options={['Member', '⭐ START Campus Lead']} onChange={value => updateEdit('role', value)} />
            <label className="wide">Other sign-in emails (comma separated)<input id="se-otherEmails" maxLength={180} value={form.otherEmails} onChange={event => updateEdit('otherEmails', event.target.value)} /></label>
          </div><div className="scholar-edit-note">Changing the contact email signs out the old address; the new address must set up a password. A school can have one Campus Lead. Changing status or role updates access immediately.</div>
          <div className="scholar-edit-error" id="se-error" role="alert">{editError}</div><div className="actions">
            <button className="pillbtn light" type="button" onClick={() => setEdit(null)}>Cancel</button><button className="pillbtn" type="submit" disabled={busy}>Save changes</button>
          </div></form></div></div>}
    {confirm && <div className="overlay" role="dialog" aria-modal="true" aria-label={confirm.title}><div className="sure"><h2>{confirm.title}</h2>
      <p className="muted">{confirm.detail}</p><div className="actions" style={{ justifyContent: 'center' }}>
        <button className="pillbtn light" type="button" onClick={() => setConfirm(null)}>Cancel</button>
        <button className="pillbtn" type="button" onClick={confirm.run}>{confirm.label}</button>
      </div></div></div>}
  </div>;
}

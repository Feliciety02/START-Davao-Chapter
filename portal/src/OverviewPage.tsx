import { useRef, useState } from 'react';
import { invoke } from './api';

export interface OverviewData {
  token: string;
  first: string;
  greeting: string;
  greetingIconHtml: string;
  roleChipHtml: string;
  lastDayCheckIn: boolean;
  totals: { leadsDone: number; leads: number; answered: number; members: number; help: number };
  quiet: { name: string; weeks: number; lead: string; msg: string }[];
  check?: { when: string; rows: [string, string, string?][] };
  report?: { label: string; url: string };
  attnDone: string[];
  help: { name: string; school: string; when: string; what: string }[];
  leadBoard: { school: string; lead: string; badgeHtml: string; checkedIn: boolean; reminderSent: boolean;
    contacted: number; help: number; joinChecks: number; attendance: number; note: boolean }[];
  rewardPending: { id: string; name: string; cost: number; email: string; school: string; when: string }[];
  weekly: { label: string; rate: number; answered: number; members: number; now: boolean; estimated: boolean }[];
  tracker: string;
  icons: { school: string; user: string; hand: string };
}

type Decision = { title: string; detail: string; label: string; action: 'reward-decide' | 'remind'; payload: unknown };
function Icon({ html }: { html: string }) { return <span dangerouslySetInnerHTML={{ __html: html }} />; }
function clampRate(value: number) { return Math.max(0, Math.min(100, Number(value) || 0)); }

export function WeeklyChart({ weeks, title = 'Weekly check-in rate · region' }: { weeks: OverviewData['weekly']; title?: string }) {
  if (weeks.length < 2) return null;
  const list = weeks.map(week => ({ ...week, rate: clampRate(week.rate) }));
  const W = 640, H = 220, L = 34, R = 18, T = 26, B = 34;
  const x = (index: number) => L + (W - L - R) * index / (list.length - 1);
  const y = (rate: number) => T + (H - T - B) * (1 - rate / 100);
  const path = (points: [number, number][]) => points.map(([px, py], index) => `${index ? 'L' : 'M'}${px} ${py}`).join(' ');
  const points = list.map((week, index): [number, number] => [x(index), y(week.rate)]);
  const done = list.at(-1)?.now ? points.slice(0, -1) : points;
  const current = list[list.length - 1], finished = current.now ? list[list.length - 2] : current;
  const before = list[current.now ? list.length - 3 : list.length - 2];
  const completed = list.slice(0, current.now ? -1 : undefined);
  const average = Math.round(completed.reduce((sum, week) => sum + week.rate, 0) / Math.max(1, completed.length));
  const best = Math.max(...completed.map(week => week.rate));
  const diff = before ? finished.rate - before.rate : 0;
  return <div className="card wkc"><h2>{title}</h2>
    <div className="wkhead"><div className="wkbig">{current.rate}<small>%</small></div><div>
      <b>{current.now ? 'This week so far' : 'Last week'}</b><span>{current.answered} of {current.members} members answered</span></div>
      {before && <span className={`wkdiff ${diff > 0 ? 'up' : diff < 0 ? 'down' : ''}`}>
        {current.now && `Last week ${finished.rate}% · `}{diff > 0 ? '+' : ''}{diff} pts vs the week before</span>}</div>
    <svg className="wkchart" viewBox={`0 0 ${W} ${H}`} role="img" aria-label="Weekly check-in rate">
      {[0, 50, 100].map(value => <g key={value}><line x1={L} x2={W - R} y1={y(value)} y2={y(value)} stroke="#DCE6F2" strokeDasharray={value ? '4 6' : undefined} />
        <text x={L - 8} y={y(value) + 4} textAnchor="end" fontSize="11" fill="#7A8699">{value}%</text></g>)}
      <path d={`${path(done)} L${done.at(-1)?.[0]} ${y(0)} L${done[0][0]} ${y(0)}Z`} fill="#0099FF" fillOpacity=".12" />
      <path d={path(done)} fill="none" stroke="#0099FF" strokeWidth="4" strokeLinecap="round" />
      {current.now && <path d={path(points.slice(-2))} fill="none" stroke="#0099FF" strokeWidth="4" strokeDasharray="2 9" strokeLinecap="round" />}
      {list.map((week, index) => <g key={`${week.label}-${index}`}><circle cx={x(index)} cy={y(week.rate)} r={index === list.length - 1 ? 7 : 4.5}
        fill={index === list.length - 1 ? '#FFDD00' : '#fff'} stroke="#12203A" strokeWidth="2.5">
        <title>{week.label}: {week.rate}% ({week.answered} of {week.members})</title></circle>
        {(index % 2 === 0 || list.length <= 7 || index === list.length - 1) && <text x={x(index)} y={H - 10} textAnchor="middle" fontSize="11" fill="#5b6b84">{week.label}</text>}</g>)}</svg>
    <div className="wkfoot"><span>Average <b>{average}%</b></span><span>Best week <b>{best}%</b></span>
      {current.now && <span className="muted">Dashed: this week, still open</span>}
      {list.some(week => week.estimated) && <span className="muted">Weeks before roster snapshots are estimates based on today’s roster.</span>}</div>
  </div>;
}

export function OverviewPage({ data, onRefresh, onNotice, onCheckIn }: {
  data: OverviewData; onRefresh: () => void; onNotice: (message: string, tone: 'ok' | 'warn') => void; onCheckIn: () => void;
}) {
  const [done, setDone] = useState(data.attnDone);
  const [busyKey, setBusyKey] = useState('');
  const [confirmation, setConfirmation] = useState<Decision | null>(null);
  const [email, setEmail] = useState('');
  const [message, setMessage] = useState('');
  const busyRef = useRef(false);
  const keep = (key: string) => !done.includes(key);
  async function action(name: string, payload: unknown, key: string, refresh = false) {
    if (busyRef.current) return;
    busyRef.current = true; setBusyKey(key); setMessage('Working…');
    try {
      const result = await invoke('webAdminAction', data.token, name, payload);
      if (!result.ok) { const error = result.msg || 'Could not complete the action.'; setMessage(error); onNotice(error, 'warn'); return; }
      const notice = result.msg || 'Done'; setMessage(notice); onNotice(notice, 'ok');
      if (name === 'attention-done') setDone(previous => [...previous, String((payload as { key: string }).key)]);
      if (refresh) onRefresh();
    } catch { setMessage('Could not reach START. Try again.'); onNotice('Could not reach START. Try again.', 'warn'); }
    finally { busyRef.current = false; setBusyKey(''); }
  }
  async function copy(value: string) {
    try { await navigator.clipboard.writeText(value); setMessage('Message copied.'); }
    catch { setMessage('Could not copy. Select the message and copy it manually.'); }
  }
  const attention: { key: string; className: string; body: React.ReactNode; label: string }[] = [];
  data.quiet.forEach(quiet => { const key = `quiet|${quiet.name}|${quiet.weeks}`; if (keep(key)) attention.push({ key, className: 't-yellow', label: 'Mark as done', body: <>
    <b>{quiet.name}</b> has been quiet for {quiet.weeks} weeks{quiet.lead && ` (Lead: ${quiet.lead})`}
    <div className="copybox">{quiet.msg}</div><div className="tdrow"><button className="pillbtn sm" type="button" onClick={() => copy(quiet.msg)}>Copy message</button></div>
  </> }); });
  data.check?.rows.filter(row => row[0] === '❌').forEach(row => { const key = `check|${row[1]}`; if (keep(key)) attention.push({ key, className: 't-red', label: 'Fixed it', body: <>
    <b>Tracker check:</b> {row[1]}{row[2] && <div className="muted sm">{row[2]}</div>}
  </> }); });
  if (data.report && keep(`report|${data.report.label}`)) attention.push({ key: `report|${data.report.label}`, className: 't-green', label: 'Mark as done', body: <>
    <b>{data.report.label} report is ready.</b> <a href={data.report.url} target="_blank" rel="noopener">Open it</a>, add your notes, then File › Download › PDF.
  </> });
  return <div className="react-page">
    {data.roleChipHtml && <div dangerouslySetInnerHTML={{ __html: data.roleChipHtml }} />}
    <div className="ph home"><div className="pagehero"><div className="grow"><div className="herokicker"><span className="sparkpill"><Icon html={data.greetingIconHtml} /></span>{data.greeting}</div>
      <h1>{data.first}</h1><p className="herosub">Spot wins and support schools.</p></div></div></div>
    {data.lastDayCheckIn && <div className="card" role="status" style={{ background: '#FFF6BF', border: '2px solid #E0B800' }}>
      <b>Last day: check-in closes at 11:59 PM.</b> <button className="pillbtn sm" type="button" onClick={onCheckIn}>Check in now</button></div>}
    <div className="kgrid c3">
      {[{ label: 'Leads in', value: data.totals.leadsDone, of: data.totals.leads, tone: 'navy', icon: data.icons.school },
        { label: 'Answered', value: data.totals.answered, of: data.totals.members, tone: 'sky', icon: data.icons.user },
        { label: 'Need help', value: data.totals.help, tone: 'sun', icon: data.icons.hand }].map(tile => <div className={`mk k-${tile.tone}`} key={tile.label}>
        <i><Icon html={tile.icon} /></i><b>{tile.value}{tile.of !== undefined && <> <small>of {tile.of}</small></>}</b><small>{tile.label}</small></div>)}</div>
    {attention.length > 0 && <div className="card" id="attn"><h2>Needs your attention <span className="cnt">{attention.length}</span></h2>
      <ul className="list todo">{attention.map(item => <li key={item.key} className={item.className}>{item.body}
        <div className="tdrow"><label className="tdone"><input type="checkbox" disabled={!!busyKey} onChange={() => action('attention-done', { key: item.key }, item.key, true)} />
          <span className="tbox">✓</span>{item.label}</label></div></li>)}</ul>
      {data.check && <p className="muted sm">Tracker checked {data.check.when}.</p>}</div>}
    <div className="card"><h2>Asked for help</h2>{data.help.length ? <ul className="list">{data.help.map((item, index) => <li key={`${item.name}-${index}`}>
      <span className="bubble"><Icon html={data.icons.hand} /></span><div className="grow"><b>{item.name}</b> <span className="muted">· {item.school}</span>
      <div className="muted sm">{item.when} · {item.what}</div></div></li>)}</ul> : <p className="muted sm">No new help requests.</p>}</div>
    {data.leadBoard.length > 0 && <div className="card"><h2>Campus Leads this week</h2><div className="tablebox"><table className="stack"><thead><tr>
      <th>School</th><th>Check-in</th><th>Reminder sent</th><th>Contacted</th><th>Join checks</th><th>Attendance</th><th>Note</th>
      </tr></thead><tbody>{data.leadBoard.map((lead, index) => <tr key={`${lead.school}-${index}`}>
        <td><span className="sline"><span dangerouslySetInnerHTML={{ __html: lead.badgeHtml }} /><span><b>{lead.school}</b><div className="muted sm">{lead.lead}</div></span></span></td>
        <td data-l="Check-in">{lead.checkedIn ? '✓' : '—'}</td><td data-l="Reminder sent">{lead.reminderSent ? '✓' : '—'}</td>
        <td data-l="Contacted">{lead.contacted}{lead.help > 0 && <span className="muted sm"> · {lead.help} asked for help</span>}</td>
        <td data-l="Join checks">{lead.joinChecks}</td><td data-l="Attendance">{lead.attendance}</td><td data-l="Note">{lead.note ? '✓' : '—'}</td></tr>)}</tbody></table></div></div>}
    <div className="card"><h2>Reward requests{data.rewardPending.length > 0 && ` · ${data.rewardPending.length} pending`}</h2>
      <p className="muted sm">Set reward names, XP costs, details and Active (Y/N) in the Rewards tab of your tracker.</p>
      {data.rewardPending.length ? <ul className="list reward-requests">{data.rewardPending.map(request => <li className="listitem" key={request.id}>
        <div className="grow"><b>{request.name}</b> · {request.cost} XP<div className="muted sm">{request.email} · {request.school} · {request.when}</div></div>
        {(['Approved', 'Declined'] as const).map(decision => <button key={decision} className={`pillbtn ${decision === 'Declined' ? 'light ' : ''}sm`}
          type="button" disabled={!!busyKey} onClick={() => setConfirmation({ title: `${decision} reward request?`,
            detail: decision === 'Approved' ? 'Confirm the reward and arrange delivery with the scholar. The reserved XP will be spent.' : 'The reserved XP will become available again.',
            label: decision, action: 'reward-decide', payload: { id: request.id, decision } })}>{decision === 'Approved' ? 'Approve' : 'Decline'}</button>)}</li>)}</ul>
        : <p className="muted sm">No requests waiting.</p>}</div>
    <WeeklyChart weeks={data.weekly} />
    <div className="card"><h2>Quick actions</h2><div className="qa"><button className="pillbtn" type="button" disabled={!!busyKey}
      onClick={() => setConfirmation({ title: 'Send the reminder now?', detail: 'Every Campus Lead and member who has not answered gets this week’s check-in email.', label: 'Send now', action: 'remind', payload: '' })}>
      Remind who has not answered</button></div>
      <p className="muted sm" style={{ margin: '8px 2px 0' }}>Sent by itself 2 days before the deadline, only to scholars and Campus Leads who have not answered. Use this only if you need to send it now.</p>
      <div className="qa2"><input type="email" aria-label="Password reset email" placeholder="Someone forgot their password? Their email" autoComplete="off"
        value={email} onChange={event => setEmail(event.target.value)} /><button className="pillbtn light" type="button" disabled={!!busyKey}
        onClick={() => { if (!email.trim()) { setMessage('Type their email first.'); return; } action('resetpw', email.trim(), 'resetpw'); }}>Reset</button></div>
      <div className="qamsg" role="status" aria-live="polite">{message}</div></div>
    {data.tracker && <div className="links"><a className="pillbtn light sm" href={data.tracker} target="_blank" rel="noopener">Open Google Sheets ↗</a></div>}
    {confirmation && <div className="overlay" role="dialog" aria-modal="true" aria-label={confirmation.title}><div className="sure"><h2>{confirmation.title}</h2>
      <p className="muted">{confirmation.detail}</p><div className="actions" style={{ justifyContent: 'center' }}>
        <button className="pillbtn light" type="button" onClick={() => setConfirmation(null)}>Cancel</button>
        <button className="pillbtn" type="button" onClick={() => { const choice = confirmation; setConfirmation(null); action(choice.action, choice.payload, choice.action, true); }}>{confirmation.label}</button>
      </div></div></div>}
  </div>;
}

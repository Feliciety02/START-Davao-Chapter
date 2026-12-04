import { EventCards, type CalendarEvent } from './CalendarPage';

export interface HomePageData {
  first: string;
  school: string;
  schoolLineHtml: string;
  greeting: string;
  greetingIconHtml: string;
  roleChipHtml: string;
  note?: { by: string; text: string; logoHtml: string };
  leadNote?: { by: string; text: string; logoHtml: string };
  checkin?: { open: boolean; late: boolean; last: boolean; due: string; lateUntil: string; opens: string };
  done: boolean;
  pending: boolean;
  weekStreak: number;
  lead: string;
  daily?: { state: string; max: number; xp: number; logoHtml: string };
  recap?: { days: number; of: number; xp: number; stars: number; dayStreak: number; level: number;
    progress: number; toNext: number; next: string };
  goal?: { done: number; total: number; checkinDone: boolean; eventDone: boolean; levelTitle: string;
    xp: number; levelTo: number; levelPct: number; ringHtml: string };
  events: CalendarEvent[];
  history: { date: string; mood: string; faceHtml: string }[];
  postcardHtml: string;
  icons: Record<string, string>;
}

function Art({ html }: { html: string }) { return <span dangerouslySetInnerHTML={{ __html: html }} />; }
function Metric({ label, value, tone, iconHtml, text = false }: { label: string; value: string; tone: string; iconHtml: string; text?: boolean }) {
  return <div className={`mk ${tone}${text ? ' ktxt' : ''}`}><i><Art html={iconHtml} /></i><b>{value}</b><small>{label}</small></div>;
}
function WeekStrip({ dueDay, done }: { dueDay: string; done: boolean }) {
  const names = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'];
  const now = new Date(), monday = new Date(now);
  monday.setDate(now.getDate() - ((now.getDay() + 6) % 7));
  const due = names.indexOf(dueDay.slice(0, 3));
  return <div className="week">{names.map((name, index) => {
    const date = new Date(monday); date.setDate(monday.getDate() + index);
    const css = `${date.toDateString() === now.toDateString() ? ' today' : ''}${index === due ? done ? ' done' : ' due' : ''}`;
    return <div key={name} className={`wd${css}`}>{name}<i>{index === due && done ? '✓' : date.getDate()}</i></div>;
  })}</div>;
}
function Hero({ data, onCheckIn, onSendPending }: { data: HomePageData; onCheckIn: () => void; onSendPending: () => void }) {
  const checkin = data.checkin;
  let style = '', title = '', subtitle = '', action = '', onAction = onCheckIn;
  if (data.pending && !data.done) {
    title = 'Saved on this phone'; subtitle = 'Your check-in will be sent when you are back online.';
    action = 'Send now'; onAction = onSendPending;
  } else if (checkin?.open && checkin.late) {
    style = 'late'; title = 'You missed last week'; subtitle = `Answer it by ${checkin.lateUntil}. It will be marked late.`; action = 'Answer now →';
  } else if (checkin?.open && !data.done) {
    title = checkin.last ? 'Last day to check in' : 'Time for your check-in';
    subtitle = checkin.last ? 'It closes tonight at 11:59 PM. About a minute.' : `About a minute. Due ${checkin.due}.`;
    action = 'Start check-in';
  } else if (data.done) { style = 'done'; title = "You're all set"; subtitle = 'Thanks for checking in this week.'; }
  else if (checkin) { style = 'done'; title = 'Check-in is closed'; subtitle = `The next one opens on ${checkin.opens}.`; }
  if (!title) return null;
  return <div className={`heroc ${style}`}><span className="sp sp1"><Art html={data.icons.spark} /></span>
    {!style && <span className="badge">✦ This week</span>}{style === 'late' && <span className="badge">✦ Late check-in</span>}
    <span className="peek" aria-hidden="true"><span className="ge"><i /></span><span className="ge"><i /></span></span>
    <h3>{title}</h3><p>{subtitle}</p>{action && <button className="pillbtn" type="button" onClick={onAction}>{action} <Art html={data.icons.arrow} /></button>}
    <Art html={data.postcardHtml} />
  </div>;
}

export function HomePage({ data, onCheckIn, onSendPending, onDaily, onNavigate }: {
  data: HomePageData;
  onCheckIn: () => void;
  onSendPending: () => void;
  onDaily: () => void;
  onNavigate: (id: string) => void;
}) {
  const daily = data.daily, recap = data.recap, goal = data.goal;
  return <div className="react-page">
    {data.roleChipHtml && <div dangerouslySetInnerHTML={{ __html: data.roleChipHtml }} />}
    <div className="ph home"><div className="pagehero"><div className="grow">
      <div className="herokicker"><span className="sparkpill"><Art html={data.greetingIconHtml} /></span>{data.greeting}</div>
      <h1>{data.first}</h1><p className="psch"><Art html={data.schoolLineHtml} /></p>
    </div></div></div>
    {data.note && <div className="notecard"><Art html={data.note.logoHtml} /><div className="say big"><b>{data.note.by}</b>{data.note.text}</div></div>}
    {data.leadNote && <div className="notecard leadnote"><Art html={data.leadNote.logoHtml} /><div className="say big"><b>{data.leadNote.by} · your Campus Lead</b>{data.leadNote.text}</div></div>}
    <WeekStrip dueDay={data.checkin?.due || ''} done={data.done} />
    <Hero data={data} onCheckIn={onCheckIn} onSendPending={onSendPending} />
    {daily && <div className="dailycard"><Art html={daily.logoHtml} /><div className="grow">{daily.state === 'today' ? <><b>Today's brain break</b><span>One quick challenge · up to +{daily.max} XP</span></>
      : daily.state === 'done' ? <><b>Brain break done · +{daily.xp} XP</b><span>A new one opens tomorrow.</span></>
        : <><b>Today's brain break is used</b><span>A new one opens tomorrow.</span></>}</div>
      {daily.state === 'today' ? <button className="pillbtn sm" type="button" onClick={onDaily}>Play</button>
        : <button className="pillbtn light sm" type="button" onClick={() => onNavigate('journey')}>Map</button>}</div>}
    {recap && <div className="recap"><div className="rhead"><b>This week</b><span>{recap.days} of {recap.of} days played
      {recap.dayStreak > 1 && <> · <Art html={data.icons.flame} /> {recap.dayStreak}-day streak</>}</span></div>
      <div className="kgrid c3"><Metric label="XP" value={`+${recap.xp}`} tone="k-blue" iconHtml={data.icons.bolt} />
        <Metric label="Stars" value={String(recap.stars)} tone="k-sun" iconHtml={data.icons.star} />
        <Metric label="Level" value={String(recap.level)} tone="k-navy" iconHtml={data.icons.shield} /></div>
      <div className="rbar"><i style={{ width: `${recap.progress}%` }} /></div><small>{recap.toNext ? `${recap.toNext} XP to ${recap.next}` : 'Top level reached!'}</small>
    </div>}
    {goal && <div className="card goal"><div className="goalring"><Art html={goal.ringHtml} /></div><div className="grow"><h2>This week's goal</h2>
      <div className={`gl${goal.checkinDone ? ' ok' : ''}`}><Art html={goal.checkinDone ? data.icons.check : data.icons.pen} /> Weekly check-in</div>
      {goal.total > 1 && <div className={`gl${goal.eventDone ? ' ok' : ''}`}><Art html={data.icons.events} /> Join this week's event{goal.total > 2 ? `s (${goal.total - 1})` : ''}</div>}
      <div className="xpbar"><div className="xpl"><b>{goal.levelTitle}</b><span>{goal.levelTo ? `${goal.xp} / ${goal.levelTo} XP` : `${goal.xp} XP · top level`}</span></div>
        <i><s style={{ width: `${Math.max(0, Math.min(100, goal.levelPct))}%` }} /></i></div>
    </div></div>}
    <div className={`kgrid c${data.lead ? 2 : 1}`}><Metric label="Week streak" value={String(data.weekStreak)} tone="k-navy" iconHtml={data.icons.flame} />
      {data.lead && <Metric label="Campus Lead" value={data.lead} tone="k-sun" iconHtml={data.icons.user} text />}</div>
    {!!data.events.length && <><div className="sech">Coming up <a href="#" onClick={event => { event.preventDefault(); onNavigate('events'); }}>See all</a></div>
      <EventCards events={data.events.slice(0, 4)} addIconHtml={data.icons.calplus} calendarIconHtml={data.icons.events} column={false} /></>}
    {!!data.history.length && <><div className="sech">Your last check-ins</div><div className="facetl">{data.history.slice(0, 6).reverse().map((item, index) =>
      <div className="ftl" key={`${item.date}-${index}`}><span className="fc"><Art html={item.faceHtml} /></span><b>{item.mood || '—'}</b>
        <small>{item.date.replace(/^\w{3},\s*/, '')}</small></div>)}</div></>}
  </div>;
}

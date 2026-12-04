import { useEffect, useRef, useState } from 'react';
import { invoke } from './api';

export interface JourneyDay {
  key: string; label: string; date: string; kind: string; gameName: string; state: string;
  today: boolean; caught: boolean; stars: number; xp: number; max: number;
  iconHtml: string; logoHtml: string;
}
export interface JourneyData {
  token: string; asEmail: string; roleChipHtml: string; lastDayCheckIn: boolean;
  game?: { xp: number; streak: number; dayStreak: number; days: JourneyDay[];
    level: { n: number; title: string; from: number; to: number; next: string };
    saver: { available: boolean; used: boolean }; allCards: number; nCards: number };
  icons: { flame: string; shield: string; star: string }; emptyLogoHtml: string;
}
type Postcard = { index: number; name: string; got: boolean };
function Icon({ html }: { html: string }) { return <span dangerouslySetInnerHTML={{ __html: html }} />; }
function PostcardTile({ card, token, asEmail, onLocked }: { card: Postcard; token: string; asEmail: string; onLocked: () => void }) {
  const [src, setSrc] = useState('');
  const host = useRef<HTMLDivElement>(null);
  useEffect(() => {
    if (!card.got) return;
    let active = true;
    const load = () => { void invoke('webPostcardImage', token, card.index, asEmail).then(result => {
      if (active && result.ok && typeof result.src === 'string') setSrc(result.src);
    }).catch(() => {}); };
    if ('IntersectionObserver' in window && host.current) {
      const observer = new IntersectionObserver(entries => { if (entries.some(entry => entry.isIntersecting)) { observer.disconnect(); load(); } }, { rootMargin: '300px' });
      observer.observe(host.current);
      return () => { active = false; observer.disconnect(); };
    }
    load(); return () => { active = false; };
  }, [card.got, card.index, token, asEmail]);
  return <div ref={host} className={`pc ${card.got ? 'got' : 'locked'}`}>{card.got
    ? <>{src ? <img src={src} loading="lazy" alt="" /> : <div className="lockbg" />}<span className="pc-name">{card.name}</span></>
    : <div className="lockbg"><button className="pc-unlock" type="button" onClick={onLocked}>Check in to unlock</button></div>}</div>;
}

export function JourneyPage({ data, onCheckIn, onDaily, onRewards, onPoints, onHome }: {
  data: JourneyData; onCheckIn: () => void; onDaily: (day?: string) => void; onRewards: () => void;
  onPoints: () => void; onHome: () => void;
}) {
  const [selected, setSelected] = useState<JourneyDay | null>(null);
  const [confirmCatchup, setConfirmCatchup] = useState(false);
  const [postcards, setPostcards] = useState<Postcard[] | null>(null);
  const game = data.game;
  useEffect(() => {
    if (!game?.allCards) return;
    let active = true;
    void invoke('webPostcards', data.token, data.asEmail).then(result => {
      if (active && result.ok && Array.isArray(result.cards)) setPostcards(result.cards as Postcard[]);
    }).catch(() => {});
    return () => { active = false; };
  }, [game?.allCards, data.token, data.asEmail]);
  const days = game?.days.slice().reverse() || [];
  const positions = days.map((_, index) => {
    const step = Math.floor(index / 2), gx = 6 * (step + index % 2), gy = 6 * step;
    return { x: 90 + (gx - gy) * 25, y: 66 + (gx + gy) * 12.5 };
  });
  const height = (positions.at(-1)?.y || 66) + 115;
  const road = positions.map((p, index) => `${index ? 'L' : 'M'}${p.x} ${p.y}`).join(' ');
  const diamond = (x: number, y: number, width: number, depth: number) => `${x},${y - depth / 2} ${x + width / 2},${y} ${x},${y + depth / 2} ${x - width / 2},${y}`;
  const colors: Record<string, [string, string]> = { done: ['#FFDD00', '#C9A300'], today: ['#0099FF', '#005FA3'],
    catchup: ['#FFF6CC', '#E0BE2C'], missed: ['#EEF2F7', '#BCC7D5'], locked: ['#FFFFFF', '#C2D5EC'] };
  const played = game?.days.filter(day => day.state === 'done').length || 0;
  const openDays = game?.days.filter(day => day.state !== 'locked').length || 0;
  const catchups = game?.days.filter(day => day.state === 'catchup').length || 0;
  const nextDay = game?.days.find(day => day.state === 'today') || game?.days.filter(day => day.state === 'catchup').at(-1);
  const level = game?.level;
  const span = level?.to ? level.to - level.from : 0;
  const inLevel = game && level ? Math.max(0, Math.min(span, game.xp - level.from)) : 0;
  const progress = span ? Math.min(100, Math.round(100 * inLevel / span)) : 100;
  function play(day: JourneyDay) {
    if (day.kind === 'checkin') { setSelected(null); onCheckIn(); return; }
    if (day.state === 'catchup') { setSelected(day); setConfirmCatchup(true); return; }
    setSelected(null); onDaily(day.key);
  }
  return <div className="react-page">
    {data.roleChipHtml && <div dangerouslySetInnerHTML={{ __html: data.roleChipHtml }} />}
    <div className="ph"><div className="pagehero"><div className="grow"><h1>{game ? 'Your journey' : 'Journey'}</h1></div></div></div>
    {data.lastDayCheckIn && <div className="card" role="status" style={{ background: '#FFF6BF', border: '2px solid #E0B800' }}>
      <b>Last day: check-in closes at 11:59 PM.</b> <button className="pillbtn sm" type="button" onClick={onCheckIn}>Check in now</button></div>}
    {!game || !level ? <div className="card"><Icon html={data.emptyLogoHtml} /><p className="muted">Your journey starts with your first check-in.</p></div> : <>
      {nextDay && <div className="journey-next"><div><strong>{nextDay.state === 'catchup' ? 'Catch-up brain break' : nextDay.kind === 'checkin' ? 'Your weekly check-in' : 'Today’s brain break'}</strong>
        <span>{nextDay.state === 'catchup' ? 'A missed brain break is ready to play.' : nextDay.kind === 'checkin' ? 'Keep your school and streak moving.' : 'Play today and earn XP.'}</span></div>
        <button className="pillbtn" type="button" onClick={() => play(nextDay)}>{nextDay.kind === 'checkin' ? 'Check in' : 'Play now'} →</button></div>}
      <div className="quest"><div className="qlv"><div className="qhex"><span>{level.n}</span></div><small>LEVEL</small></div>
        <div className="qmid"><b>{level.title}</b><div className="qbar"><i style={{ width: `${progress}%` }} /></div>
          <span>{level.to ? `${inLevel} / ${span} XP to ${level.next}` : 'Top level reached!'}</span></div>
        <div className="qfire"><Icon html={data.icons.flame} /><b>{game.streak}</b><small>week streak</small></div>
        {(game.saver.available || game.saver.used) && <div className={`qsaver${game.saver.used ? ' used' : ''}`}><Icon html={data.icons.shield} />
          {game.saver.used ? 'Streak saver used this term' : 'Streak saver ready: miss one week, keep your streak'}</div>}</div>
      <div className="rewards"><span className="rbal" aria-label={`${game.xp} XP earned`}><Icon html={data.icons.star} /><b>{game.xp}</b> XP</span>
        <button className="pillbtn sm" type="button" onClick={onRewards}>{game.xp > 0 ? 'Redeem' : 'Browse rewards'}</button>
        <button className="bblink" type="button" onClick={onPoints}>How points work</button></div>
      {catchups > 0 && <details className="catchnote"><summary><b>{catchups} brain break{catchups === 1 ? '' : 's'} to catch up</b><span>How catch-up works</span></summary>
        <p>Tap a dashed yellow day to play for up to 4 XP. Catch-up games do not count for your day streak. Missed check-in days stay closed.</p></details>}
      <div className="unit"><div><small>{game.dayStreak ? `${game.dayStreak}-DAY STREAK` : 'LAST TWO WEEKS'}</small><b>{played} day{played === 1 ? '' : 's'} played</b></div>
        <div className="ubar"><i style={{ width: `${Math.round(100 * played / Math.max(1, openDays))}%` }} /></div></div>
      <div className="board"><div className="dmap" style={{ width: 330, height }}><svg width="330" height={height} viewBox={`0 0 330 ${height}`} aria-hidden="true">
        <path d={road} fill="none" stroke="#D2E3F5" strokeWidth="18" /><path d={road} fill="none" stroke="#fff" strokeWidth="4" strokeDasharray="8 10" />
        {days.map((day, index) => { const p = positions[index]; const color = day.kind === 'checkin' && ['done', 'today'].includes(day.state)
          ? ['#23365C', '#0B1526'] : colors[day.state] || colors.locked;
          const w = day.kind === 'checkin' ? 120 : 100, h = day.kind === 'checkin' ? 60 : 50;
          return <g key={day.key}><polygon points={diamond(p.x, p.y + 15, w, h)} fill={color[1]} />
            <polygon points={diamond(p.x, p.y, w, h)} fill={color[0]} stroke={color[1]} strokeWidth="2" />
            {day.kind === 'checkin' && <path d={`M${p.x + 40} ${p.y + 4}v-39l20 7-20 7`} fill="#FFDD00" stroke="#12203A" strokeWidth="2" />}</g>;
        })}</svg>
        {days.map((day, index) => <div key={day.key} className={`dt s-${day.state} k-${day.kind}${day.caught ? ' caught' : ''}${day.today ? ' istoday' : ''}`}
          style={{ left: positions[index].x, top: positions[index].y }}>
          <span className={`dpin${day.state === 'locked' ? ' lock' : day.state === 'missed' ? ' grey' : day.state === 'catchup' ? ' catch' : day.today ? ' now' : ''}`}>
            {day.state === 'locked' ? '🔒' : <><b>{day.today ? 'Today' : `${day.label} ${day.date.replace(/^\w+\s/, '')}`}</b>
              {day.state === 'done' ? <span>{day.caught ? 'Caught up' : `${day.stars} ★`}</span>
                : day.state === 'today' ? <span className="pgo">{day.kind === 'checkin' ? 'Check in' : 'Play'}</span>
                  : day.state === 'catchup' ? <span className="pgo">Catch up</span> : day.state === 'missed' ? <span>Missed</span> : null}</>}</span>
          {day.today && <span className="dme" dangerouslySetInnerHTML={{ __html: day.logoHtml }} />}
          <button className="dhit" type="button" aria-label={`${day.today ? 'Today, ' : ''}${day.label} ${day.date}: ${day.gameName}. ${day.state}`}
            onClick={() => setSelected(day)} /></div>)}</div></div>
      {game.allCards > 0 && <><div className="sech">Davao postcards <a>{game.nCards} / {game.allCards}</a></div>
        <div className="pcgrid">{postcards ? postcards.map(card => <PostcardTile key={card.index} card={card} token={data.token} asEmail={data.asEmail} onLocked={onHome} />)
          : <div className="muted">Loading postcards…</div>}</div></>}
    </>}
    {selected && <div className="overlay" role="dialog" aria-modal="true" aria-label={`${selected.gameName} day details`}
      onClick={event => { if (event.target === event.currentTarget) setSelected(null); }}><div className={`sure dayinfo st-${selected.state}`}>
        <div className="diicon"><Icon html={selected.iconHtml} /></div><h2>{selected.gameName}</h2>
        <p className="dimeta">{selected.kind === 'checkin' ? '50 XP · +10 per event' : selected.gameName}</p>
        {selected.state === 'done' ? <p className="diline">+{selected.xp} XP{selected.caught && ' · caught up'}</p>
          : ['today', 'catchup'].includes(selected.state) ? <p className="diline">{selected.state === 'catchup' ? 'Catch up for up to' : 'Up to'} {selected.max} XP</p>
            : <p className="diline muted">{selected.state === 'missed' ? 'Missed' : 'Not open yet'}</p>}
        <div className="actions" style={{ justifyContent: 'center' }}>{['today', 'catchup'].includes(selected.state)
          ? <button className="pillbtn" type="button" onClick={() => play(selected)}>{selected.kind === 'checkin' ? 'Check in' : selected.state === 'catchup' ? 'Catch up' : 'Play'}</button>
          : <button className="pillbtn light" type="button" onClick={() => setSelected(null)}>Close</button>}</div></div></div>}
    {confirmCatchup && selected && <div className="overlay" role="dialog" aria-modal="true" aria-label="Catch up on this day?"
      onClick={event => { if (event.target === event.currentTarget) setConfirmCatchup(false); }}><div className="sure">
        <h2>Catch up on {selected.label}?</h2><p className="muted">A catch-up is worth up to {selected.max} XP and does not count for your day streak. Opening it starts it: you cannot come back to it.</p>
        <div className="actions" style={{ justifyContent: 'center' }}><button className="pillbtn light" type="button" onClick={() => setConfirmCatchup(false)}>Cancel</button>
          <button className="pillbtn" type="button" onClick={() => { const key = selected.key; setConfirmCatchup(false); setSelected(null); onDaily(key); }}>Play</button></div></div></div>}
  </div>;
}

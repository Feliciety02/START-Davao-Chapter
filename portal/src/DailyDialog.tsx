import { useEffect, useRef, useState } from 'react';
import { invoke, type ServerResult } from './api';
import { useModalFocus } from './useModalFocus';

type Kind = 'scramble' | 'odd' | 'pattern' | 'memory';
type Prompt = { title: string; choices: string[] };
type Card = { cid: number; icon: string };
interface Game {
  id: string; kind: Kind; xp: number; secs: number; remainingMs: number; catchup?: boolean;
  letters?: string[]; clue?: string; length?: number; rounds?: (Prompt | null)[];
  each?: number; perfect?: number; cards?: Card[]; pairs?: number; preview?: number;
}
interface Feedback extends ServerResult {
  correct?: boolean; correctTotal?: number; timeUp?: boolean; answer?: string;
  correctIndex?: number; why?: string; last?: boolean; score?: number;
  match?: boolean; found?: number; moves?: number; done?: boolean;
}
export interface DailyOptions {
  token: string; day?: string; dayLabel: string; practiceAs?: string;
  logoHtml: string; memoryIcons: Record<string, string>;
}
type Operation = 'start' | 'pick' | 'next' | 'match' | 'finish';
const names: Record<Operation, 'webDailyStart' | 'webDailyPick' | 'webDailyNext' | 'webDailyMatch' | 'webDailyFinish'> = {
  start: 'webDailyStart', pick: 'webDailyPick', next: 'webDailyNext', match: 'webDailyMatch', finish: 'webDailyFinish'
};
const titles: Record<Kind, string> = { scramble: 'Word scramble', odd: 'Odd one out', pattern: 'Number pattern', memory: 'Memory pairs' };
const delay = (ms: number) => new Promise(resolve => setTimeout(resolve, ms));
function shuffle<T>(items: T[]): T[] {
  const copy = items.slice();
  for (let i = copy.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); [copy[i], copy[j]] = [copy[j], copy[i]]; }
  return copy;
}

export function DailyDialog({ options, onClose, onNotice, onCheckin, onSaved, onSignedOut }: {
  options: DailyOptions; onClose: (refresh?: boolean) => void; onNotice: (text: string, tone?: 'warn' | 'ok') => void;
  onCheckin: () => void; onSaved: (member?: Record<string, unknown>) => void; onSignedOut: () => void;
}) {
  const [game, setGame] = useState<Game | null>(null);
  const [day, setDay] = useState('');
  const [phase, setPhase] = useState<'loading' | 'preview' | 'play' | 'feedback' | 'result'>('loading');
  const [round, setRound] = useState(0);
  const [prompt, setPrompt] = useState<Prompt | null>(null);
  const [deadline, setDeadline] = useState(0);
  const [slots, setSlots] = useState<number[]>([]);
  const [tiles, setTiles] = useState<number[]>([]);
  const [feedback, setFeedback] = useState<Feedback | null>(null);
  const [selected, setSelected] = useState<number | null>(null);
  const [cards, setCards] = useState<Card[]>([]);
  const [openCards, setOpenCards] = useState<number[]>([]);
  const [matched, setMatched] = useState<number[]>([]);
  const [moves, setMoves] = useState(0);
  const [found, setFound] = useState(0);
  const [pending, setPending] = useState(false);
  const [saving, setSaving] = useState(false);
  const [saved, setSaved] = useState(false);
  const [score, setScore] = useState(0);
  const [error, setError] = useState('');
  const [confirmLeave, setConfirmLeave] = useState(false);
  const [timeLeft, setTimeLeft] = useState(0);
  const dialogRef = useRef<HTMLDivElement>(null);
  useModalFocus(dialogRef, () => { if (confirmLeave) setConfirmLeave(false); else leave(); });
  const lock = useRef(false);
  const finishLock = useRef(false);
  const skipRequested = useRef(false);
  const matchRequest = useRef<{ day: string; id: string; a: number; b: number; nonce: string } | null>(null);
  const live = useRef(true);

  async function request(op: Operation, payload: Record<string, unknown> = {}): Promise<ServerResult> {
    if (options.practiceAs) return invoke('webDailyTest', options.token, op, { as: options.practiceAs, ...(op === 'start' && options.day ? { day: options.day } : {}), ...payload });
    if (op === 'start') return invoke('webDailyStart', options.token, options.day ? { day: options.day } : undefined);
    return invoke(names[op], options.token, payload);
  }

  useEffect(() => {
    live.current = true;
    const before = document.body.style.overflow;
    document.body.style.overflow = 'hidden';
    void request('start').then(response => {
      if (!live.current) return;
      if (response.signedOut) { onSignedOut(); return; }
      if (response.checkin) { onCheckin(); return; }
      if (!response.ok || response.over || !response.game) {
        onNotice(response.msg || 'Could not open today’s brain break. Try again.', response.ok ? undefined : 'warn'); onClose(!!response.over); return;
      }
      const opened = response.game as unknown as Game;
      setGame(opened); setDay(String(response.day || options.day || ''));
      setDeadline(Date.now() + Number(opened.remainingMs || opened.secs * 1000));
      if (opened.kind === 'memory') { setCards(opened.cards || []); setPhase('preview'); }
      else if (opened.kind === 'scramble') { setTiles((opened.letters || []).map((_, index) => index)); setPhase('play'); }
      else { setPrompt(opened.rounds?.[0] || null); setPhase('play'); }
    }).catch(() => { if (live.current) { onNotice('Could not reach START. Try again.', 'warn'); onClose(); } });
    return () => { live.current = false; document.body.style.overflow = before; };
    // A daily session is opened once. Its server row must never be restarted by a render.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  useEffect(() => {
    if (phase !== 'preview' || !game) return;
    const timer = setTimeout(() => { setCards(current => shuffle(current)); setOpenCards([]); setPhase('play'); }, Math.max(1000, Number(game.preview || 5) * 1000));
    return () => clearTimeout(timer);
  }, [phase, game]);

  useEffect(() => { if (game && !dialogRef.current?.contains(document.activeElement)) dialogRef.current?.querySelector<HTMLElement>('#ckx')?.focus(); }, [game]);

  useEffect(() => {
    if (phase !== 'play' || !game) return;
    const tick = () => setTimeLeft(Math.max(0, deadline - Date.now()));
    tick();
    const interval = setInterval(tick, 250);
    const timer = setTimeout(() => {
      if (game.kind === 'memory') { if (!lock.current) { setPhase('result'); void finish(false); } }
      else void pick('');
    }, Math.max(0, deadline - Date.now()));
    return () => { clearInterval(interval); clearTimeout(timer); };
    // The finish and pick guards prevent duplicate server requests at the deadline.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [phase, game, deadline, round]);

  async function finish(skip: boolean) {
    if (!game || finishLock.current || saved) return;
    if (skip) skipRequested.current = true;
    finishLock.current = true; setSaving(true); setError('');
    const payload = { day, id: game.id, ...(skipRequested.current ? { skip: true } : {}) };
    try {
      let response: ServerResult | null = null;
      for (let attempt = 0; attempt < 4; attempt++) {
        try { response = await request('finish', payload); break; }
        catch { if (attempt < 3) await delay(700 * (attempt + 1)); }
      }
      if (!live.current) return;
      if (!response) { setError('No signal. Your game result is waiting on this phone. Tap Try again.'); return; }
      if (response.signedOut) { onSignedOut(); return; }
      if (!response.ok) { setError(response.msg || 'Not saved yet. Tap Try again.'); return; }
      setScore(Number(response.xp ?? score)); setSaved(true);
      onSaved(response.member as Record<string, unknown> | undefined);
      if (skipRequested.current) onClose();
    } finally { finishLock.current = false; if (live.current) setSaving(false); }
  }

  async function pick(value: string | number) {
    if (!game || phase !== 'play' || lock.current) return;
    lock.current = true; setPending(true); setError('');
    try {
      const response = await request('pick', { day, id: game.id, round, pick: value }) as Feedback;
      if (!live.current) return;
      if (response.signedOut) { onSignedOut(); return; }
      if (!response.ok) { setError(response.msg || 'Could not check that answer. Tap Try again.'); return; }
      setFeedback(response); setScore(Number(response.score || 0));
      setPhase(game.kind === 'scramble' ? 'result' : 'feedback');
      if (game.kind === 'scramble' || response.last) void finish(false);
    } catch { if (live.current) setError('Could not reach START. Tap Try again.'); }
    finally { lock.current = false; if (live.current) setPending(false); }
  }

  async function nextRound() {
    if (!game || pending || lock.current) return;
    if (feedback?.last) { setPhase('result'); return; }
    lock.current = true; setPending(true); setError('');
    try {
      const response = await request('next', { day, id: game.id, round });
      if (!live.current) return;
      if (response.signedOut) { onSignedOut(); return; }
      if (!response.ok || !response.prompt) { setError(response.msg || 'Could not open the next round. Try again.'); return; }
      setRound(Number(response.round)); setPrompt(response.prompt as Prompt); setFeedback(null); setSelected(null);
      setDeadline(Date.now() + Number(response.remainingMs || game.secs * 1000)); setPhase('play');
    } catch { if (live.current) setError('Could not reach START. Try again.'); }
    finally { lock.current = false; if (live.current) setPending(false); }
  }

  function tile(index: number) {
    if (!game || pending || slots.includes(index)) return;
    const next = [...slots, index]; setSlots(next);
    if (next.length >= (game.length || 0)) void pick(next.map(item => game.letters?.[item] || '').join(''));
  }

  async function turnCard(cid: number) {
    if (!game || phase !== 'play' || pending || lock.current || openCards.length >= 2 || matched.includes(cid) || openCards.includes(cid)) return;
    if (!openCards.length) { setOpenCards([cid]); return; }
    const pair = [openCards[0], cid]; setOpenCards(pair);
    const nonce = typeof crypto.randomUUID === 'function' ? crypto.randomUUID() : `${Date.now()}_${Math.random().toString(36).slice(2)}`;
    const payload = { day, id: game.id, a: pair[0], b: pair[1], nonce };
    matchRequest.current = payload;
    await confirmMatch(payload);
  }

  async function confirmMatch(payload: { day: string; id: string; a: number; b: number; nonce: string }) {
    if (lock.current) return;
    const pair = [payload.a, payload.b];
    lock.current = true; setPending(true); setError('');
    try {
      let response: Feedback | null = null;
      for (let attempt = 0; attempt < 4; attempt++) {
        try { response = await request('match', payload) as Feedback; break; }
        catch { if (attempt < 3) await delay(700 * (attempt + 1)); }
      }
      if (!live.current) return;
      if (!response) { setError('No signal. This pair is waiting on this phone. Tap Check pair again.'); return; }
      if (response.signedOut) { onSignedOut(); return; }
      if (!response.ok) { setError(response.msg || 'Could not confirm the pair. Try again.'); matchRequest.current = null; setOpenCards([]); return; }
      matchRequest.current = null;
      setMoves(Number(response.moves || 0)); setFound(Number(response.found || 0));
      if (response.match) setMatched(current => [...current, ...pair]);
      if (response.done || response.timeUp) {
        setScore(Number(response.score || 0)); setPhase('result'); void finish(false);
      } else if (response.match) setOpenCards([]);
      else setTimeout(() => { if (live.current) setOpenCards([]); }, 700);
      if (!response.done && !response.timeUp && Date.now() >= deadline) { setPhase('result'); void finish(false); }
    }
    finally { lock.current = false; if (live.current) setPending(false); }
  }

  function leave() {
    if (!game || pending || saving) return;
    if (saved) { onClose(); return; }
    if (done) { void finish(false); return; }
    setConfirmLeave(true);
  }
  function confirmSkip() {
    setConfirmLeave(false); setPhase('result'); setScore(0); void finish(true);
  }
  const done = phase === 'result';
  const total = game?.kind === 'scramble' ? 1 : game?.kind === 'memory' ? Number(game.pairs || 0) : game?.rounds?.length || 0;
  useEffect(() => { if (confirmLeave) dialogRef.current?.querySelector<HTMLElement>('[role="alertdialog"] button')?.focus(); }, [confirmLeave]);
  return <div ref={dialogRef} className="lesson" id="lesson" role="dialog" aria-modal="true" aria-label="Daily brain break">
    <div className="lcard"><div className="lt"><button className="x" id="ckx" type="button" title="Leave" aria-label="Leave" disabled={!game || pending || saving} onClick={leave}>×</button>
      <div className="prog"><i style={{ width: done ? '100%' : '0%' }}><span className="ride" dangerouslySetInnerHTML={{ __html: options.logoHtml }} /></i></div></div>
      <div id="ckh"><div className="kicker">{game?.catchup ? 'Catch-up · ' : 'Today’s brain break · '}{options.dayLabel}</div>
        <h2>{game ? titles[game.kind] : 'Opening brain break…'}</h2></div>
      <div className="lq" id="ckq">{!game ? <p className="muted">Opening your game…</p> : <div className={`bb mg-${game.kind}`}>
        <div className="bbtop"><span className="bbstar s-idle" dangerouslySetInnerHTML={{ __html: options.logoHtml }} />
          <div className="bbsay">{done ? saved ? `Saved! +${score} XP` : saving ? 'Saving your result…' : 'Game finished.'
            : phase === 'preview' ? 'Meet the pairs. They will flip and shuffle!'
              : phase === 'feedback' ? feedback?.correct ? 'Yes! Keep going.' : feedback?.timeUp ? 'Time’s up!' : 'Not quite. Keep going.'
                : game.kind === 'memory' ? `Find all ${game.pairs} pairs. Beat the clock!` : game.kind === 'scramble' ? 'One try only. Beat the clock!'
                  : `Round ${round + 1} of ${total}. Quick, one tap!`}</div></div>
        <div className="bbmeta"><span>{game.kind === 'memory' ? `Moves ${moves} · Pairs ${found}/${game.pairs}`
          : game.kind === 'scramble' ? 'One try' : `Round ${round + 1} of ${total}`}</span><span>{done ? `+${score} XP` : `up to +${game.xp} XP`}</span></div>
        {phase === 'play' && <div className="bbtime" role="timer" aria-label="Time remaining"><i style={{ animation: 'none', transform: 'none', width: `${Math.max(0, Math.min(100, 100 * timeLeft / Math.max(1, game.secs * 1000)))}%` }} /></div>}
        {game.kind === 'scramble' && <><p className="bbhint">{game.clue}</p><div className="mgslots">{Array.from({ length: game.length || 0 }, (_, index) =>
          <button key={index} className={`mgslot${slots[index] != null ? ' full' : ''}`} type="button" disabled={done || pending || slots[index] == null}
            onClick={() => setSlots(current => current.filter((_, slot) => slot !== index))}>{done && !feedback?.correct && feedback?.answer ? feedback.answer[index] : slots[index] != null ? game.letters?.[slots[index]] : ''}</button>)}</div>
          {!done && <><div className="mgtiles">{tiles.map(index => <button key={index} className={`mgtile${slots.includes(index) ? ' used' : ''}`} type="button"
            disabled={slots.includes(index) || pending || !!error} onClick={() => tile(index)}>{game.letters?.[index]}</button>)}</div>
            <button className="bblink" type="button" onClick={() => setTiles(current => shuffle(current))}>Shuffle letters</button></>}
          {done && feedback && <div className={`bbfeed ${feedback.correct ? 'ok' : 'no'}`}><b>{feedback.correct ? 'Solved!' : feedback.timeUp ? 'Time’s up' : 'Not quite'}</b>
            {!feedback.correct && feedback.answer && <span>The word was {feedback.answer}.</span>}</div>}</>}
        {(game.kind === 'odd' || game.kind === 'pattern') && <>{done ? <div className="mgdone"><b>{feedback?.correctTotal || 0} of {total} right</b></div>
          : <><p className="bbq">{prompt?.title}</p><div className="mgodds">{(prompt?.choices || []).map((choice, index) =>
            <button key={`${round}-${index}`} className={`mgodd${feedback ? index === feedback.correctIndex ? ' ok' : index === selected ? ' no' : ' dim' : ''}`}
              type="button" disabled={phase !== 'play' || pending || !!error} onClick={() => { setSelected(index); void pick(index); }}>{choice}</button>)}</div>
            {phase === 'feedback' && <div className={`bbfeed ${feedback?.correct ? 'ok' : 'no'}`}><b>{feedback?.correct ? 'Correct!' : feedback?.timeUp ? 'Time’s up' : 'Not quite'}</b>
              {feedback?.why && <span>{feedback.why}</span>}
              <button className="pillbtn mgnext" type="button" disabled={pending} onClick={() => void nextRound()}>{feedback?.last ? 'See my score' : 'Next round'}</button></div>}</>}</>}
        {game.kind === 'memory' && <><div className="mgrid" id="mgrid">{cards.map(card => {
          const up = phase === 'preview' || openCards.includes(card.cid) || matched.includes(card.cid) || done;
          return <button key={card.cid} data-mc={card.cid} className={`mcard${up ? ' up' : ''}${matched.includes(card.cid) ? ' found' : ''}`} type="button"
            disabled={phase !== 'play' || pending || done || matched.includes(card.cid)} aria-label={up ? card.icon : 'Hidden card'}
            onClick={() => void turnCard(card.cid)}><span className="in"><span className="fc back">★</span>
              <span className="fc front" dangerouslySetInnerHTML={{ __html: options.memoryIcons[card.icon] || card.icon }} /></span></button>;
        })}</div>{done && <div className="mgdone"><b>{found} of {game.pairs} pairs · {moves} moves</b></div>}</>}
      </div>}</div>
      <div className="lf solo"><div className="msg" id="ckmsg" role="status">{error}</div>
        {error && done ? <button className="pillbtn" id="ckgo" type="button" onClick={() => void finish(skipRequested.current)}>Try again</button>
          : error && game?.kind === 'memory' && matchRequest.current ? <button className="pillbtn" id="ckgo" type="button"
            disabled={pending} onClick={() => { if (matchRequest.current) void confirmMatch(matchRequest.current); }}>Check pair again</button>
          : error && phase === 'play' && (game?.kind === 'scramble' || game?.kind === 'odd' || game?.kind === 'pattern') ?
            <button className="pillbtn" id="ckgo" type="button" onClick={() => { setError(''); void pick(game?.kind === 'scramble' ? slots.map(index => game.letters?.[index] || '').join('') : selected ?? ''); }}>Check answer again</button>
            : <button className="pillbtn" id="ckgo" type="button" disabled={!game || saving || phase === 'loading' || phase === 'preview' || phase === 'feedback' && !feedback?.last}
              onClick={() => done ? saved ? onClose() : void finish(false) : phase === 'feedback' ? void nextRound() : setConfirmLeave(true)}>
              {done ? saved ? 'Continue' : saving ? 'Saving…' : 'Try again' : 'Skip today · 0 XP'}</button>}</div></div>
    {confirmLeave && <div className="overlay"><div className="sure" role="alertdialog" aria-label="Leave this brain break?"><h2>Leave this brain break?</h2>
      <p className="muted">It counts as played: you get 0 XP and cannot come back to it today.</p><div className="actions" style={{ justifyContent: 'center' }}>
        <button className="pillbtn light" type="button" onClick={() => setConfirmLeave(false)}>Cancel</button>
        <button className="pillbtn" type="button" onClick={confirmSkip}>Leave</button></div></div></div>}
  </div>;
}

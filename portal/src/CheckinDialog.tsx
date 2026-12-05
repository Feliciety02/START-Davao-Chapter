import { useEffect, useRef, useState } from 'react';
import { invoke } from './api';
import { useModalFocus } from './useModalFocus';
import { MoodCard } from './MoodCard';

export interface CheckinQuestion {
  k: string;
  title: string;
  type: 'one' | 'many' | 'text';
  choices?: string[];
  none?: string;
}
export interface CheckinSpec {
  q: CheckinQuestion[];
  consent: string;
  privacy: string;
  late?: boolean;
  due?: string;
}
export interface CheckinOptions {
  token: string;
  spec: CheckinSpec;
  logoHtml: string;
  practiceName?: string;
  previousXp?: number;
}
type Answers = Record<string, string | string[] | boolean>;
type MemberResult = { streak?: number; game?: { xp?: number; level?: { n?: number; title?: string } } } & Record<string, unknown>;

function plain(value: string) {
  return value.replace(/^([^\w\s]+)\s+/, '');
}
function answered(question: CheckinQuestion | null, answers: Answers) {
  if (!question) return answers.consent === true;
  const value = answers[question.k];
  if (question.type === 'one') return typeof value === 'string' && !!value;
  if (question.type === 'many') return Array.isArray(value) && value.length > 0;
  return true;
}

export function CheckinDialog({ options, onClose, onSuccess, onOffline, onSignedOut, onPracticeDone }: {
  options: CheckinOptions;
  onClose: () => void;
  onSuccess: (member?: MemberResult, already?: boolean) => void;
  onOffline: (answers: Answers) => boolean;
  onSignedOut: () => void;
  onPracticeDone: () => void;
}) {
  const [index, setIndex] = useState(0);
  const [answers, setAnswers] = useState<Answers>({});
  const [working, setWorking] = useState(false);
  const [message, setMessage] = useState('');
  const [offline, setOffline] = useState(false);
  const [result, setResult] = useState<MemberResult | null>(null);
  const dialogRef = useRef<HTMLDivElement>(null);
  useModalFocus(dialogRef, () => { if (!working) onClose(); });
  const questions = options.spec.q || [];
  const count = questions.length + 1;
  const question = questions[index] || null;
  useEffect(() => {
    const before = document.body.style.overflow;
    document.body.style.overflow = 'hidden';
    return () => { document.body.style.overflow = before; };
  }, []);

  function choose(value: string) {
    if (!question || working) return;
    if (question.type === 'one') setAnswers(current => ({ ...current, [question.k]: value }));
    else if (question.type === 'many') setAnswers(current => {
      const selected = Array.isArray(current[question.k]) ? current[question.k] as string[] : [];
      const next = selected.includes(value) ? selected.filter(item => item !== value)
        : value === question.none ? [value] : [...selected.filter(item => item !== question.none), value];
      return { ...current, [question.k]: next };
    });
    setMessage('');
  }

  async function advance() {
    if (result || offline) { onClose(); return; }
    if (working || !answered(question, answers)) return;
    if (index < count - 1) { setIndex(index + 1); setMessage(''); return; }
    if (options.practiceName) { onPracticeDone(); onClose(); return; }
    setWorking(true); setMessage('');
    try {
      const response = await invoke('webSubmitCheckin', options.token, answers);
      if (response.signedOut) { onSignedOut(); return; }
      if (!response.ok) { setMessage(response.msg || 'Not sent. Try again.'); return; }
      const member = response.member as MemberResult | undefined;
      onSuccess(member, !!response.already);
      if (member) setResult(member);
      else onClose();
    } catch {
      if (onOffline(answers)) {
        setOffline(true);
        setMessage('No connection. Your answers are saved on this phone and will be sent when you are back online.');
      } else setMessage('Could not reach START. Try again.');
    } finally { setWorking(false); }
  }

  const urgent = typeof answers.vibe === 'string' && answers.vibe.startsWith('🆘') ||
    typeof answers.help === 'string' && answers.help.startsWith('🚨');
  const title = question?.title.replace(/\s*\(optional\)\s*$/i, '') || 'Data privacy consent';
  const selection = question ? answers[question.k] : null;
  const kicker = question?.type === 'many' ? 'Pick all that apply' : question?.type === 'text' ? 'Optional' : question?.k === 'vibe' ? 'Quick vibe check'
    : question?.k === 'learning' ? 'DataCamp meter' : question?.k === 'help' ? 'Need a hand?' : question ? 'Pick one' : 'Last step';
  const reaction = selection ? question?.type === 'many' ? Array.isArray(selection) && selection.includes(question.none || '') ? 'No worries. See you at the next one!'
    : 'Nice! Your events are recorded.' : 'Got it!' : question?.type === 'text' ? 'Anything on your mind? This one is optional.' : 'Take your time.';
  return <div ref={dialogRef} className="lesson" id="lesson" role="dialog" aria-modal="true" aria-label="Weekly check-in">
    <div className="lcard"><div className="lt"><button className="x" id="ckx" type="button" title="Later" aria-label="Close" disabled={working} onClick={onClose}>×</button>
      <div className="prog"><i style={{ width: `${result ? 100 : Math.round(100 * index / count)}%` }}><span className="ride" dangerouslySetInnerHTML={{ __html: options.logoHtml }} /></i></div></div>
      {result ? <><div id="ckh" /><div className="lq" id="ckq"><div className="win">{urgent ? <><h2>We're on it</h2>
        <p>Your Campus Lead and Regional Representative have been notified.</p></> : <><div className="bignum flamey">🔥 {result.streak || 1}</div>
        <div className="plus1">+1 week</div><h2>{(result.streak || 1) > 1 ? 'weeks in a row' : 'Check-in done'}</h2>
        <p>Thank you. See you next week.</p>{result.game?.xp != null && options.previousXp != null && <span className="xpgain">+{Math.max(0, result.game.xp - options.previousXp)} XP</span>}</>}</div></div></>
        : <><div id="ckh"><div className="kicker">{options.spec.late ? 'Late check-in · ' : ''}{index + 1} of {count}{options.spec.due ? ` · Due ${options.spec.due}` : ''}</div>
          <h2>{title}</h2><div className="coach"><span dangerouslySetInnerHTML={{ __html: options.logoHtml }} /><div className="say">{reaction || kicker}</div></div></div>
          <div className="lq" id="ckq">{question?.k === 'vibe' && question.type === 'one' ? <MoodCard question={question}
            value={typeof selection === 'string' ? selection : ''} onChoose={choose} />
            : question?.type === 'one' || question?.type === 'many' ? <div className={question.k === 'events' ? 'tickets' : question.k === 'help' ? 'signals' : question.k === 'learning' ? 'meters' : 'choices'}>
            {(question.choices || []).map((choice, choiceIndex) => {
              const selected = question.type === 'one' ? selection === choice : Array.isArray(selection) && selection.includes(choice);
              const css = question.k === 'events' ? choice === question.none ? 'choice tnone' : 'choice ticket'
                : question.k === 'help' ? `choice signal s${choiceIndex}` : question.k === 'learning' ? 'choice meter' : 'choice';
              const separator = choice.lastIndexOf(' · ');
              const eventTitle = separator < 0 ? choice : choice.slice(0, separator);
              const eventDate = separator < 0 ? '' : choice.slice(separator + 3);
              const dateParts = eventDate.match(/^(\w{3}),\s*(\w{3})\s+(\d+)/);
              return <button key={choice} className={css} type="button" aria-pressed={selected} onClick={() => choose(choice)}>
                {question.k === 'events' && choice !== question.none ? <><span className="tdate">{dateParts ? <><small>{dateParts[1]}</small><b>{dateParts[3]}</b><small>{dateParts[2]}</small></> : '✦'}</span>
                  <span className="tname">{eventTitle}</span><span className="stamp">Attended</span></>
                  : question.k === 'help' ? <><span className="sic">{['✓', '✋', '!'][choiceIndex] || '!'}</span><b>{['All good', 'A little help', 'Urgent'][choiceIndex] || plain(choice)}</b><small>{['No help needed this week', 'Someone will reach out', "We'll reach out today"][choiceIndex] || ''}</small></>
                  : question.k === 'learning' ? <><span className="mbar"><i style={{ width: `${[100, 50, 8][choiceIndex] || 0}%` }} /></span><span>{plain(choice)}</span></>
                  : <><span>{plain(choice)}</span>{question.type === 'many' && <span className="box2">✓</span>}</>}
              </button>;
            })}</div> : question?.type === 'text' ? <><div className="sticky"><textarea id="cktea" maxLength={1000} value={typeof selection === 'string' ? selection : ''}
              placeholder="Anything on your mind? Leave it blank if not." onChange={event => setAnswers(current => ({ ...current, [question.k]: event.target.value }))} /></div>
              <div className="starters">{['Exams this week', 'Schedule conflict', 'Stipend question', 'An idea for START'].map(starter =>
                <button key={starter} className="starter" type="button" onClick={() => setAnswers(current => ({ ...current,
                  [question.k]: `${typeof current[question.k] === 'string' && current[question.k] ? `${String(current[question.k]).trimEnd()}\n` : ''}${starter}: ` }))}>+ {starter}</button>)}</div></>
              : <><button className="choice pact" id="ckok" type="button" aria-pressed={answers.consent === true}
                onClick={() => setAnswers(current => ({ ...current, consent: current.consent !== true }))}>
                <span className="pic">✓</span><span className="ptxt">{options.spec.consent}</span><span className="switch"><i /></span></button>
                <div className="privacy">{options.spec.privacy}</div></>}
            {question?.k === 'vibe' && typeof selection === 'string' && selection.startsWith('🆘') && <div className="carenote"><b>Thank you for telling us.</b> Your Campus Lead and Regional Representative will reach out. Need to talk to someone right now? NCMH Crisis Hotline: 1553 or 0917-899-8727.</div>}
          </div></>}
      <div className={`lf${index === 0 || result || offline ? ' solo' : ''}`}><div className="msg" id="ckmsg" role="status">{message}</div>
        {index > 0 && !result && !offline && <button className="pillbtn" id="ckback" type="button" disabled={working} onClick={() => { setIndex(index - 1); setMessage(''); }}>Back</button>}
        <button className="pillbtn" id="ckgo" type="button" disabled={!result && !offline && (working || !answered(question, answers))} onClick={() => void advance()}>
          {result ? 'Continue' : offline ? 'OK' : working ? 'Sending…' : index === count - 1 ? 'Submit' : question?.type === 'text' && !selection ? 'Skip' : 'Continue'}</button></div></div>
  </div>;
}

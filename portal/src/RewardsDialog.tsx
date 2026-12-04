import { useEffect, useRef, useState } from 'react';
import { invoke, type Reward, type RewardState } from './api';

function validState(value: unknown): value is RewardState {
  if (!value || typeof value !== 'object') return false;
  const state = value as Partial<RewardState>;
  return Number.isFinite(state.earned) && Number.isFinite(state.available) &&
    Array.isArray(state.rewards) && Array.isArray(state.requests);
}

/** A real Apps Script workflow. Server authorization and XP reservation remain authoritative. */
export function RewardsDialog({ token, onClose, onNotice }: {
  token: string;
  onClose: () => void;
  onNotice: (message: string, tone: 'ok' | 'warn') => void;
}) {
  const [state, setState] = useState<RewardState | null>(null);
  const [error, setError] = useState('');
  const [loading, setLoading] = useState(true);
  const [submitting, setSubmitting] = useState(false);
  const [confirm, setConfirm] = useState<Reward | null>(null);
  const [reload, setReload] = useState(0);
  const closeButton = useRef<HTMLButtonElement>(null);
  const inFlight = useRef(false);

  useEffect(() => {
    let active = true;
    setLoading(true);
    setError('');
    invoke('webRewards', token).then(result => {
      if (!active) return;
      if (!result.ok || !validState(result.state)) {
        setError(result.msg || 'Could not load rewards.');
      } else setState(result.state);
    }).catch(() => { if (active) setError('Could not reach START. Try again.'); })
      .finally(() => { if (active) setLoading(false); });
    return () => { active = false; };
  }, [token, reload]);

  useEffect(() => {
    closeButton.current?.focus();
    const keydown = (event: KeyboardEvent) => { if (event.key === 'Escape' && !submitting) onClose(); };
    document.addEventListener('keydown', keydown);
    return () => document.removeEventListener('keydown', keydown);
  }, [onClose, submitting]);

  async function request(reward: Reward) {
    if (inFlight.current) return;
    inFlight.current = true;
    setSubmitting(true);
    setError('');
    try {
      const result = await invoke('webRewardRequest', token, reward.id);
      if (!result.ok || !validState(result.state)) {
        setError(result.msg || 'Could not request reward.');
        return;
      }
      setState(result.state);
      setConfirm(null);
      onNotice(result.msg || 'Request sent.', 'ok');
    } catch { setError('Could not reach START. Try again.'); }
    finally { inFlight.current = false; setSubmitting(false); }
  }

  return <div className="overlay" data-react-rewards onMouseDown={event => {
    if (event.target === event.currentTarget && !submitting) onClose();
  }}>
    <div className="sure reward-dialog" role="dialog" aria-modal="true" aria-labelledby="reward-title">
      <h2 id="reward-title">Redeem XP</h2>
      {loading && <p role="status">Loading rewards…</p>}
      {!loading && state && <>
        <p><b>{state.available} XP available</b> <span className="muted">of {state.earned} earned</span></p>
        {state.rewards.length ? <ul className="reward-catalog">{state.rewards.map(reward => {
          const canRequest = state.available >= reward.cost;
          return <li key={reward.id}>
            <b>{reward.name}</b> <span className="muted">· {reward.cost} XP</span>
            {reward.details && <div className="muted sm">{reward.details}</div>}
            <button className="pillbtn sm" type="button" disabled={!canRequest || submitting}
              onClick={() => setConfirm(reward)}>{canRequest ? 'Request reward' : `Need ${reward.cost - state.available} more XP`}</button>
          </li>;
        })}</ul> : <p className="muted">No rewards are available yet. Your RR can add them in the Rewards tab.</p>}
        {!!state.requests.length && <><h3>Your requests</h3><ul>{state.requests.map(request =>
          <li key={request.id}>{request.name} · {request.cost} XP · <b>{request.status}</b>
            {request.note && <div className="muted sm">{request.note}</div>}
          </li>)}</ul></>}
      </>}
      {confirm && <div className="reward-confirm" role="group" aria-label="Confirm reward request">
        <p><b>Request {confirm.name}?</b><br />{confirm.cost} XP will be held until your RR approves or declines.</p>
        <div className="actions"><button className="pillbtn light sm" type="button" disabled={submitting} onClick={() => setConfirm(null)}>Cancel</button>
          <button className="pillbtn sm" type="button" disabled={submitting} onClick={() => request(confirm)}>{submitting ? 'Sending…' : 'Request'}</button></div>
      </div>}
      {error && <p className="err on" role="alert">{error}{!state && !loading && <button className="linkish" type="button" onClick={() => setReload(value => value + 1)}>Try again</button>}</p>}
      <div className="actions"><button ref={closeButton} className="pillbtn light sm" type="button" disabled={submitting} onClick={onClose}>Close</button></div>
    </div>
  </div>;
}

import { useRef, useState, type FormEvent } from 'react';
import { invoke } from './api';

export function PasswordDialog({ token, onToken, onSignedOut, onClose }: {
  token: string; onToken: (token: string) => void; onSignedOut: () => void; onClose: () => void;
}) {
  const [current, setCurrent] = useState('');
  const [next, setNext] = useState('');
  const [confirm, setConfirm] = useState('');
  const [error, setError] = useState('');
  const [busy, setBusy] = useState(false);
  const [saved, setSaved] = useState(false);
  const inFlight = useRef(false);
  async function submit(event: FormEvent) {
    event.preventDefault();
    if (inFlight.current) return;
    if (next.length < 8) { setError('Use 8 or more characters'); return; }
    if (next !== confirm) { setError('Those passwords didn’t match'); return; }
    inFlight.current = true; setBusy(true); setError('');
    try {
      const result = await invoke('webChangePassword', token, current, next);
      if (!result.ok) { if (result.signedOut) { onSignedOut(); return; } setError(result.msg || 'Not saved'); return; }
      if (typeof result.token !== 'string' || !result.token) { onSignedOut(); return; }
      onToken(result.token);
      setSaved(true);
      setCurrent(''); setNext(''); setConfirm('');
    } catch { setError('Could not reach START. Try again.'); }
    finally { inFlight.current = false; setBusy(false); }
  }
  return <div className="overlay" role="presentation" onClick={event => { if (event.target === event.currentTarget && !busy) onClose(); }}>
    {saved ? <div className="auth" role="dialog" aria-modal="true" aria-label="Password changed"><div><h1>Password changed</h1>
      <p className="lede">You’re still signed in here.</p></div><div className="actions"><button className="next" type="button" onClick={onClose}>Done</button></div></div>
      : <form className="auth" role="dialog" aria-modal="true" aria-label="Change password" onSubmit={submit}>
        <div><h1>Change password</h1><p className="lede">Other devices will be signed out.</p></div>
        <div><div className="field" id="f-op"><input id="op" type="password" autoComplete="current-password" placeholder=" "
          value={current} onChange={event => setCurrent(event.target.value)} autoFocus /><label htmlFor="op">Current password</label></div>
          <div className="field" id="f-n1" style={{ marginTop: 18 }}><input id="n1" type="password" autoComplete="new-password" placeholder=" "
            value={next} onChange={event => setNext(event.target.value)} /><label htmlFor="n1">New password</label></div>
          <div className="field" id="f-n2" style={{ marginTop: 18 }}><input id="n2" type="password" autoComplete="new-password" placeholder=" "
            value={confirm} onChange={event => setConfirm(event.target.value)} /><label htmlFor="n2">Confirm</label></div>
          <div className={`err${error ? ' on' : ''}`} id="cerr" role="alert"><span>ⓘ</span><span id="cerrt">{error}</span></div>
          <div className="actions"><button className="linkish" type="button" id="ccancel" disabled={busy} onClick={onClose}>Cancel</button>
            <button className="next" type="submit" disabled={busy}>{busy ? 'Saving…' : 'Save'}</button></div></div>
      </form>}
  </div>;
}

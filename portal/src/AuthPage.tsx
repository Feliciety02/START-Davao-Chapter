import { useEffect, useRef, useState, type FormEvent } from 'react';
import { invoke } from './api';

type Step = 'email' | 'signin' | 'welcome' | 'code' | 'newpass' | 'join' | 'pending' | 'joined' | 'ready';
type JoinFields = { last: string; first: string; mi: string; school: string; program: string; year: string;
  awarded: string; kind: string; province: string; city: string };
type Choices = { schools: { name: string; label: string }[]; programs: string[]; years: string[];
  awarded: string[]; kinds: string[]; places: Record<string, string[]> };
export interface AuthData { region: string; version: string; brandHtml: string; postcardHtml: string; logoHtml: string;
  initialEmail: string; notice: string }
const emptyJoin: JoinFields = { last: '', first: '', mi: '', school: '', program: '', year: '', awarded: '', kind: '', province: '', city: '' };
const emptyChoices: Choices = { schools: [], programs: [], years: [], awarded: [], kinds: [], places: {} };
const validEmail = (value: string) => /\S+@\S+\.\S+/.test(value.trim());
function Icon({ html }: { html: string }) { return <span dangerouslySetInnerHTML={{ __html: html }} />; }
function Field({ id, label, value, onChange, type = 'text', error, autoComplete, maxLength, disabled }: {
  id: string; label: string; value: string; onChange: (value: string) => void; type?: string; error?: string;
  autoComplete?: string; maxLength?: number; disabled?: boolean;
}) {
  return <div className={`field${error ? ' bad' : ''}`} id={`f-${id}`}><input id={id} type={type} value={value} disabled={disabled}
    onChange={event => onChange(event.target.value)} placeholder=" " autoComplete={autoComplete} maxLength={maxLength}
    aria-invalid={error ? true : undefined} aria-describedby={`${id}-error`} />
    <label htmlFor={id}>{label}</label><span className="field-error" id={`${id}-error`} aria-live="polite">{error}</span></div>;
}
function Select({ id, label, value, options, onChange, disabled, error }: { id: string; label: string; value: string;
  options: { value: string; label: string }[]; onChange: (value: string) => void; disabled?: boolean; error?: string;
}) {
  return <div className={`field sel${error ? ' bad' : ''}`} id={`f-${id}`}><select id={id} value={value} disabled={disabled}
    onChange={event => onChange(event.target.value)} aria-invalid={error ? true : undefined}>
    <option value="">Choose {label.toLowerCase()}</option>{options.map(option => <option key={option.value} value={option.value}>{option.label}</option>)}</select>
    <label htmlFor={id}>{label}</label><span className="field-error" aria-live="polite">{error}</span></div>;
}
const asOptions = (values: string[]) => values.map(value => ({ value, label: value }));

export function AuthPage({ data, onAuthenticated, onRememberEmail }: {
  data: AuthData; onAuthenticated: (token: string) => void; onRememberEmail: (email: string) => void;
}) {
  const [step, setStep] = useState<Step>('email');
  const [email, setEmail] = useState(data.initialEmail);
  const [password, setPassword] = useState('');
  const [code, setCode] = useState('');
  const [newPassword, setNewPassword] = useState('');
  const [confirmPassword, setConfirmPassword] = useState('');
  const [showPassword, setShowPassword] = useState(false);
  const [staySignedIn, setStaySignedIn] = useState(true);
  const [purpose, setPurpose] = useState<'new' | 'reset'>('new');
  const [ticket, setTicket] = useState('');
  const [setupTo, setSetupTo] = useState('');
  const [join, setJoin] = useState<JoinFields>(emptyJoin);
  const [joinStage, setJoinStage] = useState(0);
  const [choices, setChoices] = useState<Choices>(emptyChoices);
  const [joinResult, setJoinResult] = useState('');
  const [pendingTitle, setPendingTitle] = useState('Registration pending');
  const [pendingText, setPendingText] = useState('Your Regional Representative is reviewing your request. Return here to check for a decision.');
  const [readyToken, setReadyToken] = useState('');
  const [readyNeedsSignIn, setReadyNeedsSignIn] = useState(false);
  const [notice, setNotice] = useState(data.notice);
  const [error, setError] = useState('');
  const [badField, setBadField] = useState('');
  const [busy, setBusy] = useState(false);
  const [codeUntil, setCodeUntil] = useState(0);
  const [secondsLeft, setSecondsLeft] = useState(0);
  const inFlight = useRef(false);
  useEffect(() => {
    if (!codeUntil || step !== 'code') return;
    const update = () => setSecondsLeft(Math.max(0, Math.ceil((codeUntil - Date.now()) / 1000)));
    update(); const timer = setInterval(update, 1000); return () => clearInterval(timer);
  }, [codeUntil, step]);
  function change(next: Step) { setStep(next); setError(''); setBadField(''); setNotice(''); }
  function fail(text: string, field = '') { setNotice(''); setError(text); setBadField(field); }
  function remember(value: string) { const clean = value.trim(); onRememberEmail(clean); }
  async function run<T>(request: () => Promise<T>, apply: (result: T) => void, fallback = 'Could not reach START. Try again.') {
    if (inFlight.current) return;
    inFlight.current = true; setBusy(true); setError(''); setBadField(''); setNotice('');
    try { apply(await request()); } catch { fail(fallback); }
    finally { inFlight.current = false; setBusy(false); }
  }
  async function openJoin() {
    setJoinStage(0); setJoin(emptyJoin); change('join');
    if (choices.schools.length) return;
    try {
      const result = await invoke('webJoinSchools');
      if (!result.ok) { fail(result.msg || 'Could not load the form choices. Try again.'); return; }
      setChoices({
        schools: (Array.isArray(result.schools) ? result.schools : []).map((item: string | { name: string; label?: string }) =>
          typeof item === 'string' ? { name: item, label: item } : { name: item.name, label: item.label || item.name }),
        programs: Array.isArray(result.programs) ? result.programs as string[] : [],
        years: Array.isArray(result.years) ? result.years as string[] : [],
        awarded: Array.isArray(result.awarded) ? result.awarded as string[] : [],
        kinds: Array.isArray(result.kinds) ? result.kinds as string[] : [],
        places: result.places && typeof result.places === 'object' ? result.places as Record<string, string[]> : {}
      });
    } catch { fail('Could not load the join form choices. Check your connection, then go back and try again.'); }
  }
  function updateJoin(key: keyof JoinFields, value: string) {
    setJoin(previous => ({ ...previous, [key]: value, ...(key === 'province' ? { city: '' } : {}) }));
    setError(''); setBadField('');
  }
  function validateJoin(stage: number) {
    const rules: [keyof JoinFields, boolean, string][] = stage === 0
      ? [['last', join.last.trim().length >= 2, 'Enter your last name'], ['first', join.first.trim().length >= 2, 'Enter your first name']]
      : stage === 1 ? [['school', !!join.school, 'Choose your school'], ['program', !!join.program, 'Choose your degree program'], ['year', !!join.year, 'Choose your year level']]
        : [['awarded', !!join.awarded, 'Choose the year awarded'], ['kind', !!join.kind, 'Choose your DOST scholarship'],
          ['province', !!join.province, 'Choose your province'], ['city', !!join.city, 'Choose your city or municipality']];
    const invalid = rules.find(rule => !rule[1]);
    if (invalid) { fail(invalid[2], invalid[0]); return false; }
    return true;
  }
  function accessCheck(message?: string) {
    setPendingTitle('Account needs a check');
    setPendingText(message || 'Please contact your Regional Representative to check the Scholars sheet. You do not need to register again.');
    change('pending');
  }
  function pending() {
    setPendingTitle('Registration pending');
    setPendingText('Your Regional Representative is reviewing your request. Return here to check for a decision.');
    change('pending');
  }
  async function checkRegistration(fallback?: string) {
    await run(() => invoke('webJoinStatus', email.trim()), result => {
      if (!result.ok) { fail(fallback || 'Could not check the status. Try again in a moment.'); return; }
      if (result.state === 'setup' || result.state === 'password') { remember(email); setPurpose('new'); setSetupTo(''); change(result.state === 'setup' ? 'welcome' : 'signin'); return; }
      if (result.state === 'pending') { pending(); setNotice('Status checked just now.'); return; }
      if (result.state === 'access-check') { accessCheck(); return; }
      if (result.state === 'declined') { setPendingTitle('Registration not approved'); setPendingText('Contact your Regional Representative if your details need correcting.'); change('pending'); return; }
      if (result.state === 'noteligible') { setJoinResult('This registration does not meet the current START membership requirements. Contact your Regional Representative if you think this is a mistake.'); change('joined'); return; }
      fail(fallback || 'We could not find a registration for this email. Check the address and try again.');
    }, fallback || 'Could not check the status. Check your connection and try again.');
  }
  async function begin(nextPurpose: '' | 'reset' | 'setup', again = false) {
    if (!validEmail(email)) { change('email'); fail('Enter a valid email address', 'em'); return; }
    await run(() => invoke('webStart', email.trim(), nextPurpose), result => {
      if (!result.ok) { fail(result.msg || 'Something went wrong. Try again.'); return; }
      remember(email);
      setPurpose(result.purpose === 'reset' ? 'reset' : 'new');
      if (result.mode === 'password') { change('signin'); return; }
      if (result.mode === 'setup') { setSetupTo(String(result.to || '')); change('welcome'); return; }
      if (result.mode === 'join') { setPurpose('new'); void openJoin(); return; }
      if (result.mode === 'pending') { pending(); return; }
      if (result.mode === 'access-check') { accessCheck(typeof result.msg === 'string' ? result.msg : undefined); return; }
      if (result.mode === 'joined') { setJoinResult(String(result.msg || 'Request received.')); change('joined'); return; }
      setCodeUntil(Date.now() + (Number(result.retryAfter) || 60) * 1000);
      change('code'); setNotice(result.recent ? 'A code was sent less than a minute ago. Check Spam or Promotions if needed.'
        : `${again ? 'New code requested.' : 'Code sent.'} It can take a minute. Check Spam or Promotions if needed.`);
    });
  }
  async function signIn() {
    if (!validEmail(email)) { fail('Enter a valid email address', 'em'); return; }
    if (!password) { fail('Enter your password', 'pw'); return; }
    await run(() => invoke('webPasswordSignIn', email.trim(), password, staySignedIn), result => {
      if (!result.ok || typeof result.token !== 'string') { fail(result.msg || 'Could not sign in. Check your details or reset your password.'); return; }
      remember(email); onAuthenticated(result.token);
    });
  }
  async function verifyCode() {
    if (code.replace(/\D/g, '').length !== 6) { fail('Enter the 6-digit code', 'cd'); return; }
    await run(() => invoke('webCheckCode', email.trim(), code), result => {
      if (!result.ok || typeof result.ticket !== 'string') { fail(result.msg || 'Could not check the code'); return; }
      setTicket(result.ticket); setPurpose(result.purpose === 'reset' ? 'reset' : purpose); change('newpass');
    });
  }
  async function savePassword() {
    if (newPassword.length < 8) { fail('Use 8 or more characters', 'np'); return; }
    if (newPassword !== confirmPassword) { fail('Those passwords didn’t match. Try again.', 'np2'); return; }
    if (inFlight.current) return;
    inFlight.current = true; setBusy(true); setError(''); setBadField('');
    try {
      const result = await invoke('webSetPassword', ticket, newPassword, staySignedIn);
      if (!result.ok) { if (result.restart) change('email'); fail(result.msg || 'Could not save the password'); return; }
      setReadyNeedsSignIn(!!result.signIn || typeof result.token !== 'string');
      setReadyToken(typeof result.token === 'string' ? result.token : ''); change('ready');
    } catch {
      if (purpose === 'new') {
        try {
          const status = await invoke('webJoinStatus', email.trim());
          if (status.ok && status.state === 'password') { setReadyNeedsSignIn(true); setReadyToken(''); change('ready'); return; }
        } catch { /* status could not be confirmed */ }
        fail('Could not confirm that your password was saved. Check your connection before trying again.');
      } else fail('Could not confirm the password change. Return to sign-in and check your account before trying again.');
    } finally { inFlight.current = false; setBusy(false); }
  }
  async function sendJoin() {
    for (let index = 0; index < 3; index++) if (!validateJoin(index)) { setJoinStage(index); return; }
    if (inFlight.current) return;
    const mi = join.mi.replace(/[^A-Za-zÑñ]/g, '').slice(0, 1).toUpperCase();
    const name = `${join.last.trim()}, ${join.first.trim()}${mi ? ` ${mi}.` : ''}`;
    inFlight.current = true; setBusy(true); setError(''); setBadField('');
    try {
      const result = await invoke('webJoinRequest', email.trim(), name, join.school, '', {
        last: join.last.trim(), first: join.first.trim(), mi, program: join.program, year: join.year,
        awarded: join.awarded, kind: join.kind, city: join.city, province: join.province
      });
      if (!result.ok) { queueMicrotask(() => void checkRegistration(result.msg || 'We could not confirm your registration. Check your connection, then try again.')); return; }
      remember(email);
      if (result.onList || result.auto) { setPurpose('new'); setSetupTo(''); change(result.hasPassword ? 'signin' : 'welcome'); return; }
      if (result.accessCheck) { accessCheck(typeof result.msg === 'string' ? result.msg : undefined); return; }
      if (result.pending) { pending(); return; }
      if (result.sorry) { setJoinResult(String(result.msg || 'Thank you for your interest in START!')); change('joined'); return; }
      queueMicrotask(() => void checkRegistration('We could not confirm your registration result. Check your connection and use your email to check its status.'));
    } catch { queueMicrotask(() => void checkRegistration('We could not confirm your registration. Check your connection, then try again.')); }
    finally { inFlight.current = false; setBusy(false); }
  }
  function next() {
    if (busy) return;
    if (step === 'email') { void begin(purpose === 'reset' ? 'reset' : ''); return; }
    if (step === 'signin') { void signIn(); return; }
    if (step === 'welcome') { void begin('setup'); return; }
    if (step === 'code') { void verifyCode(); return; }
    if (step === 'newpass') { void savePassword(); return; }
    if (step === 'join') { if (joinStage === 1 && !choices.schools.length) { fail('School and program choices are still loading. Please wait a moment.'); return; }
      if (!validateJoin(joinStage)) return;
      if (joinStage < 2) setJoinStage(joinStage + 1); else void sendJoin(); return; }
    if (step === 'pending') { void checkRegistration(); return; }
    if (step === 'joined') { setPurpose('new'); change('email'); return; }
    if (step === 'ready') { if (readyNeedsSignIn) change('signin'); else if (readyToken) onAuthenticated(readyToken); }
  }
  function back() {
    if (step === 'join' && joinStage > 0) { setJoinStage(joinStage - 1); setError(''); return; }
    if (step === 'email' && purpose === 'reset') { setPurpose('new'); change('email'); return; }
    if (step === 'signin') { setPurpose('reset'); void begin('reset'); return; }
    if (step !== 'code') setPurpose('new'); change('email');
  }
  const heading: Record<Step, string> = { email: purpose === 'reset' ? 'Reset password' : 'Welcome to START', signin: 'Welcome Back!',
    welcome: 'Welcome to START!', code: purpose === 'reset' ? 'Reset password' : 'Verify your email',
    newpass: purpose === 'reset' ? 'Set a new password' : 'Set up your password', join: 'Register for START',
    pending: pendingTitle, joined: 'Request received', ready: 'You’re all set!' };
  const description: Record<Step, string> = { email: purpose === 'reset' ? 'Enter your account email to get a code.' : 'Enter your email to continue.',
    signin: `Enter your password to continue to START ${data.region}`, welcome: 'Set up your password to continue.',
    code: `Enter the code sent to ${email.trim()}.`, newpass: '', join: 'A few details help us find your scholar record.',
    pending: '', joined: '', ready: readyNeedsSignIn ? 'Sign in with your new password.' : '' };
  const label: Record<Step, string> = { email: purpose === 'reset' ? 'Send reset code' : 'Continue', signin: 'Sign in', welcome: 'Set Up Password',
    code: 'Continue', newpass: purpose === 'reset' ? 'Save password' : 'Create password', join: joinStage === 2 ? 'Submit registration' : 'Continue',
    pending: 'Check approval', joined: 'Use another email', ready: readyNeedsSignIn ? 'Sign In' : 'Go to Dashboard' };
  const e = (id: string) => badField === id ? error : undefined;
  const strength = !newPassword ? '' : newPassword.length < 8 ? 'Too short' : newPassword.length >= 14 ? 'Strong' : 'Okay';
  function submit(event: FormEvent) { event.preventDefault(); next(); }
  return <><div className={`auth${step === 'join' ? ' register' : ''}`}><div className="left">
    <div dangerouslySetInnerHTML={{ __html: data.brandHtml }} /><h1>{heading[step]}</h1><p className="lede">{description[step]}</p>
    {!['email', 'signin', 'ready'].includes(step) && <button className="who" type="button" onClick={() => change('email')}>
      <span className="av">{email.charAt(0).toUpperCase()}</span><span>{email}</span> ▾</button>}
    <div dangerouslySetInnerHTML={{ __html: data.postcardHtml }} /></div>
    <form className="right" onSubmit={submit} noValidate>
      {(step === 'email' || step === 'signin') && <Field id="em" label="Email" type="email" autoComplete="username" value={email}
        onChange={value => { setEmail(value); setError(''); }} error={e('em')} />}
      {step === 'signin' && <><Field id="pw" label="Password" type={showPassword ? 'text' : 'password'} autoComplete="current-password"
        value={password} onChange={value => { setPassword(value); setError(''); }} error={e('pw')} />
        <label className="show"><input type="checkbox" checked={showPassword} onChange={event => setShowPassword(event.target.checked)} /> Show password</label>
        <label className="show"><input type="checkbox" checked={staySignedIn} onChange={event => setStaySignedIn(event.target.checked)} /> Stay signed in on this device</label>
        <p className="hint switch"><button className="linkish" type="button" onClick={() => { setPurpose('reset'); void begin('reset'); }}>Set up or reset password</button></p></>}
      {step === 'welcome' && <p className="hint">We’ll send a code to <b>{setupTo ? `your main START email (${setupTo})` : email}</b>. If that address is wrong, ask your Regional Representative to update your account.</p>}
      {step === 'code' && <><Field id="cd" label="6-digit code" value={code} maxLength={6}
        onChange={value => { setCode(value.replace(/\D/g, '').slice(0, 6)); setError(''); }} error={e('cd')} />
        <p className="hint"><button className="linkish" type="button" disabled={secondsLeft > 0 || busy}
          onClick={() => void begin(purpose === 'reset' ? 'reset' : 'setup', true)}>{secondsLeft ? `Resend in ${secondsLeft}s` : 'Resend code'}</button>
          {' · '}<button className="linkish" type="button" onClick={() => setNotice('Search your inbox, Spam and Promotions for “START”. Still nothing? Message your Campus Lead or Regional Representative.')}>Still no code?</button></p></>}
      {step === 'newpass' && <><Field id="np" label="New password" type={showPassword ? 'text' : 'password'} autoComplete="new-password"
        value={newPassword} onChange={value => { setNewPassword(value); setError(''); }} error={e('np')} />
        <Field id="np2" label="Confirm password" type={showPassword ? 'text' : 'password'} autoComplete="new-password"
          value={confirmPassword} onChange={value => { setConfirmPassword(value); setError(''); }} error={e('np2')} />
        <div className={`pwmeter ${strength === 'Too short' ? 's1' : strength === 'Okay' ? 's2' : strength === 'Strong' ? 's3' : ''}`}><i /><span>{strength}</span></div>
        <p className="hint">Use 8 or more characters. A short phrase is easy to remember and hard to guess.</p>
        <label className="show"><input type="checkbox" checked={showPassword} onChange={event => setShowPassword(event.target.checked)} /> Show password</label>
        <label className="show"><input type="checkbox" checked={staySignedIn} onChange={event => setStaySignedIn(event.target.checked)} /> Stay signed in on this device</label></>}
      {step === 'join' && <><div className="join-progress" style={{ '--join-progress': `${(joinStage + 1) * 100 / 3}%` } as React.CSSProperties}>
        <strong>Step {joinStage + 1} of 3</strong><span>{['Your name', 'School and program', 'Scholarship and hometown'][joinStage]}</span><i /></div>
        {joinStage === 0 && <section className="join-step"><h2>Your name</h2><p>Use the name on your DOST scholarship record.</p><div className="jrow3">
          <Field id="jln" label="Last name" value={join.last} onChange={value => updateJoin('last', value)} error={e('last')} maxLength={60} autoComplete="family-name" />
          <Field id="jfn" label="First name" value={join.first} onChange={value => updateJoin('first', value)} error={e('first')} maxLength={60} autoComplete="given-name" />
          <Field id="jmi" label="Middle initial (optional)" value={join.mi} onChange={value => updateJoin('mi', value.replace(/[^A-Za-zÑñ]/g, '').slice(-1).toUpperCase())} maxLength={1} /></div></section>}
        {joinStage === 1 && <section className="join-step"><h2>School and program</h2><p>Choose your current school, degree program, and year level.</p>
          <Select id="js" label="School" value={join.school} onChange={value => updateJoin('school', value)} error={e('school')}
            options={choices.schools.map(item => ({ value: item.name, label: item.label }))} />
          <Select id="jp" label="Degree program" value={join.program} onChange={value => updateJoin('program', value)} error={e('program')} options={asOptions(choices.programs)} />
          <Select id="jy" label="Year level" value={join.year} onChange={value => updateJoin('year', value)} error={e('year')} options={asOptions(choices.years)} /></section>}
        {joinStage === 2 && <section className="join-step"><h2>Scholarship and hometown</h2><p>These details help us check your scholar record.</p><div className="jrow">
          <Select id="jya" label="Year awarded" value={join.awarded} onChange={value => updateJoin('awarded', value)} error={e('awarded')} options={asOptions(choices.awarded)} />
          <Select id="jc" label="DOST scholarship" value={join.kind} onChange={value => updateJoin('kind', value)} error={e('kind')} options={asOptions(choices.kinds)} /></div>
          <Select id="jprov" label="Province" value={join.province} onChange={value => updateJoin('province', value)} error={e('province')} options={asOptions(Object.keys(choices.places).sort())} />
          <Select id="jcity" label="City or municipality" value={join.city} onChange={value => updateJoin('city', value)} error={e('city')}
            disabled={!join.province} options={asOptions(choices.places[join.province] || [])} />
          <div className="join-note">If your record qualifies for automatic approval, you’ll confirm your email before START sends a code. Other requests go to your Regional Representative for review.</div></section>}</>}
      {step === 'pending' && <div className="join-note">{pendingText}</div>}
      {step === 'joined' && <div className="joined"><Icon html={data.logoHtml} /><p>{joinResult}</p></div>}
      {step === 'ready' && <div className="joined"><Icon html={data.logoHtml} /><p>Your weekly check-in and school updates are waiting.</p></div>}
      <p className="statusnote" role="status" aria-live="polite">{notice}</p>
      {error && !badField && <div className="err on" role="alert"><span>ⓘ</span><span>{error}</span></div>}
      <div className="actions"><button className="linkish" id="alt" type="button" style={{ visibility: step === 'email' && purpose === 'new' || step === 'ready' ? 'hidden' : 'visible' }}
        onClick={back}>{step === 'signin' ? 'Forgot password?' : step === 'code' || step === 'pending' || step === 'joined' ? 'Use another email' : 'Back'}</button>
        <button className="next" id="next" type="submit" disabled={busy} aria-busy={busy}>{busy ? 'Working…' : label[step]}</button></div>
    </form></div><div className="authfoot"><span>Version {data.version}</span><span>START will never ask for your password or code</span></div></>;
}

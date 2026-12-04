import { useEffect, useRef, useState, type FormEvent } from 'react';
import { invoke } from './api';

export interface EventRecord {
  row: number;
  title: string;
  date: string;
  start: string;
  end: string;
  type: string;
  who: string;
  rep: string;
  until: string;
  place: string;
  details: string;
  invite: boolean;
}

export interface EventEditorOptions {
  token: string;
  record: EventRecord;
  types: string[];
  repeats: string[];
  schools: string[];
}

type TextKey = Exclude<keyof EventRecord, 'row' | 'invite'>;

export function EventEditor({ options, onClose, onSaved }: {
  options: EventEditorOptions;
  onClose: () => void;
  onSaved: (message: string) => void;
}) {
  const [form, setForm] = useState<EventRecord>(options.record);
  const [error, setError] = useState('');
  const [busy, setBusy] = useState(false);
  const [confirmDelete, setConfirmDelete] = useState(false);
  const titleRef = useRef<HTMLInputElement>(null);
  const inFlight = useRef(false);
  useEffect(() => { titleRef.current?.focus(); }, []);
  useEffect(() => {
    const keydown = (event: KeyboardEvent) => { if (event.key === 'Escape' && !busy) onClose(); };
    document.addEventListener('keydown', keydown);
    return () => document.removeEventListener('keydown', keydown);
  }, [busy, onClose]);

  function setValue(key: TextKey, value: string) {
    setForm(previous => ({ ...previous, [key]: value }));
    setError('');
  }
  async function save(event: FormEvent) {
    event.preventDefault();
    if (inFlight.current) return;
    if (!form.title.trim() || !form.date) { setError('Enter an event title and date.'); return; }
    if (form.end && (!form.start || form.end <= form.start)) { setError('Choose an end time after the start time.'); return; }
    if (form.rep !== 'Never' && (!form.until || form.until < form.date)) { setError('Choose an end date for this repeating event.'); return; }
    inFlight.current = true; setBusy(true); setError('');
    try {
      const result = await invoke('webAdminAction', options.token, 'event-save', {
        ...form, original: options.record.title,
        title: form.title.trim(), place: form.place.trim(), details: form.details.trim()
      });
      if (!result.ok) { setError(result.msg || 'Could not save event.'); return; }
      onSaved(result.msg || 'Event saved.');
    } catch { setError('Could not reach START. Try again.'); }
    finally { inFlight.current = false; setBusy(false); }
  }
  async function remove() {
    if (inFlight.current || !form.row) return;
    inFlight.current = true; setBusy(true); setError('');
    try {
      const result = await invoke('webAdminAction', options.token, 'event-delete', { row: form.row, original: options.record.title });
      if (!result.ok) { setError(result.msg || 'Could not remove event.'); return; }
      onSaved(result.msg || 'Event removed.');
    } catch { setError('Could not reach START. Try again.'); }
    finally { inFlight.current = false; setBusy(false); }
  }

  const input = (key: TextKey, label: string, type = 'text', wide = false) => <label className={wide ? 'wide' : undefined} key={key}>{label}
    <input id={`ev-${key}`} ref={key === 'title' ? titleRef : undefined} type={type} maxLength={500} value={form[key]}
      onChange={event => setValue(key, event.target.value)} /></label>;
  const select = (key: TextKey, label: string, values: string[]) => <label key={key}>{label}
    <select id={`ev-${key}`} value={form[key]} onChange={event => setValue(key, event.target.value)}>{values.map(value =>
      <option value={value} key={value}>{value}</option>)}</select></label>;

  return <div className="overlay" data-react-event-editor onMouseDown={event => {
    if (event.target === event.currentTarget && !busy) onClose();
  }}><div className="scholar-dialog" role="dialog" aria-modal="true" aria-labelledby="event-editor-title">
    <h2 id="event-editor-title">{form.row ? 'Edit event' : 'Add event'}</h2>
    <form id="ev-form" onSubmit={save}><div className="scholar-form">
      {input('title', 'Title', 'text', true)}{input('date', 'Date', 'date')}
      {input('start', 'Start', 'time')}{input('end', 'End', 'time')}
      {select('type', 'Type', options.types)}
      {select('who', 'Audience', ['All members', 'Campus Leads', 'Only me', ...options.schools])}
      {select('rep', 'Repeats', options.repeats)}{input('until', 'Until', 'date')}
      {input('place', 'Place or link', 'text', true)}{input('details', 'Details', 'text', true)}
      <label className="wide rrdb-check"><input id="ev-invite" type="checkbox" checked={form.invite}
        onChange={event => setForm(previous => ({ ...previous, invite: event.target.checked }))} /> Invite Campus Leads</label>
    </div>
      {confirmDelete && <div className="reward-confirm" role="group" aria-label="Confirm event removal">
        <p>Remove this event? It will be removed from the tracker and synced calendars.</p>
        <div className="actions"><button type="button" className="pillbtn light" disabled={busy} onClick={() => setConfirmDelete(false)}>Keep event</button>
          <button type="button" className="pillbtn" disabled={busy} onClick={remove}>{busy ? 'Removing…' : 'Remove event'}</button></div>
      </div>}
      {error && <div className="scholar-edit-error" id="ev-error" role="alert">{error}</div>}
      <div className="actions">{!!form.row && !confirmDelete && <button type="button" className="pillbtn light" disabled={busy} onClick={() => setConfirmDelete(true)}>Remove event</button>}
        <button type="button" className="pillbtn light" id="ev-cancel" disabled={busy} onClick={onClose}>Cancel</button>
        <button type="submit" className="pillbtn" id="ev-save" disabled={busy}>{busy ? 'Saving…' : 'Save event'}</button></div>
    </form>
  </div></div>;
}

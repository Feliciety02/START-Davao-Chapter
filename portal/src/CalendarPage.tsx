import { useState } from 'react';

export interface CalendarEvent {
  date?: string;
  when?: string;
  start?: string;
  title: string;
  place?: string;
  add?: string;
}

export interface ManagedEvent {
  row: number;
  date: string;
  title: string;
  who: string;
  rep?: string;
}

export interface CalendarData {
  events: CalendarEvent[];
  managedEvents?: ManagedEvent[];
  calendars: { name: string; url: string }[];
  roleChipHtml: string;
  calendarIconHtml: string;
  addIconHtml: string;
  initialMonth: number | null;
  initialDay: string | null;
  lastDayCheckIn: boolean;
}

const weekdays = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'];
function keyOf(date: Date) {
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}-${String(date.getDate()).padStart(2, '0')}`;
}
function dateOf(event: CalendarEvent): Date | null {
  const raw = event.date || event.when || event.start || '';
  const date = /^\d{4}-\d{2}-\d{2}$/.test(raw) ? new Date(`${raw}T12:00:00`) : new Date(raw.split(' · ')[0]);
  return Number.isNaN(date.getTime()) ? null : date;
}
function niceDate(value: string) {
  const match = value.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) return value;
  return new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3]))
    .toLocaleDateString('en-US', { weekday: 'short', month: 'short', day: 'numeric' });
}
function Icon({ html }: { html: string }) {
  return <span dangerouslySetInnerHTML={{ __html: html }} />;
}
export function EventCards({ events, addIconHtml, calendarIconHtml, column = true }: {
  events: CalendarEvent[]; addIconHtml: string; calendarIconHtml: string; column?: boolean;
}) {
  if (!events.length) return <div className="noev"><Icon html={calendarIconHtml} /><p className="muted">No events in the next 3 weeks.</p></div>;
  return <div className={column ? 'tklist' : 'tkrow'}>{events.map((event, index) => {
    const [day, time = ''] = (event.when || '').split(' · ');
    const parts = day.match(/^(\w{3}),\s*(\w{3})\s+(\d+)/);
    return <div className="tk" key={`${event.date || day}-${event.title}-${index}`}>
      <span className="tdate">{parts ? <><small>{parts[1]}</small><b>{parts[3]}</b><small>{parts[2]}</small></> : <Icon html={calendarIconHtml} />}</span>
      <div className="tbody"><b>{event.title}</b><span>{time}{event.place && `${time ? ' · ' : ''}${event.place}`}</span>
        {event.add && <a className="gadd" href={event.add} target="_blank" rel="noopener"><Icon html={addIconHtml} /> Add to calendar</a>}
      </div>
    </div>;
  })}</div>;
}

export function CalendarPage({ data, onSelectionChange, onEditEvent, onCheckIn }: {
  data: CalendarData;
  onSelectionChange: (month: number | null, day: string | null) => void;
  onEditEvent: (row: number) => void;
  onCheckIn: () => void;
}) {
  const now = new Date();
  const [month, setMonth] = useState(() => data.initialMonth == null ? new Date(now.getFullYear(), now.getMonth(), 1).getTime() : data.initialMonth);
  const [selected, setSelected] = useState(() => data.initialDay || keyOf(now));
  const monthDate = new Date(month);
  const year = monthDate.getFullYear(), monthIndex = monthDate.getMonth();
  const first = (monthDate.getDay() + 6) % 7;
  const last = new Date(year, monthIndex + 1, 0).getDate();
  const today = keyOf(now);
  const dated = data.events.map(event => ({ event, date: dateOf(event) })).filter((entry): entry is { event: CalendarEvent; date: Date } => !!entry.date);
  const eventsOn = dated.filter(entry => keyOf(entry.date) === selected).map(entry => entry.event);
  const upcoming = dated.filter(entry => keyOf(entry.date) >= today).sort((a, b) => a.date.getTime() - b.date.getTime()).map(entry => entry.event);
  const agenda = upcoming.slice(0, 3);
  const selectedBelow = eventsOn.filter(event => !agenda.includes(event));
  const selectedDate = new Date(`${selected}T12:00:00`);
  const selectedLabel = Number.isNaN(selectedDate.getTime()) ? 'Selected day' : selectedDate.toLocaleDateString('en-PH', { weekday: 'long', month: 'long', day: 'numeric', year: 'numeric' });

  function changeMonth(value: number | 'today') {
    if (value === 'today') {
      const next = new Date(now.getFullYear(), now.getMonth(), 1).getTime();
      setMonth(next); setSelected(today); onSelectionChange(next, null);
    } else {
      const next = new Date(year, monthIndex + value, 1).getTime();
      setMonth(next); setSelected(today); onSelectionChange(next, null);
    }
  }
  function changeDay(day: string) { setSelected(day); onSelectionChange(month, day); }

  return <div className="react-page">
    {data.roleChipHtml && <div dangerouslySetInnerHTML={{ __html: data.roleChipHtml }} />}
    <div className="ph"><div className="pagehero"><div className="grow"><h1>Calendar</h1><p className="herosub">START events and schedules</p></div></div></div>
    {data.lastDayCheckIn && <div className="card" role="status" style={{ background: '#FFF6BF', border: '2px solid #E0B800' }}>
      <b>Last day: check-in closes at 11:59 PM.</b> <button className="pillbtn sm" type="button" onClick={onCheckIn}>Check in now</button>
    </div>}
    {upcoming.length ? <section className="event-agenda" aria-label="Next START events"><h2>Next START events</h2>
      <EventCards events={agenda} addIconHtml={data.addIconHtml} calendarIconHtml={data.calendarIconHtml} /></section>
      : <div className="event-agenda-empty"><strong>No upcoming START events</strong><p>Check the calendar for earlier events or come back for new dates.</p></div>}
    {data.managedEvents && <div className="card"><div className="rrdb-head"><h2>Manage events</h2>
      <button className="pillbtn sm" type="button" onClick={() => onEditEvent(0)}>Add event</button></div>
      {data.managedEvents.length ? <div className="tablebox"><table className="stack"><thead><tr><th>Date</th><th>Title</th><th>Audience</th><th>Repeat</th><th></th></tr></thead>
        <tbody>{data.managedEvents.map(event => <tr key={event.row}><td data-l="Date">{niceDate(event.date)}</td><td data-l="Title">{event.title}</td>
          <td data-l="Audience">{event.who}</td><td data-l="Repeat">{event.rep || 'Never'}</td>
          <td><button className="pillbtn light sm" type="button" onClick={() => onEditEvent(event.row)}>Edit</button></td></tr>)}</tbody></table></div>
        : <p className="muted">No events recorded yet.</p>}</div>}
    <div className="card startcal"><div className="startcal-head"><h2>{monthDate.toLocaleDateString('en-PH', { month: 'long', year: 'numeric' })}</h2>
      <div className="startcal-controls"><button type="button" onClick={() => changeMonth(-1)} aria-label="Previous month">‹</button>
        <button type="button" onClick={() => changeMonth('today')}>Today</button>
        <button type="button" onClick={() => changeMonth(1)} aria-label="Next month">›</button></div></div>
      <div className="startcal-grid">{weekdays.map(day => <div className="startcal-dayname" key={day}>{day}</div>)}
        {Array.from({ length: first }, (_, index) => <span key={`blank-${index}`} />)}
        {Array.from({ length: last }, (_, index) => {
          const date = new Date(year, monthIndex, index + 1), key = keyOf(date);
          const hasEvent = dated.some(entry => keyOf(entry.date) === key);
          return <button type="button" key={key} className={`startcal-date${key === today ? ' today' : ''}`} aria-pressed={key === selected}
            aria-label={`${key === today ? 'Today, ' : ''}${date.toDateString()}${hasEvent ? ', START event' : ''}`} onClick={() => changeDay(key)}>
            {index + 1}{hasEvent && <i aria-hidden="true" />}
          </button>;
        })}</div>
      <div className="startcal-selection">{selectedLabel}</div>
      {selectedBelow.length ? <EventCards events={selectedBelow} addIconHtml={data.addIconHtml} calendarIconHtml={data.calendarIconHtml} />
        : eventsOn.length ? <p className="muted sm">Events for this day are listed above.</p>
          : <p className="muted sm">No START events scheduled for this day.</p>}
    </div>
    {!!data.calendars.length && <div className="card"><h2>Google Calendar</h2><div className="cals">{data.calendars.map(calendar =>
      <a key={calendar.url} className="pillbtn light sm" style={{ boxShadow: 'var(--shadow)' }} href={calendar.url} target="_blank" rel="noopener"><Icon html={data.calendarIconHtml} /> {calendar.name}</a>)}</div></div>}
  </div>;
}

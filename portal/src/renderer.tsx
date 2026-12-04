import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { flushSync } from 'react-dom';
import './api';
import { RanksPage, type RanksPageData } from './RanksPage';
import { RewardsDialog } from './RewardsDialog';
import { CalendarPage, type CalendarData } from './CalendarPage';
import { EventEditor, type EventEditorOptions } from './EventEditor';
import { MePage, type MePageData } from './MePage';
import { DiagnosticsPage, type DiagnosticsData } from './DiagnosticsPage';
import { SettingsPage, type SettingsData } from './SettingsPage';
import { OutreachPage, type OutreachData } from './OutreachPage';
import { HomePage, type HomePageData } from './HomePage';
import { SchoolsPage, type SchoolsData } from './SchoolsPage';
import { OverviewPage, type OverviewData } from './OverviewPage';
import { ScholarsPage, type ScholarsData } from './ScholarsPage';
import { LeadPage, type LeadData } from './LeadPage';
import { JourneyPage, type JourneyData } from './JourneyPage';
import { PasswordDialog } from './PasswordDialog';
import { AuthPage, type AuthData } from './AuthPage';
import { CheckinDialog, type CheckinOptions } from './CheckinDialog';
import { DailyDialog, type DailyOptions } from './DailyDialog';
import { PointsDialog } from './PointsDialog';

export interface Destination {
  id: string;
  label: string;
  iconHtml: string;
  dot?: boolean;
}

type Renderer = {
  render(markup: string): void;
  renderRanks(data: RanksPageData, onCheckIn: () => void): void;
  renderCalendar(data: CalendarData, onSelectionChange: (month: number | null, day: string | null) => void, onEditEvent: (row: number) => void, onCheckIn: () => void): void;
  renderMe(data: MePageData, onAction: (id: string) => void): void;
  renderDiagnostics(data: DiagnosticsData, onRefresh: () => void, onCheckIn: () => void): void;
  renderSettings(data: SettingsData, onSaved: (message: string) => void, onCheckIn: () => void): void;
  renderOutreach(data: OutreachData, onSaved: (message: string) => void, onCheckIn: () => void): void;
  renderHome(data: HomePageData, onCheckIn: () => void, onSendPending: () => void, onDaily: () => void, onNavigate: (id: string) => void): void;
  renderSchools(data: SchoolsData, onSaved: (message: string) => void, onCheckIn: () => void): void;
  renderOverview(data: OverviewData, onRefresh: () => void, onNotice: (message: string, tone: 'ok' | 'warn') => void, onCheckIn: () => void): void;
  renderScholars(data: ScholarsData, onRefresh: (message: string) => void, onCheckIn: () => void): void;
  renderLead(data: LeadData, onSelect: (index: number) => void, onAction: (action: string, payload: Record<string, unknown>) => Promise<void>, onCheckIn: () => void): void;
  renderJourney(data: JourneyData, onCheckIn: () => void, onDaily: (day?: string) => void, onRewards: () => void,
    onPoints: () => void, onHome: () => void): void;
  renderNavigation(items: Destination[], active: string, bottomIds: string[], navigate: (id: string) => void): void;
  clearNavigation(): void;
  openRewards(token: string, onNotice: (message: string, tone: 'ok' | 'warn') => void): void;
  openEventEditor(options: EventEditorOptions, onSaved: (message: string) => void): void;
  openPassword(token: string, onToken: (token: string) => void, onSignedOut: () => void): void;
  renderAuth(data: AuthData, onAuthenticated: (token: string) => void, onRememberEmail: (email: string) => void): void;
  openCheckin(options: CheckinOptions, onClose: () => void, onSuccess: (member?: Record<string, unknown>, already?: boolean) => void,
    onOffline: (answers: Record<string, unknown>) => boolean, onSignedOut: () => void, onPracticeDone: () => void): void;
  closeCheckin(): void;
  openDaily(options: DailyOptions, onClose: (refresh?: boolean) => void, onNotice: (message: string, tone?: 'warn' | 'ok') => void,
    onCheckin: () => void, onSaved: (member?: Record<string, unknown>) => void, onSignedOut: () => void): void;
  openPoints(logoHtml: string): void;
};

declare global {
  interface Window { START_REACT_RENDERER?: Renderer }
}

const host = document.getElementById('app');
if (!host) throw new Error('START portal root is missing');
const root = createRoot(host);
let legacyViewRevision = 0;
const sideHost = document.getElementById('nav');
const bottomHost = document.getElementById('nav2');
if (!sideHost || !bottomHost) throw new Error('START navigation roots are missing');
const sideRoot = createRoot(sideHost);
const bottomRoot = createRoot(bottomHost);
let rewardRoot: Root | null = null;
let rewardHost: HTMLElement | null = null;
let eventRoot: Root | null = null;
let eventHost: HTMLElement | null = null;
let passwordRoot: Root | null = null;
let passwordHost: HTMLElement | null = null;
let checkinRoot: Root | null = null;
let checkinHost: HTMLElement | null = null;
let dailyRoot: Root | null = null;
let dailyHost: HTMLElement | null = null;
let pointsRoot: Root | null = null;
let pointsHost: HTMLElement | null = null;

function closeRewards() {
  rewardRoot?.unmount();
  rewardHost?.remove();
  rewardRoot = null;
  rewardHost = null;
}
function closeEventEditor() {
  eventRoot?.unmount();
  eventHost?.remove();
  eventRoot = null;
  eventHost = null;
}
function closePassword() {
  passwordRoot?.unmount();
  passwordHost?.remove();
  passwordRoot = null;
  passwordHost = null;
}
function closeCheckin() {
  checkinRoot?.unmount();
  checkinHost?.remove();
  checkinRoot = null;
  checkinHost = null;
}
function closeDaily() {
  dailyRoot?.unmount();
  dailyHost?.remove();
  dailyRoot = null;
  dailyHost = null;
}
function closePoints() {
  pointsRoot?.unmount();
  pointsHost?.remove();
  pointsRoot = null;
  pointsHost = null;
}

function PortalPage({ markup }: { markup: string }) {
  return <div className="react-page" dangerouslySetInnerHTML={{ __html: markup }} />;
}

function Navigation({ items, active, navigate }: {
  items: Destination[];
  active: string;
  navigate: (id: string) => void;
}) {
  return <>{items.map(item => <button
    key={item.id}
    className="tab"
    type="button"
    title={item.label}
    data-t={item.id}
    aria-current={item.id === active ? 'page' : undefined}
    onClick={() => navigate(item.id)}
  >
    <span className="ic" dangerouslySetInnerHTML={{ __html: item.iconHtml }} />
    <span>{item.label}</span>
    {item.dot && <span className="dot" />}
  </button>)}</>;
}

window.START_REACT_RENDERER = {
  renderAuth(data, onAuthenticated, onRememberEmail) {
    host.dataset.renderer = 'react';
    flushSync(() => root.render(<AuthPage data={data} onAuthenticated={onAuthenticated} onRememberEmail={onRememberEmail} />));
  },
  render(markup) {
    // Existing event wiring expects the new page to be in the DOM before it runs.
    // Remount each legacy page: the old app() always replaced innerHTML, even for identical markup.
    host.dataset.renderer = 'react';
    flushSync(() => root.render(<PortalPage key={++legacyViewRevision} markup={markup} />));
  },
  renderRanks(data, onCheckIn) {
    host.dataset.renderer = 'react';
    flushSync(() => root.render(<RanksPage data={data} onCheckIn={onCheckIn} />));
  },
  renderCalendar(data, onSelectionChange, onEditEvent, onCheckIn) {
    host.dataset.renderer = 'react';
    flushSync(() => root.render(<CalendarPage data={data} onSelectionChange={onSelectionChange} onEditEvent={onEditEvent} onCheckIn={onCheckIn} />));
  },
  renderMe(data, onAction) {
    host.dataset.renderer = 'react';
    flushSync(() => root.render(<MePage data={data} onAction={onAction} />));
  },
  renderDiagnostics(data, onRefresh, onCheckIn) {
    host.dataset.renderer = 'react';
    flushSync(() => root.render(<DiagnosticsPage data={data} onRefresh={onRefresh} onCheckIn={onCheckIn} />));
  },
  renderSettings(data, onSaved, onCheckIn) {
    host.dataset.renderer = 'react';
    flushSync(() => root.render(<SettingsPage data={data} onSaved={onSaved} onCheckIn={onCheckIn} />));
  },
  renderOutreach(data, onSaved, onCheckIn) {
    host.dataset.renderer = 'react';
    flushSync(() => root.render(<OutreachPage data={data} onSaved={onSaved} onCheckIn={onCheckIn} />));
  },
  renderHome(data, onCheckIn, onSendPending, onDaily, onNavigate) {
    host.dataset.renderer = 'react';
    flushSync(() => root.render(<HomePage data={data} onCheckIn={onCheckIn} onSendPending={onSendPending} onDaily={onDaily} onNavigate={onNavigate} />));
  },
  renderSchools(data, onSaved, onCheckIn) {
    host.dataset.renderer = 'react';
    flushSync(() => root.render(<SchoolsPage data={data} onSaved={onSaved} onCheckIn={onCheckIn} />));
  },
  renderOverview(data, onRefresh, onNotice, onCheckIn) {
    host.dataset.renderer = 'react';
    flushSync(() => root.render(<OverviewPage data={data} onRefresh={onRefresh} onNotice={onNotice} onCheckIn={onCheckIn} />));
  },
  renderScholars(data, onRefresh, onCheckIn) {
    host.dataset.renderer = 'react';
    flushSync(() => root.render(<ScholarsPage data={data} onRefresh={onRefresh} onCheckIn={onCheckIn} />));
  },
  renderLead(data, onSelect, onAction, onCheckIn) {
    host.dataset.renderer = 'react';
    flushSync(() => root.render(<LeadPage key={data.school.school} data={data} onSelect={onSelect} onAction={onAction} onCheckIn={onCheckIn} />));
  },
  renderJourney(data, onCheckIn, onDaily, onRewards, onPoints, onHome) {
    host.dataset.renderer = 'react';
    flushSync(() => root.render(<JourneyPage data={data} onCheckIn={onCheckIn} onDaily={onDaily} onRewards={onRewards} onPoints={onPoints} onHome={onHome} />));
  },
  renderNavigation(items, active, bottomIds, navigate) {
    const bottom = bottomIds.map(id => items.find(item => item.id === id)).filter((item): item is Destination => !!item);
    flushSync(() => {
      sideRoot.render(<Navigation items={items} active={active} navigate={navigate} />);
      bottomRoot.render(<Navigation items={bottom} active={active} navigate={navigate} />);
    });
  },
  clearNavigation() {
    closeRewards();
    closeEventEditor();
    closePassword();
    closePoints();
    closeCheckin();
    closeDaily();
    flushSync(() => {
      sideRoot.render(null);
      bottomRoot.render(null);
    });
  },
  openCheckin(options, onClose, onSuccess, onOffline, onSignedOut, onPracticeDone) {
    if (checkinRoot) return;
    checkinHost = document.createElement('div');
    document.body.appendChild(checkinHost);
    checkinRoot = createRoot(checkinHost);
    checkinRoot.render(<CheckinDialog options={options}
      onClose={() => queueMicrotask(() => { closeCheckin(); onClose(); })}
      onSuccess={onSuccess} onOffline={onOffline}
      onSignedOut={() => queueMicrotask(() => { closeCheckin(); onSignedOut(); })}
      onPracticeDone={onPracticeDone} />);
  },
  closeCheckin() { queueMicrotask(closeCheckin); },
  openDaily(options, onClose, onNotice, onCheckin, onSaved, onSignedOut) {
    if (dailyRoot) return;
    dailyHost = document.createElement('div');
    document.body.appendChild(dailyHost);
    dailyRoot = createRoot(dailyHost);
    dailyRoot.render(<DailyDialog options={options}
      onClose={refresh => queueMicrotask(() => { closeDaily(); onClose(refresh); })}
      onNotice={onNotice}
      onCheckin={() => queueMicrotask(() => { closeDaily(); onCheckin(); })}
      onSaved={onSaved}
      onSignedOut={() => queueMicrotask(() => { closeDaily(); onSignedOut(); })} />);
  },
  openPoints(logoHtml) {
    if (pointsRoot) return;
    pointsHost = document.createElement('div');
    document.body.appendChild(pointsHost);
    pointsRoot = createRoot(pointsHost);
    pointsRoot.render(<PointsDialog logoHtml={logoHtml} onClose={() => queueMicrotask(closePoints)} />);
  },
  openRewards(token, onNotice) {
    if (rewardRoot) return;
    rewardHost = document.createElement('div');
    document.body.appendChild(rewardHost);
    rewardRoot = createRoot(rewardHost);
    rewardRoot.render(<RewardsDialog token={token} onNotice={onNotice}
      onClose={() => queueMicrotask(closeRewards)} />);
  },
  openEventEditor(options, onSaved) {
    if (eventRoot) return;
    eventHost = document.createElement('div');
    document.body.appendChild(eventHost);
    eventRoot = createRoot(eventHost);
    eventRoot.render(<EventEditor options={options}
      onClose={() => queueMicrotask(closeEventEditor)}
      onSaved={message => queueMicrotask(() => { closeEventEditor(); onSaved(message); })} />);
  },
  openPassword(token, onToken, onSignedOut) {
    if (passwordRoot) return;
    passwordHost = document.createElement('div');
    document.body.appendChild(passwordHost);
    passwordRoot = createRoot(passwordHost);
    passwordRoot.render(<PasswordDialog token={token} onToken={onToken}
      onSignedOut={() => queueMicrotask(() => { closePassword(); onSignedOut(); })}
      onClose={() => queueMicrotask(closePassword)} />);
  }
};

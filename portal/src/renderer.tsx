import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { flushSync } from 'react-dom';
import './api';
import { RanksPage, type RanksPageData } from './RanksPage';
import { RewardsDialog } from './RewardsDialog';

export interface Destination {
  id: string;
  label: string;
  iconHtml: string;
  dot?: boolean;
}

type Renderer = {
  render(markup: string): void;
  renderRanks(data: RanksPageData, onCheckIn: () => void): void;
  renderNavigation(items: Destination[], active: string, bottomIds: string[], navigate: (id: string) => void): void;
  clearNavigation(): void;
  openRewards(token: string, onNotice: (message: string, tone: 'ok' | 'warn') => void): void;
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

function closeRewards() {
  rewardRoot?.unmount();
  rewardHost?.remove();
  rewardRoot = null;
  rewardHost = null;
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
  renderNavigation(items, active, bottomIds, navigate) {
    const bottom = bottomIds.map(id => items.find(item => item.id === id)).filter((item): item is Destination => !!item);
    flushSync(() => {
      sideRoot.render(<Navigation items={items} active={active} navigate={navigate} />);
      bottomRoot.render(<Navigation items={bottom} active={active} navigate={navigate} />);
    });
  },
  clearNavigation() {
    closeRewards();
    flushSync(() => {
      sideRoot.render(null);
      bottomRoot.render(null);
    });
  },
  openRewards(token, onNotice) {
    if (rewardRoot) return;
    rewardHost = document.createElement('div');
    document.body.appendChild(rewardHost);
    rewardRoot = createRoot(rewardHost);
    rewardRoot.render(<RewardsDialog token={token} onNotice={onNotice}
      onClose={() => queueMicrotask(closeRewards)} />);
  }
};

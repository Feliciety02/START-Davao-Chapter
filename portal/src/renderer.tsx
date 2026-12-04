import { createRoot } from 'react-dom/client';
import { flushSync } from 'react-dom';

type Renderer = { render(markup: string): void };

declare global {
  interface Window { START_REACT_RENDERER?: Renderer }
}

const host = document.getElementById('app');
if (!host) throw new Error('START portal root is missing');
const root = createRoot(host);

function PortalPage({ markup }: { markup: string }) {
  return <div className="react-page" dangerouslySetInnerHTML={{ __html: markup }} />;
}

window.START_REACT_RENDERER = {
  render(markup) {
    // Existing event wiring expects the new page to be in the DOM before it runs.
    host.dataset.renderer = 'react';
    flushSync(() => root.render(<PortalPage markup={markup} />));
  }
};

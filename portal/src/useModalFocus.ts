import { useEffect, useRef, type RefObject } from 'react';

const focusable = 'button:not([disabled]), a[href], input:not([disabled]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex="-1"])';

export function useModalFocus(root: RefObject<HTMLElement | null>, onEscape: () => void) {
  const escape = useRef(onEscape);
  escape.current = onEscape;
  useEffect(() => {
    const previous = document.activeElement instanceof HTMLElement ? document.activeElement : null;
    const node = root.current;
    node?.querySelector<HTMLElement>(focusable)?.focus();
    function keydown(event: KeyboardEvent) {
      const host = root.current;
      if (!host) return;
      if (event.key === 'Escape') { event.preventDefault(); escape.current(); return; }
      if (event.key !== 'Tab') return;
      const modal = host.querySelector<HTMLElement>('[role="alertdialog"]') || host;
      const items = [...modal.querySelectorAll<HTMLElement>(focusable)].filter(item => item.getClientRects().length > 0);
      if (!items.length) { event.preventDefault(); return; }
      const first = items[0], last = items[items.length - 1];
      if (event.shiftKey && (document.activeElement === first || !modal.contains(document.activeElement))) {
        event.preventDefault(); last.focus();
      } else if (!event.shiftKey && (document.activeElement === last || !modal.contains(document.activeElement))) {
        event.preventDefault(); first.focus();
      }
    }
    document.addEventListener('keydown', keydown);
    return () => { document.removeEventListener('keydown', keydown); previous?.focus(); };
  }, [root]);
}

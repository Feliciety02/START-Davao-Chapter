import { useRef } from 'react';
import { useModalFocus } from './useModalFocus';

export function PointsDialog({ logoHtml, onClose }: { logoHtml: string; onClose: () => void }) {
  const dialogRef = useRef<HTMLDivElement>(null);
  useModalFocus(dialogRef, onClose);
  const items = [
    ['Weekly check-in', '50 XP, +10 for each START event you joined. The biggest reward of the week.'],
    ["Today’s brain break", '3 stars 10 XP · 2 stars 6 · 1 star 3. Same for every game.'],
    ['Catch-up (a missed brain break)', '3 stars 4 XP · 2 stars 2 · 1 star 1. Play it from your Journey map. No day-streak credit, and opening it starts it.'],
    ['Stars', 'Word scramble: solved = 3. Odd one out and number pattern: 1 per right round. Memory pairs: all found in few moves = 3, all found = 2, half = 1.'],
    ['Check-in days', 'Due by 11:59 PM. A missed check-in day stays closed: it cannot be answered later.'],
    ['Rewards', 'Request a reward with available XP. Your RR approves or declines the request.']
  ];
  return <div ref={dialogRef} className="overlay" onMouseDown={event => { if (event.target === event.currentTarget) onClose(); }}>
    <div className="sure pointshelp" role="dialog" aria-modal="true" aria-label="How points work">
      <span dangerouslySetInnerHTML={{ __html: logoHtml }} /><h2>How points work</h2>
      <ul className="phl">{items.map(([title, description]) => <li key={title}><b>{title}</b><span>{description}</span></li>)}</ul>
      <div className="actions" style={{ justifyContent: 'center' }}><button className="pillbtn" id="phok" type="button" onClick={onClose}>Got it</button></div>
    </div>
  </div>;
}

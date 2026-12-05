import { useRef, useState, type CSSProperties } from 'react';
import type { CheckinQuestion } from './CheckinDialog';

const moods = [
  { word: 'Need support', bg: '#12203A', ink: '#FFDD00', x: 0, y: 5 },
  { word: 'Tough', bg: '#CFE3F7', ink: '#12203A', x: -5, y: -3 },
  { word: 'Good', bg: '#7CCBFF', ink: '#12203A', x: 3, y: 0 },
  { word: 'Great', bg: '#FFDD00', ink: '#12203A', x: 0, y: -5 }
];

export function MoodCard({ question, value, onChoose }: {
  question: CheckinQuestion; value: string; onChoose: (choice: string) => void;
}) {
  const choices = question.choices || [];
  const picked = choices.indexOf(value);
  const selected = picked < 0 ? -1 : choices.length - 1 - picked;
  const [slider, setSlider] = useState((selected < 0 ? 2 : selected) * 100);
  const touched = useRef(false);
  const position = Math.max(0, Math.min(3, Math.round(slider / 100)));
  const mood = moods[position];
  function choosePosition(next: number) {
    const position = Math.max(0, Math.min(3, next));
    setSlider(position * 100);
    touched.current = false;
    const choice = choices[choices.length - 1 - position];
    if (choice) onChoose(choice);
  }
  const eye = (cx: number) => <g className="eye" key={cx}><circle cx={cx} cy="80" r="27" fill="url(#eyeg)" stroke="#12203A" strokeOpacity=".15" strokeWidth="2" />
    <g className="pupil"><circle cx={cx} cy="80" r="9" fill="#12203A" /><circle cx={cx + 3} cy="76" r="3" fill="#fff" /></g></g>;
  return <div className={`moodcard${selected < 0 ? ' idle' : ''}`} id="moodc" data-p={position}
    style={{ '--bg': mood.bg, '--ink': mood.ink } as CSSProperties}>
    <svg className="mface" viewBox="0 0 200 170" aria-hidden="true"><defs><radialGradient id="eyeg" cx="40%" cy="35%" r="70%">
      <stop offset="0" stopColor="#fff" /><stop offset=".75" stopColor="#F1F5FB" /><stop offset="1" stopColor="#C9D6E6" /></radialGradient></defs>
      <g className="eyes" style={{ transform: `translate(${mood.x}px, ${mood.y}px)` }}>{eye(62)}{eye(138)}</g>
      <g className="mm m0"><rect x="70" y="128" width="60" height="22" rx="11" fill="#12203A" stroke="#FF8FA3" strokeWidth="5" />
        <path d="M80 139h40" stroke="#fff" strokeWidth="7" strokeDasharray="6 3" /></g>
      <g className="mm m1"><rect x="90" y="122" width="20" height="34" rx="10" fill="#12203A" stroke="#FF8FA3" strokeWidth="5" /></g>
      <g className="mm m2"><path d="M72 130q28 22 56 0" fill="none" stroke="#12203A" strokeWidth="9" strokeLinecap="round" /></g>
      <g className="mm m3"><path d="M66 124h68q0 34-34 34t-34-34z" fill="#12203A" stroke="#FF8FA3" strokeWidth="5" strokeLinejoin="round" />
        <path d="M76 128h48" stroke="#fff" strokeWidth="6" strokeLinecap="round" /></g></svg>
    <div className="mpanel"><input type="range" id="moodr" min="0" max="300" step="1" value={slider} aria-label={question.title}
      onChange={event => { touched.current = true; setSlider(Number(event.target.value)); }}
      onPointerUp={event => choosePosition(Math.round(Number(event.currentTarget.value) / 100))}
      onKeyUp={event => choosePosition(Math.round(Number(event.currentTarget.value) / 100))}
      onBlur={event => { if (touched.current) choosePosition(Math.round(Number(event.currentTarget.value) / 100)); }} />
      <div className="mticks"><i /><b /><b /><i /><b /><b /><i /><b /><b /><i /></div>
      <div className="mstops">{moods.map((item, position) => {
        const index = choices.length - 1 - position;
        return <button key={item.word} className="choice mstop" data-j={index} type="button" aria-pressed={selected === position}
          title={choices[index] || item.word} onClick={() => choosePosition(position)}>{item.word}</button>;
      })}</div></div>
  </div>;
}

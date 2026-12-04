export interface RankItem {
  name: string;
  rank: number;
  rate: number;
  answered: number;
  members: number;
  streak: number;
  stars: number;
  me: boolean;
  small: boolean;
  badgeHtml: string;
  podiumBadgeHtml: string;
}

export interface RanksPageData {
  items: RankItem[];
  minimumMembers: number;
  hiddenCount: number;
  canCheckIn: boolean;
  roleChipHtml: string;
  flameIconHtml: string;
  starIconHtml: string;
}

const ordinal: Record<number, string> = { 1: 'first', 2: 'second', 3: 'third' };

function Art({ html, className }: { html: string; className?: string }) {
  return <span className={className} dangerouslySetInnerHTML={{ __html: html }} />;
}

export function RanksPage({ data, onCheckIn }: { data: RanksPageData; onCheckIn: () => void }) {
  const top = data.items.filter(item => item.rank >= 1 && item.rank <= 3);
  const mine = data.items.find(item => item.me && item.small);
  const needed = mine ? Math.max(0, data.minimumMembers - mine.members) : 0;
  return <div className="react-page">
    {data.roleChipHtml && <div dangerouslySetInnerHTML={{ __html: data.roleChipHtml }} />}
    <header className="rank-pagehead"><h1>School ranks</h1><p>Members who checked in this week</p></header>
    {mine && <div className="rank-guidance">
      <strong>{needed} more eligible {needed === 1 ? 'member' : 'members'} needed for {mine.name} to enter the rankings</strong>
      <p>Ask eligible START scholars at your school to register. Check-ins count toward your school once it has {data.minimumMembers} members.</p>
      {data.canCheckIn && <button className="pillbtn sm" type="button" onClick={onCheckIn}>Check in this week</button>}
    </div>}
    <section className="rank-stage" aria-label="This week's top schools">
      {top.length ? <div className="rank-podium">{top.map(item =>
        <div key={item.name} className={`rank-pod ${ordinal[item.rank]}${item.me ? ' me' : ''}`}
          role="group" aria-label={`Rank ${item.rank}: ${item.name}, ${item.rate} percent, ${item.answered} of ${item.members} members checked in`}>
          <span className="rank-pod-mark" aria-hidden="true">
            <Art html={item.podiumBadgeHtml} />
            {item.rank === 1 && <Art className="rank-star" html={data.starIconHtml} />}
          </span>
          <b className="rank-pod-name">{item.name}</b>
          <strong className="rank-pod-score">{item.rate}%</strong>
          <span className="rank-pod-base" aria-hidden="true">{item.rank}</span>
        </div>)}</div>
        : <div className="rank-stage-empty">The podium opens when a school has at least {data.minimumMembers} members.</div>}
    </section>
    <section className="card rank-board" aria-label="School standings">
      {data.items.length ? <ol className="rank-list">{data.items.map(item => {
        const rate = Math.max(0, Math.min(100, item.rate));
        return <li key={item.name} className={`rank-item${item.me ? ' me' : ''}${item.small ? ' small' : ''}${item.rank >= 1 && item.rank <= 3 ? ` place-${item.rank}` : ''}`}>
          <span className="rank-position">{item.rank || '—'}</span>
          <div className="rank-detail"><div className="rank-school"><Art html={item.badgeHtml} /><b className="rank-school-name">{item.name}{item.me && <em>Your school</em>}</b></div>
            {item.small ? <small>Needs {data.minimumMembers} members to enter the rankings</small>
              : <div className="rank-progress" role="meter" aria-label={`${item.name} check-in rate`} aria-valuemin={0} aria-valuemax={100} aria-valuenow={rate}><i style={{ width: `${rate}%` }} /></div>}
          </div>
          <strong className="rank-metrics">{item.small ? `${item.answered}/${item.members}` : `${item.rate}%`}</strong>
          <span className="rank-streak" title={`${item.streak} week streak`}><Art html={data.flameIconHtml} />{item.streak}</span>
          {!!item.stars && <span className="rank-stars" title="Brain-break stars this week"><Art html={data.starIconHtml} />{item.stars}</span>}
        </li>;
      })}</ol> : <p className="muted sm">Schools will appear here once they join the tracker.</p>}
      {!!data.hiddenCount && <p className="muted sm rank-board-foot">This view shows the top three schools and your school. {data.hiddenCount} other {data.hiddenCount === 1 ? 'school is' : 'schools are'} hidden.</p>}
    </section>
  </div>;
}

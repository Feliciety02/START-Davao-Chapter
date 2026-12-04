export interface MeBadge {
  name: string;
  desc: string;
  tier: string;
  iconHtml: string;
  got: boolean;
  need: number;
  now: number;
}
export interface MeGame {
  xp: number;
  level: { n: number; title: string; to: number; next: string; pct: number };
  checkins: number;
  best: number;
  events: number;
  dayStreak: number;
  badges: MeBadge[];
}
export interface MeLink {
  id: string;
  title: string;
  description: string;
  iconHtml: string;
  href?: string;
}
export interface MePageData {
  name: string;
  email: string;
  initials: string;
  roles: { label: string; kind: 'rr' | 'lead' | 'mem'; iconHtml: string }[];
  game?: MeGame;
  more: MeLink[];
  tools: MeLink[];
  help: MeLink[];
  canManageAccount: boolean;
  about: string;
  roleChipHtml: string;
  lastDayCheckIn: boolean;
  icons: Record<string, string>;
}

function Icon({ html }: { html: string }) { return <span dangerouslySetInnerHTML={{ __html: html }} />; }
function ActionRow({ row, onAction, icons, tone }: {
  row: MeLink; onAction: (id: string) => void; icons: Record<string, string>; tone?: string;
}) {
  const body = <><span className="mic"><Icon html={row.iconHtml} /></span><span className="mtx"><b>{row.title}</b>
    {row.description && <small>{row.description}</small>}</span><span className="mchev"><Icon html={icons[row.href ? 'external' : 'arrow']} /></span></>;
  return row.href ? <a className={`mrow${tone ? ` ${tone}` : ''}`} href={row.href} target={row.href.startsWith('mailto:') ? undefined : '_blank'}
    rel={row.href.startsWith('mailto:') ? undefined : 'noopener'}>{body}</a>
    : <button type="button" data-me-action={row.id} className={`mrow${tone ? ` ${tone}` : ''}`} onClick={() => onAction(row.id)}>{body}</button>;
}
function Section({ title, rows, onAction, icons }: {
  title: string; rows: MeLink[]; onAction: (id: string) => void; icons: Record<string, string>;
}) {
  return rows.length ? <section className="msec"><h3>{title}</h3><div className="mlist">{rows.map(row =>
    <ActionRow key={row.id} row={row} onAction={onAction} icons={icons} tone={row.id === 'sign-out' ? 'out' : undefined} />)}</div></section> : null;
}
function Metric({ label, value, tone, iconHtml }: { label: string; value: number; tone: string; iconHtml: string }) {
  return <div className={`mk ${tone}`}><i><Icon html={iconHtml} /></i><b>{value}</b><small>{label}</small></div>;
}

export function MePage({ data, onAction }: { data: MePageData; onAction: (id: string) => void }) {
  const game = data.game;
  const earned = game?.badges.filter(badge => badge.got).length || 0;
  const account: MeLink[] = data.canManageAccount ? [
    { id: 'change-password', title: 'Change password', description: 'Use a new password on every device', iconHtml: data.icons.key },
    { id: 'sign-out-all', title: 'Sign out of all devices', description: 'If you used START on a shared computer', iconHtml: data.icons.devices },
    { id: 'sign-out', title: 'Sign out', description: 'Only on this device', iconHtml: data.icons.logout }
  ] : [];
  return <div className="react-page">
    {data.roleChipHtml && <div dangerouslySetInnerHTML={{ __html: data.roleChipHtml }} />}
    <div className="ph"><div className="pagehero"><div className="grow"><h1>Me</h1></div></div></div>
    {data.lastDayCheckIn && <div className="card" role="status" style={{ background: '#FFF6BF', border: '2px solid #E0B800' }}>
      <b>Last day: check-in closes at 11:59 PM.</b> <button className="pillbtn sm" type="button" onClick={() => onAction('check-in')}>Check in now</button>
    </div>}
    <div className="mewrap"><div className="mecol">
      <div className="card mehead me-profile-card"><span className="avwrap"><span className="av big">{data.initials}</span></span><div className="grow">
        <h2 style={{ margin: 0 }}>{data.name}</h2><div className="muted">{data.email}</div>
        <div className="mroles">{data.roles.map((role, index) => <span key={`${role.kind}-${index}`} className={`mrole r-${role.kind}`}>
          <Icon html={role.iconHtml} /> {role.label}</span>)}</div>
        {game && <><div className="lvline"><Icon html={data.icons.shield} /> Level {game.level.n} · {game.level.title}</div>
          <div className="xpbar"><i><s style={{ width: `${Math.max(0, Math.min(100, game.level.pct))}%` }} /></i><div className="xpl">
            <span>{game.xp} XP</span><span>{game.level.to ? `${game.level.to - game.xp} XP to ${game.level.next}` : 'Top level!'}</span>
          </div></div></>}
      </div></div>
      {game && <div className="kgrid c4">
        <Metric label="Check-ins" value={game.checkins} tone="k-sky" iconHtml={data.icons.check} />
        <Metric label="Best streak" value={game.best} tone="k-navy" iconHtml={data.icons.flame} />
        <Metric label="Events" value={game.events} tone="k-sun" iconHtml={data.icons.events} />
        <Metric label="Day streak" value={game.dayStreak} tone="k-blue" iconHtml={data.icons.bolt} />
      </div>}
      {!!data.more.length && <div className="phoneonly"><Section title="More pages" rows={data.more} onAction={onAction} icons={data.icons} /></div>}
      <Section title="Help" rows={data.help} onAction={onAction} icons={data.icons} />
    </div><div className="mecol">
      {game && <section className="msec"><h3>Progress</h3><div className="mlist"><details className="mbadges"><summary className="mrow">
        <span className="mic"><Icon html={data.icons.shield} /></span><span className="mtx"><b>Badges</b>
          <small>{earned} of {game.badges.length} unlocked · tap to see them all</small></span><span className="mchev"><Icon html={data.icons.arrow} /></span>
      </summary><div className="badges">{game.badges.map(badge => {
        const progress = Math.max(0, Math.min(100, Math.round(100 * badge.now / Math.max(1, badge.need))));
        return <div key={badge.name} className={`badge3 ${badge.got ? 'got' : 'locked'} t-${badge.tier}`} title={badge.desc}>
          <div className="medal3"><i className="rib" /><div className="hex"><Icon html={badge.iconHtml} /></div>
            {badge.got ? <em className="shine" /> : <span className="lk"><Icon html={data.icons.lock} /></span>}</div>
          <span className="tier">{badge.tier}</span><b>{badge.name}</b><span>{badge.desc}</span>
          {badge.got ? <span className="won">Unlocked</span> : <><div className="bprog"><i style={{ width: `${progress}%` }} /></div><span className="bnum">{badge.now} / {badge.need}</span></>}
        </div>;
      })}</div></details></div></section>}
      <Section title="Tools" rows={data.tools} onAction={onAction} icons={data.icons} />
      <Section title="Account" rows={account} onAction={onAction} icons={data.icons} />
      <p className="mabout">{data.about}</p>
    </div></div>
  </div>;
}

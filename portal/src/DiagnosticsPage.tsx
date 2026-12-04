export interface DiagnosticRow {
  tone: 'ok' | 'warn' | 'bad';
  title: string;
  detail: string;
}
export interface RequestTiming { request: string; ms: number; bytes: number }
export interface DiagnosticsData {
  rows: DiagnosticRow[];
  timings: RequestTiming[];
  trackerUrl: string;
  roleChipHtml: string;
  lastDayCheckIn: boolean;
  icons: { check: string; info: string; siren: string; shield: string };
}
function Icon({ html }: { html: string }) { return <span dangerouslySetInnerHTML={{ __html: html }} />; }

export function DiagnosticsPage({ data, onRefresh, onCheckIn }: {
  data: DiagnosticsData; onRefresh: () => void; onCheckIn: () => void;
}) {
  const bad = data.rows.filter(row => row.tone !== 'ok').length;
  const icon = (tone: DiagnosticRow['tone']) => data.icons[tone === 'bad' ? 'siren' : tone === 'warn' ? 'info' : 'check'];
  return <div className="react-page">
    {data.roleChipHtml && <div dangerouslySetInnerHTML={{ __html: data.roleChipHtml }} />}
    <div className="ph"><div className="pagehero"><div className="grow"><h1>Diagnostics</h1>
      <p className="herosub">Tracker checks and this device's website timings</p></div></div></div>
    {data.lastDayCheckIn && <div className="card" role="status" style={{ background: '#FFF6BF', border: '2px solid #E0B800' }}>
      <b>Last day: check-in closes at 11:59 PM.</b> <button className="pillbtn sm" type="button" onClick={onCheckIn}>Check in now</button>
    </div>}
    <div className="card"><h2>Tracker checks <span className="cnt">{data.rows.length}</span></h2>
      <div className={`diaghead ${bad ? 'dh-warn' : 'dh-ok'}`}><span className="dbub"><Icon html={bad ? data.icons.info : data.icons.shield} /></span>
        <div><b>{bad ? `${bad} ${bad === 1 ? 'thing' : 'things'} to look at` : 'Everything looks good'}</b>
          <div className="muted sm">{bad ? 'Each one says what to do next.' : 'Your tracker passed every check.'}</div></div></div>
      <ul className="list diaglist">{data.rows.map((row, index) => <li key={`${row.title}-${index}`} className={`diag d-${row.tone}`}>
        <span className="dbub"><Icon html={icon(row.tone)} /></span><div className="grow"><b>{row.title}</b>
          {row.detail && <div className="muted sm">{row.detail}</div>}</div>
        <span className={`pill p-${row.tone === 'ok' ? 'green' : row.tone === 'warn' ? 'yellow' : 'red'}`}>
          {row.tone === 'ok' ? 'All good' : row.tone === 'warn' ? 'Look at this' : 'Fix this'}</span>
      </li>)}</ul>
      <button className="pillbtn light sm" type="button" onClick={onRefresh}>Run checks again</button>
    </div>
    <div className="card"><h2>Recent website requests</h2><p className="muted sm">Times include the network and Google Apps Script. No scholar details are recorded.</p>
      <div className="tablebox"><table><thead><tr><th>Request</th><th>Time</th><th>Response</th></tr></thead><tbody>
        {data.timings.map((timing, index) => <tr key={`${timing.request}-${index}`}><td>{timing.request}</td>
          <td>{timing.ms} ms</td><td>{Math.round(timing.bytes / 1024)} KB</td></tr>)}</tbody></table></div>
    </div>
    <div className="card"><h2>Setup</h2><p className="muted sm">The tracker owner runs setup from the Google Sheet so authorization and progress stay visible.</p>
      {data.trackerUrl && <a className="pillbtn light sm" href={data.trackerUrl} target="_blank" rel="noopener">Open tracker</a>}
    </div>
  </div>;
}

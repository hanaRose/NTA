import * as React from 'react';
import { DisplayMode } from '@microsoft/sp-core-library';
import * as ReactDom from 'react-dom';
import { MSGraphClientV3 } from '@microsoft/sp-http';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { ONBOARDING_CLUSTER_COLORS } from '../../services/onboarding/IOnboardingTaskMetrics';
import { load } from './load';
import { headers, IRow, summary } from './report';
import { workbook } from './xlsx';
import s from './ManagerReport.module.scss';

function download(rows:IRow[]):void {
  const link = document.createElement('a');
  link.href = URL.createObjectURL(new Blob([workbook(rows)],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
  link.download = 'NTA-onboarding.xlsx';
  link.click();
  window.setTimeout(()=>URL.revokeObjectURL(link.href),30000);
}

function Dashboard({fetchRows}:{fetchRows:()=>Promise<IRow[]>}):React.ReactElement {
  const [rows,setRows] = React.useState<IRow[]>([]);
  const [message,setMessage] = React.useState('טוען נתונים…');
  const [query,search] = React.useState('');
  const [unit,setUnit] = React.useState('');
  const [status,setStatus] = React.useState('');
  const [selected,select] = React.useState<number>();
  const [revision,refresh] = React.useState(0);
  React.useEffect(()=>{
    let active = true;
    setMessage('טוען נתונים…');
    fetchRows().then(data=>{
      if (active) { setRows(data); setMessage(''); }
    }).catch((error:Error)=>{
      if (active) setMessage('טעינת הדוח נכשלה • '+error.message);
    });
    return ()=>{ active=false; };
  },[fetchRows,revision]);
  const visible = rows.filter(r=>(!unit || r.unit===unit) && (!status || r.status===status)
    && r.name.toLowerCase().includes(query.trim().toLowerCase()));
  const values = summary(visible);
  const labels = ['עובדים במסע','השלמה ממוצעת','עובדים עם משימות באיחור','משימות באיחור בסך הכול'];
  const date = new Intl.DateTimeFormat('he-IL',{timeZone:'Asia/Jerusalem',weekday:'long',day:'numeric',month:'long',year:'numeric'}).format(new Date());
  return <section dir="rtl" className={s.report}>
    <div className={s.wrap}>
      <div className={s.heading}>
        <div>
          <button type="button" className={s.refresh} onClick={()=>refresh(revision+1)} title="רענון הדוח">
            דוחות · נכון ל{date} <span aria-hidden="true">↻</span>
          </button>
          <h2>דוח התקדמות קליטה</h2>
          <p>כל העובדים שנמצאים כרגע במסע 100 הימים. לחיצה על עובד פותחת את הפירוט שלו.</p>
        </div>
        <button type="button" className={s.download} disabled={!!message || !visible.length} onClick={()=>download(visible)}>
          <svg aria-hidden="true" width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
            <path d="M12 3v13m-5-5 5 5 5-5M4 20h16"/>
          </svg>ייצוא לאקסל
        </button>
      </div>
      {message ? <p role="status">{message}</p> : <>
        <div className={s.cards}>{labels.map((label,i)=>
          <div key={label}><strong>{values[i]}{i===1?'%':''}</strong>{label}</div>
        )}</div>
        <div className={s.filters}>
          <label>
            <svg aria-hidden="true" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2">
              <circle cx="10" cy="10" r="7"/><path d="m15 15 6 6"/>
            </svg>
            <input type="search" aria-label="חיפוש עובד" placeholder="חיפוש עובד" value={query} onChange={e=>search(e.target.value)}/>
          </label>
          <select aria-label="יחידה" value={unit} onChange={e=>setUnit(e.target.value)}>
            <option value="">כל היחידות</option>
            {Array.from(new Set(rows.map(r=>r.unit).concat(unit))).filter(Boolean).sort().map(u=><option key={u}>{u}</option>)}
          </select>
          <select aria-label="מצב" value={status} onChange={e=>setStatus(e.target.value)}>
            <option value="">כל המצבים</option><option>בזמן</option><option>באיחור</option><option>מוקפא</option>
          </select>
          {(query || unit || status) && <button type="button" onClick={()=>{search('');setUnit('');setStatus('');}}>ניקוי</button>}
          <span aria-live="polite">{visible.length===1?'עובד אחד':visible.length+' עובדים'}</span>
        </div>
        {!visible.length ? <p>אין עובדים להצגה</p> : <div className={s.grid}>
          <table aria-label="התקדמות קליטה">
            <thead><tr>{headers.map(h=><th key={h} scope="col">{h}</th>)}<th aria-label="פירוט"/></tr></thead>
            <tbody>{visible.map(r=>{
              const open = selected===r.id;
              const toggle = ():void=>select(open?undefined:r.id);
              return <React.Fragment key={r.id}>
                <tr className={s.person} onClick={toggle}>
                  <td><button type="button" aria-expanded={open} onClick={e=>{e.stopPropagation();toggle();}}>
                    <span className={s.avatar} aria-hidden="true">
                      {r.name.split(/\s+/).slice(0,2).map(word=>word.charAt(0)).join('')}
                      {r.email && <img alt="" loading="lazy" src={'/_layouts/15/userphoto.aspx?size=S&accountname='+encodeURIComponent(r.email)}
                        onError={e=>{e.currentTarget.hidden=true;}}/>}
                    </span>
                    <span><bdi>{r.name}</bdi><small>{r.role}</small></span>
                  </button></td>
                  <td>{r.unit}</td><td>{r.date}</td><td><b>{r.day}</b></td>
                  <td><div className={s.progress}><span><i style={{width:r.percent+'%'}}/></span>{Math.round(r.percent)}%</div></td>
                  <td>{r.overdueTaskCount ? <b className={s.late}>{r.overdueTaskCount}</b> : 0}</td>
                  <td><div className={s.clusters}>{r.clusterProgress.map(c=>{
                    const title = c.name+' '+c.completedTasks+'/'+c.totalTasks;
                    return <span key={c.name} title={title} role="img" aria-label={title}>
                      <i style={{background:ONBOARDING_CLUSTER_COLORS[c.name] || '#596284',
                        width:(c.totalTasks?100*c.completedTasks/c.totalTasks:0)+'%'}}/>
                    </span>;
                  })}</div></td>
                  <td><b className={r.status==='באיחור'?s.late:r.status==='בזמן'?s.good:s.frozen}>{r.status}</b></td>
                  <td><svg aria-hidden="true" width="14" height="14" viewBox="0 0 16 16" style={{transform:open?'rotate(-90deg)':'none'}}>
                    <path d="M10 3 5 8l5 5" stroke="currentColor" fill="none" strokeWidth="1.6"/>
                  </svg></td>
                </tr>
                {open && <tr><td colSpan={9} className={s.details}>
                  <strong>הושלמו {r.completedTasks} מתוך {r.totalTasks} משימות</strong>
                  <div>{r.clusterProgress.filter(c=>c.totalTasks>0).map(c=><section key={c.name}>
                    <h4 style={{borderRightColor:ONBOARDING_CLUSTER_COLORS[c.name]}}>{c.name} · <bdi>{c.completedTasks}/{c.totalTasks}</bdi></h4>
                    {c.milestones?.slice().sort((a,b)=>a.day-b.day).map(t=><div key={t.id}>
                      <span>יום {t.day} · {t.title}</span>
                      <b className={t.isCompleted?s.good:t.day<r.day?s.late:s.frozen}>
                        {t.isCompleted?'הושלמה':t.day<r.day?'באיחור':t.day===r.day?'להיום':'עתידית'}
                      </b>
                    </div>)}
                  </section>)}</div>
                </td></tr>}
              </React.Fragment>;
            })}</tbody>
          </table>
        </div>}
      </>}
    </div>
  </section>;
}

export default class ManagerReportWebPart extends BaseClientSideWebPart<Record<string,never>> {
  private _loadRows = async (): Promise<IRow[]> => {
    const graphClient: MSGraphClientV3 = await this.context.msGraphClientFactory.getClient('3');
    return load(
      this.context.spHttpClient,
      this.context.pageContext.web.absoluteUrl,
      graphClient
    );
  };

  private _syncReportLayout(mode: DisplayMode): void {
    const page = window.location.pathname;
    const params = new URLSearchParams(window.location.search);
    const fullPage = mode === DisplayMode.Read &&
      /\/SitePages\/ManagerDashboard\.aspx$/i.test(page) &&
      params.get('ntaChrome') !== '1' &&
      (params.get('Mode') || params.get('mode') || '').toLowerCase() !== 'edit';
    if (fullPage) {
      this.domElement.setAttribute('data-nta-report-view', 'full');
    } else {
      this.domElement.removeAttribute('data-nta-report-view');
    }
  }

  protected onDisplayModeChanged(mode: DisplayMode): void {
    super.onDisplayModeChanged(mode);
    this._syncReportLayout(mode);
  }

  public render():void {
    this._syncReportLayout(this.displayMode);
    ReactDom.render(<Dashboard fetchRows={this._loadRows}/>,this.domElement);
  }
  protected onDispose():void {
    this.domElement.removeAttribute('data-nta-report-view');
    ReactDom.unmountComponentAtNode(this.domElement);
  }
}
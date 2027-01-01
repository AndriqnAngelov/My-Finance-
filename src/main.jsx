import React, { useEffect, useMemo, useState } from 'react';
import { createRoot } from 'react-dom/client';
import { PublicClientApplication } from '@azure/msal-browser';
import { Wallet, TrendingUp, TrendingDown, CalendarDays, Plus, LogOut, Download, Pencil, Trash2, X, Menu, Wrench, Fuel, Package, ReceiptText, LockKeyhole, Cloud, BarChart3, ChevronLeft, ChevronRight } from 'lucide-react';
import './style.css';

const msalConfig = {
  auth: {
    clientId: import.meta.env.VITE_MICROSOFT_CLIENT_ID || 'c363af76-ef0f-4d7a-a293-d2d30c1a899f',
    authority: 'https://login.microsoftonline.com/organizations',
    redirectUri: window.location.origin + import.meta.env.BASE_URL,
  },
  cache: { cacheLocation: 'localStorage' },
};
const msal = new PublicClientApplication(msalConfig);
const loginRequest = { scopes: ['User.Read', 'Files.ReadWrite'] };
const dataFilePath = '/me/drive/root:/My Folder/My_Finance/my-finance-data.json';
let msalReady = false;
async function getAccessToken() {
  const account = msal.getActiveAccount() || msal.getAllAccounts()[0];
  if (!account) throw new Error('Моля, влез с Microsoft акаунта си.');
  msal.setActiveAccount(account);
  try { return (await msal.acquireTokenSilent({ ...loginRequest, account })).accessToken; }
  catch { return (await msal.acquireTokenPopup({ ...loginRequest, account })).accessToken; }
}
async function graphRequest(url, options = {}) {
  const token = await getAccessToken();
  const response = await fetch(`https://graph.microsoft.com/v1.0${url}`, {
    ...options, headers: { Authorization: `Bearer ${token}`, ...(options.headers || {}) },
  });
  if (!response.ok) {
    let detail = ''; try { detail = (await response.json()).error?.message || ''; } catch {}
    throw new Error(`${detail || 'OneDrive грешка.'} [HTTP ${response.status}]`);
  }
  if (response.status === 204) return null;
  return response;
}
async function readRowsFromOneDrive() {
  const response = await graphRequest(dataFilePath + ':/content');
  return await response.json();
}
async function writeRowsToOneDrive(rows) {
  await graphRequest(dataFilePath + ':/content', {
    method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(rows, null, 2),
  });
}
const euro = n => new Intl.NumberFormat('bg-BG',{style:'currency',currency:'EUR'}).format(Number(n||0));
const today = () => new Date().toLocaleDateString('en-CA');
const monthNames = ['Януари','Февруари','Март','Април','Май','Юни','Юли','Август','Септември','Октомври','Ноември','Декември'];
const categories = ['Части','Гориво','Консумативи','Други разходи'];

function App(){
  const [session,setSession]=useState(null), [authLoading,setAuthLoading]=useState(true);
  const [authError,setAuthError]=useState(''), [authBusy,setAuthBusy]=useState(false);
  const [rows,setRows]=useState([]), [loading,setLoading]=useState(false), [view,setView]=useState('overview');
  const [month,setMonth]=useState(new Date().getMonth()), [year,setYear]=useState(new Date().getFullYear());
  const [modal,setModal]=useState(false), [editing,setEditing]=useState(null), [mobileMenu,setMobileMenu]=useState(false);
  const [form,setForm]=useState({type:'income',amount:'',category:'',transaction_date:today(),note:''});
  const [notice,setNotice]=useState('');

  useEffect(()=>{(async()=>{try{await msal.initialize();msalReady=true;const account=msal.getAllAccounts()[0];if(account){msal.setActiveAccount(account);setSession({user:{id:account.homeAccountId,email:account.username}});}}catch(e){setAuthError(e.message);}finally{setAuthLoading(false);}})();},[]);
  useEffect(()=>{if(session) loadRows(); else setRows([]);},[session]);
  async function loadRows(){setLoading(true);try{const data=await readRowsFromOneDrive();setRows(Array.isArray(data)?data:[]);}catch(e){if(!String(e.message).includes('[HTTP 404]'))setNotice(e.message);else {setRows([]);try{await writeRowsToOneDrive([]);}catch(writeError){setNotice('Не успях да създам файла в OneDrive. Провери дали папката My Folder/My_Finance съществува и дали Microsoft Graph разрешението е позволено. '+writeError.message);}}}finally{setLoading(false);}}
  async function authenticate(e){e.preventDefault();setAuthBusy(true);setAuthError('');try{if(!msalReady)await msal.initialize();const result=await msal.loginPopup(loginRequest);msal.setActiveAccount(result.account);setSession({user:{id:result.account.homeAccountId,email:result.account.username}});}catch(e){setAuthError(e.message||'Входът не беше успешен.');}finally{setAuthBusy(false);}}
  async function saveEntry(e){e.preventDefault();const amount=Number(String(form.amount).replace(',','.'));if(!amount||amount<=0){setNotice('Въведи сума, по-голяма от нула.');return;}const payload={id:editing?.id||crypto.randomUUID(),type:form.type,amount,category:form.type==='income'?'Приход':form.category,transaction_date:form.transaction_date,note:form.note.trim()};const next=editing?rows.map(x=>x.id===editing.id?payload:x):[payload,...rows];try{await writeRowsToOneDrive(next);setRows(next);setModal(false);setEditing(null);setNotice('Записът е запазен в OneDrive.');}catch(e){setNotice(e.message);}}
  async function deleteEntry(id){if(!confirm('Да изтрия ли този запис?'))return;const next=rows.filter(r=>r.id!==id);try{await writeRowsToOneDrive(next);setRows(next);setNotice('Записът е изтрит.');}catch(e){setNotice(e.message);}}
  function openNew(type='income'){setEditing(null);setForm({type,amount:'',category:type==='income'?'Приход':'Части',transaction_date:today(),note:''});setModal(true);}
  function openEdit(row){setEditing(row);setForm({type:row.type,amount:String(row.amount),category:row.category||'Други разходи',transaction_date:row.transaction_date,note:row.note||''});setModal(true);}
  const monthRows=useMemo(()=>rows.filter(r=>{const d=new Date(r.transaction_date+'T12:00:00');return d.getMonth()===month&&d.getFullYear()===year;}),[rows,month,year]);
  const totals=useMemo(()=>{const income=monthRows.filter(r=>r.type==='income').reduce((s,r)=>s+Number(r.amount),0);const expense=monthRows.filter(r=>r.type==='expense').reduce((s,r)=>s+Number(r.amount),0);return {income,expense,profit:income-expense};},[monthRows]);
  const allTotals=useMemo(()=>{const income=rows.filter(r=>r.type==='income').reduce((s,r)=>s+Number(r.amount),0);const expense=rows.filter(r=>r.type==='expense').reduce((s,r)=>s+Number(r.amount),0);return {income,expense,profit:income-expense};},[rows]);
  const categoryTotals=categories.map(c=>({name:c,value:monthRows.filter(r=>r.type==='expense'&&r.category===c).reduce((s,r)=>s+Number(r.amount),0)}));
  function shiftMonth(delta){const d=new Date(year,month+delta,1);setMonth(d.getMonth());setYear(d.getFullYear());}
  function exportCsv(){const lines=[['Дата','Тип','Категория','Сума EUR','Бележка'],...monthRows.map(r=>[r.transaction_date,r.type==='income'?'Приход':'Разход',r.category,r.amount,r.note||''])];const csv='\ufeff'+lines.map(line=>line.map(v=>'"'+String(v).replaceAll('"','""')+'"').join(';')).join('\n');const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([csv],{type:'text/csv;charset=utf-8'}));a.download=`otchet-${year}-${String(month+1).padStart(2,'0')}.csv`;a.click();URL.revokeObjectURL(a.href);}

  if(authLoading)return <div className="center"><div className="spinner"/>Зареждане…</div>;
  if(!session)return <main className="auth-wrap"><div className="auth-card"><div className="brand-icon"><Wallet/></div><p className="eyebrow">ЛИЧНО РАБОТНО ПРИЛОЖЕНИЕ</p><h1>Моето счетоводство</h1><p className="muted">Приходи, разходи и печалба – на едно място.</p><div className="stack">{authError&&<p className="error">{authError}</p>}<button className="primary wide" disabled={authBusy} onClick={authenticate}>{authBusy?'Моля, изчакай…':'Вход с Microsoft'}</button></div><p className="tiny"><LockKeyhole size={13}/> Данните се съхраняват в твоя OneDrive.</p></div></main>;

  return <div className="app-shell"><aside className={`sidebar ${mobileMenu?'show':''}`}><div className="side-brand"><div className="brand-icon small"><Wallet/></div><div><b>Моето счетоводство</b><small>РАБОТЕН ДНЕВНИК</small></div></div><nav><button className={view==='overview'?'active':''} onClick={()=>{setView('overview');setMobileMenu(false)}}><BarChart3/>Общ преглед</button><button className={view==='calendar'?'active':''} onClick={()=>{setView('calendar');setMobileMenu(false)}}><CalendarDays/>Календар</button><button className={view==='entries'?'active':''} onClick={()=>{setView('entries');setMobileMenu(false)}}><ReceiptText/>Всички записи</button></nav><div className="side-bottom"><div className="cloud-note"><Cloud size={17}/><span>Синхронизирано в облака</span></div><button className="logout" onClick={async()=>{await msal.logoutPopup();setSession(null);setRows([]);}}><LogOut/>Изход</button></div></aside>
  <main className="main"><header className="topbar"><button className="icon-btn menu-btn" onClick={()=>setMobileMenu(!mobileMenu)}><Menu/></button><div><p className="eyebrow">РАБОТНО ФИНАНСОВО ТАБЛО</p><h1>{view==='overview'?'Общ преглед':view==='calendar'?'Календар':'Всички записи'}</h1></div><div className="top-actions"><span className="user-email">{session.user.email}</span><button className="primary" onClick={()=>openNew('income')}><Plus size={18}/> Добави запис</button></div></header>
  <section className="monthbar"><button className="icon-btn" onClick={()=>shiftMonth(-1)}><ChevronLeft/></button><strong>{monthNames[month]} {year}</strong><button className="icon-btn" onClick={()=>shiftMonth(1)}><ChevronRight/></button><button className="secondary export" onClick={exportCsv}><Download size={16}/> Експорт CSV</button></section>
  {notice&&<div className="notice" onClick={()=>setNotice('')}>{notice}<button><X size={15}/></button></div>}
  {view==='overview'&&<><div className="stats-grid"><Stat icon={<TrendingUp/>} label="Приходи" value={euro(totals.income)} tone="green"/><Stat icon={<TrendingDown/>} label="Разходи" value={euro(totals.expense)} tone="orange"/><Stat icon={<Wallet/>} label="Чиста печалба" value={euro(totals.profit)} tone="blue"/><Stat icon={<CalendarDays/>} label="Записани дни" value={new Set(monthRows.map(r=>r.transaction_date)).size} tone="purple"/></div><div className="content-grid"><section className="panel"><div className="panel-head"><div><h2>Разходи по категории</h2><p>За избрания месец</p></div></div>{categoryTotals.map((c,i)=><div className="category-row" key={c.name}><div className="cat-icon">{i===0?<Wrench/>:i===1?<Fuel/>:i===2?<Package/>:<ReceiptText/>}</div><div className="cat-info"><div><b>{c.name}</b><strong>{euro(c.value)}</strong></div><div className="bar"><span style={{width:`${totals.expense?Math.max(0,c.value/totals.expense*100):0}%`}}/></div></div></div>)}</section><section className="panel"><div className="panel-head"><div><h2>Последни записи</h2><p>Приходи и разходи</p></div><button className="link-button" onClick={()=>setView('entries')}>Всички</button></div><EntryList rows={monthRows.slice(0,7)} onEdit={openEdit} onDelete={deleteEntry}/></section></div><section className="panel year-panel"><div><h2>Общо за всички записани периоди</h2><p>Сбор от всички въведени записи</p></div><div className="year-stats"><span>Приходи <b>{euro(allTotals.income)}</b></span><span>Разходи <b>{euro(allTotals.expense)}</b></span><span>Резултат <b>{euro(allTotals.profit)}</b></span></div></section></>}
  {view==='entries'&&<section className="panel"><div className="panel-head"><div><h2>Записи за {monthNames[month].toLowerCase()}</h2><p>{monthRows.length} записа</p></div></div><EntryList rows={monthRows} onEdit={openEdit} onDelete={deleteEntry}/></section>}
  {view==='calendar'&&<CalendarView month={month} year={year} rows={monthRows} onDay={day=>{setForm({type:'income',amount:'',category:'Приход',transaction_date:day,note:''});setEditing(null);setModal(true)}}/>}
  <footer>Лично работно счетоводство · Всички суми са в евро (€)</footer></main>
  {modal&&<div className="modal-backdrop" onMouseDown={e=>{if(e.target===e.currentTarget)setModal(false)}}><form className="modal" onSubmit={saveEntry}><div className="modal-head"><div><p className="eyebrow">ФИНАНСОВ ЗАПИС</p><h2>{editing?'Редактирай запис':'Нов запис'}</h2></div><button type="button" className="icon-btn" onClick={()=>setModal(false)}><X/></button></div><div className="segmented"><button type="button" className={form.type==='income'?'selected income':''} onClick={()=>setForm({...form,type:'income',category:'Приход'})}>Получени пари</button><button type="button" className={form.type==='expense'?'selected expense':''} onClick={()=>setForm({...form,type:'expense',category:'Части'})}>Разход</button></div><label>Сума (€)<input type="text" inputMode="decimal" value={form.amount} onChange={e=>setForm({...form,amount:e.target.value})} placeholder="0,00" required/></label>{form.type==='expense'&&<label>Категория<select value={form.category} onChange={e=>setForm({...form,category:e.target.value})}>{categories.map(c=><option key={c}>{c}</option>)}</select></label>}<label>Дата<input type="date" value={form.transaction_date} onChange={e=>setForm({...form,transaction_date:e.target.value})} required/></label><label>Бележка (по желание)<textarea rows="3" value={form.note} onChange={e=>setForm({...form,note:e.target.value})} placeholder="Например: обект, клиент, какво е купено…"/></label><button className="primary wide">{editing?'Запази промените':'Запази записа'}</button></form></div>}</div>;
}
function Stat({icon,label,value,tone}){return <div className="stat-card"><div className={`stat-icon ${tone}`}>{icon}</div><div><p>{label}</p><strong>{value}</strong></div></div>}
function EntryList({rows,onEdit,onDelete}){if(!rows.length)return <div className="empty"><ReceiptText/><b>Все още няма записи</b><span>Добави първия си приход или разход.</span></div>;return <div className="entry-list">{rows.map(r=><div className="entry" key={r.id}><div className={`entry-symbol ${r.type}`}>{r.type==='income'?<TrendingUp/>:<TrendingDown/>}</div><div className="entry-main"><b>{r.type==='income'?'Получени пари':r.category}</b><span>{new Date(r.transaction_date+'T12:00:00').toLocaleDateString('bg-BG')}{r.note?` · ${r.note}`:''}</span></div><strong className={r.type==='income'?'positive':'negative'}>{r.type==='income'?'+':'−'}{euro(r.amount)}</strong><div className="entry-actions"><button className="icon-btn" onClick={()=>onEdit(r)} aria-label="Редактирай"><Pencil size={16}/></button><button className="icon-btn danger" onClick={()=>onDelete(r.id)} aria-label="Изтрий"><Trash2 size={16}/></button></div></div>)}</div>}
function CalendarView({month,year,rows,onDay}){const first=new Date(year,month,1).getDay();const offset=(first+6)%7;const days=new Date(year,month+1,0).getDate();const sums={};rows.forEach(r=>{sums[r.transaction_date]=(sums[r.transaction_date]||0)+(r.type==='income'?1:-1)*Number(r.amount)});return <section className="panel calendar-panel"><div className="calendar-grid">{['Пон','Вт','Ср','Чет','Пет','Съб','Нед'].map(d=><div className="weekday" key={d}>{d}</div>)}{Array.from({length:offset},(_,i)=><div key={'blank'+i}/>)}{Array.from({length:days},(_,i)=>{const day=i+1,key=`${year}-${String(month+1).padStart(2,'0')}-${String(day).padStart(2,'0')}`;return <button className="day-cell" key={key} onClick={()=>onDay(key)}><b>{day}</b>{sums[key]!==undefined&&<span className={sums[key]>=0?'positive':'negative'}>{euro(sums[key])}</span>}</button>})}</div><p className="hint">Натисни върху ден, за да добавиш запис за него. Показаната сума е дневният нетен резултат.</p></section>}
function SetupScreen(){return <main className="auth-wrap"><div className="auth-card setup"><div className="brand-icon"><Cloud/></div><h1>My Finance</h1><p>Влез с Microsoft акаунта си, за да използваш OneDrive.</p><div className="setup-note"><LockKeyhole/> Данните се записват във файла My_Finance/my-finance-data.json в OneDrive.</div></div></main>}

createRoot(document.getElementById('root')).render(<App/>);

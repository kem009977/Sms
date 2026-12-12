import './style.css';
import { Capacitor, registerPlugin } from '@capacitor/core';
import { SQLiteConnection, CapacitorSQLite } from '@capacitor-community/sqlite';
import * as XLSX from 'xlsx';
import initSqlJs from 'sql.js';
import sqlWasmUrl from 'sql.js/dist/sql-wasm.wasm?url';

const BulkSms = registerPlugin('BulkSms');
const BackgroundSms = registerPlugin('SmsBackground');
const $ = s => document.querySelector(s);
const state = { rows:[], sent:0, failed:0, cursor:0, running:false, paused:false, cancelled:false, simId:-1, db:null, history:[], startedAt:0, queueTotal:0 };
const app = $('#app');
const todayLocal = () => { const d=new Date(); return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0'); };
app.innerHTML = `
<header class="topbar" id="homeBar"><b class="bar-title">واصل</b><div class="bar-actions"><button id="historyOpen" class="icon-btn" title="سجل الرسائل"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M8 5h12M8 12h12M8 19h12M3 5h.01M3 12h.01M3 19h.01"/></svg></button><button id="settingsOpen" class="icon-btn" title="الإعدادات"><svg viewBox="0 0 24 24" aria-hidden="true" focusable="false"><path d="M9.671 4.136a2.34 2.34 0 0 1 4.659 0 2.34 2.34 0 0 0 3.319 1.915 2.34 2.34 0 0 1 2.33 4.033 2.34 2.34 0 0 0 0 3.831 2.34 2.34 0 0 1-2.33 4.033 2.34 2.34 0 0 0-3.319 1.915 2.34 2.34 0 0 1-4.659 0 2.34 2.34 0 0 0-3.32-1.915 2.34 2.34 0 0 1-2.33-4.033 2.34 2.34 0 0 0 0-3.831A2.34 2.34 0 0 1 6.35 6.051a2.34 2.34 0 0 0 3.319-1.915"/><circle cx="12" cy="12" r="3"/></svg></button></div></header>
<main id="homePage">
 <section class="panel"><h2>استيراد البيانات</h2><div class="import-grid">
  <label class="upload" for="excel"><span class="file-icon green-bg">XLS</span><b>استيراد Excel / CSV</b><input id="excel" type="file" accept=".xlsx,.xls,.csv"/></label>
  <label class="upload" for="database"><span class="file-icon blue-bg">DB</span><b>استيراد قاعدة بيانات</b><input id="database" type="file" accept="*/*"/></label>
 </div></section>
 <section id="importConfig" class="panel hidden"><h2>تحديد البيانات</h2>
  <div id="tableChooser" class="field hidden"><label>الجدول</label><select id="tableSelect"></select></div>
  <div class="fields-grid"><div class="field"><label>عمود رقم الهاتف</label><select id="phoneSelect"></select></div><div class="field"><label>عمود الرسالة</label><select id="messageSelect"></select></div></div>
  <div class="actions"><button id="importData" class="btn primary">استيراد السجلات</button><button id="cancelImport" class="btn light">إلغاء</button></div>
 </section>
 <section class="panel"><div class="section-head"><h2>الإرسال</h2><span id="progressState">جاهز</span></div>
  <div class="progress-label"><b id="progressCount">0 من 0</b><strong id="percent">0%</strong></div><div class="progress"><span id="bar"></span></div>
  <div class="actions"><button id="start" class="btn primary" disabled>بدء الإرسال</button><button id="pause" class="btn light" disabled>إيقاف</button><button id="resume" class="btn light" disabled>استكمال</button><button id="cancel" class="btn danger" disabled>إلغاء</button></div><div id="notice" class="notice"></div>
 </section>
 <section class="panel"><div class="section-head"><h2>الرسائل</h2><span id="shown">0</span></div><div class="search-wrap"><input id="search" placeholder="بحث بالرقم أو الرسالة أو الرسالة"/></div>
  <div class="table-wrap"><table><thead><tr><th>رقم الهاتف</th><th>الرسالة</th><th>الحالة</th></tr></thead><tbody id="rows"><tr><td colspan="3" class="empty">لا توجد رسائل</td></tr></tbody></table></div>
 </section>
</main>
<section id="historyPage" class="hidden"><header class="topbar history-bar"><button id="historyBack" class="icon-btn"><svg viewBox="0 0 24 24"><path d="m15 18-6-6 6-6"/></svg></button><b class="bar-title">سجل الرسائل</b><span></span></header><main>
 <section class="panel history-filter-panel">
  <div class="search-wrap"><input id="historySearch" placeholder="بحث بالاسم أو الرقم"/></div>
  <div class="history-filter-row">
   <div class="field"><label>من تاريخ</label><input id="historyFrom" type="date" lang="en" dir="ltr" aria-label="From date"/></div>
   <div class="field"><label>إلى تاريخ</label><input id="historyTo" type="date" lang="en" dir="ltr" aria-label="To date"/></div>
   <button id="historyPrint" class="btn light history-print" type="button" title="طباعة السجل وحفظه PDF" aria-label="طباعة السجل وحفظه PDF"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M7 8V3h10v5M7 17H5a2 2 0 0 1-2-2v-4a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2v4a2 2 0 0 1-2 2h-2M7 14h10v7H7z"/><path d="M17 11h.01"/></svg><span>PDF</span></button>
  </div>
 </section>
 <section class="panel history-table-panel"><div class="table-wrap"><table><thead><tr><th>التاريخ</th><th>الوقت</th><th>الرقم</th><th>الرسالة</th></tr></thead><tbody id="historyRows"><tr><td colspan="4" class="empty">لا يوجد سجل</td></tr></tbody></table></div></section>
</main></section>
<div id="settingsModal" class="modal hidden"><div class="dialog"><div class="section-head"><h2>الإعدادات</h2><button id="settingsClose" class="icon-btn">×</button></div>
 <div class="field"><label>شريحة الاتصال</label><select id="sim"><option value="-1">الشريحة الافتراضية</option></select><small id="simNote"></small></div>
 <div class="field"><label>الفاصل بين الرسائل</label><select id="delay"><option value="0">بدون فاصل</option><option value="500" selected>نصف ثانية</option></select></div>
 <div class="consent"><input id="consent" type="checkbox"/><label for="consent">أؤكد أن الرسائل معاملات مرتبطة بمشتريات فعلية وأن العملاء وافقوا على استلامها.</label></div>
 </div></div>`;

const today=todayLocal(); $('#historyFrom').value=today; $('#historyTo').value=today;
const norm = v => String(v ?? '').trim();
const escapeHtml = s => String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const notify = (msg,error=false) => { $('#notice').textContent=msg; $('#notice').className='notice'+(error?' error':''); };
const log = (msg,type='info') => console.info(type,msg);
const pick = (obj,keys) => { const k=Object.keys(obj).find(x=>keys.includes(x.toLowerCase().replace(/[ _-]/g,''))); return k?obj[k]:''; };
const cleanRows = raw => raw.map(x=>({name:norm(pick(x,['name','customer','customername','اسم','الاسم','اسمالعميل'])),phone:norm(pick(x,['phone','mobile','number','phonenumber','mobilenumber','رقمالهاتف','الهاتف','رقم','الجوال'])),message:norm(pick(x,['message','sms','text','body','الرسالة','نصالرسالة']))})).filter(x=>x.phone&&x.message).map(x=>({...x,status:'pending',createdAt:Date.now()}));

let sqlDb=null, pendingRaw=[];
function setupColumns(headers){
 const opts=headers.map(h=>'<option value="'+escapeHtml(h)+'">'+escapeHtml(h)+'</option>').join('');
 $('#phoneSelect').innerHTML=opts; $('#messageSelect').innerHTML=opts;
 const guess=(re,prefix)=>headers.find(h=>String(h).trim().toLowerCase().startsWith(prefix))||headers.find(h=>re.test(h))||headers[0];
 $('#phoneSelect').value=guess(/phone|mobile|number|tel|رقم|جوال|هاتف/i,'phon');
 $('#messageSelect').value=guess(/message|sms|text|body|رسالة/i,'messg');
 $('#importConfig').classList.remove('hidden');
}
function fillDbColumns(){
 const t=$('#tableSelect').value;
 const result=sqlDb.exec('PRAGMA table_info("'+t.replace(/"/g,'""')+'")');
 const names=result[0]?.values.map(x=>x[1])||[];
 setupColumns(names);
}
function parseCsv(text){
 const lines=text.replace(/^\uFEFF/,'').split(/\r?\n/).filter(Boolean);
 if(!lines.length) return [];
 const delimiter=(lines[0].match(/;/g)||[]).length>(lines[0].match(/,/g)||[]).length?';':',';
 const parse=line=>{const out=[];let v='',quoted=false;for(let i=0;i<line.length;i++){const c=line[i];if(c==='"'&&line[i+1]==='"'&&quoted){v+='"';i++;}else if(c==='"')quoted=!quoted;else if(c===delimiter&&!quoted){out.push(v);v='';}else v+=c;}out.push(v);return out;};
 const headers=parse(lines.shift()).map(x=>x.trim());
 return lines.map(line=>Object.fromEntries(headers.map((h,i)=>[h,parse(line)[i]||''])));
}
async function initDb(){
 if(!Capacitor.isNativePlatform()) return;
 try{
  const sqlite=new SQLiteConnection(CapacitorSQLite); await sqlite.checkConnectionsConsistency();
  const conn=await sqlite.createConnection('wasel',false,'no-encryption',1,false); await conn.open();
  await conn.execute('CREATE TABLE IF NOT EXISTS messages(id INTEGER PRIMARY KEY AUTOINCREMENT,name TEXT DEFAULT "",phone TEXT NOT NULL,message TEXT NOT NULL,status TEXT DEFAULT "pending",created_at INTEGER,sent_at INTEGER)');
  for(const sql of ['ALTER TABLE messages ADD COLUMN name TEXT DEFAULT ""','ALTER TABLE messages ADD COLUMN created_at INTEGER','ALTER TABLE messages ADD COLUMN sent_at INTEGER']){try{await conn.execute(sql)}catch{}}
  await conn.execute('CREATE TABLE IF NOT EXISTS campaigns(id INTEGER PRIMARY KEY AUTOINCREMENT,total INTEGER,sent INTEGER,failed INTEGER,created_at INTEGER)');
  state.db=conn;
 }catch(e){console.warn('SQLite init',e);}
}
async function saveRows(){
 if(!state.db)return;
 for(const r of state.rows){
  const result=await state.db.run('INSERT INTO messages(name,phone,message,status,created_at) VALUES(?,?,?,?,?)',[r.name||'',r.phone,r.message,r.status,r.createdAt||Date.now()]);
  const idRow=await state.db.query('SELECT last_insert_rowid() AS id'); r.dbId=idRow.values?.[0]?.[0]||result?.changes?.lastId||result?.lastId||null;
 }
 await state.db.run('INSERT INTO campaigns(total,sent,failed,created_at) VALUES(?,?,?,?)',[state.rows.length,0,0,Date.now()]);
}
async function loadExcel(file){
 sqlDb=null;
 const ext=file.name.toLowerCase().split('.').pop();
 if(ext==='csv') pendingRaw=parseCsv(await file.text());
 else{
  const wb=XLSX.read(await file.arrayBuffer(),{type:'array',cellDates:false,dense:false,WTF:false});
  if(!wb.SheetNames?.length)throw new Error('ملف Excel لا يحتوي على أوراق عمل.');
  const sheet=wb.Sheets[wb.SheetNames[0]];
  if(!sheet||!sheet['!ref'])throw new Error('ورقة Excel الأولى فارغة.');
  pendingRaw=XLSX.utils.sheet_to_json(sheet,{defval:'',raw:false});
 }
 if(!pendingRaw.length)throw new Error('الملف لا يحتوي على سجلات.');
 $('#tableChooser').classList.add('hidden'); setupColumns(Object.keys(pendingRaw[0]));
 notify('حدد أعمدة الاسم والهاتف والرسالة ثم اضغط استيراد.');
}
function readFileAsArrayBuffer(file){
 return new Promise((resolve,reject)=>{
  const reader=new FileReader();
  reader.onload=()=>resolve(reader.result);
  reader.onerror=()=>reject(new Error('تعذرت قراءة الملف. جرّب فتحه من تطبيق مدير الملفات.'));
  reader.onabort=()=>reject(new Error('تم إلغاء قراءة الملف.'));
  reader.readAsArrayBuffer(file);
 });
}
async function loadDatabase(file){
 const buffer=await readFileAsArrayBuffer(file);
 const bytes=new Uint8Array(buffer);
 const sqliteHeader='SQLite format 3\\0';
 const header=String.fromCharCode(...bytes.slice(0,16));
 if(header!==sqliteHeader)throw new Error('الملف المحدد ليس قاعدة SQLite صالحة أو تعذرت قراءة محتواه. اختر ملف DB أصلياً.');
 const SQL=await initSqlJs({locateFile:()=>sqlWasmUrl});
 try{sqlDb=new SQL.Database(bytes);}
 catch(e){throw new Error('تعذر فتح قاعدة البيانات. قد يكون الملف تالفاً أو مشفراً.');}
 const result=sqlDb.exec("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name");
 if(!result[0]?.values.length)throw new Error('قاعدة البيانات لا تحتوي على جداول.');
 $('#tableSelect').innerHTML=result[0].values.map(x=>'<option value="'+escapeHtml(x[0])+'">'+escapeHtml(x[0])+'</option>').join('');
 $('#tableChooser').classList.remove('hidden'); fillDbColumns();
 notify('اختر الجدول والأعمدة ثم اضغط استيراد.');
}
$('#tableSelect').onchange=fillDbColumns;

// Open Android's system document picker directly. It uses the Storage Access Framework,
// so users can browse available file-manager and cloud-storage providers without broad storage permission.
$('#excel').onchange=async e=>{try{if(e.target.files[0])await loadExcel(e.target.files[0]);}catch(err){notify(err.message,true);}e.target.value='';};
$('#database').onchange=async e=>{try{if(e.target.files[0])await loadDatabase(e.target.files[0]);}catch(err){notify(err.message,true);}e.target.value='';};
$('#importData').onclick=async()=>{
 try{
  const phoneCol=$('#phoneSelect').value,msgCol=$('#messageSelect').value,nameCol='';
  let raw=pendingRaw;
  if(sqlDb){const table=$('#tableSelect').value;const result=sqlDb.exec('SELECT * FROM "'+table.replace(/"/g,'""')+'"');if(!result.length)throw new Error('الجدول فارغ.');raw=result[0].values.map(row=>Object.fromEntries(result[0].columns.map((c,i)=>[c,row[i]])));}
  state.rows=raw.map(x=>({name:nameCol?norm(x[nameCol]):'',phone:norm(x[phoneCol]),message:norm(x[msgCol]),status:'pending',createdAt:Date.now()})).filter(x=>x.phone&&x.message);
  if(!state.rows.length)throw new Error('لم توجد سجلات تحتوي على رقم ورسالة. تحقق من اختيار الأعمدة.');
  // Treat every successful import as a completely new campaign.
  // Never carry the previous campaign's counters or queue size into this file.
  state.sent=0;state.failed=0;state.cursor=0;state.queueTotal=state.rows.length;
  state.running=false;state.paused=false;state.cancelled=false;state.startedAt=0;
  await saveRows(); update(); $('#importConfig').classList.add('hidden'); notify('تم استيراد '+state.rows.length+' رسالة.');
 }catch(e){notify(e.message,true);}
};
$('#cancelImport').onclick=()=>$('#importConfig').classList.add('hidden');

function update(){
 const total=state.rows.length,done=state.sent+state.failed,pct=total?Math.min(100,Math.floor(done/total*100)):0;
 $('#percent').textContent=pct+'%';$('#bar').style.width=pct+'%';$('#progressCount').textContent=done+' من '+total;$('#shown').textContent=total+' رسالة';
 $('#start').disabled=!total||state.running||state.paused||state.cursor>=total;
 $('#pause').disabled=!state.running;$('#resume').disabled=!state.paused;$('#cancel').disabled=!state.running&&!state.paused;
 $('#progressState').textContent=state.running?'جارٍ الإرسال'+(state.startedAt?' • '+new Date(state.startedAt).toLocaleTimeString('en-GB'):''):state.paused?'متوقف مؤقتاً':state.cursor>=total&&total?'اكتمل':'جاهز';
 renderRows();
}
function renderRows(){
 const q=norm($('#search').value).toLowerCase(),body=$('#rows');body.innerHTML='';
 const rows=state.rows.filter(r=>[r.name,r.phone,r.message].some(v=>norm(v).toLowerCase().includes(q))).slice(0,300);
 if(!rows.length){body.innerHTML='<tr><td colspan="4" class="empty">لا توجد رسائل</td></tr>';return;}
 rows.forEach(r=>{const tr=document.createElement('tr');[r.phone,r.message,r.status==='sent'?'تم الإرسال':r.status==='failed'?'فشل':'بانتظار'].forEach((v,i)=>{const td=document.createElement('td');td.textContent=v;if(i===3)td.className='state-'+r.status;tr.append(td)});body.append(tr);});
}
$('#search').oninput=renderRows;
async function refreshSims(){
 if(!Capacitor.isNativePlatform()){$('#simNote').textContent='';return;}
 try{const r=await BulkSms.listSims();if(r.sims?.length)$('#sim').innerHTML=r.sims.map(s=>'<option value="'+s.subscriptionId+'">'+escapeHtml(s.displayName||('SIM '+(s.slotIndex+1)))+'</option>').join('');state.simId=Number($('#sim').value);}
 catch{$('#simNote').textContent='سيتم استخدام الشريحة الافتراضية.';}
}
$('#sim').onchange=e=>state.simId=Number(e.target.value);
const sleep=ms=>new Promise(r=>setTimeout(r,ms));
async function sendOne(row){
 if(!Capacitor.isNativePlatform())throw new Error('إرسال الرسائل متاح من تطبيق Android فقط.');
 return BulkSms.send({phone:row.phone,message:row.message,subscriptionId:state.simId});
}
async function persistStatus(row){
 if(!state.db||!row.dbId)return;
 try{await state.db.run('UPDATE messages SET status=?,sent_at=? WHERE id=?',[row.status,row.status==='sent'?Date.now():null,row.dbId]);}catch(e){console.warn(e);}
}
async function runQueue(){
 while(state.cursor<state.rows.length&&state.running){
  if(state.paused||state.cancelled)break;
  const row=state.rows[state.cursor];
  try{await sendOne(row);row.status='sent';state.sent++;}
  catch(e){row.status='failed';state.failed++;console.warn('SMS failed',e);}
  state.cursor++;await persistStatus(row);update();
  if(state.cursor<state.rows.length&&state.running)await sleep(Number($('#delay').value));
 }
 if(state.cursor>=state.rows.length){state.running=false;state.paused=false;notify('اكتمل الإرسال.');}
 else if(state.cancelled){state.running=false;state.paused=false;notify('تم إلغاء الحملة.');}
 else if(state.paused){state.running=false;notify('توقف الإرسال مؤقتاً. يمكنك الاستكمال.');}
 update();
}
$('#start').onclick=async()=>{
 if(!$('#consent').checked){notify('يرجى تأكيد موافقة العملاء من الإعدادات.',true);return;}
 if(!state.rows.length)return;
 try{
  await BulkSms.requestSmsPermission();
  await BackgroundSms.startBackgroundQueue({rows:state.rows.map(r=>({phone:r.phone,message:r.message})),subscriptionId:state.simId,delayMs:Number($('#delay').value)});
  state.running=true;state.paused=false;state.cancelled=false;state.startedAt=Date.now();state.queueTotal=state.rows.length;notify('بدأ الإرسال في الخلفية. سيستمر عند تصغير التطبيق.');update();
 }catch(e){state.running=false;notify(e.message||'تعذر بدء الإرسال.',true);update();}
};
$('#pause').onclick=async()=>{await BackgroundSms.pauseBackgroundQueue();state.paused=true;state.running=false;notify('تم إيقاف الإرسال مؤقتاً.');update();};
$('#resume').onclick=async()=>{if(!$('#consent').checked){notify('يرجى تأكيد موافقة العملاء من الإعدادات.',true);return;}await BackgroundSms.resumeBackgroundQueue();state.paused=false;state.running=true;update();};
$('#cancel').onclick=async()=>{await BackgroundSms.cancelBackgroundQueue();state.cancelled=true;state.paused=false;state.running=false;notify('تم إلغاء الحملة.');update();};

async function loadHistory(){
 if(!Capacitor.isNativePlatform()){$('#historyRows').innerHTML='<tr><td colspan="3" class="empty">سجل الرسائل متاح على Android.</td></tr>';return;}
 try{const r=await BackgroundSms.getSentHistory();state.history=r.rows||[];renderHistory();}
 catch(e){$('#historyRows').innerHTML='<tr><td colspan="3" class="empty">تعذر قراءة السجل.</td></tr>';}
}
function renderHistory(){
 const q=norm($('#historySearch').value).toLowerCase(),from=$('#historyFrom').value,to=$('#historyTo').value,body=$('#historyRows');body.innerHTML='';
 const rows=state.history.filter(r=>{
  const stamp=Number(r.sent_at||r.sentAt||r[2]||0),day=stamp?(()=>{const d=new Date(stamp);return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0')})():'';
  const phone=String(r.phone||r[0]||''),message=String(r.message||r[1]||'');
  return (!q||phone.toLowerCase().includes(q)||message.toLowerCase().includes(q))&&(!from||day>=from)&&(!to||day<=to);
 });
 if(!rows.length){body.innerHTML='<tr><td colspan="4" class="empty">لا توجد رسائل مرسلة</td></tr>';return;}
 rows.forEach(r=>{
  const stamp=Number(r.sent_at||r.sentAt||r[2]||0),date=stamp?new Date(stamp):null;
  const dateText=date?date.toLocaleDateString('en-GB'):'';
  const timeText=date?date.toLocaleTimeString('en-GB',{hour:'2-digit',minute:'2-digit',hour12:false}):'';
  const phone=r.phone||r[0]||'',message=r.message||r[1]||'';
  const tr=document.createElement('tr');tr.className='history-row';
  [dateText,timeText,phone,message].forEach((v,i)=>{const td=document.createElement('td');td.textContent=v;td.className=['history-date','history-time','history-phone','history-message'][i];tr.append(td);});
  body.append(tr);
 });
}
$('#historyOpen').onclick=async()=>{$('#homePage').classList.add('hidden');$('#homeBar').classList.add('hidden');$('#historyPage').classList.remove('hidden');await loadHistory();};
$('#historyBack').onclick=()=>{$('#historyPage').classList.add('hidden');$('#homePage').classList.remove('hidden');$('#homeBar').classList.remove('hidden');};
['historySearch','historyFrom','historyTo'].forEach(id=>$('#'+id).addEventListener('input',renderHistory));
$('#historyPrint').onclick=()=>{renderHistory();window.print();};
$('#settingsOpen').onclick=()=>$('#settingsModal').classList.remove('hidden');
$('#settingsClose').onclick=()=>$('#settingsModal').classList.add('hidden');
$('#settingsModal').addEventListener('click',e=>{if(e.target.id==='settingsModal')$('#settingsModal').classList.add('hidden');});
window.addEventListener('beforeunload',e=>{if(state.running){e.preventDefault();e.returnValue='';}});
async function refreshBackgroundStatus(){
 if(!Capacitor.isNativePlatform())return;
 try{
  const r=await BackgroundSms.getQueueStatus();
  // A finished/old native queue must not overwrite a newly imported campaign.
  const shouldSyncNativeQueue = state.running || state.paused || (!state.rows.length && !r.finished && !r.cancelled);
  if(r.total>0 && shouldSyncNativeQueue){
   state.sent=Number(r.sent)||0;state.failed=Number(r.failed)||0;
   state.cursor=Math.min(state.rows.length||Number(r.total),state.sent+state.failed);
   state.paused=!!r.paused;state.cancelled=!!r.cancelled;
   state.running=!r.finished&&!state.paused&&!state.cancelled;
   state.startedAt=r.startedAt||state.startedAt;
   if(!state.rows.length)state.queueTotal=Number(r.total)||0;
   update();
  }
 }
 catch(e){console.warn('Queue status',e);}
}
setInterval(refreshBackgroundStatus,1200);
async function bootstrap(){await initDb();await refreshSims();update();}
bootstrap().catch(e=>notify('تعذر تهيئة التطبيق: '+e.message,true));

import './style.css';
import { Capacitor, registerPlugin } from '@capacitor/core';
import { SQLiteConnection, CapacitorSQLite } from '@capacitor-community/sqlite';
import * as XLSX from 'xlsx';
import initSqlJs from 'sql.js';
import sqlWasmUrl from 'sql.js/dist/sql-wasm.wasm?url';

const BulkSms = registerPlugin('BulkSms');
const $ = s => document.querySelector(s);
const state = { rows:[], sent:0, failed:0, cursor:0, running:false, paused:false, cancelled:false, simId:-1, db:null, history:[] };
const app = $('#app');
app.innerHTML = `
<header class="topbar" id="homeBar"><b class="bar-title">واصل</b><div class="bar-actions"><button id="historyOpen" class="icon-btn" title="سجل الرسائل">▤</button><button id="settingsOpen" class="icon-btn" title="الإعدادات">⚙</button></div></header>
<main id="homePage">
 <section class="panel"><h2>استيراد البيانات</h2><div class="import-grid">
  <label class="upload" for="excel"><span class="file-icon green-bg">XLS</span><b>استيراد Excel / CSV</b><input id="excel" type="file" accept=".xlsx,.xls,.csv"/></label>
  <label class="upload" for="database"><span class="file-icon blue-bg">DB</span><b>استيراد قاعدة بيانات</b><input id="database" type="file" accept=".db,.sqlite,.sqlite3"/></label>
 </div></section>
 <section id="importConfig" class="panel hidden"><h2>تحديد البيانات</h2>
  <div id="tableChooser" class="field hidden"><label>الجدول</label><select id="tableSelect"></select></div>
  <div class="fields-grid"><div class="field"><label>عمود الاسم (اختياري)</label><select id="nameSelect"></select></div><div class="field"><label>عمود رقم الهاتف</label><select id="phoneSelect"></select></div><div class="field"><label>عمود الرسالة</label><select id="messageSelect"></select></div></div>
  <div class="actions"><button id="importData" class="btn primary">استيراد السجلات</button><button id="cancelImport" class="btn light">إلغاء</button></div>
 </section>
 <section class="panel"><div class="section-head"><h2>الإرسال</h2><span id="progressState">جاهز</span></div>
  <div class="progress-label"><b id="progressCount">0 من 0</b><strong id="percent">0%</strong></div><div class="progress"><span id="bar"></span></div>
  <div class="actions"><button id="start" class="btn primary" disabled>بدء الإرسال</button><button id="pause" class="btn light" disabled>إيقاف</button><button id="resume" class="btn light" disabled>استكمال</button><button id="cancel" class="btn danger" disabled>إلغاء</button></div><div id="notice" class="notice"></div>
 </section>
 <section class="panel"><div class="section-head"><h2>الرسائل</h2><span id="shown">0</span></div><div class="search-wrap"><input id="search" placeholder="بحث بالاسم أو الرقم أو الرسالة"/></div>
  <div class="table-wrap"><table><thead><tr><th>الاسم</th><th>رقم الهاتف</th><th>الرسالة</th><th>الحالة</th></tr></thead><tbody id="rows"><tr><td colspan="4" class="empty">لا توجد رسائل</td></tr></tbody></table></div>
 </section>
</main>
<section id="historyPage" class="hidden"><header class="topbar history-bar"><button id="historyBack" class="icon-btn">‹</button><b class="bar-title">سجل الرسائل</b><span></span></header><main><section class="panel">
 <div class="search-wrap"><input id="historySearch" placeholder="بحث بالاسم أو الرقم"/></div>
 <div class="fields-grid history-filters"><div class="field"><label>التاريخ</label><input id="historyDate" type="date"/></div><div class="field"><label>حالة الإرسال</label><select id="historyStatus"><option value="">الكل</option><option value="sent">تم الإرسال</option><option value="failed">لم يتم الإرسال</option><option value="pending">بانتظار الإرسال</option></select></div></div>
 <div class="table-wrap"><table><thead><tr><th>التاريخ</th><th>الاسم</th><th>الرقم</th><th>الرسالة</th><th>الحالة</th></tr></thead><tbody id="historyRows"><tr><td colspan="5" class="empty">لا يوجد سجل</td></tr></tbody></table></div>
 </section></main></section>
<div id="settingsModal" class="modal hidden"><div class="dialog"><div class="section-head"><h2>الإعدادات</h2><button id="settingsClose" class="icon-btn">×</button></div>
 <div class="field"><label>شريحة الاتصال</label><select id="sim"><option value="-1">الشريحة الافتراضية</option></select><small id="simNote"></small></div>
 <div class="field"><label>الفاصل بين الرسائل</label><select id="delay"><option value="0">بدون فاصل</option><option value="500" selected>نصف ثانية</option></select></div>
 <div class="consent"><input id="consent" type="checkbox"/><label for="consent">أؤكد أن الرسائل معاملات مرتبطة بمشتريات فعلية وأن العملاء وافقوا على استلامها.</label></div>
 </div></div>`;

const norm = v => String(v ?? '').trim();
const escapeHtml = s => String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const notify = (msg,error=false) => { $('#notice').textContent=msg; $('#notice').className='notice'+(error?' error':''); };
const log = (msg,type='info') => console.info(type,msg);
const pick = (obj,keys) => { const k=Object.keys(obj).find(x=>keys.includes(x.toLowerCase().replace(/[ _-]/g,''))); return k?obj[k]:''; };
const cleanRows = raw => raw.map(x=>({name:norm(pick(x,['name','customer','customername','اسم','الاسم','اسمالعميل'])),phone:norm(pick(x,['phone','mobile','number','phonenumber','mobilenumber','رقمالهاتف','الهاتف','رقم','الجوال'])),message:norm(pick(x,['message','sms','text','body','الرسالة','نصالرسالة']))})).filter(x=>x.phone&&x.message).map(x=>({...x,status:'pending',createdAt:Date.now()}));

let sqlDb=null, pendingRaw=[];
function setupColumns(headers){
 const opts=headers.map(h=>'<option value="'+escapeHtml(h)+'">'+escapeHtml(h)+'</option>').join('');
 $('#nameSelect').innerHTML='<option value="">بدون اسم</option>'+opts;
 $('#phoneSelect').innerHTML=opts; $('#messageSelect').innerHTML=opts;
 const guess=(re)=>headers.find(h=>re.test(h))||headers[0];
 $('#nameSelect').value=headers.find(h=>/name|customer|اسم/i.test(h))||'';
 $('#phoneSelect').value=guess(/phone|mobile|number|tel|رقم|جوال|هاتف/i);
 $('#messageSelect').value=guess(/message|sms|text|body|رسالة/i);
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
async function loadDatabase(file){
 const SQL=await initSqlJs({locateFile:()=>sqlWasmUrl});
 sqlDb=new SQL.Database(new Uint8Array(await file.arrayBuffer()));
 const result=sqlDb.exec("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name");
 if(!result[0]?.values.length)throw new Error('قاعدة البيانات لا تحتوي على جداول.');
 $('#tableSelect').innerHTML=result[0].values.map(x=>'<option value="'+escapeHtml(x[0])+'">'+escapeHtml(x[0])+'</option>').join('');
 $('#tableChooser').classList.remove('hidden'); fillDbColumns();
 notify('اختر الجدول والأعمدة ثم اضغط استيراد.');
}
$('#tableSelect').onchange=fillDbColumns;
$('#excel').onchange=async e=>{try{if(e.target.files[0])await loadExcel(e.target.files[0]);}catch(err){notify(err.message,true);}e.target.value='';};
$('#database').onchange=async e=>{try{if(e.target.files[0])await loadDatabase(e.target.files[0]);}catch(err){notify(err.message,true);}e.target.value='';};
$('#importData').onclick=async()=>{
 try{
  const phoneCol=$('#phoneSelect').value,msgCol=$('#messageSelect').value,nameCol=$('#nameSelect').value;
  let raw=pendingRaw;
  if(sqlDb){const table=$('#tableSelect').value;const result=sqlDb.exec('SELECT * FROM "'+table.replace(/"/g,'""')+'"');if(!result.length)throw new Error('الجدول فارغ.');raw=result[0].values.map(row=>Object.fromEntries(result[0].columns.map((c,i)=>[c,row[i]])));}
  state.rows=raw.map(x=>({name:nameCol?norm(x[nameCol]):'',phone:norm(x[phoneCol]),message:norm(x[msgCol]),status:'pending',createdAt:Date.now()})).filter(x=>x.phone&&x.message);
  if(!state.rows.length)throw new Error('لم توجد سجلات تحتوي على رقم ورسالة. تحقق من اختيار الأعمدة.');
  state.sent=0;state.failed=0;state.cursor=0;state.paused=false;state.cancelled=false;
  await saveRows(); update(); $('#importConfig').classList.add('hidden'); notify('تم استيراد '+state.rows.length+' رسالة.');
 }catch(e){notify(e.message,true);}
};
$('#cancelImport').onclick=()=>$('#importConfig').classList.add('hidden');

function update(){
 const total=state.rows.length,done=state.sent+state.failed,pct=total?Math.floor(done/total*100):0;
 $('#percent').textContent=pct+'%';$('#bar').style.width=pct+'%';$('#progressCount').textContent=done+' من '+total;$('#shown').textContent=total+' رسالة';
 $('#start').disabled=!total||state.running||state.paused||state.cursor>=total;
 $('#pause').disabled=!state.running;$('#resume').disabled=!state.paused;$('#cancel').disabled=!state.running&&!state.paused;
 $('#progressState').textContent=state.running?'جارٍ الإرسال':state.paused?'متوقف مؤقتاً':state.cursor>=total&&total?'اكتمل':'جاهز';
 renderRows();
}
function renderRows(){
 const q=norm($('#search').value).toLowerCase(),body=$('#rows');body.innerHTML='';
 const rows=state.rows.filter(r=>[r.name,r.phone,r.message].some(v=>norm(v).toLowerCase().includes(q))).slice(0,300);
 if(!rows.length){body.innerHTML='<tr><td colspan="4" class="empty">لا توجد رسائل</td></tr>';return;}
 rows.forEach(r=>{const tr=document.createElement('tr');[r.name||'—',r.phone,r.message,r.status==='sent'?'تم الإرسال':r.status==='failed'?'فشل':'بانتظار'].forEach((v,i)=>{const td=document.createElement('td');td.textContent=v;if(i===3)td.className='state-'+r.status;tr.append(td)});body.append(tr);});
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
 try{await BulkSms.requestSmsPermission();state.running=true;state.paused=false;state.cancelled=false;notify('بدأ الإرسال.');update();await runQueue();}
 catch(e){state.running=false;notify(e.message||'تعذر بدء الإرسال.',true);update();}
};
$('#pause').onclick=()=>{state.paused=true;state.running=false;notify('جارٍ إيقاف الإرسال بعد الرسالة الحالية.');update();};
$('#resume').onclick=async()=>{if(!$('#consent').checked){notify('يرجى تأكيد موافقة العملاء من الإعدادات.',true);return;}state.paused=false;state.running=true;update();await runQueue();};
$('#cancel').onclick=()=>{state.cancelled=true;state.paused=false;state.running=false;notify('تم طلب إلغاء الحملة.');update();};

async function loadHistory(){
 if(!state.db){$('#historyRows').innerHTML='<tr><td colspan="5" class="empty">سجل الرسائل متاح بعد فتح التطبيق على Android.</td></tr>';return;}
 try{const r=await state.db.query('SELECT id,name,phone,message,status,created_at,sent_at FROM messages ORDER BY id DESC');state.history=r.values||[];renderHistory();}
 catch(e){$('#historyRows').innerHTML='<tr><td colspan="5" class="empty">تعذر قراءة السجل.</td></tr>';}
}
function renderHistory(){
 const q=norm($('#historySearch').value).toLowerCase(),date=$('#historyDate').value,status=$('#historyStatus').value,body=$('#historyRows');body.innerHTML='';
 const rows=state.history.filter(r=>{
  const day=r[5]?(()=>{const d=new Date(Number(r[5]));return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0')})():'';
  return (!q||String(r[1]||'').toLowerCase().includes(q)||String(r[2]||'').toLowerCase().includes(q))&&(!date||date===day)&&(!status||r[4]===status);
 });
 if(!rows.length){body.innerHTML='<tr><td colspan="5" class="empty">لا توجد نتائج</td></tr>';return;}
 rows.forEach(r=>{const tr=document.createElement('tr');const dt=r[5]?new Date(Number(r[5])).toLocaleString('ar'):'';const st=r[4]==='sent'?'تم الإرسال':r[4]==='failed'?'لم يتم الإرسال':'بانتظار الإرسال';[dt,r[1]||'—',r[2],r[3],st].forEach((v,i)=>{const td=document.createElement('td');td.textContent=v;if(i===4)td.className='state-'+r[4];tr.append(td);});body.append(tr);});
}
$('#historyOpen').onclick=async()=>{$('#homePage').classList.add('hidden');$('#homeBar').classList.add('hidden');$('#historyPage').classList.remove('hidden');await loadHistory();};
$('#historyBack').onclick=()=>{$('#historyPage').classList.add('hidden');$('#homePage').classList.remove('hidden');$('#homeBar').classList.remove('hidden');};
['historySearch','historyDate','historyStatus'].forEach(id=>$('#'+id).addEventListener('input',renderHistory));
$('#settingsOpen').onclick=()=>$('#settingsModal').classList.remove('hidden');
$('#settingsClose').onclick=()=>$('#settingsModal').classList.add('hidden');
$('#settingsModal').addEventListener('click',e=>{if(e.target.id==='settingsModal')$('#settingsModal').classList.add('hidden');});
window.addEventListener('beforeunload',e=>{if(state.running){e.preventDefault();e.returnValue='';}});
async function bootstrap(){await initDb();await refreshSims();update();}
bootstrap().catch(e=>notify('تعذر تهيئة التطبيق: '+e.message,true));

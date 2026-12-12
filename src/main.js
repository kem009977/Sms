import './style.css';
import { Capacitor, registerPlugin } from '@capacitor/core';
import { SQLiteConnection, CapacitorSQLite } from '@capacitor-community/sqlite';
import * as XLSX from 'xlsx';
import initSqlJs from 'sql.js';
import sqlWasmUrl from 'sql.js/dist/sql-wasm.wasm?url';

const BulkSms = registerPlugin('BulkSms');
const $ = (s) => document.querySelector(s);
const state = { rows: [], sent: 0, failed: 0, cursor: 0, running: false, paused: false, campaign: null, simId: -1, db: null, history: [] };
const app = $('#app');

app.innerHTML = `
<header class="topbar"><div class="brand"><div class="logo">و</div><div><b>واصل SMS</b><small>رسائل عملائك… في وقتها</small></div></div><span class="status"><i></i> يعمل محلياً</span></header>
<main>
<section class="welcome"><div><span class="eyebrow">مركز التواصل مع العملاء</span><h1>مرحباً بك 👋</h1><p>استورد بيانات المبيعات وأرسل رسائل العملاء بسهولة وأمان.</p></div><div class="hero-icon">✉</div></section>
<section class="stats">
 <article><span>إجمالي المستلمين</span><strong id="total">0</strong><small>في الحملة الحالية</small></article>
 <article><span>تم الإرسال</span><strong id="sent" class="green">0</strong><small>رسائل ناجحة</small></article>
 <article><span>بانتظار الإرسال</span><strong id="pending">0</strong><small>رسائل متبقية</small></article>
 <article><span>تعذّر الإرسال</span><strong id="failed" class="red">0</strong><small>تحتاج مراجعة</small></article>
</section>
<section class="panel">
 <div class="section-head"><div><span class="eyebrow">الخطوة الأولى</span><h2>استيراد بيانات العملاء</h2></div><span class="step">01</span></div>
 <p class="muted">يدعم Excel وملفات قواعد بيانات SQLite. يجب أن يحتوي كل سجل على رقم هاتف ورسالة خاصة به.</p>
 <div class="import-grid">
  <label class="upload" for="excel"><span class="file-icon green-bg">XLS</span><b>ملف Excel</b><small>Excel 97–2003 (.xls) وExcel (.xlsx) وCSV</small><em>اختيار الملف</em><input id="excel" type="file" accept=".xlsx,.xls,.csv" /></label>
  <label class="upload" for="database"><span class="file-icon blue-bg">DB</span><b>قاعدة SQLite</b><small>.db أو .sqlite أو .sqlite3</small><em>اختيار الملف</em><input id="database" type="file" accept=".db,.sqlite,.sqlite3" /></label>
 </div>
 <div id="dbTables" class="db-tables hidden"></div>
 <div class="hint">ⓘ يتعرف التطبيق تلقائياً على أعمدة الهاتف والرسالة الشائعة، ويمكنك اختيارها عند الحاجة.</div>
</section>
<section class="panel">
 <div class="section-head"><div><span class="eyebrow">الخطوة الثانية</span><h2>مراجعة الرسائل</h2></div><span class="step">02</span></div>
 <div class="toolbar"><div class="search-wrap">⌕ <input id="search" placeholder="ابحث برقم الهاتف أو نص الرسالة" /></div><button id="clear" class="btn light">مسح القائمة</button></div>
 <div class="table-wrap"><table><thead><tr><th>#</th><th>رقم الهاتف</th><th>نص الرسالة</th><th>الحالة</th></tr></thead><tbody id="rows"><tr><td colspan="4" class="empty">لم يتم استيراد بيانات بعد</td></tr></tbody></table></div>
 <div class="table-foot"><span id="shown">0 سجل</span><span>معاينة أول 200 سجل</span></div>
</section>
<section class="panel campaign">
 <div class="section-head"><div><span class="eyebrow">الخطوة الثالثة</span><h2>إعداد وإرسال الحملة</h2></div><span class="step">03</span></div>
 <div class="settings-grid"><div><label>شريحة الاتصال</label><select id="sim"><option value="-1">الشريحة الافتراضية</option></select><small id="simNote">سيتم طلب صلاحية الرسائل عند بدء الإرسال.</small></div><div><label>الفاصل بين الرسائل</label><select id="delay"><option value="0">بدون فاصل</option><option value="500" selected>نصف ثانية (موصى به)</option></select><small>قد يفرض الهاتف أو مشغل الشبكة قيوداً إضافية.</small></div></div>
 <div class="consent"><input id="consent" type="checkbox" /><label for="consent">أؤكد أن هذه الرسائل معاملات مرتبطة بمشتريات فعلية، وأن العملاء وافقوا على استلام رسائل الخدمة، ولن أستخدم التطبيق للرسائل المزعجة.</label></div>
 <div class="progress-area"><div class="progress-label"><b>تقدم الإرسال</b><strong id="percent">0%</strong></div><div class="progress"><span id="bar"></span></div><div class="progress-meta"><span id="progressCount">0 من 0</span><span id="progressState">جاهز للإرسال</span></div></div>
 <div class="actions"><button id="start" class="btn primary" disabled>▶ بدء الإرسال</button><button id="pause" class="btn light" disabled>Ⅱ إيقاف مؤقت</button><button id="resume" class="btn light" disabled>▶ استكمال</button></div>
 <div id="notice" class="notice">استورد ملفاً يحتوي على بيانات العملاء للبدء.</div>
</section>
<section class="panel"><div class="section-head"><div><span class="eyebrow">سجل العمليات</span><h2>آخر نشاط</h2></div></div><div id="activity" class="activity"><p class="empty">لا توجد عمليات بعد.</p></div></section>
<footer>واصل SMS <span>•</span> بياناتك تبقى على جهازك</footer>
</main>
<div id="modal" class="modal hidden"><div class="dialog"><h3>تحديد أعمدة قاعدة البيانات</h3><p class="muted">اختر الجدول والعمود الذي يحتوي على رقم الهاتف والرسالة.</p><label>الجدول</label><select id="tableSelect"></select><label>عمود الهاتف</label><select id="phoneSelect"></select><label>عمود الرسالة</label><select id="messageSelect"></select><div class="actions"><button id="importTable" class="btn primary">استيراد السجلات</button><button id="cancelModal" class="btn light">إلغاء</button></div></div></div>
`;

const log = (msg, type='info') => { const box=$('#activity'); if(box.querySelector('.empty')) box.innerHTML=''; const el=document.createElement('p'); el.className='activity-item '+type; el.textContent=new Date().toLocaleTimeString('ar')+' — '+msg; box.prepend(el); };
const norm = v => String(v ?? '').trim();
const pick = (obj, keys) => { const k=Object.keys(obj).find(x=>keys.includes(x.toLowerCase().replace(/[ _-]/g,''))); return k ? obj[k] : ''; };
const cleanRows = raw => raw.map(x=>({phone:norm(pick(x,['phone','mobile','number','phonenumber','mobilenumber','رقمالهاتف','الهاتف','رقم','الجوال'])), message:norm(pick(x,['message','sms','text','body','الرسالة','نصالرسالة']))})).filter(x=>x.phone && x.message).map(x=>({...x,status:'pending'}));
function update(){
 const total=state.rows.length, done=state.sent+state.failed, pct=total?Math.floor(done/total*100):0;
 $('#total').textContent=total; $('#sent').textContent=state.sent; $('#pending').textContent=Math.max(0,total-done); $('#failed').textContent=state.failed;
 $('#percent').textContent=pct+'%'; $('#bar').style.width=pct+'%'; $('#progressCount').textContent=done+' من '+total; $('#shown').textContent=total+' سجل';
 $('#start').disabled=!total||state.running||done>=total; $('#pause').disabled=!state.running; $('#resume').disabled=!state.paused;
 $('#progressState').textContent=state.running?'جارٍ الإرسال':state.paused?'متوقف مؤقتاً':done===total&&total?'اكتملت الحملة':'جاهز للإرسال';
 renderRows();
}
function renderRows(){
 const q=norm($('#search').value).toLowerCase(), body=$('#rows'); body.innerHTML='';
 const rows=state.rows.filter(r=>r.phone.toLowerCase().includes(q)||r.message.toLowerCase().includes(q)).slice(0,200);
 if(!rows.length){body.innerHTML='<tr><td colspan="4" class="empty">لا توجد سجلات للعرض</td></tr>';return;}
 rows.forEach((r,i)=>{const tr=document.createElement('tr'); const vals=[i+1,r.phone,r.message,r.status==='sent'?'تم الإرسال':r.status==='failed'?'فشل':'بانتظار']; vals.forEach((v,j)=>{const td=document.createElement('td');td.textContent=v;if(j===3)td.className='state-'+r.status;tr.append(td)});body.append(tr)});
}
async function saveRows(){
 if(!state.db) return;
 const db=state.db;
 await db.execute('DELETE FROM messages');
 const batch=state.rows.map(r=>[r.phone,r.message,r.status]);
 for(const r of batch) await db.run('INSERT INTO messages (phone,message,status) VALUES (?,?,?)',r);
 await db.execute('INSERT INTO campaigns (total,sent,failed,created_at) VALUES ('+state.rows.length+',0,0,'+Date.now()+')');
}
async function initDb(){
 if(!Capacitor.isNativePlatform()) return;
 const sqlite=new SQLiteConnection(CapacitorSQLite);
 try { const ret=await sqlite.checkConnectionsConsistency(); const conn=await sqlite.createConnection('wasel',false,'no-encryption',1,false); await conn.open(); await conn.execute('CREATE TABLE IF NOT EXISTS messages(id INTEGER PRIMARY KEY AUTOINCREMENT,phone TEXT NOT NULL,message TEXT NOT NULL,status TEXT DEFAULT "pending")'); await conn.execute('CREATE TABLE IF NOT EXISTS campaigns(id INTEGER PRIMARY KEY AUTOINCREMENT,total INTEGER,sent INTEGER,failed INTEGER,created_at INTEGER)'); state.db=conn; } catch(e){ console.warn('SQLite init',e); }
}
async function loadExcel(file){
 const data=await file.arrayBuffer();
 // SheetJS detects the legacy BIFF formats used by Excel 97–2003 (.xls)
 // as well as modern OOXML workbooks (.xlsx) from the file bytes.
 const wb=XLSX.read(data,{type:'array',cellDates:false,dense:false,WTF:false});
 if(!wb.SheetNames?.length) throw new Error('ملف Excel لا يحتوي على أوراق عمل.');
 const sheet=wb.Sheets[wb.SheetNames[0]];
 if(!sheet || !sheet['!ref']) throw new Error('ورقة Excel الأولى فارغة أو غير قابلة للقراءة.');
 const raw=XLSX.utils.sheet_to_json(sheet,{defval:'',raw:false}); const rows=cleanRows(raw);
 if(!rows.length) throw new Error('لم نعثر على أعمدة رقم الهاتف والرسالة. تأكد من وجود صف عناوين.');
 state.rows=rows;state.sent=0;state.failed=0;state.cursor=0;state.paused=false; await saveRows();update();log('تم استيراد '+rows.length+' سجل من '+file.name,'success');
}
let sqlDb=null, dbTables=[];
async function loadSqlite(file){
 const SQL=await initSqlJs({locateFile:()=>sqlWasmUrl}); const bytes=new Uint8Array(await file.arrayBuffer()); sqlDb=new SQL.Database(bytes);
 const result=sqlDb.exec("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name");
 if(!result.length||!result[0].values.length) throw new Error('قاعدة البيانات لا تحتوي على جداول.');
 dbTables=result[0].values.map(x=>x[0]); $('#tableSelect').innerHTML=dbTables.map(t=>'<option>'+escapeHtml(t)+'</option>').join(''); fillColumns();$('#modal').classList.remove('hidden');
}
function escapeHtml(s){return String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));}
function fillColumns(){
 const t=$('#tableSelect').value, cols=sqlDb.exec('PRAGMA table_info("'+t.replace(/"/g,'""')+'")'); const names=cols[0].values.map(x=>x[1]);
 const phone=names.find(x=>/phone|mobile|number|tel|رقم|جوال|هاتف/i.test(x))||names[0], message=names.find(x=>/message|sms|text|body|رسالة/i.test(x))||names[1]||names[0];
 const opts=names.map(n=>'<option value="'+escapeHtml(n)+'">'+escapeHtml(n)+'</option>').join('');$('#phoneSelect').innerHTML=opts;$('#messageSelect').innerHTML=opts;$('#phoneSelect').value=phone;$('#messageSelect').value=message;
}
$('#tableSelect').addEventListener('change',fillColumns);
$('#importTable').onclick=async()=>{try{const t=$('#tableSelect').value,p=$('#phoneSelect').value,m=$('#messageSelect').value;const res=sqlDb.exec('SELECT "'+p.replace(/"/g,'""')+'","'+m.replace(/"/g,'""')+'" FROM "'+t.replace(/"/g,'""')+'"');state.rows=res[0].values.map(x=>({phone:norm(x[0]),message:norm(x[1]),status:'pending'})).filter(x=>x.phone&&x.message);if(!state.rows.length)throw new Error('لا توجد سجلات صالحة.');state.sent=0;state.failed=0;state.cursor=0;state.paused=false;await saveRows();update();$('#modal').classList.add('hidden');log('تم استيراد '+state.rows.length+' سجل من قاعدة البيانات','success');}catch(e){notify(e.message,true)}};
$('#cancelModal').onclick=()=>$('#modal').classList.add('hidden');
function notify(msg,error=false){$('#notice').textContent=msg;$('#notice').className='notice '+(error?'error':'');}
$('#excel').onchange=async e=>{try{if(e.target.files[0])await loadExcel(e.target.files[0])}catch(err){notify(err.message,true)}e.target.value=''};
$('#database').onchange=async e=>{try{if(e.target.files[0])await loadSqlite(e.target.files[0])}catch(err){notify(err.message,true)}e.target.value=''};
$('#search').oninput=renderRows;
$('#clear').onclick=()=>{if(state.running)return;state.rows=[];state.sent=state.failed=state.cursor=0;update();notify('تم مسح القائمة.');};
async function refreshSims(){
 if(!Capacitor.isNativePlatform()){$('#simNote').textContent='اختر APK على هاتف Android لتفعيل الإرسال الفعلي.';return;}
 try{const r=await BulkSms.listSims();if(r.sims?.length){$('#sim').innerHTML=r.sims.map(s=>'<option value="'+s.subscriptionId+'">'+escapeHtml(s.displayName||('SIM '+s.slotIndex+1))+'</option>').join('');state.simId=Number($('#sim').value);$('#simNote').textContent='اختر الشريحة المناسبة قبل بدء الحملة.';} }catch(e){$('#simNote').textContent='سيتم استخدام الشريحة الافتراضية إذا لم تتوفر معلومات الشرائح.';}
}
$('#sim').onchange=e=>state.simId=Number(e.target.value);
const sleep=ms=>new Promise(r=>setTimeout(r,ms));
async function sendOne(row){
 if(!Capacitor.isNativePlatform()) throw new Error('إرسال SMS الحقيقي متاح من تطبيق Android المثبت فقط.');
 const result=await BulkSms.send({phone:row.phone,message:row.message,subscriptionId:state.simId});
 return result;
}
$('#start').onclick=async()=>{if(!$('#consent').checked){notify('يرجى تأكيد أن الرسائل مخصصة لعملاء وافقوا على استقبالها.',true);return;}if(!state.rows.length)return;
 try{await BulkSms.requestSmsPermission();state.running=true;state.paused=false;notify('بدأ إرسال الحملة. لا تغلق التطبيق أثناء الإرسال.');update();log('بدأت الحملة — '+state.rows.length+' رسالة');await runQueue();}catch(e){state.running=false;notify(e.message||'تعذر بدء الإرسال',true);update();}};
async function runQueue(){
 while(state.cursor<state.rows.length&&state.running){
  if(state.paused)break;
  const row=state.rows[state.cursor];
  try{await sendOne(row);row.status='sent';state.sent++;log('تم إرسال الرسالة إلى '+row.phone,'success');}
  catch(e){row.status='failed';state.failed++;log('فشل الإرسال إلى '+row.phone+': '+(e.message||'خطأ غير معروف'),'error');}
  state.cursor++;update();
  if(state.cursor<state.rows.length) await sleep(Number($('#delay').value));
  if(state.db){try{await state.db.run('UPDATE messages SET status=? WHERE id=?',[row.status,state.cursor]);}catch{}}
 }
 if(state.cursor>=state.rows.length){state.running=false;state.paused=false;notify('انتهت الحملة. راجع سجل النتائج للرسائل الفاشلة.');log('اكتملت الحملة. نجاح: '+state.sent+'، فشل: '+state.failed,'success');}
 else if(state.paused){state.running=false;notify('تم الإيقاف المؤقت. يمكنك الاستكمال من حيث توقفت.');}
 update();
}
$('#pause').onclick=()=>{state.paused=true;state.running=false;notify('جارٍ إيقاف الحملة بعد انتهاء الرسالة الحالية.');update();};
$('#resume').onclick=async()=>{if(!$('#consent').checked){notify('أكد موافقة العملاء أولاً.',true);return;}state.paused=false;state.running=true;update();log('استكمال الحملة من السجل '+(state.cursor+1));await runQueue();};
window.addEventListener('beforeunload',e=>{if(state.running){e.preventDefault();e.returnValue='';}});
async function bootstrap(){ await initDb(); await refreshSims(); update(); }
bootstrap().catch(e=>notify('تعذر تهيئة التطبيق: '+e.message,true));

/**
 * 塚本道場 個人タスク（羅針盤に出さないタスク）
 * 羅針盤の Code.gs とは別の Apps Script プロジェクト。
 * データは羅針盤と同じスプレッドシートの『app_個人タスク』シートに保存する。
 *
 * 設置：
 *   1. script.google.com で新しいプロジェクト「塚本道場 個人タスク」を作り、このコードを貼る
 *   2. 関数 setup を1回実行（権限の承認。シートができる）
 *   3. デプロイ → 新しいデプロイ → 種類「ウェブアプリ」、実行ユーザー「自分」、アクセス「全員」
 *   4. 表示された …/exec の URL を kato/index.html の PERSONAL_API_URL に入れる
 * パスコードは羅針盤と同じ 0100（変えるときはスクリプトプロパティ PASSCODE）
 */
const SHEET_ID = '1fFnYluK66vXtxaYNuipfVhvDjohK3hje0lYihus9NOw'; // 羅針盤（理事会ダッシュボード）
const SHEET_NAME = 'app_個人タスク';
const LOG_NAME = 'app_個人タスク_履歴';
const COLS = ['id','person','task','due','priority','status','progress','dod','nextAction','reportNote','blocker','createdBy','createdAt','lastUpdate','updatedBy','deleted','movedTo'];
const EDITABLE = ['task','due','priority','status','progress','dod','nextAction','reportNote','blocker','deleted','movedTo'];
const PERSONS = ['kato'];

function passcode_(){ return PropertiesService.getScriptProperties().getProperty('PASSCODE') || '0100'; }
function out_(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function now_(){ return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm'); }

function sheet_(){
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh){ sh = ss.insertSheet(SHEET_NAME); sh.getRange(1,1,1,COLS.length).setValues([COLS]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
function log_(by, op, id, before, after){
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(LOG_NAME);
  if (!sh){ sh = ss.insertSheet(LOG_NAME); sh.appendRow(['日時','変更者','操作','ID','変更前','変更後']); sh.setFrozenRows(1); }
  sh.appendRow([now_(), by||'', op, id, before?JSON.stringify(before):'', after?JSON.stringify(after):'']);
}
function rows_(){
  const sh = sheet_(); const v = sh.getDataRange().getDisplayValues(); const head = v[0];
  return v.slice(1).map((r,i)=>{ const o={_row:i+2}; head.forEach((h,j)=>o[h]=r[j]); return o; }).filter(o=>o.id);
}
const clean_ = o => { const c={}; COLS.forEach(k=>c[k]=o[k]==null?'':String(o[k])); return c; };

function setup(){ sheet_(); Logger.log('シート「' + SHEET_NAME + '」を用意しました'); }

function doGet(e){
  const p = e.parameter || {};
  if (p.key !== passcode_()) return out_({ok:false, error:'unauthorized'});
  const person = p.person || 'kato';
  const list = rows_().filter(o=>o.person===person && o.deleted!=='1' && !o.movedTo).map(clean_);
  return out_({ok:true, data:{tasks:list, reports:reports_(person, 45)}});
}

function doPost(e){
  let b; try { b = JSON.parse(e.postData.contents); } catch(err){ return out_({ok:false, error:'bad_request'}); }
  if (b.key !== passcode_()) return out_({ok:false, error:'unauthorized'});
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const d = b.data || {}, by = String(b.by||'');
    if (b.action === 'add'){
      if (!d.task) return out_({ok:false, error:'タスクが空です'});
      if (PERSONS.indexOf(d.person)<0) return out_({ok:false, error:'担当が違います'});
      const t = {id:'P-' + Utilities.formatDate(new Date(),'Asia/Tokyo','yyMMddHHmmss') + '-' + Math.floor(Math.random()*90+10),
        person:d.person, task:d.task, due:d.due||'', priority:d.priority||'中', status:d.status||'未着手', progress:d.progress||'0%',
        dod:d.dod||'', nextAction:'', reportNote:'', blocker:'', createdBy:by, createdAt:now_(), lastUpdate:now_(), updatedBy:by, deleted:'', movedTo:''};
      const sh = sheet_(); sh.appendRow(COLS.map(k=>t[k]));
      sh.getRange(sh.getLastRow(), 1, 1, COLS.length).setNumberFormat('@').setValues([COLS.map(k=>t[k])]);
      log_(by, '追加', t.id, null, t);
      return out_({ok:true, data:{task:t}});
    }
    if (b.action === 'update'){
      const r = rows_().find(o=>o.id===d.id); if (!r) return out_({ok:false, error:'タスクが見つかりません'});
      const ch = d.changes || {}, orig = d.orig || {};
      const conflict = Object.keys(orig).filter(k=>EDITABLE.indexOf(k)>=0 && String(r[k]||'')!==String(orig[k]||''));
      if (conflict.length) return out_({ok:false, error:'別の人が先に変えています（' + conflict.join('・') + '）'});
      const sh = sheet_(); const before={}, after={};
      Object.keys(ch).forEach(k=>{ if (EDITABLE.indexOf(k)<0) return; before[k]=r[k]; after[k]=String(ch[k]==null?'':ch[k]); r[k]=after[k]; });
      r.lastUpdate = now_(); r.updatedBy = by;
      const rng = sh.getRange(r._row, 1, 1, COLS.length); rng.setNumberFormat('@'); rng.setValues([COLS.map(k=>r[k]==null?'':r[k])]);
      log_(by, after.movedTo ? '羅針盤へ移動' : after.deleted==='1' ? '削除' : '更新', r.id, before, after);
      return out_({ok:true, data:{task:clean_(r)}});
    }
    if (b.action === 'report'){
      if (PERSONS.indexOf(d.person)<0) return out_({ok:false, error:'担当が違います'});
      if (REPORT_KINDS.indexOf(d.kind)<0) return out_({ok:false, error:'報告の種類が違います'});
      const r = {at:now_(), person:d.person, taskId:String(d.taskId||''), task:String(d.task||''), kind:d.kind, note:String(d.note||'').slice(0,500), by:by};
      const sh = reportSheet_(); sh.appendRow(REPORT_COLS.map(k=>r[k]));
      sh.getRange(sh.getLastRow(), 1, 1, REPORT_COLS.length).setNumberFormat('@').setValues([REPORT_COLS.map(k=>r[k])]);
      let sent = 0; try { sent = notifyReport_(r); } catch(e){ Logger.log('LINE送信エラー：' + e.message); }
      return out_({ok:true, data:{report:r, line:sent}});
    }
    return out_({ok:false, error:'unknown_action'});
  } finally { lock.releaseLock(); }
}

/* ============================================================
 * Google カレンダー連携（一方向：タスク → カレンダー）
 * 専用カレンダー「加藤タスク」に、期限のある未完了タスクを入れる。
 *   ・期限の日の 9:00〜9:30 の予定（前日9時と当日9時に通知）
 *   ・期限を過ぎた未完了タスクは「今日」の 9:00 に【期限切れ○日】として毎日出す
 *   ・完了・削除・羅針盤へ移したタスクの予定は消す
 * カレンダー側で予定を動かしてもタスクには戻さない。1時間ごとに合わせ直す。
 * 準備：サービスに「Google Calendar API」を追加 → setupCalendar を1回実行
 * ============================================================ */
const RASHINBAN_API = 'https://script.google.com/macros/s/AKfycbziWNY_XnUyTjyz_3PqkA2upXDF4mnqGXVqjqUmj24NMUf7859FrEvrvdBOQds1PceP3w/exec';
const CAL_PEOPLE = { kato: { name:'加藤タスク', match:['加藤伊織','伊織','加藤'], share:['wbd43252@gmail.com'] } };
const PAGE_URL = 'https://tanaka254.github.io/tsukamoto-dojo-report/kato/';

function props_(){ return PropertiesService.getScriptProperties(); }
function calFor_(person){
  const key = 'CAL_ID_' + person; let id = props_().getProperty(key);
  let cal = id ? CalendarApp.getCalendarById(id) : null;
  if (!cal){
    cal = CalendarApp.createCalendar(CAL_PEOPLE[person].name, {timeZone:'Asia/Tokyo', color: CalendarApp.Color.RED, summary:'塚本道場 ' + CAL_PEOPLE[person].name + '（自動。タスクの変更はページか羅針盤で）'});
    props_().setProperty(key, cal.getId());
  }
  return cal;
}
function setupCalendar(){
  Object.keys(CAL_PEOPLE).forEach(person=>{
    const cal = calFor_(person);
    CAL_PEOPLE[person].share.forEach(email=>{
      try { Calendar.Acl.insert({role:'reader', scope:{type:'user', value:email}}, cal.getId(), {sendNotifications:true}); Logger.log('共有しました：' + email); }
      catch(e){ Logger.log('共有できませんでした（' + email + '）：' + e.message); }
    });
  });
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='syncCalendar').forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('syncCalendar').timeBased().everyHours(1).create();
  syncCalendar();
}

function parseYmd_(s){ const m = String(s||'').match(/(\d{4})\D(\d{1,2})\D(\d{1,2})/); return m ? new Date(+m[1], +m[2]-1, +m[3]) : null; }
function ymd_(d){ return Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy-MM-dd'); }

function rashinbanTasks_(){
  const r = UrlFetchApp.fetch(RASHINBAN_API + '?key=' + encodeURIComponent(passcode_()) + '&t=' + Date.now(), {muteHttpExceptions:true, followRedirects:true});
  const j = JSON.parse(r.getContentText());
  if (!j.ok) throw new Error('羅針盤を読めませんでした：' + (j.error||''));
  return (j.data && j.data.tasks) || [];
}

function syncCalendar(){
  const lock = LockService.getScriptLock(); if (!lock.tryLock(30000)) return;
  try {
    const today = new Date(); today.setHours(0,0,0,0);
    let rTasks; try { rTasks = rashinbanTasks_(); } catch(e){ Logger.log(e.message); return; } // 読めないときは何も消さない
    const local = rows_().filter(o=>o.deleted!=='1' && !o.movedTo);
    Object.keys(CAL_PEOPLE).forEach(person=>{
      const conf = CAL_PEOPLE[person], cal = calFor_(person);
      const mine = t => { const o = String(t.owner||'').replace(/[\s　]/g,''); return conf.match.some(x=>o.indexOf(x)>=0); };
      const list = rTasks.filter(mine).map(t=>({key:'R:'+t.id, t:t, src:'羅針盤'}))
        .concat(local.filter(o=>o.person===person).map(t=>({key:'P:'+t.id, t:t, src:'ここだけ'})));
      // 期限のある未完了タスク → 予定の中身
      const want = {};
      list.forEach(x=>{
        const t = x.t; if (t.status==='完了') return;
        const due = parseYmd_(t.due); if (!due) return;
        const days = Math.round((due - today)/86400000);
        const day = days < 0 ? today : due;
        const title = (days < 0 ? '【期限切れ' + (-days) + '日】' : days === 0 ? '【今日まで】' : '') + t.task;
        const desc = ['期限：' + t.due, '状態：' + (t.status||'未着手') + '　進み具合：' + (t.progress||'—'), '優先度：' + (t.priority||'—'),
          t.dod ? '完了の条件：' + t.dod : '', t.nextAction ? '次にやること：' + t.nextAction : '',
          '（' + x.src + '　' + t.id + '）', '更新はこちら：' + PAGE_URL].filter(Boolean).join('\n');
        want[x.key] = {title:title, day:ymd_(day), desc:desc};
      });
      const mapKey = 'CAL_MAP_' + person;
      const map = JSON.parse(props_().getProperty(mapKey) || '{}');
      // 要らなくなった予定を消す
      Object.keys(map).forEach(k=>{ if (!want[k]){ try { const ev = cal.getEventById(map[k].id); if (ev) ev.deleteEvent(); } catch(e){} delete map[k]; } });
      // 作る・直す
      Object.keys(want).forEach(k=>{
        const w = want[k], sig = w.title + '|' + w.day + '|' + w.desc;
        let ev = map[k] ? cal.getEventById(map[k].id) : null;
        if (ev && map[k].sig === sig) return;
        const p = w.day.split('-'); const start = new Date(+p[0], +p[1]-1, +p[2], 9, 0), end = new Date(+p[0], +p[1]-1, +p[2], 9, 30);
        if (!ev){ ev = cal.createEvent(w.title, start, end, {description:w.desc}); }
        else { ev.setTitle(w.title); ev.setTime(start, end); ev.setDescription(w.desc); }
        ev.removeAllReminders(); ev.addPopupReminder(0); ev.addPopupReminder(24*60);
        map[k] = {id: ev.getId(), sig: sig};
      });
      props_().setProperty(mapKey, JSON.stringify(map));
      Logger.log(conf.name + '：予定 ' + Object.keys(map).length + ' 件');
    });
  } finally { lock.releaseLock(); }
}

// 権限の確認（外部への接続を許可し直すとき1回実行）
function authorize(){ ScriptApp.requireScopes(ScriptApp.AuthMode.FULL, ['https://www.googleapis.com/auth/script.external_request']); Logger.log('許可されています'); }


/* ============================================================
 * 報告（2026-12-23 追加）
 * ページの「やった・進んだ・終わった・困っている」ボタンの記録を『app_個人タスク_報告』に残し、
 * 社長・師範の LINE（塚本道場 羅針盤アカウント）に知らせる。
 * 毎晩20時台に、その日の報告が無ければ本人へ催促。2日続けて無ければ社長にも知らせる。
 * 準備：
 *   1. スクリプトプロパティ LINE_TOKEN に、羅針盤と同じ「塚本道場 羅針盤」のチャネルアクセストークンを入れる
 *   2. 関数 setupReport を1回実行（シートと毎晩のトリガーができる）
 * 送り先は『app_LINE担当者』（羅針盤LINEに「羅針盤登録」した人）の担当者名で決める。
 * ============================================================ */
const REPORT_NAME = 'app_個人タスク_報告';
const REPORT_COLS = ['at','person','taskId','task','kind','note','by'];
const REPORT_KINDS = ['やった','進んだ','終わった','困っている'];
const PERSON_LABEL = { kato: '加藤' };
const PERSON_SELF = { kato: '加藤伊織' };            // 本人がページで選ぶ名前
const LINE_MATCH = { tanaka:['田中'], shihan:['師範','塚本'], kato:['加藤'] }; // 『app_LINE担当者』の担当者名との照合
const REMIND_ESCALATE_DAYS = 2;                     // この日数つづけて報告が無ければ社長にも知らせる

function reportSheet_(){
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(REPORT_NAME);
  if (!sh){ sh = ss.insertSheet(REPORT_NAME); sh.getRange(1,1,1,7).setValues([['日時','担当','タスクID','タスク','報告','一言','報告した人']]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
function reports_(person, days){
  const v = reportSheet_().getDataRange().getDisplayValues().slice(1);
  const since = new Date(Date.now() - days*86400000);
  return v.map(r=>{ const o={}; REPORT_COLS.forEach((k,i)=>o[k]=r[i]); return o; })
    .filter(o=>o.person===person && o.at && (parseYmd_(o.at)||0) >= new Date(since.getFullYear(), since.getMonth(), since.getDate()));
}
function lineTargets_(keys){
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName('app_LINE担当者'); if (!sh) return [];
  const v = sh.getDataRange().getDisplayValues().slice(1);
  const ids = [];
  v.forEach(r=>{ const uid=r[0], name=String(r[2]||'').replace(/[\s　]/g,''), on=r[4];
    if (!uid || on==='0') return;
    if (keys.some(k=>LINE_MATCH[k].some(m=>name.indexOf(m)>=0)) && ids.indexOf(uid)<0) ids.push(uid); });
  return ids;
}
function linePushTo_(ids, text){
  const token = props_().getProperty('LINE_TOKEN');
  if (!token){ Logger.log('LINE_TOKEN が未設定なので送りません：' + text); return 0; }
  let n = 0;
  ids.forEach(id=>{
    const r = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {method:'post', contentType:'application/json', muteHttpExceptions:true,
      headers:{Authorization:'Bearer ' + token}, payload: JSON.stringify({to:id, messages:[{type:'text', text:text.slice(0,4900)}]})});
    if (r.getResponseCode() === 200) n++; else Logger.log('LINE送信失敗 ' + r.getResponseCode() + ' ' + r.getContentText());
  });
  return n;
}
function notifyReport_(r){
  const who = PERSON_LABEL[r.person] || r.person;
  const mark = {'やった':'✅','進んだ':'▶','終わった':'🎉','困っている':'⚠'}[r.kind] || '';
  const text = ['【' + who + 'タスク】' + mark + r.kind + '（' + (r.by||'') + '）', r.task, r.note ? '一言：' + r.note : '', PAGE_URL + '?who=tanaka'].filter(Boolean).join('\n');
  const keys = ['tanaka','shihan'].filter(k=>!(k==='tanaka' && /田中/.test(r.by)) && !(k==='shihan' && /師範/.test(r.by)));
  return linePushTo_(lineTargets_(keys), text);
}
function daysWithoutReport_(person){
  const rs = reports_(person, 14).filter(o=>o.by===PERSON_SELF[person]);
  const days = {}; rs.forEach(o=>{ const d=parseYmd_(o.at); if (d) days[ymd_(d)]=1; });
  let n = 0; const d = new Date(); d.setHours(0,0,0,0);
  while (n < 14 && !days[ymd_(d)]){ n++; d.setDate(d.getDate()-1); }
  return n; // 0＝今日は報告あり
}
function remindReports(){
  Object.keys(PERSON_SELF).forEach(person=>{
    const n = daysWithoutReport_(person);
    if (n === 0){ Logger.log(person + '：今日は報告あり'); return; }
    const page = PAGE_URL + '?who=' + (person==='kato' ? 'iori' : person);
    linePushTo_(lineTargets_([person]), '【今日の報告】まだ届いていません。\nタスクの「やった・進んだ・終わった・困っている」を押すだけでOKです。\n' + page);
    if (n >= REMIND_ESCALATE_DAYS){
      linePushTo_(lineTargets_(['tanaka']), '【' + (PERSON_LABEL[person]||person) + 'タスク】' + n + '日つづけて報告がありません。\n' + PAGE_URL + '?who=tanaka');
    }
    Logger.log(person + '：報告なし ' + n + '日');
  });
}
function setupReport(){
  reportSheet_();
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='remindReports').forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('remindReports').timeBased().everyDays(1).atHour(20).inTimezone('Asia/Tokyo').create();
  Logger.log('報告シートと毎晩20時台の催促を用意しました。LINE_TOKEN：' + (props_().getProperty('LINE_TOKEN') ? '設定あり' : '未設定'));
  Logger.log('送り先の数：社長 ' + lineTargets_(['tanaka']).length + '・師範 ' + lineTargets_(['shihan']).length + '・加藤 ' + lineTargets_(['kato']).length);
}
// 試し：社長にだけ試しの1通を送る
function testLineToTanaka(){ Logger.log('送った数：' + linePushTo_(lineTargets_(['tanaka']), '【試し】加藤タスクの報告通知のテストです。')); }

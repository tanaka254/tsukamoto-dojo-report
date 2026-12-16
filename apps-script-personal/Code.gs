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
  return out_({ok:true, data:{tasks:list}});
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

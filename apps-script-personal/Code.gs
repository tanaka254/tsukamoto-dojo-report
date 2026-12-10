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

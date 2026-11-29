/**
 * 部活動アンケート（保存・集計用 Apps Script ／ 画面は GitHub Pages）
 * - 回答はこのスプレッドシートの「回答」シートにたまる
 * - 同じスマホからの再回答は、同じ行を上書きする（回答を直す）
 * - 結果画面には、自由記述・「その他」の記入は送らない
 */
const SHEET_NAME = '回答';
const PRIVATE_KEYS = ['comment','k_plan_name']; // 結果画面に出さない設問
const COLUMNS = ['aware','expect','days','when','cost','ride','area','place','worry','coach','help','want','want_other','info','k_time','k_plan','k_plan_name','k_value','k_noclub','comment'];
const HEADERS = ['回答ID','日時','終了の認知','期待','週の日数','平日・休日','費用','送迎','通える範囲','活動場所の希望','不安','指導者に求めること','関われること','あったらいい活動','その他（活動）','情報の受け取り方','【子】長く過ごしていること','【子】入りたい活動','【子】活動の名前','【子】大事にしたいこと','【子】部活がない場合','自由記述','JSON'];

/**
 * 画面はGitHub Pagesに置き、ここは回答の保存と集計だけを受け持つ
 * - GET  ?action=results → 結果（JSON）
 * - POST {rid, answers}  → 保存して結果（JSON）
 */
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    return json_({ ok: true, results: getResults() });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function doPost(e) {
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    return json_({ ok: true, results: submit(data.rid, data.answers) });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

/**
 * 回答を書き込むスプレッドシート
 * - スプレッドシートの「拡張機能」から作ったスクリプトなら、そのスプレッドシート
 * - script.google.com から直接作った場合は、「部活動アンケート 回答」を自動で作って使う
 */
function ss_() {
  let ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) {}
  if (ss) return ss;
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SS_ID');
  if (id) return SpreadsheetApp.openById(id);
  ss = SpreadsheetApp.create('部活動アンケート 回答');
  props.setProperty('SS_ID', ss.getId());
  return ss;
}

/** 最初に一度「実行」する：回答シートを用意して、スプレッドシートのURLを実行ログに出す */
function setup() {
  sheet_();
  Logger.log('回答はこちらにたまります：' + ss_().getUrl());
}

function sheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  }
  return sh;
}

function clean_(v) {
  if (Array.isArray(v)) return v.slice(0, 20).map(x => String(x).slice(0, 100));
  if (v == null) return '';
  return String(v).slice(0, 1000);
}

/** 回答を保存して、最新の集計用データを返す */
function submit(rid, answers) {
  rid = String(rid || '').replace(/[^a-zA-Z0-9-]/g, '').slice(0, 40);
  if (!rid || typeof answers !== 'object') throw new Error('bad request');
  const a = {};
  COLUMNS.forEach(k => { if (answers[k] != null) a[k] = clean_(answers[k]); });

  const row = [rid, new Date()]
    .concat(COLUMNS.map(k => Array.isArray(a[k]) ? a[k].join(' / ') : (a[k] || '')))
    .concat([JSON.stringify(a)]);

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    const last = sh.getLastRow();
    let target = 0;
    if (last > 1) {
      const ids = sh.getRange(2, 1, last - 1, 1).getValues();
      const i = ids.findIndex(r => r[0] === rid);
      if (i >= 0) target = i + 2;
    }
    if (target) sh.getRange(target, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
  } finally {
    lock.releaseLock();
  }
  return getResults();
}

/** 結果画面用：全回答（自由記述・その他の記入を除く） */
function getResults() {
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const jsonCol = HEADERS.length;
  const vals = sh.getRange(2, 1, last - 1, jsonCol).getValues();
  return vals.map(r => {
    let a = {};
    try { a = JSON.parse(r[jsonCol - 1] || '{}'); } catch (e) {}
    PRIVATE_KEYS.forEach(k => delete a[k]);
    Object.keys(a).forEach(k => { if (/_other$/.test(k)) delete a[k]; });
    return { a: a }; // 回答IDは返さない（他人の回答を上書きできないように）
  });
}

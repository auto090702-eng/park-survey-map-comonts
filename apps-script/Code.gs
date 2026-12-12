/**
 * 公園アンケート結果マップ：コメント受付用 Apps Script
 *
 * 1. https://script.google.com で「新しいプロジェクト」を作り、このファイルの中身を貼り付けて保存
 * 2. 上の関数の選択欄で「setup」を選んで「実行」（初回は権限の承認が出ます）
 *    → 回答用スプレッドシートが新しく作られ、URL が実行ログに出ます
 * 3. 「デプロイ」→「新しいデプロイ」→ 種類「ウェブアプリ」
 *      次のユーザーとして実行：自分 ／ アクセスできるユーザー：全員
 *    → 表示された …/exec のURLを index.html の COMMENT_URL に貼る
 *
 * コメントを非表示にしたいときは、スプレッドシートの「表示」列のチェックを外してください。
 * コードを書き換えたら「デプロイを管理」→ 編集 →「新バージョン」で更新します（URLは変わりません）。
 */

const SHEET_NAME = 'コメント';
const HEADERS = ['受付日時', '公園番号', '公園名', 'お名前・ご所属', 'コメント', '表示'];
const MAX_TEXT = 500, MAX_WHO = 30;

function setup() {
  const props = PropertiesService.getScriptProperties();
  let ss = null;
  const id = props.getProperty('SHEET_ID');
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) ss = SpreadsheetApp.getActiveSpreadsheet(); // スプレッドシートから開いたスクリプトならそれを使う
  if (!ss) ss = SpreadsheetApp.create('公園アンケート結果マップ コメント');
  props.setProperty('SHEET_ID', ss.getId());

  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.getSheets().length === 1 && ss.getSheets()[0].getLastRow() === 0
      ? ss.getSheets()[0].setName(SHEET_NAME) : ss.insertSheet(SHEET_NAME);
  }
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold').setBackground('#eef2f0');
  sh.setFrozenRows(1);
  sh.setColumnWidth(1, 140); sh.setColumnWidth(2, 70); sh.setColumnWidth(3, 180);
  sh.setColumnWidth(4, 150); sh.setColumnWidth(5, 420); sh.setColumnWidth(6, 50);
  sh.getRange('E:E').setWrap(true);
  Logger.log('回答用スプレッドシート: ' + ss.getUrl());
}

function sheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('not_setup');
  return SpreadsheetApp.openById(id).getSheetByName(SHEET_NAME);
}

function list_() {
  const sh = sheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, HEADERS.length).getValues()
    .filter(r => r[5] !== false && r[4] !== '')
    .map(r => ({ at: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
                 no: Number(r[1]), who: String(r[3]), text: String(r[4]) }));
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// スプレッドシートで数式として扱われないようにする
function safe_(s, max) {
  s = String(s || '').replace(/\r\n?/g, '\n').trim().slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function doGet(e) {
  try { return json_({ ok: true, comments: list_() }); }
  catch (err) { return json_({ ok: false, error: String(err.message || err) }); }
}

function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents);
    if (b.hp) return json_({ ok: true, comments: list_() });          // ボット対策（隠し欄に入力があれば保存しない）
    const no = Number(b.no);
    if (!Number.isInteger(no) || no < 0 || no > 999) throw new Error('bad_no');
    const text = safe_(b.text, MAX_TEXT);
    if (!text) throw new Error('empty');
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const sh = sheet_();
      sh.appendRow([new Date(), no, safe_(b.name, 60), safe_(b.who, MAX_WHO), text, true]);
      sh.getRange(sh.getLastRow(), 6).insertCheckboxes().setValue(true);
    } finally { lock.releaseLock(); }
    return json_({ ok: true, comments: list_() });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

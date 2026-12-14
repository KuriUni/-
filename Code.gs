// 出勤簿入力用 高速同期スクリプト（スタンドアロン版）
// Apps Scriptの新規プロジェクトに貼って、ウェブアプリとしてデプロイしてください。
// 実行ユーザー「自分」、アクセスできるユーザー「全員」。
// デプロイ後に setup を1回実行すると、見出しの整備と、シート直接編集時の
// 更新時刻・反映待ちフラグ付け（onEditトリガー）が有効になります。
const TOKEN = "ここに合言葉を設定"; // ページ側と共有する合言葉（実値はリポジトリに入れない）
const SPREADSHEET_ID = "ここに入力用スプレッドシートのIDを設定"; // 「出勤簿入力用」のID
const SHEET_NAME = '入力';
const HEADERS = ['日付','勤怠区分','作業開始時刻','作業終了時刻','休憩時間','勤務場所','経費','定期券期間内','備考'];
const EXTRA_HEADERS = ['更新時刻','反映待ち','チェック'];

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    if (!body || body.token !== TOKEN) return json_({ ok: false, error: '合言葉が一致しません。Apps Script側のTOKENとページ側の合言葉を同じにしてください。' });
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const sheet = ensureSheet_();
      if (body.action === 'ping') return json_({ ok: true });
      if (body.action === 'sync') { sync_(sheet, body.upserts || [], body.deletes || []); return json_({ ok: true }); }
      if (body.action === 'list') return json_({ ok: true, rows: list_(sheet) });
      if (body.action === 'markReflected') { markReflected_(sheet, body.dates || []); return json_({ ok: true }); }
      return json_({ ok: false, error: '不明な操作です。' });
    } finally { lock.releaseLock(); }
  } catch (err) {
    return json_({ ok: false, error: 'Apps Scriptでエラー: ' + err.message });
  }
}

// 初回に1回実行する（見出しJ:Lの追加と、直接編集用トリガーの作成）
function setup() {
  ensureSheet_();
  ensureEditTrigger_();
  return '設定完了';
}

function ensureEditTrigger_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const exists = ScriptApp.getProjectTriggers().some(function (t) {
    return t.getHandlerFunction() === 'onEdit';
  });
  if (!exists) {
    ScriptApp.newTrigger('onEdit').forSpreadsheet(ss).onEdit().create();
  }
}

// シートを直接編集したときも、更新時刻と反映待ちフラグを即時付ける
function onEdit(e) {
  const sheet = e.range.getSheet();
  if (sheet.getParent().getId() !== SPREADSHEET_ID) return;
  if (sheet.getName() !== SHEET_NAME) return;
  const row = e.range.getRow(), col = e.range.getColumn();
  if (row < 2 || col > 9) return;
  ensureSheet_();
  const values = sheet.getRange(row, 1, 1, 9).getValues()[0];
  sheet.getRange(row, 10, 1, 3).setValues([[new Date(), true, checkRow_(values)]]);
}

function ensureSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  const head = sheet.getRange(1, 1, 1, 12).getValues()[0];
  for (let i = 0; i < 9; i++) {
    if (String(head[i] || '') !== HEADERS[i]) {
      if (head[i]) throw new Error('見出しが想定と違います（' + (i + 1) + '列目）。');
      sheet.getRange(1, i + 1).setValue(HEADERS[i]);
    }
  }
  sheet.getRange(1, 10, 1, 3).setValues([EXTRA_HEADERS]);
  sheet.setFrozenRows(1);
  return sheet;
}

function sync_(sheet, upserts, deletes) {
  const map = dateRowMap_(sheet);
  const delRows = deletes.map(d => map[d]).filter(Boolean).sort((a, b) => b - a);
  delRows.forEach(r => sheet.deleteRow(r));
  const map2 = dateRowMap_(sheet);
  const now = new Date();
  upserts.forEach(en => {
    const values = [en.date, en.category || '', en.startTime || '', en.endTime || '',
      en.breakTime || '', en.workplace || '',
      (en.expense === null || en.expense === undefined) ? '' : en.expense,
      !!en.commuterPass, en.note || '', now, true, checkEntry_(en)];
    const row = map2[en.date];
    if (row) sheet.getRange(row, 1, 1, 12).setValues([values]);
    else { sheet.appendRow(values); map2[en.date] = sheet.getLastRow(); }
  });
  const last = sheet.getLastRow();
  if (last > 2) sheet.getRange(2, 1, last - 1, 12).sort({ column: 1, ascending: true });
  SpreadsheetApp.flush();
}

function list_(sheet) {
  const last = sheet.getLastRow();
  if (last < 2) return [];
  const values = sheet.getRange(2, 1, last - 1, 9).getValues();
  const rows = [];
  values.forEach((v, i) => {
    if (v.every(c => c === '' || c === null)) return;
    const date = normDate_(v[0]);
    if (!date) throw new Error((i + 2) + '行目の日付を読み取れません。');
    rows.push({
      date: date,
      category: String(v[1] || ''),
      startTime: normTime_(v[2]), endTime: normTime_(v[3]), breakTime: normTime_(v[4]),
      workplace: String(v[5] || ''),
      expense: (v[6] === '' || v[6] === null) ? null : Number(String(v[6]).replace(/[¥,]/g, '')),
      commuterPass: v[7] === true || String(v[7]).toUpperCase() === 'TRUE' || v[7] === 1,
      note: String(v[8] || ''),
    });
  });
  return rows;
}

function markReflected_(sheet, dates) {
  const map = dateRowMap_(sheet);
  dates.forEach(d => { if (map[d]) sheet.getRange(map[d], 11).setValue(false); });
  SpreadsheetApp.flush();
}

function dateRowMap_(sheet) {
  const last = sheet.getLastRow();
  const map = {};
  if (last < 2) return map;
  sheet.getRange(2, 1, last - 1, 1).getValues().forEach((v, i) => {
    const d = normDate_(v[0]);
    if (d) map[d] = i + 2;
  });
  return map;
}

function normDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const m = String(v || '').trim().match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (!m) return '';
  return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
}

function normTime_(v) {
  if (v === '' || v === null || v === undefined) return '';
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'HH:mm');
  if (typeof v === 'number') {
    const mins = Math.round(v * 24 * 60);
    return ('0' + Math.floor(mins / 60)).slice(-2) + ':' + ('0' + (mins % 60)).slice(-2);
  }
  const m = String(v).trim().match(/^(\d{1,2}):(\d{2})/);
  return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : '';
}

function checkEntry_(en) {
  return checkRow_([en.date, en.category, en.startTime, en.endTime, en.breakTime]);
}

function checkRow_(v) {
  const start = normTime_(v[2]), end = normTime_(v[3]);
  if (!!start !== !!end) return '開始・終了時刻は両方入力';
  if (start && start === end) return '開始と終了が同じ時刻';
  return '';
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

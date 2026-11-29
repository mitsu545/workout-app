// 3UP（運動アプリ）の保存係
// 置き場所：スプシ「運動アプリ_db」にひもづいた Apps Script に、このファイルの中身を丸ごと貼る
// 合言葉はコードに書かない：Apps Script の「スクリプト プロパティ」に KEY という名前で入れる
// アプリから「1回の完了＝1行」と「メニュー」を受け取って書く。action:'read' のときだけ、運動ログとメニューを返す（iPhone のデータが消えたあとの復元用）

const LOG = '運動ログ', MENU = 'メニュー設定';
const LOG_HEAD = ['timestamp', 'date', 'kind', 'menu', 'mind', 'canceled'];
const MENU_HEAD = ['kind', 'order', 'item', 'amount', 'mind'];

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const key = PropertiesService.getScriptProperties().getProperty('KEY');
    if (!key || req.key !== key) return out_({ ok: false, error: '合言葉がちがいます' });
    if (req.action === 'read') return out_({ ok: true, rows: readLogs_(), menu: readMenu_() });  // 読むだけ。書き込みはしない
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);  // 2回続けて押されても、書き込みがぶつからないように順番待ち
    try {
      if (Array.isArray(req.rows) && req.rows.length) upsertLogs_(req.rows);
      if (req.menu) writeMenu_(req.menu);
    } finally {
      lock.releaseLock();
    }
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// タブがなければ作る。全部の列を「書式なしテキスト」にして、日付が勝手に変換されないようにする
function sheet_(name, head) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, sh.getMaxRows(), head.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

// 同じ timestamp の行があれば上書き（取り消しの反映。送り直しても二重にならない）、なければ下に足す
function upsertLogs_(rows) {
  const sh = sheet_(LOG, LOG_HEAD);
  const last = sh.getLastRow();
  const ts = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0])) : [];
  rows.forEach(r => {
    const v = [LOG_HEAD.map(h => (r[h] == null ? '' : String(r[h])))];
    const i = ts.indexOf(String(r.timestamp));
    const at = i >= 0 ? i + 2 : ts.push(String(r.timestamp)) + 1;
    sh.getRange(at, 1, 1, LOG_HEAD.length).setNumberFormat('@').setValues(v);
  });
}

// メニューは毎回まるごと書き直す（種類×種目＝1行。意識することは各種類の1行目にだけ書く）
function writeMenu_(menu) {
  const sh = sheet_(MENU, MENU_HEAD);
  const rows = [];
  Object.keys(menu).forEach(kind => {
    const m = menu[kind] || {}, items = Array.isArray(m.items) ? m.items : [];
    if (!items.length) rows.push([kind, '', '', '', m.mind || '']);
    items.forEach((x, i) => rows.push([kind, String(i + 1), x.item || '', x.amount || '', i === 0 ? (m.mind || '') : '']));
  });
  const last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, MENU_HEAD.length).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, MENU_HEAD.length).setNumberFormat('@').setValues(rows);
}

// 運動ログを全部返す（全列を文字として）
function readLogs_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(LOG);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, LOG_HEAD.length).getValues()
    .map(r => { const o = {}; LOG_HEAD.forEach((h, i) => { o[h] = String(r[i]); }); return o; });
}

// メニュー設定を { 種類: { mind, items: [{order,item,amount}] } } の形で返す
function readMenu_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(MENU);
  if (!sh || sh.getLastRow() < 2) return {};
  const out = {};
  sh.getRange(2, 1, sh.getLastRow() - 1, MENU_HEAD.length).getValues().forEach(r => {
    const kind = String(r[0]).trim();
    if (!kind) return;
    const m = out[kind] = out[kind] || { mind: '', items: [] };
    if (String(r[4]) !== '' && !m.mind) m.mind = String(r[4]);
    if (String(r[2]) !== '') m.items.push({ order: Number(r[1]) || 0, item: String(r[2]), amount: String(r[3]) });
  });
  Object.keys(out).forEach(k => out[k].items.sort((a, b) => a.order - b.order));
  return out;
}

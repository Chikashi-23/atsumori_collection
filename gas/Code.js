/**
 * あつもり収集帳 — API（Google Apps Script）
 * 画面（index.html）は GitHub Pages に置き、このスクリプトはデータの読み書きだけを担当します。
 *
 * 前提：「あつもり」シートがあるスプレッドシートの［拡張機能］→［Apps Script］から作成した
 *       （スプレッドシートに紐づいた）スクリプトとして使います。
 *       1行目の見出し：名前 / タブ / タイプ / 気分 / 色 / 取得
 *
 * スクリプトプロパティ：
 *   API_TOKEN … 画面から送られる合言葉（createToken() を一度実行すると作成されます）
 */
const CONFIG = {
  SPREADSHEET_ID: '',   // 空 = 紐づいているスプレッドシートを使う
  SHEET: 'あつもり',
  // タブの並び順。空ならシートに出てくる順。例：['生き物', '発掘', '美術品', '植物', '曲', 'レシピ']
  TAB_ORDER: [],
};

/* ---------- API入口 ---------- */

/** 動作確認用：ブラウザでURLを開くと {"ok":true,...} が表示されます */
function doGet() {
  return json_({ ok: true, service: 'atsumori-api' });
}

const API_FUNCTIONS = {
  getData: () => getData(),
  setGot: (row, name, value) => setGot(row, name, value),
};

/** 送信形式：{ token, fn, args }（Content-Type: text/plain） */
function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); }
  catch (err) { return json_({ ok: false, error: 'bad_request' }); }

  const token = PropertiesService.getScriptProperties().getProperty('API_TOKEN');
  if (!token || req.token !== token) return json_({ ok: false, error: 'unauthorized' });

  const fn = API_FUNCTIONS[req.fn];
  if (!fn) return json_({ ok: false, error: 'unknown_function' });

  try {
    return json_({ ok: true, data: fn.apply(null, Array.isArray(req.args) ? req.args : []) });
  } catch (err) {
    return json_({ ok: false, error: 'server_error', message: String(err.message || err) });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/** 合言葉を作成してスクリプトプロパティに保存します（初回に一度だけ実行） */
function createToken() {
  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
  PropertiesService.getScriptProperties().setProperty('API_TOKEN', token);
  Logger.log('合言葉：' + token);
}

/* ---------- 読み込み ---------- */

function getData() {
  const sh = sheet_();
  const col = columns_(sh);
  const last = sh.getLastRow();
  if (last < 2) return { items: [], tabs: [] };
  const values = sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();

  const items = [];
  const tabTypes = {};      // タブ → 出てきた順のタイプ一覧
  const tabSeen = [];
  values.forEach((r, i) => {
    const name = String(r[col['名前'] - 1]).trim();
    const tab = String(r[col['タブ'] - 1]).trim();
    if (!name || !tab) return;
    const type = String(r[col['タイプ'] - 1] || '').trim();
    if (!tabTypes[tab]) { tabTypes[tab] = []; tabSeen.push(tab); }
    if (type && tabTypes[tab].indexOf(type) === -1) tabTypes[tab].push(type);
    const got = r[col['取得'] - 1];
    items.push({
      row: i + 2,
      name: name,
      tab: tab,
      type: type,
      mood: col['気分'] ? String(r[col['気分'] - 1] || '').trim() : '',
      color: col['色'] ? String(r[col['色'] - 1] || '').trim() : '',
      got: got === true || String(got).toUpperCase() === 'TRUE',
    });
  });

  const order = CONFIG.TAB_ORDER.filter(t => tabTypes[t]).concat(tabSeen.filter(t => CONFIG.TAB_ORDER.indexOf(t) === -1));
  return { items: items, tabs: order.map(t => ({ name: t, types: tabTypes[t] })) };
}

/* ---------- 更新 ---------- */

/** 取得のオン・オフ。画面を開いた後に行が並べ替えられていたら、誤った行を書き換えないよう止める */
function setGot(row, name, value) {
  const sh = sheet_();
  const col = columns_(sh);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const cur = String(sh.getRange(row, col['名前']).getValue()).trim();
    if (cur !== name) throw new Error('シートの行が変わっています。再読み込みしてください');
    sh.getRange(row, col['取得']).setValue(value === true);
  } finally {
    lock.releaseLock();
  }
  return true;
}

/* ---------- 共通 ---------- */

function sheet_() {
  const ss = CONFIG.SPREADSHEET_ID
    ? SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('スプレッドシートが見つかりません。CONFIG.SPREADSHEET_ID を設定してください');
  const sh = ss.getSheetByName(CONFIG.SHEET);
  if (!sh) throw new Error('「' + CONFIG.SHEET + '」シートがありません');
  return sh;
}

function columns_(sh) {
  const header = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const col = {};
  header.forEach((h, i) => { h = String(h).trim(); if (h) col[h] = i + 1; });
  ['名前', 'タブ', 'タイプ', '取得'].forEach(k => {
    if (!col[k]) throw new Error('「' + CONFIG.SHEET + '」シートに「' + k + '」列がありません');
  });
  return col;
}
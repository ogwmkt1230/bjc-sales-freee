/**
 * 05_WebApp：ウェブアプリ（専用画面）のサーバー側
 *  - doGet で Index.html を返す
 *  - 画面から呼ぶ関数はすべて requireUser_() で利用者を確かめる
 * 画面：月次処理／freee取込データ（確認・修正）／売上グラフ／設定
 */

const APP_TITLE = 'BJC売上 月次処理';
const FREEE_KINDS = {
  income: { sheet: 'freee_収入取引', label: '収入取引', amountCols: [8, 10] },
  transfer: { sheet: 'freee_振替伝票', label: '振替伝票', amountCols: [14, 16, 28, 30] },
  ec: { sheet: 'freee_EC原価振替', label: 'EC原価振替', amountCols: [14, 16, 28, 30] },
};
// 画面から編集できる表（シート名と、1行目の見出し）
const EDITABLE_TABLES = {
  ec: { sheet: '設定_EC取引先', label: 'EC取引先' },
  item: { sheet: '設定_振替品目', label: '振替品目' },
  cp: { sheet: 'CP補填', label: 'CP補填' },
  channel: { sheet: '販路マスタ', label: '販路マスタ', header: ['顧客ID', '顧客名', '販路'] },
};

function doGet() {
  try {
    requireUser_();
  } catch (e) {
    const html = '<div style="font-family:sans-serif;max-width:520px;margin:80px auto;padding:24px;border:1px solid #e5e7eb;border-radius:8px;line-height:1.8">' +
      '<h2 style="margin-top:0;font-size:18px">' + APP_TITLE + '</h2><p>' + String(e.message).replace(/[<>&]/g, '') + '</p></div>';
    return HtmlService.createHtmlOutput(html).setTitle(APP_TITLE).addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  return HtmlService.createHtmlOutputFromFile('Index').setTitle(APP_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 利用者の確認：デプロイした人と、「設定」の 利用者メール に入っている人だけ */
function requireUser_() {
  let owner = '', me = '';
  try {
    owner = Session.getEffectiveUser().getEmail().toLowerCase();
    me = (Session.getActiveUser().getEmail() || '').toLowerCase();
  } catch (e) {
    throw new Error('権限の許可がまだです。デプロイした人がスプレッドシートを開き、メニュー［freee取込］→［初回セットアップ］（または［専用画面を開く］）を一度実行して、表示される権限をすべて許可してください。その後この画面を再読み込みしてください。');
  }
  if (me && me === owner) return me;
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.SETTINGS);
  let allow = [];
  if (sh) {
    sh.getDataRange().getDisplayValues().forEach(r => { if (r[0] === '利用者メール') allow = splitList_(r[1]).map(x => x.toLowerCase()); });
  }
  if (me && allow.indexOf(me) >= 0) return me;
  throw new Error('この画面を使うには、管理者に「設定」シートの 利用者メール への登録を頼んでください（' + (me || 'アドレス不明') + '）');
}

/**
 * 権限の許可と確認（メニューから実行）
 * 専用画面で使う権限（メール・スプレッドシート・Drive）をまとめて使うので、未許可なら許可画面が出る。
 */
function authorizeApp() {
  const email = Session.getEffectiveUser().getEmail();
  SpreadsheetApp.getActive().getName();
  DriveApp.getRootFolder().getName();
  const url = readSettingValue_('専用画面URL') || '（「設定」の 専用画面URL が空です）';
  SpreadsheetApp.getUi().alert('権限は許可されています。\n\n実行したアカウント：' + email +
    '\n専用画面（このスクリプトの最新デプロイ）：' + url +
    '\n\n専用画面は「デプロイした人」の権限で動きます。デプロイした人がこのアカウントと違う場合は、その人もこのメニューを実行してください。');
}

/** メニューから画面のURLを出す */
function openWebApp() {
  // ScriptApp.getService().getUrl() は古い形式のURLを返し、開けないことがあるため、「設定」の 専用画面URL を優先する
  const url = readSettingValue_('専用画面URL') || ScriptApp.getService().getUrl();
  const ui = SpreadsheetApp.getUi();
  if (!url) { ui.alert('ウェブアプリがまだデプロイされていません。READMEの手順でデプロイしてください。'); return; }
  const html = HtmlService.createHtmlOutput('<div style="font-family:sans-serif;font-size:14px;line-height:1.8">' +
    '<a href="' + url + '" target="_blank" style="font-size:16px;font-weight:700;color:#1a73a8">' + APP_TITLE + ' を開く</a>' +
    '<p style="color:#6b7280">ブックマークしておくと、次からスプレッドシートを開かずに使えます。</p></div>').setWidth(360).setHeight(130);
  ui.showModalDialog(html, '専用画面');
}

// ---------------- 月次処理 ----------------

function getHome() {
  const me = requireUser_();
  const ss = SpreadsheetApp.getActive();
  if (!ss.getSheetByName(SHEET.SETTINGS)) return { needSetup: true, me };
  const cfg = readSettings_();
  const p = PropertiesService.getDocumentProperties().getProperties();

  const months = {};
  let monthStatus = 'なし', detailRows = 0;
  const det = ss.getSheetByName(SHEET.DETAIL);
  if (det && det.getLastRow() > 1) {
    det.getRange(2, 1, det.getLastRow() - 1, 3).getDisplayValues().forEach(r => {
      if (!r[0] || r[2] !== '実績') return;
      months[r[0]] = r[1];
      if (r[0] === cfg.month) { detailRows++; monthStatus = r[1]; }
    });
  }
  let checks = [];
  const ch = ss.getSheetByName(SHEET.CHECK);
  if (ch && ch.getLastRow() > 1 && p.freeeMonth === cfg.month) checks = ch.getRange(2, 1, ch.getLastRow() - 1, 4).getDisplayValues();

  return {
    me,
    month: cfg.month,
    months: Object.keys(months).sort().map(m => ({ month: m, status: months[m] })),
    settings: { folderUrl: cfg.folderUrl, masterUrl: cfg.masterUrl, cpIds: cfg.cpIds.join(','), routeA: cfg.routeA.join(','), users: readSettingValue_('利用者メール') },
    raw: p.rawMonth === cfg.month ? { file: p.rawFile, at: fmtTime_(p.rawAt) } : null,
    detail: { status: monthStatus, rows: detailRows, at: p.detailMonth === cfg.month ? fmtTime_(p.detailAt) : '' },
    freee: p.freeeMonth === cfg.month ? { at: fmtTime_(p.freeeAt), edited: countEdits_() } : null,
    exported: p.exportMonth === cfg.month ? { at: fmtTime_(p.exportAt) } : null,
    checks,
  };
}

function saveBasicSettings(obj) {
  requireUser_();
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.SETTINGS);
  const v = sh.getDataRange().getValues();
  const map = { '対象月': obj.month, 'ACE_CSVフォルダURL': obj.folderUrl, '商品マスタURL': obj.masterUrl, 'CP商品ID': obj.cpIds, '収入データの決済種別': obj.routeA, '利用者メール': obj.users };
  const seen = {};
  v.forEach((r, i) => {
    if (i === 0 || !(r[0] in map)) return;
    seen[r[0]] = true;
    if (map[r[0]] === undefined) return;
    sh.getRange(i + 1, 2).setNumberFormat('@').setValue(String(map[r[0]]).trim());
  });
  if (!seen['利用者メール'] && obj.users !== undefined) {
    sh.appendRow(['利用者メール', String(obj.users).trim(), '画面を使える人のメール（カンマ区切り）。デプロイした人は常に使える']);
  }
  readSettings_();
  return getHome();
}

function runStep(step) {
  requireUser_();
  const cfg = readSettings_();
  let res = null;
  switch (step) {
    case 'importDrive': res = importAceCsv(); break;
    case 'detail': res = updateDetail(); break;
    case 'freee': buildFreeeData(); break;
    case 'export': exportFreeeCsv(); break;
    case 'confirm': res = confirmMonth_(cfg.month); break;
    case 'all': updateDetail(); buildFreeeData(); break;
    default: throw new Error('不明な処理：' + step);
  }
  return { result: res, home: getHome() };
}

function uploadAndRunAll(base64, fileName) {
  requireUser_();
  importUploadedCsv(base64, fileName);
  return runStep('all');
}

// ---------------- freee取込データ ----------------

function getFreeeData(kind) {
  requireUser_();
  const k = FREEE_KINDS[kind];
  if (!k) throw new Error('不明なデータ：' + kind);
  const sh = SpreadsheetApp.getActive().getSheetByName(k.sheet);
  if (!sh || sh.getLastRow() < 1) return { kind, label: k.label, header: [], rows: [], edited: [] };
  const v = sh.getDataRange().getValues();
  const header = v.shift().map(String);
  const rows = v.map(r => r.map(x => (x instanceof Date ? Utilities.formatDate(x, 'Asia/Tokyo', 'yyyy/M/d') : x)));
  return { kind, label: k.label, header, rows, amountCols: k.amountCols, edited: readEdits_(kind) };
}

/** 1行を書き換える（i は見出しを除いた0始まりの行番号） */
function saveFreeeRow(kind, i, values) {
  requireUser_();
  const k = FREEE_KINDS[kind];
  if (!k) throw new Error('不明なデータ：' + kind);
  const sh = SpreadsheetApp.getActive().getSheetByName(k.sheet);
  const width = sh.getLastColumn();
  if (!Array.isArray(values) || values.length !== width) throw new Error('列の数が合いません');
  if (i < 0 || i + 2 > sh.getLastRow()) throw new Error('行が見つかりません');
  const row = values.map((x, c) => (k.amountCols.indexOf(c) >= 0 ? toNum_(x) : String(x)));
  sh.getRange(i + 2, 1, 1, width).setValues([row]);
  const e = readEdits_(kind);
  if (e.indexOf(i) < 0) e.push(i);
  writeEdits_(kind, e);
  return getFreeeData(kind);
}

function readEdits_(kind) {
  try { return JSON.parse(PropertiesService.getDocumentProperties().getProperty('edits_' + kind) || '[]'); } catch (e) { return []; }
}
function writeEdits_(kind, arr) {
  PropertiesService.getDocumentProperties().setProperty('edits_' + kind, JSON.stringify(arr));
}
function countEdits_() {
  return Object.keys(FREEE_KINDS).reduce((s, k) => s + readEdits_(k).length, 0);
}
/** freee取込データを作り直したときは、手修正の印を消す */
function clearEdits_() {
  const p = PropertiesService.getDocumentProperties();
  Object.keys(FREEE_KINDS).forEach(k => p.deleteProperty('edits_' + k));
}

// ---------------- 売上グラフ ----------------

function getSales() {
  requireUser_();
  const ss = SpreadsheetApp.getActive();
  const det = ss.getSheetByName(SHEET.DETAIL);
  const out = { months: [], channels: [], byChannel: {}, cp: {}, split: {}, status: {}, top: {} };
  if (!det || det.getLastRow() < 2) return out;

  const chMap = {};
  const chSheet = ss.getSheetByName(EDITABLE_TABLES.channel.sheet);
  if (chSheet && chSheet.getLastRow() > 0) {
    chSheet.getDataRange().getDisplayValues().slice(1).forEach(r => { if (r[0] && r[2]) chMap[String(r[0]).trim()] = r[2]; });
  }
  const v = det.getRange(2, 1, det.getLastRow() - 1, DETAIL_HEADER.length).getValues();
  const disp = det.getRange(2, 1, det.getLastRow() - 1, 1).getDisplayValues();
  const months = {}, chans = {}, cust = {};
  v.forEach((r, i) => {
    const m = disp[i][0]; if (!m) return;
    const kubun = r[7], ex = toNum_(r[12]), cid = String(r[3]).trim();
    months[m] = true;
    if (r[2] === '実績') out.status[m] = r[1];
    if (kubun === 'CP値引') { out.cp[m] = (out.cp[m] || 0) + ex; return; }
    if (kubun === '支払分割調整') { out.split[m] = (out.split[m] || 0) + ex; return; }
    if (kubun !== '売上高') return;
    const ch = chMap[cid] || '卸';
    chans[ch] = true;
    out.byChannel[ch] = out.byChannel[ch] || {};
    out.byChannel[ch][m] = (out.byChannel[ch][m] || 0) + ex;
    const ck = m + '|' + cid;
    if (!cust[ck]) cust[ck] = { m, cid, name: r[4], ch, ex: 0 };
    cust[ck].ex += ex;
  });
  out.months = Object.keys(months).sort();
  const order = ['卸', '内部取引', 'EC', 'EC（委託販売）'];
  out.channels = Object.keys(chans).sort((a, b) => ((order.indexOf(a) + 1) || 99) - ((order.indexOf(b) + 1) || 99));
  Object.values(cust).forEach(c => { (out.top[c.m] = out.top[c.m] || []).push(c); });
  Object.keys(out.top).forEach(m => { out.top[m] = out.top[m].sort((a, b) => b.ex - a.ex).slice(0, 15); });
  return out;
}

// ---------------- 設定の表 ----------------

function getTables() {
  requireUser_();
  const ss = SpreadsheetApp.getActive();
  const res = {};
  Object.keys(EDITABLE_TABLES).forEach(key => {
    const t = EDITABLE_TABLES[key];
    const sh = ss.getSheetByName(t.sheet);
    let v = sh && sh.getLastRow() > 0 ? sh.getDataRange().getDisplayValues() : [];
    if (!v.length && t.header) v = [t.header];
    res[key] = { label: t.label, header: v[0] || [], rows: v.slice(1).filter(r => r.some(x => x !== '')) };
  });
  return res;
}

function saveTable(key, rows) {
  requireUser_();
  const t = EDITABLE_TABLES[key];
  if (!t) throw new Error('不明な表：' + key);
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(t.sheet);
  if (!sh) { sh = ss.insertSheet(t.sheet); sh.getRange(1, 1, 1, t.header.length).setValues([t.header]); }
  const width = Math.max(sh.getLastColumn(), (t.header || []).length, 1);
  const clean = (rows || []).map(r => Array.from({ length: width }, (_, j) => String(r[j] == null ? '' : r[j]).trim()))
    .filter(r => r.some(x => x !== ''));
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, width).clearContent();
  if (clean.length) {
    sh.getRange(2, 1, clean.length, width).setNumberFormat('@').setValues(clean);
  }
  return getTables();
}

// ---------------- 共通 ----------------

function readSettingValue_(key) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.SETTINGS);
  if (!sh) return '';
  let val = '';
  sh.getDataRange().getDisplayValues().forEach(r => { if (r[0] === key) val = r[1]; });
  return val;
}

function fmtTime_(iso) {
  return iso ? Utilities.formatDate(new Date(iso), 'Asia/Tokyo', 'M/d HH:mm') : '';
}

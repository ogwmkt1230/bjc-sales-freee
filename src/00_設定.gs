/**
 * BJC売上 freee取込データ自動作成
 * 00_設定：シート名・既定値・設定シートの読み書き
 *
 * 置き場所：スプレッドシート「BJC売上分析データ」の Apps Script
 * 分析シート（販路別売上など）は「貼付用」を参照する。このスクリプトは「貼付用」の対象月の行だけを入れ替える。
 */

const SHEET = {
  SETTINGS: '設定',
  EC: '設定_EC取引先',
  ITEM: '設定_振替品目',
  CP: 'CP補填',
  RAW: '受注データ',
  DETAIL: '貼付用',      // 分析シートが参照する明細（月度×顧客×商品×税率×決済種別）
  INCOME: 'freee_収入取引',
  TRANSFER: 'freee_振替伝票',
  ECCOST: 'freee_EC原価振替',
  CHECK: 'チェック',
};

// 設定シートの既定値（初回セットアップで書き込む）
const DEFAULT_SETTINGS = [
  ['対象月', '2026-09', '売上日で月度を決める（yyyy-MM）'],
  ['ACE_CSVフォルダURL', '', 'ACE 9000受注データのCSVを置くDriveフォルダ'],
  ['CP商品ID', 'O02LR02006', 'CP値引の商品ID。複数ならカンマ区切り（月ごとに変わることがある）'],
  ['CP勘定科目_既定', '販売促進費_CP値引', 'CP補填シートに伝票番号が無いときの勘定科目（チェックで警告）'],
  ['収入データの決済種別', '売掛,都度請求,なし', 'freee収入取引（取引先別）で計上する決済種別。それ以外は振替伝票'],
  ['商品マスタURL', '', 'BJCグループ商品マスタのスプレッドシートURL'],
  ['商品マスタシート名', '商品マスタ', ''],
  ['商品マスタ見出し行', '6', '「新_商品ID」「原価」がある行'],
  ['収入取引_品目', '売上_通常商品', ''],
  ['利用者メール', '', '専用画面を使える人のメール（カンマ区切り）。デプロイした人は常に使える'],
  ['専用画面URL', '', 'Apps Scriptの［デプロイを管理］に出るウェブアプリのURL（メニュー［専用画面を開く］で使う）'],
];

const DEFAULT_EC = [
  ['取引先コード', '取引先名', 'マイナスをそのまま計上', 'メモ'],
  ['1774393', 'Amazonジャパン合同会社', '', ''],
  ['1774396', 'eBay Japan合同会社（Qoo10）', '', ''],
  ['1774395', 'LINEヤフー株式会社', '', ''],
  ['12033', '株式会社ＲｉＬｉＳｈ', '〇', '委託販売。売掛金/未払金の仕訳が別途必要'],
  ['1774847', '株式会社Ｓ', '', ''],
];

const DEFAULT_ITEM = [
  ['決済種別略名称', '品目', '摘要の表記'],
  ['代引', '売上_通常商品(代引)', '代引'],
  ['AMEX決済', '売上_クレジットカード決済', 'AMEX決済'],
  ['NP', '売上_NP掛け払い', 'NP掛け払い'],
  ['NP掛け払い', '売上_NP掛け払い', 'NP掛け払い'],
  ['ペイペイ', '売上_ペイペイ', 'ペイペイ'],
  ['無料', '売上_通常商品', '無料'],
];

const DEFAULT_CP = [
  ['伝票番号', '勘定科目', '顧客ID', '顧客名', '請求月', '申請番号'],
];

/** 初回セットアップ：設定系シートを作る（既にあれば中身は残す） */
function setupSheets() {
  const ss = SpreadsheetApp.getActive();
  ensureSheet_(ss, SHEET.SETTINGS, [['項目', '値', '説明']].concat(DEFAULT_SETTINGS));
  ensureSheet_(ss, SHEET.EC, DEFAULT_EC);
  ensureSheet_(ss, SHEET.ITEM, DEFAULT_ITEM);
  ensureSheet_(ss, SHEET.CP, DEFAULT_CP);
  SpreadsheetApp.getUi().alert('設定シートを用意しました。「設定」のフォルダURLと商品マスタURLを入れてください。');
}

function ensureSheet_(ss, name, rows) {
  let sh = ss.getSheetByName(name);
  if (sh) return sh;
  sh = ss.insertSheet(name);
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sh.getRange(1, 1, 1, rows[0].length).setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.getRange('A:A').setNumberFormat('@');
  return sh;
}

/** 設定値をオブジェクトで返す */
function readSettings_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.SETTINGS);
  if (!sh) throw new Error('「設定」シートがありません。メニューの「初回セットアップ」を実行してください。');
  const v = sh.getDataRange().getDisplayValues();
  const s = {};
  v.slice(1).forEach(r => { if (r[0]) s[r[0]] = String(r[1]).trim(); });
  const month = s['対象月'];
  if (!/^\d{4}-\d{2}$/.test(month)) throw new Error('「対象月」は 2026-09 の形で入れてください。');
  return {
    month,
    folderUrl: s['ACE_CSVフォルダURL'],
    cpIds: splitList_(s['CP商品ID']),
    cpDefault: s['CP勘定科目_既定'] || '販売促進費_CP値引',
    routeA: splitList_(s['収入データの決済種別']),
    masterUrl: s['商品マスタURL'],
    masterSheet: s['商品マスタシート名'] || '商品マスタ',
    masterHeaderRow: Number(s['商品マスタ見出し行'] || 6),
    incomeItem: s['収入取引_品目'] || '売上_通常商品',
  };
}

function readTable_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('「' + name + '」シートがありません。初回セットアップを実行してください。');
  return sh.getDataRange().getDisplayValues().slice(1).filter(r => r[0] !== '');
}

function splitList_(s) {
  return String(s || '').split(/[,、\s]+/).map(x => x.trim()).filter(Boolean);
}

/** 対象月から日付・表記を作る */
function monthInfo_(month) {
  const [y, m] = month.split('-').map(Number);
  const end = new Date(y, m, 0).getDate();
  const nextEnd = new Date(y, m + 1, 0);
  return {
    csvPrefix: y + '/' + String(m).padStart(2, '0'),
    monthEnd: y + '/' + m + '/' + end,
    nextMonthEnd: nextEnd.getFullYear() + '/' + (nextEnd.getMonth() + 1) + '/' + nextEnd.getDate(),
    label: y + '年' + m + '月',
  };
}

/** 各処理の実行記録（操作パネルの表示用） */
function markDone_(key, month) {
  const o = {}; o[key + 'Month'] = month; o[key + 'At'] = new Date().toISOString();
  PropertiesService.getDocumentProperties().setProperties(o);
}

/** 受注データが対象月のものか確かめる */
function requireRawMonth_(month) {
  const props = PropertiesService.getDocumentProperties().getProperties();
  if (props.rawMonth !== month) {
    throw new Error('受注データは ' + (props.rawMonth || '未取込') + ' 分です。対象月 ' + month + ' のCSVを先に取り込んでください。');
  }
  return props;
}

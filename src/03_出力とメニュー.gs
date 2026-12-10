/**
 * 03_出力とメニュー：freee取込用CSVの書き出しとメニュー
 */

function freeeMenu() {
  SpreadsheetApp.getUi().createMenu('freee取込')
    .addItem('専用画面を開く', 'openWebApp')
    .addItem('一括実行（取込→明細→freee）', 'runAll')
    .addSeparator()
    .addItem('1. ACEの受注CSVを取り込む', 'importAceCsv')
    .addItem('2. 貼付用（分析明細）を更新する', 'updateDetail')
    .addItem('3. freee取込データを作る', 'buildFreeeData')
    .addItem('4. 取込用CSVをDriveに書き出す', 'exportFreeeCsv')
    .addSeparator()
    .addItem('対象月を確定する', 'confirmMonth')
    .addItem('初回セットアップ', 'setupSheets')
    .addItem('権限を許可・確認する', 'authorizeApp')
    .addToUi();
}

function runAll() {
  importAceCsv();
  updateDetail();
  buildFreeeData();
}

/** 3シートを Shift_JIS のCSVにして、CSVフォルダ内の「freee取込」フォルダへ保存 */
function exportFreeeCsv() {
  const ss = SpreadsheetApp.getActive();
  const cfg = readSettings_();
  const parent = DriveApp.getFolderById(idFromUrl_(cfg.folderUrl));
  const sub = parent.getFoldersByName('freee取込');
  const folder = sub.hasNext() ? sub.next() : parent.createFolder('freee取込');

  const names = [SHEET.INCOME, SHEET.TRANSFER, SHEET.ECCOST];
  const made = [];
  names.forEach(n => {
    const sh = ss.getSheetByName(n);
    if (!sh || sh.getLastRow() < 2) return;
    const v = sh.getDataRange().getValues(); // 金額は数値のまま（桁区切りなし）、日付・コードは文字列
    const csv = v.map(r => r.map(csvCell_).join(',')).join('\r\n');
    const blob = Utilities.newBlob('', 'text/csv', cfg.month + '_' + n + '.csv');
    blob.setDataFromString(csv, 'Shift_JIS');
    folder.createFile(blob);
    made.push(blob.getName());
  });
  markDone_('export', cfg.month);
  ss.toast(made.join('、') + ' を保存しました', 'CSV書き出し', 8);
}

function csvCell_(x) {
  const s = String(x);
  return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
}

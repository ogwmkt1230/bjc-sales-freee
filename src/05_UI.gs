/**
 * 05_UI：サイドバー（操作パネル）のサーバー側
 * メニュー［freee取込］→［操作パネルを開く］で表示する。
 */

function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar').setTitle('BJC売上 月次処理');
  SpreadsheetApp.getUi().showSidebar(html);
}

/** パネルに出す現在の状態 */
function getState() {
  const ss = SpreadsheetApp.getActive();
  if (!ss.getSheetByName(SHEET.SETTINGS)) return { needSetup: true };
  const cfg = readSettings_();
  const p = PropertiesService.getDocumentProperties().getProperties();

  let monthStatus = 'なし', detailRows = 0;
  const det = ss.getSheetByName(SHEET.DETAIL);
  if (det && det.getLastRow() > 1) {
    const v = det.getRange(2, 1, det.getLastRow() - 1, 3).getDisplayValues();
    v.forEach(r => {
      if (r[0] !== cfg.month || r[2] !== '実績') return;
      detailRows++;
      monthStatus = r[1];
    });
  }

  let checks = [];
  const ch = ss.getSheetByName(SHEET.CHECK);
  if (ch && ch.getLastRow() > 1 && p.freeeMonth === cfg.month) {
    checks = ch.getRange(2, 1, ch.getLastRow() - 1, 4).getDisplayValues();
  }

  return {
    month: cfg.month,
    folderUrl: cfg.folderUrl,
    masterUrl: cfg.masterUrl,
    cpIds: cfg.cpIds.join(','),
    raw: p.rawMonth === cfg.month ? { file: p.rawFile, at: fmtTime_(p.rawAt) } : null,
    detail: { status: monthStatus, rows: detailRows, at: p.detailMonth === cfg.month ? fmtTime_(p.detailAt) : '' },
    freee: p.freeeMonth === cfg.month ? { at: fmtTime_(p.freeeAt) } : null,
    exported: p.exportMonth === cfg.month ? { at: fmtTime_(p.exportAt) } : null,
    checks,
  };
}

/** パネルから設定を保存 */
function saveSettingsFromUi(obj) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.SETTINGS);
  const v = sh.getDataRange().getValues();
  const map = { '対象月': obj.month, 'ACE_CSVフォルダURL': obj.folderUrl, '商品マスタURL': obj.masterUrl, 'CP商品ID': obj.cpIds };
  v.forEach((r, i) => {
    if (i === 0 || !(r[0] in map) || map[r[0]] === undefined) return;
    sh.getRange(i + 1, 2).setNumberFormat('@').setValue(String(map[r[0]]).trim());
  });
  readSettings_(); // 形式チェック
  return getState();
}

/** パネルのボタンから各処理を呼ぶ */
function runStep(step) {
  const cfg = readSettings_();
  let res;
  switch (step) {
    case 'importDrive': res = importAceCsv(); break;
    case 'detail': res = updateDetail(); break;
    case 'freee': buildFreeeData(); break;
    case 'export': exportFreeeCsv(); break;
    case 'confirm': res = confirmMonth_(cfg.month); break;
    case 'all': updateDetail(); buildFreeeData(); break;
    default: throw new Error('不明な処理：' + step);
  }
  return { result: res || null, state: getState() };
}

/** アップロードしたCSVを取り込み、続けて明細・freeeまで作る */
function uploadAndRunAll(base64, fileName) {
  importUploadedCsv(base64, fileName);
  return runStep('all');
}

function fmtTime_(iso) {
  return iso ? Utilities.formatDate(new Date(iso), 'Asia/Tokyo', 'M/d HH:mm') : '';
}

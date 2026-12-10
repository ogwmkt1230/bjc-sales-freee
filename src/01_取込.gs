/**
 * 01_取込：ACE 9000受注データ（CSV, Shift_JIS）を「受注データ」シートに入れる
 * フォルダ内でいちばん新しいCSVを読み、対象月（売上日）の行だけを残す。
 */

const RAW_HEADER = [
  '伝票番号', '顧客ＩＤ', '氏名', '受注日(YYYY/MM/DD)', '売上日(YYYY/MM/DD)', '決済種別略名称',
  '倉庫略名称', '売上出荷区分(文字)', '問合せ番号(先頭のみ)', '都道府県', '商品ＩＤ', '商品名称',
  '税率', '数量', '税抜き金額(返品ﾏｲﾅｽ)', '税込み金額(返品ﾏｲﾅｽ)', '受注備考', '納品書備考',
  '合計金額(返品ﾏｲﾅｽ)', '取引区分', '請求書発送', '受注経路名称', '数量(返品ﾏｲﾅｽ)', '外部注文番号',
];

function importAceCsv() {
  const cfg = readSettings_();
  const mi = monthInfo_(cfg.month);
  if (!cfg.folderUrl) throw new Error('「設定」の ACE_CSVフォルダURL が空です。');
  const folder = DriveApp.getFolderById(idFromUrl_(cfg.folderUrl));

  // いちばん新しいCSV
  let latest = null;
  const it = folder.getFiles();
  while (it.hasNext()) {
    const f = it.next();
    if (!/\.csv$/i.test(f.getName())) continue;
    if (!latest || f.getLastUpdated() > latest.getLastUpdated()) latest = f;
  }
  if (!latest) throw new Error('フォルダにCSVがありません。');

  return importFromBlob_(latest.getBlob(), latest.getName());
}

/** サイドバーからのアップロード（base64） */
function importUploadedCsv(base64, fileName) {
  const blob = Utilities.newBlob(Utilities.base64Decode(base64), 'text/csv', fileName);
  const cfg = readSettings_();
  if (cfg.folderUrl) { // 控えとしてDriveフォルダにも保存
    try { DriveApp.getFolderById(idFromUrl_(cfg.folderUrl)).createFile(blob.copyBlob().setName(fileName)); } catch (e) { /* 保存できなくても取込は続ける */ }
  }
  return importFromBlob_(blob, fileName);
}

/** CSVの中身を受注データシートに入れる（共通） */
function importFromBlob_(blob, fileName) {
  const cfg = readSettings_();
  const mi = monthInfo_(cfg.month);
  const text = decodeSjis_(blob);
  const rows = Utilities.parseCsv(text);
  const header = rows.shift().map(h => h.trim());
  const idx = RAW_HEADER.map(h => header.indexOf(h));
  const missing = RAW_HEADER.filter((h, i) => idx[i] < 0);
  if (missing.length) throw new Error('CSVの列が足りません：' + missing.join('、'));

  const iSales = idx[RAW_HEADER.indexOf('売上日(YYYY/MM/DD)')];
  const out = [];
  rows.forEach(r => {
    if (r.length < header.length) return;
    if (String(r[iSales]).indexOf(mi.csvPrefix) !== 0) return;
    out.push(idx.map(i => r[i]));
  });
  if (!out.length) throw new Error(cfg.month + ' の売上日の行がCSVにありません。ACEで売上日の範囲を確認してください。');

  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET.RAW) || ss.insertSheet(SHEET.RAW);
  sh.clear();
  sh.getRange(1, 1, 1, RAW_HEADER.length).setValues([RAW_HEADER]).setFontWeight('bold');
  // 伝票番号・顧客ID・商品ID・問合せ番号を文字列で保つ（末尾000化を防ぐ）
  sh.getRange(1, 1, out.length + 1, RAW_HEADER.length).setNumberFormat('@');
  writeChunked_(sh, 2, out);
  sh.setFrozenRows(1);

  PropertiesService.getDocumentProperties().setProperties({
    rawMonth: cfg.month,
    rawFile: fileName,
    rawAt: new Date().toISOString(),
  });
  ss.toast(fileName + ' から ' + out.length + ' 行を取り込みました（' + cfg.month + '）', '取込完了', 8);
  return { rows: out.length, file: fileName };
}

function decodeSjis_(blob) {
  try { return blob.getDataAsString('MS932'); } catch (e) { return blob.getDataAsString('Shift_JIS'); }
}

function idFromUrl_(url) {
  const m = String(url).match(/[-\w]{25,}/);
  if (!m) throw new Error('URLからIDを読めません：' + url);
  return m[0];
}

function writeChunked_(sh, startRow, values) {
  const CHUNK = 10000;
  for (let i = 0; i < values.length; i += CHUNK) {
    const part = values.slice(i, i + CHUNK);
    sh.getRange(startRow + i, 1, part.length, part[0].length).setValues(part);
    SpreadsheetApp.flush();
  }
}

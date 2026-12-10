/**
 * 実データでの検算（データはリポジトリに置かない）
 *   node tests/check-real.js <受注データ.json> <yyyy-MM>
 * JSONは [見出し行, ...データ行]（ACE 9000受注データの列そのまま、対象月の行だけ）
 * 商品マスタは読まないので、EC原価は0になる。
 */
const fs = require('fs');
const path = require('path');
const [, , file, month] = process.argv;
if (!file || !month) { console.error('使い方: node tests/check-real.js <受注データ.json> <yyyy-MM>'); process.exit(1); }
const load = f => fs.readFileSync(path.join(__dirname, '..', 'src', f), 'utf8').replace(/^const /gm, 'var ');
eval(load('00_設定.gs'));
eval(load('01_取込.gs'));
eval(load('02_freee.gs'));
eval(load('04_明細.gs'));

const sheets = {};
const mkSheet = data => ({
  data,
  getDataRange() { return { getDisplayValues: () => this.data.map(r => r.map(String)), getValues: () => this.data }; },
  clear() { this.data = []; },
  getRange(r, c, nr, nc) {
    const s = this;
    const block = () => Array.from({ length: nr || 1 }, (_, i) => Array.from({ length: nc || 1 }, (_, j) => ((s.data[r - 1 + i] || [])[c - 1 + j] ?? '')));
    return {
      setValues(v) { v.forEach((row, i) => { s.data[r - 1 + i] = s.data[r - 1 + i] || []; row.forEach((x, j) => { s.data[r - 1 + i][c - 1 + j] = x; }); }); return this; },
      getValues: block, getDisplayValues: () => block().map(x => x.map(String)),
      clearContent() { return this; }, setFontWeight() { return this; }, setNumberFormat() { return this; },
    };
  },
  setFrozenRows() {}, setColumnWidth() {}, activate() {}, getLastRow() { return this.data.length; },
});
global.SpreadsheetApp = { getActive: () => ({ getSheetByName: n => sheets[n], insertSheet: n => (sheets[n] = mkSheet([])), toast() {} }), flush() {} };
global.PropertiesService = { getDocumentProperties: () => ({ getProperties: () => ({ rawMonth: month, rawFile: path.basename(file) }), setProperties() {} }) };
global.Utilities = { formatDate: () => 'now' };
sheets['設定'] = mkSheet([['項目', '値', '説明']].concat(DEFAULT_SETTINGS.map(r => r[0] === '対象月' ? [r[0], month, r[2]] : r)));
sheets['設定_EC取引先'] = mkSheet(DEFAULT_EC);
sheets['設定_振替品目'] = mkSheet(DEFAULT_ITEM);
sheets['CP補填'] = mkSheet([DEFAULT_CP[0]].concat(process.env.CP ? process.env.CP.split(',').map(x => x.split(':')) : []));
sheets['受注データ'] = mkSheet(JSON.parse(fs.readFileSync(file)));
loadMasterCost_ = () => ({});

const d = updateDetail();
console.log('貼付用', d.rows, '行  税抜', d.ex, '税込', d.inc);
buildFreeeData();
sheets['チェック'].data.forEach(r => console.log(r.slice(0, 3).join(' | ')));

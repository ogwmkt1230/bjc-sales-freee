/**
 * GASのロジックをNodeで確かめるテスト（実データは使わない）
 *   npm test
 * SpreadsheetApp などをメモリ上のダミーに差し替えて buildFreeeData() を動かす。
 */
const fs = require('fs');
const path = require('path');
const assert = require('assert');

const load = f => fs.readFileSync(path.join(__dirname, '..', 'src', f), 'utf8').replace(/^const /gm, 'var ');
eval(load('00_設定.gs'));
eval(load('01_取込.gs'));
eval(load('02_freee.gs'));
eval(load('04_明細.gs'));
eval(load('05_WebApp.gs'));
eval(load('06_集計.gs'));

// ---- ダミーのシート ----
const sheets = {};
function mkSheet(data) {
  return {
    data,
    getDataRange() { return { getDisplayValues: () => this.data.map(r => r.map(x => String(x))), getValues: () => this.data }; },
    clear() { this.data = []; },
    getRange(r, c, nr, nc) {
      const s = this;
      const block = () => Array.from({ length: nr || 1 }, (_, i) => Array.from({ length: nc || 1 }, (_, j) => ((s.data[r - 1 + i] || [])[c - 1 + j] ?? '')));
      return {
        setValues(v) { v.forEach((row, i) => { s.data[r - 1 + i] = s.data[r - 1 + i] || []; row.forEach((x, j) => { s.data[r - 1 + i][c - 1 + j] = x; }); }); return this; },
        getValues: block, getDisplayValues: () => block().map(x => x.map(String)),
        clearContent() { for (let i = 0; i < nr; i++) if (s.data[r - 1 + i]) for (let j = 0; j < nc; j++) s.data[r - 1 + i][c - 1 + j] = ''; s.data = s.data.filter((row, k) => k < r - 1 || row.some(x => x !== '')); return this; },
        setFontWeight() { return this; }, setNumberFormat() { return this; },
      };
    },
    setFrozenRows() {}, setColumnWidth() {}, activate() {}, getLastRow() { return this.data.length; },
    getLastColumn() { return Math.max(0, ...this.data.map(r => r.length)); }, appendRow(r) { this.data.push(r); },
  };
}
global.SpreadsheetApp = {
  getActive: () => ({ getSheetByName: n => sheets[n], insertSheet: n => (sheets[n] = mkSheet([])), toast() {} }),
  flush() {},
};
const PROPS = { rawMonth: '2026-09', rawFile: 'test.csv' };
global.PropertiesService = { getDocumentProperties: () => ({
  getProperties: () => Object.assign({}, PROPS), getProperty: k => (k in PROPS ? PROPS[k] : null),
  setProperties(o) { Object.assign(PROPS, o); }, setProperty(k, v) { PROPS[k] = v; }, deleteProperty(k) { delete PROPS[k]; },
}) };
let ACTIVE = 'owner@example.com';
global.Session = { getEffectiveUser: () => ({ getEmail: () => 'owner@example.com' }), getActiveUser: () => ({ getEmail: () => ACTIVE }) };
global.Utilities = { formatDate: () => 'now' };
global.ScriptApp = { getService: () => ({ getUrl: () => '' }) };

sheets['設定'] = mkSheet([['項目', '値', '説明']].concat(DEFAULT_SETTINGS));
sheets['設定_EC取引先'] = mkSheet(DEFAULT_EC);
sheets['設定_振替品目'] = mkSheet(DEFAULT_ITEM);
sheets['CP補填'] = mkSheet([DEFAULT_CP[0], ['900', '売上値引高']]);
loadMasterCost_ = () => ({ P1: 100, P2: 50 });

// 伝票, 顧客ID, 氏名, 決済種別, 商品ID, 税率, 数量, 税抜, 税込
const rows = [
  ['1', '3', 'A社', '売掛', 'P1', 8, 1, 3600, 3888],
  ['1', '3', 'A社', '売掛', 'P1', 10, 1, 63660, 70026],
  ['2', '8', 'B社', '売掛', 'P1', 10, -1, -5000, -5499],
  ['3', '8', 'B社', '売掛', 'tyousei2', 0, 1, 99999, 99999],        // 支払分割調整：除外
  ['4', '9', 'C社', '都度請求', 'P1', 10, 1, 0, 0],                 // 金額0：出さない
  ['900', '3', 'A社', '売掛', 'O02LR02006', 10, 1, -10000, -11000], // CP（CP補填あり）
  ['901', '3', 'A社', '売掛', 'O02LR02006', 10, 1, -1000, -1100],   // CP（CP補填なし→既定科目）
  ['5', '50', 'D', '代引', 'P1', 10, 1, 2382925, 2621217],
  ['6', '1774393', 'Amazon', '売掛', 'P1', 10, 3, 300, 330],        // EC原価 3×100
  ['7', '1774393', 'Amazon', '売掛', 'P2', 10, 1, -50, -55],        // 返品 −1×50
  ['8', '12033', 'RiLiSh', '売掛', 'P2', 10, 2, -100, -110],        // マイナスのまま
];
const H = RAW_HEADER;
sheets['受注データ'] = mkSheet([H].concat(rows.map(r => {
  const o = new Array(H.length).fill('');
  o[H.indexOf('伝票番号')] = r[0]; o[H.indexOf('顧客ＩＤ')] = r[1]; o[H.indexOf('氏名')] = r[2];
  o[H.indexOf('決済種別略名称')] = r[3]; o[H.indexOf('商品ＩＤ')] = r[4]; o[H.indexOf('税率')] = r[5];
  o[H.indexOf('数量')] = r[6]; o[H.indexOf('数量(返品ﾏｲﾅｽ)')] = r[6]; o[H.indexOf('税抜き金額(返品ﾏｲﾅｽ)')] = r[7]; o[H.indexOf('税込み金額(返品ﾏｲﾅｽ)')] = r[8];
  return o;
})));

// ---- 単体 ----
assert.strictEqual(freeeTax_(3888, 8), 288);
assert.strictEqual(freeeTax_(70026, 10), 6366);
assert.strictEqual(freeeTax_(-5499, 10), -499);
assert.strictEqual(roundUpDiv_(7, 2), 4);
assert.strictEqual(roundUpDiv_(-7, 2), -4);

// ---- 全体 ----
buildFreeeData();
const inc = sheets['freee_収入取引'].data.slice(1);
const tr = sheets['freee_振替伝票'].data.slice(1);
const ec = sheets['freee_EC原価振替'].data.slice(1);
const ch = Object.fromEntries(sheets['チェック'].data.slice(1).map(r => [r[0], r]));

const key = r => [r[5], r[6], r[7]].join('|');
const byKey = Object.fromEntries(inc.map(r => [key(r), r]));
assert.ok(!inc.some(r => r[5] === '9'), '金額0の行は出さない');
assert.strictEqual(byKey['3|売上高|課税売上8%（軽）'][0], '収入', '取引先の先頭行に収入');
assert.strictEqual(byKey['3|売上高|課税売上10%'][0], '', '2行目以降は空');
assert.strictEqual(byKey['3|売上値引高|課対仕入10%'][8], -11000, 'CP補填の科目を使う');
assert.strictEqual(byKey['3|販売促進費_CP値引|課対仕入10%'][8], -1100, 'CP補填に無い伝票は既定科目');
assert.strictEqual(byKey['8|売上高|課税売上10%'][10], -499);
assert.ok(!inc.some(r => r[8] === 99999), '税率0%は除外');
assert.strictEqual(inc[0][2], '2026/9/30'); assert.strictEqual(inc[0][3], '2026/10/31');

assert.strictEqual(tr.length, 1);
assert.strictEqual(tr[0][3], '売掛金'); assert.strictEqual(tr[0][14], 2621217); assert.strictEqual(tr[0][30], 238292);
assert.strictEqual(tr[0][31], '2026年9月売上_代引10%');

const ecBy = Object.fromEntries(ec.map(r => [r[7], r[14]]));
assert.strictEqual(ecBy['1774393'], 250, 'EC原価 3×100 − 1×50');
assert.strictEqual(ecBy['12033'], -100, 'RiLiShはマイナスのまま');

assert.strictEqual(ch['CP補填に無いCP伝票'][2], '要確認');
assert.strictEqual(ch['振替伝票 貸借一致'][2], 'OK');
assert.strictEqual(ch['税込合計の一致（収入＋振替＝受注データ 税率0%除く）'][2], 'OK');

// ---- 貼付用（分析明細） ----
const DH = DETAIL_HEADER;
sheets['貼付用'] = mkSheet([DH,
  ['2026-08', '確定', '実績', '3', 'A社', '売掛', 'A:収入データ', '売上高', 'P1', '商品1', 10, 1, 111, 122, 11],
  ['2026-09', '進行', '実績', '3', 'A社', '売掛', 'A:収入データ', '売上高', 'OLD', '古い行', 10, 1, 999, 999, 0],
  ['2026-09', '進行', '会計調整', '', '(突合残差)', '売掛', 'A:収入データ', '売上高', 'ZZ-ADJ-DF', '【会計調整】', 10, 1, -3, -3, 0],
]);
const res = updateDetail();
const det = sheets['貼付用'].data.slice(1).filter(r => r.some(x => x !== ''));
assert.ok(det.some(r => r[0] === '2026-08' && r[12] === 111), '確定済みの別月は残る');
assert.ok(!det.some(r => r[8] === 'OLD'), '対象月の古い実績は入れ替わる');
assert.ok(det.some(r => r[2] === '会計調整'), '会計調整は残る');
const sep = det.filter(r => r[0] === '2026-09' && r[2] === '実績');
assert.strictEqual(sep.reduce((a, r) => a + r[12], 0), rows.reduce((a, r) => a + r[7], 0), '税抜合計が受注データと一致');
const p1a = sep.find(r => r[3] === '3' && r[8] === 'P1' && r[10] === 10);
assert.strictEqual(p1a[6], 'A:収入データ'); assert.strictEqual(p1a[7], '売上高');
assert.strictEqual(sep.find(r => r[8] === 'tyousei2')[7], '支払分割調整');
assert.strictEqual(sep.find(r => r[8] === 'O02LR02006')[7], 'CP値引');
assert.strictEqual(sep.find(r => r[5] === '代引')[6], 'B:振替伝票');
assert.strictEqual(res.rows, sep.length);

// 確定済みの月は更新しない
sheets['貼付用'].data.forEach((r, i) => { if (i > 0 && r[0] === '2026-09') r[1] = '確定'; });
assert.throws(() => updateDetail(), /確定済み/);

// ---- ウェブアプリのサーバー側 ----
sheets['貼付用'].data.forEach((r, i) => { if (i > 0 && r[0] === '2026-09') r[1] = '進行'; });
updateDetail(); buildFreeeData();
const h = getHome();
assert.strictEqual(h.month, '2026-09');
assert.ok(h.months.some(m => m.month === '2026-08' && m.status === '確定'));
assert.strictEqual(h.freee.edited, 0);

const fd = getFreeeData('income');
assert.strictEqual(fd.header[0], '収支区分');
const before = fd.rows[0].slice();
const changed = before.slice(); changed[8] = '1,234'; changed[11] = '手修正';
const fd2 = saveFreeeRow('income', 0, changed);
assert.strictEqual(fd2.rows[0][8], 1234, '金額は数値で保存');
assert.deepStrictEqual(fd2.edited, [0]);
assert.strictEqual(getHome().freee.edited, 1);
assert.throws(() => saveFreeeRow('income', 0, ['x']), /列の数/);
buildFreeeData();
assert.strictEqual(getHome().freee.edited, 0, '作り直すと手修正の印は消える');

sheets['販路マスタ'] = mkSheet([['顧客ID', '顧客名', '販路'], ['1774393', 'Amazon', 'EC']]);
const sales = getSales();
assert.ok(sales.months.includes('2026-08') && sales.months.includes('2026-09'));
assert.strictEqual(sales.byChannel['EC']['2026-09'], 250, 'Amazonの売上高は販路EC');
assert.strictEqual(sales.cp['2026-09'], -11000);
assert.ok(sales.top['2026-09'].length > 0);

const tb = saveTable('cp', [['123', '売上値引高'], ['', ''], ['456', '販売促進費_CP値引']]);
assert.strictEqual(tb.cp.rows.length, 2, '空行は捨てる');
assert.throws(() => saveTable('zzz', []), /不明な表/);

// ---- 集計 ----
sheets['商品属性'] = mkSheet([ATTR_HEADER, ['P1', '商品1', 'soaddicted', 'Addict', 'まつ毛', 'ﾕﾆｹﾞ', 40], ['P2', '商品2', 'SPICARE', 'V3', 'ファンデ', 'ﾕﾆｹﾞ', 20]]);
const src = loadPivotSource_();
const r1 = pivot_(src, { rows: ['商品ブランド'], col: '月度', filters: { '科目区分': ['売上高'] } });
const sa = r1.list.find(g => g.keys[0] === 'soaddicted');
assert.ok(sa && sa.cells['2026-09'], 'ブランド×月で集計できる');
assert.strictEqual(r1.grand.ex, src.filter(x => x.d['科目区分'] === '売上高').reduce((a, x) => a + x.ex, 0), '合計は売上高の合計');
const p1 = src.find(x => x.d['商品'].indexOf('P1') === 0 && x.d['取引先'].indexOf('3') === 0 && x.ex === 3600);
assert.strictEqual(p1.cost, 40, '原価＝数量×商品マスタ原価');
const r2 = pivot_(src, { rows: ['販路', '取引先'], col: '', from: '2026-09', to: '2026-09', compare: 'prev' });
assert.strictEqual(r2.compare.from, '2026-08'); assert.strictEqual(r2.compare.to, '2026-08');
assert.ok(r2.list.every(g => g.keys.length === 2));
assert.strictEqual(comparePeriod_('2026-04', '2026-09', 'yoy').from, '2025-04');
assert.strictEqual(comparePeriod_('2026-01', '2026-03', 'prev').from, '2025-10');
const r3 = pivot_(src, { rows: ['商品'], col: '', filters: { '商品ブランド': ['SPICARE'] } });
assert.ok(r3.list.every(g => g.keys[0].indexOf('P2') === 0), '絞り込みが効く');
assert.ok(src.some(x => x.d['都道府県'] === '（未取得）'), '古い行は未取得');

ACTIVE = 'other@example.com';
assert.throws(() => getHome(), /利用者メール/);
sheets['設定'].data.push(['利用者メール', 'Other@Example.com', '']);
assert.strictEqual(getHome().me, 'other@example.com', '登録した人は使える');
ACTIVE = 'owner@example.com';

console.log('OK: すべてのテストに通りました');

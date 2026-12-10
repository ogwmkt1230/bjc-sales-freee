/**
 * 06_集計：専用画面の「集計」（ピボットのように軸を自由に組む）
 *  - 元データは「貼付用」。商品の属性と原価は「商品属性」シート（商品マスタの写し）から読む
 *  - 行の軸（最大3つ）× 列の軸（1つ、なしも可）× 数字（売上高・数量・原価・粗利）
 *  - 期間と、比較（直前の同じ長さの期間／前年同期間）を選べる
 */

const ATTR_SHEET = '商品属性';
const ATTR_HEADER = ['商品ID', '商品名', '商品ブランド', '予算用ブランド', 'カテゴリ', 'メーカー', '原価'];
const PIVOT_DIMS = ['月度', '販路', '取引先', '決済種別', '計上ルート', '科目区分', '商品', '商品ブランド', '予算用ブランド', 'カテゴリ', 'メーカー', '都道府県', '受注経路', '倉庫', '状態'];
const PIVOT_MAX_ROWS = 1000;
const NA = '（未登録）';

/** 商品マスタから、集計に使う属性と原価を「商品属性」シートに写す */
function refreshProductAttrs_(cfg) {
  cfg = cfg || readSettings_();
  if (!cfg.masterUrl) throw new Error('「設定」の 商品マスタURL が空です。');
  const sh = SpreadsheetApp.openById(idFromUrl_(cfg.masterUrl)).getSheetByName(cfg.masterSheet);
  if (!sh) throw new Error('商品マスタのシート「' + cfg.masterSheet + '」が見つかりません。');
  const v = sh.getDataRange().getValues();
  const head = v[cfg.masterHeaderRow - 1].map(x => String(x).trim());
  const col = name => head.indexOf(name);
  const idx = { id: col('新_商品ID'), name: col('商品名'), brand: col('商品ブランド'), budget: col('予算用ブランド'), cat: col('カテゴリ'), maker: col('メーカー'), cost: col('原価') };
  if (idx.id < 0) throw new Error('商品マスタの見出し行に「新_商品ID」がありません。');
  const seen = {}, out = [];
  v.slice(cfg.masterHeaderRow).forEach(r => {
    const id = String(r[idx.id]).trim();
    if (!id || seen[id]) return;
    seen[id] = true;
    const pick = i => (i >= 0 ? String(r[i]).trim() : '');
    const cost = idx.cost >= 0 ? Number(String(r[idx.cost]).replace(/,/g, '')) : NaN;
    out.push([id, pick(idx.name), pick(idx.brand), pick(idx.budget), pick(idx.cat), pick(idx.maker), isNaN(cost) || r[idx.cost] === '' ? '' : cost]);
  });
  const ss = SpreadsheetApp.getActive();
  const dst = ss.getSheetByName(ATTR_SHEET) || ss.insertSheet(ATTR_SHEET);
  dst.clear();
  dst.getRange(1, 1, 1, ATTR_HEADER.length).setValues([ATTR_HEADER]).setFontWeight('bold');
  dst.getRange(2, 1, out.length, 1).setNumberFormat('@');
  if (out.length) writeChunked_(dst, 2, out);
  dst.setFrozenRows(1);
  PropertiesService.getDocumentProperties().setProperty('attrAt', new Date().toISOString());
  return out.length;
}

/** 画面のボタンから：商品マスタを読み直す */
function refreshProductAttrs() {
  requireUser_();
  const n = refreshProductAttrs_();
  return { rows: n, at: fmtTime_(new Date().toISOString()) };
}

/** 集計の元データ（行ごとに軸の値を返す関数と数字） */
function loadPivotSource_() {
  const ss = SpreadsheetApp.getActive();
  const det = ss.getSheetByName(SHEET.DETAIL);
  if (!det || det.getLastRow() < 2) return [];
  const n = det.getLastRow() - 1;
  const width = Math.min(DETAIL_HEADER.length, det.getLastColumn());
  const v = det.getRange(2, 1, n, width).getValues();
  const months = det.getRange(2, 1, n, 1).getDisplayValues();

  const chMap = {};
  const ch = ss.getSheetByName('販路マスタ');
  if (ch && ch.getLastRow() > 1) ch.getRange(2, 1, ch.getLastRow() - 1, 3).getDisplayValues().forEach(r => { if (r[0] && r[2]) chMap[String(r[0]).trim()] = r[2]; });
  const attr = {};
  const at = ss.getSheetByName(ATTR_SHEET);
  if (at && at.getLastRow() > 1) at.getRange(2, 1, at.getLastRow() - 1, ATTR_HEADER.length).getValues().forEach(r => { attr[String(r[0]).trim()] = r; });

  return v.map((r, i) => {
    const cid = String(r[3]).trim(), pid = String(r[8]).trim();
    const a = attr[pid];
    const unit = a && a[6] !== '' ? Number(a[6]) : null;
    const qty = toNum_(r[11]);
    return {
      d: {
        '月度': months[i][0], '状態': r[1], '販路': chMap[cid] || '卸', '取引先': cid ? cid + '　' + r[4] : String(r[4]),
        '決済種別': r[5], '計上ルート': r[6], '科目区分': r[7], '商品': pid + '　' + r[9],
        '商品ブランド': (a && a[2]) || NA, '予算用ブランド': (a && a[3]) || NA, 'カテゴリ': (a && a[4]) || NA, 'メーカー': (a && a[5]) || NA,
        '都道府県': r[15] || '（未取得）', '受注経路': r[16] || '（未取得）', '倉庫': r[17] || '（未取得）',
      },
      ex: toNum_(r[12]), qty, cost: unit === null ? 0 : Math.round(qty * unit), noCost: unit === null && toNum_(r[12]) !== 0,
    };
  });
}

/** 集計画面の初期情報 */
function getPivotMeta() {
  requireUser_();
  const src = loadPivotSource_();
  const months = [...new Set(src.map(x => x.d['月度']).filter(Boolean))].sort();
  const p = PropertiesService.getDocumentProperties().getProperties();
  return { dims: PIVOT_DIMS, months, attrAt: p.attrAt ? fmtTime_(p.attrAt) : '', hasAttr: !!SpreadsheetApp.getActive().getSheetByName(ATTR_SHEET) };
}

/** 絞り込みの候補（その軸の値と売上高） */
function getPivotValues(dim) {
  requireUser_();
  if (PIVOT_DIMS.indexOf(dim) < 0) throw new Error('不明な軸：' + dim);
  const m = {};
  loadPivotSource_().forEach(x => { const k = x.d[dim]; m[k] = (m[k] || 0) + x.ex; });
  return Object.keys(m).map(k => ({ value: k, ex: m[k] })).sort((a, b) => (dim === '月度' ? (a.value < b.value ? -1 : 1) : b.ex - a.ex)).slice(0, 3000);
}

/**
 * 集計する
 * q = { rows: ['商品ブランド', ...], col: '月度' | '', filters: { 軸: [値, ...] }, from: 'yyyy-MM', to: 'yyyy-MM', compare: '' | 'prev' | 'yoy' }
 */
function getPivot(q) {
  requireUser_();
  return pivot_(loadPivotSource_(), q);
}

function pivot_(src, q) {
  const rows = (q.rows || []).filter(d => PIVOT_DIMS.indexOf(d) >= 0).slice(0, 3);
  const col = PIVOT_DIMS.indexOf(q.col) >= 0 ? q.col : '';
  const filters = q.filters || {};
  const fkeys = Object.keys(filters).filter(k => PIVOT_DIMS.indexOf(k) >= 0 && filters[k] && filters[k].length);
  const fsets = {}; fkeys.forEach(k => { fsets[k] = new Set(filters[k]); });
  const allMonths = [...new Set(src.map(x => x.d['月度']).filter(Boolean))].sort();
  const from = q.from || allMonths[0], to = q.to || allMonths[allMonths.length - 1];
  const cmp = comparePeriod_(from, to, q.compare);

  const groups = {}, colSet = {}, grand = zero_(), grandCmp = zero_();
  let noCost = 0;
  src.forEach(x => {
    for (let i = 0; i < fkeys.length; i++) if (!fsets[fkeys[i]].has(x.d[fkeys[i]])) return;
    const m = x.d['月度'];
    const inMain = m >= from && m <= to, inCmp = cmp && m >= cmp.from && m <= cmp.to;
    if (!inMain && !inCmp) return;
    const key = rows.map(d => x.d[d]).join('\u0001');
    const g = groups[key] || (groups[key] = { keys: rows.map(d => x.d[d]), cells: {}, total: zero_(), cmp: zero_() });
    if (inMain) {
      const ck = col ? x.d[col] : '';
      colSet[ck] = true;
      add_(g.cells[ck] || (g.cells[ck] = zero_()), x);
      add_(g.total, x); add_(grand, x);
      if (x.noCost) noCost++;
    }
    if (inCmp) { add_(g.cmp, x); add_(grandCmp, x); }
  });

  let list = Object.values(groups).filter(g => g.total.n || g.cmp.n);
  list.sort((a, b) => b.total.ex - a.total.ex);
  const count = list.length;
  list = list.slice(0, PIVOT_MAX_ROWS);
  let colKeys = Object.keys(colSet);
  colKeys = col === '月度' ? colKeys.sort() : colKeys.sort((a, b) => colTotal_(list, b) - colTotal_(list, a)).slice(0, 40);
  return { rows, col, colKeys, from, to, compare: cmp, list, count, grand, grandCmp, noCost };
}

function comparePeriod_(from, to, mode) {
  if (!mode) return null;
  const idx = m => { const [y, mo] = m.split('-').map(Number); return y * 12 + mo - 1; };
  const str = i => Math.floor(i / 12) + '-' + String(i % 12 + 1).padStart(2, '0');
  const a = idx(from), b = idx(to), len = b - a + 1;
  if (mode === 'yoy') return { mode, from: str(a - 12), to: str(b - 12), label: '前年同期' };
  if (mode === 'prev') return { mode, from: str(a - len), to: str(a - 1), label: '直前の期間' };
  return null;
}
function zero_() { return { ex: 0, qty: 0, cost: 0, n: 0 }; }
function add_(acc, x) { acc.ex += x.ex; acc.qty += x.qty; acc.cost += x.cost; acc.n++; }
function colTotal_(list, k) { return list.reduce((s, g) => s + ((g.cells[k] || {}).ex || 0), 0); }

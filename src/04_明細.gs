/**
 * 04_明細：受注データを圧縮して分析用シート「貼付用」に反映する
 *  - 圧縮キー：顧客ID × 商品ID × 税率 × 決済種別 × 都道府県 × 受注経路 × 倉庫（後ろ3つは集計画面用）
 *  - 対象月の「実績」行だけを入れ替える。「会計調整」行はそのまま残す
 *  - 状態が「確定」の月は入れ替えない（月の確定はメニューから）
 * 分析シート（商品別売上推移・取引先別売上推移など）は「貼付用」の列を参照している。
 */

const DETAIL_HEADER = ['月度', '状態', 'データ種別', '顧客ID', '顧客名', '決済種別', '計上ルート', '科目区分',
  '商品ID', '商品名', '税率', '数量', '税抜売上', '税込売上', '消費税', '都道府県', '受注経路', '倉庫'];

function updateDetail() {
  const ss = SpreadsheetApp.getActive();
  const cfg = readSettings_();
  requireRawMonth_(cfg.month);

  const raw = ss.getSheetByName(SHEET.RAW).getDataRange().getDisplayValues();
  const H = raw.shift();
  const c = name => H.indexOf(name);
  const I = {
    cid: c('顧客ＩＤ'), name: c('氏名'), pay: c('決済種別略名称'), pid: c('商品ＩＤ'), pname: c('商品名称'),
    rate: c('税率'), qty: c('数量(返品ﾏｲﾅｽ)'), ex: c('税抜き金額(返品ﾏｲﾅｽ)'), inc: c('税込み金額(返品ﾏｲﾅｽ)'),
    pref: c('都道府県'), route: c('受注経路名称'), wh: c('倉庫略名称'),
  };
  const routeA = new Set(cfg.routeA), cpIds = new Set(cfg.cpIds);

  const g = {}; let rawEx = 0, rawInc = 0;
  raw.forEach(r => {
    const cid = String(r[I.cid]).trim(), pid = String(r[I.pid]).trim(), pay = r[I.pay];
    const rate = toNum_(r[I.rate]), ex = toNum_(r[I.ex]), inc = toNum_(r[I.inc]), qty = toNum_(r[I.qty]);
    rawEx += ex; rawInc += inc;
    const pref = r[I.pref] || '', oroute = r[I.route] || '', wh = r[I.wh] || '';
    const k = [cid, pid, rate, pay, pref, oroute, wh].join('|');
    if (!g[k]) {
      const kubun = rate === 0 ? '支払分割調整' : (cpIds.has(pid) ? 'CP値引' : '売上高');
      const route = routeA.has(pay) ? 'A:収入データ' : 'B:振替伝票';
      g[k] = [cfg.month, '進行', '実績', cid, r[I.name], pay, route, kubun, pid, r[I.pname], rate, 0, 0, 0, 0, pref, oroute, wh];
    }
    g[k][11] += qty; g[k][12] += ex; g[k][13] += inc; g[k][14] += inc - ex;
  });
  const fresh = Object.values(g).sort((a, b) => (a[3] < b[3] ? -1 : a[3] > b[3] ? 1 : 0) || (a[8] < b[8] ? -1 : a[8] > b[8] ? 1 : 0));
  const sumEx = fresh.reduce((s, r) => s + r[12], 0), sumInc = fresh.reduce((s, r) => s + r[13], 0);
  if (sumEx !== rawEx || sumInc !== rawInc) throw new Error('圧縮前後の合計が合いません。処理を止めました。');

  const sh = ss.getSheetByName(SHEET.DETAIL) || ss.insertSheet(SHEET.DETAIL);
  const lastRow = sh.getLastRow();
  let keep = [];
  if (lastRow >= 2) {
    const vals = sh.getRange(2, 1, lastRow - 1, DETAIL_HEADER.length).getValues();
    const disp = sh.getRange(2, 1, lastRow - 1, 3).getDisplayValues();
    if (disp.some(d => d[0] === cfg.month && d[1] === '確定')) {
      throw new Error(cfg.month + ' は確定済みのため、貼付用は更新しませんでした。');
    }
    keep = vals.filter((v, i) => !(disp[i][0] === cfg.month && disp[i][2] === '実績'));
  }
  const all = keep.concat(fresh);

  sh.getRange(1, 1, 1, DETAIL_HEADER.length).setValues([DETAIL_HEADER]).setFontWeight('bold');
  if (lastRow >= 2) sh.getRange(2, 1, lastRow - 1, DETAIL_HEADER.length).clearContent();
  sh.getRange(2, 1, all.length, 1).setNumberFormat('@'); // 月度は文字列（2026-09）
  sh.getRange(2, 4, all.length, 1).setNumberFormat('@'); // 顧客ID
  sh.getRange(2, 9, all.length, 1).setNumberFormat('@'); // 商品ID
  writeChunked_(sh, 2, all);
  sh.getRange(2, 12, all.length, 4).setNumberFormat('#,##0');
  sh.setFrozenRows(1);

  markDone_('detail', cfg.month);
  if (typeof refreshProductAttrs_ === 'function') { try { refreshProductAttrs_(cfg); } catch (e) { /* 商品マスタが読めなくても明細の更新は済んでいる */ } }
  ss.toast(cfg.month + '：' + fresh.length + '行を反映（税抜 ' + sumEx.toLocaleString() + ' 円）', '貼付用を更新', 8);
  return { rows: fresh.length, ex: sumEx, inc: sumInc };
}

/** 対象月を確定する：貼付用の該当月の状態を「確定」にする（以後、更新を受け付けない） */
function confirmMonth() {
  const cfg = readSettings_();
  const ui = SpreadsheetApp.getUi();
  const ans = ui.alert(cfg.month + ' を確定します。以後この月の貼付用は更新されません。よろしいですか？', ui.ButtonSet.OK_CANCEL);
  if (ans !== ui.Button.OK) return;
  confirmMonth_(cfg.month);
}

function confirmMonth_(month) {
  const ss = SpreadsheetApp.getActive();
  const cfg = { month };
  const sh = ss.getSheetByName(SHEET.DETAIL);
  const n = sh.getLastRow() - 1;
  if (n < 1) return;
  const rng = sh.getRange(2, 1, n, 2);
  const v = rng.getDisplayValues();
  let cnt = 0;
  const out = v.map(r => { if (r[0] === cfg.month) { cnt++; return [r[0], '確定']; } return r; });
  rng.setValues(out);
  ss.toast(cfg.month + '：' + cnt + '行を確定しました', '月の確定', 8);
  return { rows: cnt };
}

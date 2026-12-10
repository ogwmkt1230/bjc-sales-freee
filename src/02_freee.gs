/**
 * 02_freee：受注データから freee 取込用の3シートとチェックを作る
 *  - freee_収入取引   … 売掛・都度請求・なし を 取引先×勘定科目×税率 で集計（取引先ごとに1取引）
 *  - freee_振替伝票   … それ以外の決済種別を 決済種別×税率 で集計（売掛金/売上高）＋税額の調整仕訳
 *  - freee_EC原価振替 … EC取引先の原価（数量×商品マスタ原価）を EC事業 部門へ振替
 * ルールは「月次売上帳票」の計算シートと同じ（2026年9月分で数値一致を確認済み）。
 */

const INCOME_HEADER = ['収支区分', '管理番号', '発生日', '決済期日', '取引先', '取引先コード', '勘定科目', '税区分',
  '金額', '税計算区分', '税額', '備考', '品目', '部門', 'メモタグ（複数指定可、カンマ区切り）', '決済日', '決済口座',
  '決済金額', 'セグメント1', 'セグメント2', 'セグメント3'];

const JOURNAL_HEADER = ['日付', '伝票番号', '決算整理仕訳',
  '借方勘定科目', '借方科目コード', '借方補助科目', '借方取引先', '借方取引先コード', '借方部門', '借方品目', '借方メモタグ',
  '借方セグメント1', '借方セグメント2', '借方セグメント3', '借方金額', '借方税区分', '借方税額',
  '貸方勘定科目', '貸方科目コード', '貸方補助科目', '貸方取引先', '貸方取引先コード', '貸方部門', '貸方品目', '貸方メモタグ',
  '貸方セグメント1', '貸方セグメント2', '貸方セグメント3', '貸方金額', '貸方税区分', '貸方税額', '摘要'];

function buildFreeeData() {
  const ss = SpreadsheetApp.getActive();
  const cfg = readSettings_();
  const mi = monthInfo_(cfg.month);
  const props = PropertiesService.getDocumentProperties().getProperties();
  if (props.rawMonth !== cfg.month) {
    throw new Error('受注データは ' + (props.rawMonth || '未取込') + ' 分です。対象月 ' + cfg.month + ' のCSVを先に取り込んでください。');
  }

  const raw = ss.getSheetByName(SHEET.RAW).getDataRange().getDisplayValues();
  const H = raw.shift();
  const c = name => H.indexOf(name);
  const I = {
    slip: c('伝票番号'), cid: c('顧客ＩＤ'), name: c('氏名'), pay: c('決済種別略名称'), pid: c('商品ＩＤ'),
    rate: c('税率'), qty: c('数量'), ex: c('税抜き金額(返品ﾏｲﾅｽ)'), inc: c('税込み金額(返品ﾏｲﾅｽ)'),
  };

  const cpMap = {};
  readTable_(SHEET.CP).forEach(r => { if (r[1]) cpMap[String(r[0]).trim()] = r[1].trim(); });
  const ecList = readTable_(SHEET.EC).map(r => ({ code: r[0].trim(), name: r[1], keepSign: r[2] !== '' }));
  const ecCodes = new Set(ecList.map(e => e.code));
  const itemRows = readTable_(SHEET.ITEM);
  const itemMap = {}; const itemOrder = {};
  itemRows.forEach((r, i) => { itemMap[r[0]] = { item: r[1], abbr: r[2] || r[0] }; itemOrder[r[0]] = i; });
  const cost = loadMasterCost_(cfg);

  const routeA = new Set(cfg.routeA);
  const cpIds = new Set(cfg.cpIds);
  const inc = {}, tr = {}, ec = {};
  const warn = { cpMissing: new Set(), cpRouteB: 0, unknownPay: new Set(), costMissing: new Set() };
  const tot = { ex: 0, inc: 0, ex0: 0, inc0: 0, aceTaxA: 0 };

  raw.forEach(r => {
    const rate = toNum_(r[I.rate]), ex = toNum_(r[I.ex]), vi = toNum_(r[I.inc]), qty = toNum_(r[I.qty]);
    const cid = String(r[I.cid]).trim(), pid = String(r[I.pid]).trim(), pay = r[I.pay];
    tot.ex += ex; tot.inc += vi;

    // EC原価（税率0の行も数量があれば対象：帳票と同じく全行で計算）
    if (ecCodes.has(cid)) {
      const u = cost[pid];
      if (u === undefined) { if (qty !== 0) warn.costMissing.add(pid); }
      else ec[cid] = (ec[cid] || 0) + (ex < 0 ? -qty * u : qty * u);
    }

    if (rate === 0) { tot.ex0 += ex; tot.inc0 += vi; return; } // 支払分割調整は会計に入れない

    let acct = '売上高';
    if (cpIds.has(pid)) {
      acct = cpMap[String(r[I.slip]).trim()];
      if (!acct) { acct = cfg.cpDefault; warn.cpMissing.add(r[I.slip]); }
    }

    if (routeA.has(pay)) {
      const k = cid + '|' + acct + '|' + rate;
      if (!inc[k]) inc[k] = { cid, name: r[I.name], acct, rate, ex: 0, inc: 0 };
      inc[k].ex += ex; inc[k].inc += vi;
    } else {
      if (!itemMap[pay]) warn.unknownPay.add(pay);
      if (acct !== '売上高') warn.cpRouteB++;
      const k = pay + '|' + rate;
      if (!tr[k]) tr[k] = { pay, rate, ex: 0, inc: 0 };
      tr[k].ex += ex; tr[k].inc += vi;
    }
  });

  // ---- 収入取引 ----
  const incList = Object.values(inc).filter(g => g.inc !== 0)
    .sort((a, b) => Number(a.cid) - Number(b.cid) || a.rate - b.rate || (a.acct === '売上高' ? -1 : 1) - (b.acct === '売上高' ? -1 : 1));
  let prev = null; const incOut = []; let incTax = 0, incSum = 0, incAceTax = 0;
  incList.forEach(g => {
    const tax = freeeTax_(g.inc, g.rate);
    incTax += tax; incSum += g.inc; incAceTax += g.inc - g.ex;
    incOut.push([g.cid === prev ? '' : '収入', '', mi.monthEnd, mi.nextMonthEnd, g.name, g.cid, g.acct,
      taxClass_(g.acct, g.rate), g.inc, '税込', tax, mi.label + '度売上', cfg.incomeItem, '', '', '', '', '', '', '', '']);
    prev = g.cid;
  });

  // ---- 振替伝票 ----
  const trList = Object.values(tr).filter(g => g.inc !== 0 || g.ex !== 0)
    .sort((a, b) => (itemOrder[a.pay] ?? 99) - (itemOrder[b.pay] ?? 99) || a.rate - b.rate);
  const trOut = [], adjOut = []; let drSum = 0, crSum = 0;
  trList.forEach(g => {
    const it = itemMap[g.pay] || { item: '売上_通常商品', abbr: g.pay };
    const tc = taxClass_('売上高', g.rate);
    const tax = freeeTax_(g.inc, g.rate);
    const memo = mi.label + '売上_' + it.abbr + g.rate + '%';
    trOut.push(journal_(mi, '売掛金', it.item, g.inc, '対象外', 0, '売上高', it.item, g.inc, tc, tax, memo));
    drSum += g.inc; crSum += g.inc;

    // 税額の調整仕訳（帳票「1.仕訳入力サマリ」S〜Z列と同じ計算）
    const J = g.ex - (g.inc - tax);
    if (J !== 0) {
      const L = roundUpDiv_(J * (100 + g.rate), 100);
      const N = L - (L - exFromInc_(L, g.rate));
      const O = N - J, P = L - O, Q = P - J;
      const dr = P > 0 ? '仮受消費税' : '売上高';
      const cr = dr === '仮受消費税' ? '売上高' : '仮受消費税';
      adjOut.push(journal_(mi, dr, it.item, P, dr === '仮受消費税' ? '対象外' : tc, Math.abs(dr === '仮受消費税' ? 0 : Q),
        cr, it.item, P, cr === '仮受消費税' ? '対象外' : tc, Math.abs(cr === '仮受消費税' ? 0 : Q), memo));
      drSum += P; crSum += P;
    }
  });

  // ---- EC原価振替 ----
  const ecOut = []; let ecSum = 0;
  ecList.forEach(e => {
    let amt = ec[e.code] || 0;
    if (amt < 0 && !e.keepSign) amt = -amt;
    if (amt === 0) return;
    ecSum += amt;
    const row = journal_(mi, '仕入高', '', amt, '対象外', 0, '仕入高', '', amt, '対象外', 0, 'EC事業商品原価振替');
    row[6] = e.name; row[7] = e.code; row[8] = 'EC事業';
    ecOut.push(row);
  });

  writeOut_(ss, SHEET.INCOME, INCOME_HEADER, incOut, [9, 11], [3, 4, 6]);
  writeOut_(ss, SHEET.TRANSFER, JOURNAL_HEADER, trOut.concat(adjOut), [15, 17, 29, 31], [1, 2]);
  writeOut_(ss, SHEET.ECCOST, JOURNAL_HEADER, ecOut, [15, 17, 29, 31], [1, 2, 8]);

  // ---- チェック ----
  const aceIncNon0 = tot.inc - tot.inc0;
  const checks = [
    ['項目', '値', '判定', 'メモ'],
    ['対象月', cfg.month, '', props.rawFile || ''],
    ['受注データ 行数', raw.length, '', ''],
    ['受注データ 税抜合計', tot.ex, '', '帳票「3-1.受注データ」O1と一致するはず'],
    ['受注データ 税込合計', tot.inc, '', '帳票「3-1.受注データ」P1と一致するはず'],
    ['支払分割調整（税率0%）税抜', tot.ex0, '', '会計に入れない'],
    ['収入取引 金額合計（税込）', incSum, '', mi.label + '：' + incOut.length + '行'],
    ['収入取引 税額合計（freee方式）', incTax, '', 'ACE税額との差 ' + (incTax - incAceTax) + ' 円（freeeは税込から逆算）'],
    ['振替伝票 金額合計（税込）', trList.reduce((s, g) => s + g.inc, 0), '', trOut.length + '行＋調整 ' + adjOut.length + '行'],
    ['税込合計の一致（収入＋振替＝受注データ 税率0%除く）', incSum + trList.reduce((s, g) => s + g.inc, 0), ok_(incSum + trList.reduce((s, g) => s + g.inc, 0) === aceIncNon0), '受注データ側 ' + aceIncNon0],
    ['振替伝票 貸借一致', drSum, ok_(drSum === crSum), ''],
    ['EC原価振替 合計', ecSum, '', '帳票「3-1.受注データ」AB1と一致するはず'],
    ['CP補填に無いCP伝票', warn.cpMissing.size, ok_(warn.cpMissing.size === 0), [...warn.cpMissing].join(', ') + (warn.cpMissing.size ? ' → 既定科目で計上' : '')],
    ['振替伝票側に入ったCP行', warn.cpRouteB, ok_(warn.cpRouteB === 0), warn.cpRouteB ? '売上高として計上。要確認' : ''],
    ['設定に無い決済種別', warn.unknownPay.size, ok_(warn.unknownPay.size === 0), [...warn.unknownPay].join(', ')],
    ['商品マスタに原価が無いEC商品', warn.costMissing.size, ok_(warn.costMissing.size === 0), [...warn.costMissing].join(', ')],
    ['作成日時', Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm'), '', ''],
  ];
  let ch = ss.getSheetByName(SHEET.CHECK) || ss.insertSheet(SHEET.CHECK);
  ch.clear();
  ch.getRange(1, 1, checks.length, 4).setValues(checks);
  ch.getRange(1, 1, 1, 4).setFontWeight('bold');
  ch.getRange(2, 2, checks.length - 1, 1).setNumberFormat('#,##0');
  ch.setColumnWidth(1, 320); ch.setColumnWidth(4, 420);
  ch.activate();
  ss.toast('収入取引 ' + incOut.length + '行／振替伝票 ' + (trOut.length + adjOut.length) + '行／EC原価 ' + ecOut.length + '行', 'freee取込データを作成', 8);
}

// ---------- 計算部品 ----------

function toNum_(s) {
  const n = Number(String(s).replace(/[,\s]/g, ''));
  return isNaN(n) ? 0 : Math.round(n);
}

/** ROUNDUP(a/b, 0)：0から遠い方向へ切上げ（整数で計算して誤差を出さない） */
function roundUpDiv_(a, b) {
  return a >= 0 ? Math.floor((a + b - 1) / b) : -Math.floor((-a + b - 1) / b);
}

/** 税込→税抜（ROUNDUP(税込/(1+税率), 0)） */
function exFromInc_(inc, rate) {
  return roundUpDiv_(inc * 100, 100 + rate);
}

/** freee方式の消費税：税込 − ROUNDUP(税込/(1+税率)) */
function freeeTax_(inc, rate) {
  return inc - exFromInc_(inc, rate);
}

function taxClass_(acct, rate) {
  const sales = acct === '売上高';
  if (rate === 10) return sales ? '課税売上10%' : '課対仕入10%';
  return sales ? '課税売上8%（軽）' : '課対仕入8%（軽）';
}

function journal_(mi, drAcct, drItem, drAmt, drTc, drTax, crAcct, crItem, crAmt, crTc, crTax, memo) {
  const r = new Array(JOURNAL_HEADER.length).fill('');
  r[0] = mi.monthEnd; r[1] = mi.label + '売上';
  r[3] = drAcct; r[9] = drItem; r[14] = drAmt; r[15] = drTc; r[16] = drTax;
  r[17] = crAcct; r[23] = crItem; r[28] = crAmt; r[29] = crTc; r[30] = crTax;
  r[31] = memo;
  return r;
}

function ok_(b) { return b ? 'OK' : '要確認'; }

/** 商品マスタから 新_商品ID → 原価 を読む */
function loadMasterCost_(cfg) {
  if (!cfg.masterUrl) throw new Error('「設定」の 商品マスタURL が空です。');
  const sh = SpreadsheetApp.openById(idFromUrl_(cfg.masterUrl)).getSheetByName(cfg.masterSheet);
  if (!sh) throw new Error('商品マスタのシート「' + cfg.masterSheet + '」が見つかりません。');
  const v = sh.getDataRange().getValues();
  const head = v[cfg.masterHeaderRow - 1].map(x => String(x).trim());
  const ci = head.indexOf('新_商品ID'), co = head.indexOf('原価');
  if (ci < 0 || co < 0) throw new Error('商品マスタの見出し行に「新_商品ID」「原価」がありません（見出し行 ' + cfg.masterHeaderRow + '）。');
  const map = {};
  v.slice(cfg.masterHeaderRow).forEach(r => {
    const id = String(r[ci]).trim();
    const n = Number(String(r[co]).replace(/,/g, ''));
    if (id && r[co] !== '' && !isNaN(n)) map[id] = n;
  });
  return map;
}

/** 出力シートに書く（numCols：金額列、textCols：日付・コード列。どちらも1始まり） */
function writeOut_(ss, name, header, rows, numCols, textCols) {
  let sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clear();
  sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
  sh.setFrozenRows(1);
  if (!rows.length) return;
  textCols.forEach(c => sh.getRange(2, c, rows.length, 1).setNumberFormat('@'));
  sh.getRange(2, 1, rows.length, header.length).setValues(rows);
  numCols.forEach(c => sh.getRange(2, c, rows.length, 1).setNumberFormat('#,##0'));
}

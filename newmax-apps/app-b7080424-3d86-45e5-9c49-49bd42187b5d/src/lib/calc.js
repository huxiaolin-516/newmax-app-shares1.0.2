/* 补货作战台 · 核心计算（纯函数，无依赖；浏览器挂载 window.BattleCalc，node 可 require）
   口径：2026-12-25 晨会口径（近 7 天销量 → 20 天预估）
   日均销量 = 近7天销量 ÷ 7
   20 天预估 = round(日均 × 20)
   20 天缺口 = round(总库存 − 20 天预估)
   在途 = max(中宝出库在途, 浙江睿择在途)
   中宝出库在途只取自「中宝出库记录」文件（出库记录导出）；日销售备货表内若带中宝在途列，一律不读取
   在途后仍需补 = max(0, round(20 天预估 − 总库存 − 在途))
   缺口行 = 近 7 天销量 > 0 且 可用天数 < 20

   追进度（物流跟进）：
   睿择在途超 5 天 = 基准日 − 中宝出库记录业务日期 > 5 天（基础表浙江睿择在途物流单号 ↔ 中宝出库记录快递单号）
   乐药到期未到 = 备货反馈=可备货 且 预计到货时间 ≤ 基准日 且 当前仍在乐药仓配缺口行（子公司 ↔ 门店 + 睿择编码）
*/
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.BattleCalc = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var TIER_LABEL = { S: 'S ≥50', A: 'A 20-50', B: 'B 5-20', C: 'C <5' };
  var URGENCY_LABEL = { P1: 'P1 断货风险', P2: 'P2 紧急', P3: 'P3 关注' };
  var TIER_RANK = { S: 0, A: 1, B: 2, C: 3 };
  var PATH_SELF = '浙江睿择自营';
  var PATH_LEYao = '乐药仓配';

  var WH_BY_STORE = {
    '山东定惠': '济南仓',
    '沈阳定惠': '沈阳乐兴定惠仓',
    '广州佑安': '广州从化仓',
    '重庆定惠': '重庆仓',
    '厦门定惠': '厦门仓',
    '苏州定惠': '苏州仓',
    '北京睿择云药房': '北京仓'
  };

  var SUPPLIER_TO_STORE = {
    '济南共好医药有限公司': '山东定惠',
    '辽宁乐兴医药有限公司': '沈阳定惠',
    '广东帝豪药业有限公司': '广州佑安',
    '重庆央拓医药有限公司': '重庆定惠',
    '东华宇泰（福建）医药有限公司': '厦门定惠',
    '东华宇泰(福建)医药有限公司': '厦门定惠',
    '江苏金石医药有限公司': '苏州定惠',
    '北京惠生医药有限责任公司': '北京睿择云药房'
  };

  var STORE_NAMES = ['山东定惠', '沈阳定惠', '广州佑安', '重庆定惠', '厦门定惠', '苏州定惠', '北京睿择云药房', '金华定惠', '长沙定惠', '遵义定惠'];
  var SELF_STORES = /金华|长沙|遵义/;
  var SKIP_STORE = /湖北好药师|益丰大药房|常德城西店|重庆定惠大药房[（(]VIP[）)]|广州定惠|外采发货|体验卡/;

  // 追进度：浙江睿择在途超过 5 天未到预警；乐药子公司（备货需求清单）→ 门店
  var RZ_TRANSIT_LIMIT_DAYS = 5;
  var LEYAO_SUB_STORE = [
    { kw: '共好', store: '山东定惠' },
    { kw: '乐兴', store: '沈阳定惠' },
    { kw: '帝豪', store: '广州佑安' },
    { kw: '央拓', store: '重庆定惠' },
    { kw: '东华宇泰', store: '厦门定惠' },
    { kw: '金石', store: '苏州定惠' },
    { kw: '惠生', store: '北京睿择云药房' }
  ];

  function num(v) {
    if (v == null || v === '') return 0;
    if (typeof v === 'number') return isFinite(v) ? v : 0;
    var n = Number(String(v).replace(/[,，\s]/g, ''));
    return isFinite(n) ? n : 0;
  }

  function normHeader(s) {
    return String(s == null ? '' : s)
      .replace(/\s+/g, '')
      .replace(/（/g, '(').replace(/）/g, ')')
      .replace(/／/g, '/')
      .replace(/　/g, '')
      .toLowerCase();
  }

  function normalizeStore(s) {
    return String(s || '')
      .replace(/有限公司/g, '')
      .replace(/有限责任公司/g, '')
      .replace(/（VIP）/g, '')
      .replace(/\(VIP\)/g, '')
      .replace(/\s+/g, '')
      .replace(/^北京定惠大药房$/, '北京睿择云药房')
      .replace(/^山东定惠大药房$/, '山东定惠')
      .replace(/^沈阳定惠大药房$/, '沈阳定惠')
      .replace(/^重庆定惠大药房$/, '重庆定惠')
      .replace(/^厦门定惠大药房$/, '厦门定惠')
      .replace(/^苏州定惠大药房$/, '苏州定惠')
      .replace(/^金华定惠大药房$/, '金华定惠')
      .replace(/^长沙定惠大药房$/, '长沙定惠')
      .replace(/^遵义定惠大药房$/, '遵义定惠')
      .replace(/^广州佑安药房$/, '广州佑安')
      .trim();
  }

  function pad2(n) { return n < 10 ? '0' + n : String(n); }

  // 解析为 YYYY-MM-DD（兼容 Excel 序列值、2026/12/25、2026-12-25、2026.12.25、26.12.25 等）
  function parseDateYmd(v) {
    if (v == null || v === '') return '';
    if (typeof v === 'number' && isFinite(v) && v > 20000 && v < 80000) {
      var d = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 86400000);
      return d.toISOString().slice(0, 10);
    }
    var s = String(v).trim();
    if (!s) return '';
    if (/^\d{5}(\.\d+)?$/.test(s)) {
      var n = Number(s);
      if (n > 20000 && n < 80000) {
        var d2 = new Date(Date.UTC(1899, 11, 30) + Math.round(n) * 86400000);
        return d2.toISOString().slice(0, 10);
      }
    }
    var m = s.match(/^(\d{2,4})[\/\-.](\d{1,2})[\/\-.](\d{1,2})/);
    if (!m) return '';
    var y = m[1].length === 2 ? '20' + m[1] : m[1];
    var mo = +m[2], da = +m[3];
    if (mo < 1 || mo > 12 || da < 1 || da > 31) return '';
    return y + '-' + pad2(mo) + '-' + pad2(da);
  }

  function dayDiff(fromYmd, toYmd) {
    if (!fromYmd || !toYmd) return null;
    var a = Date.UTC(+fromYmd.slice(0, 4), +fromYmd.slice(5, 7) - 1, +fromYmd.slice(8, 10));
    var b = Date.UTC(+toYmd.slice(0, 4), +toYmd.slice(5, 7) - 1, +toYmd.slice(8, 10));
    return Math.round((b - a) / 86400000);
  }

  function leyaoSubStore(sub) {
    var s = String(sub || '').trim();
    if (!s) return '';
    for (var i = 0; i < LEYAO_SUB_STORE.length; i++) if (s.indexOf(LEYAO_SUB_STORE[i].kw) >= 0) return LEYAO_SUB_STORE[i].store;
    return '';
  }

  function isSelfPath(row, it, col, ruize, hasRuizeList, hasZjFlag) {
    var isSelf = SELF_STORES.test(it.rawStore) || SELF_STORES.test(it.stored);
    if (!isSelf) {
      if (hasRuizeList) isSelf = !!ruize.set[it.code];
      else if (hasZjFlag) isSelf = String(row[col.zjFlag] == null ? '' : row[col.zjFlag]).trim() === '是';
    }
    return isSelf;
  }

  /* ---------- 表头识别 ---------- */

  function findCol(nh, test) {
    for (var i = 0; i < nh.length; i++) if (test(nh[i], i)) return i;
    return -1;
  }

  function matchBaseColumns(header) {
    var nh = header.map(normHeader);
    var col = {};
    col.store = findCol(nh, function (h) { return h === '门店名称' || h === '门店' || h === '店铺名称'; });
    col.code = findCol(nh, function (h) { return h === '睿择编码' || h === '商品编码' || h === '商品编号'; });
    col.name = findCol(nh, function (h) { return h === '商品名称'; });
    col.spec = findCol(nh, function (h) { return h === '药品规格' || h === '规格'; });
    col.factory = findCol(nh, function (h) { return h === '生产厂家' || h === '厂家'; });
    col.leyao = findCol(nh, function (h) { return h === '乐药编码'; });
    col.s7 = findCol(nh, function (h) { return h.indexOf('安全库存') >= 0 && (h.indexOf('7天') >= 0 || h.indexOf('7日') >= 0) && h.indexOf('_门店') < 0 && h.indexOf('_仓库') < 0; });
    col.s15 = findCol(nh, function (h) { return h.indexOf('安全库存') >= 0 && (h.indexOf('15天') >= 0 || h.indexOf('15日') >= 0) && h.indexOf('_门店') < 0 && h.indexOf('_仓库') < 0; });
    col.s30 = findCol(nh, function (h) { return h.indexOf('安全库存') >= 0 && (h.indexOf('30天') >= 0 || h.indexOf('30日') >= 0) && h.indexOf('_门店') < 0 && h.indexOf('_仓库') < 0; });
    col.total = findCol(nh, function (h) {
      if (h.indexOf('安全') >= 0) return false;
      return h === '总库存' || h.indexOf('剩余可用库存') >= 0 || h.indexOf('库存(仓库') >= 0;
    });
    col.excl = findCol(nh, function (h) { return h.indexOf('专属库存') >= 0; });
    col.pub = findCol(nh, function (h) { return h.indexOf('公共库存') >= 0; });
    col.rzTransit = findCol(nh, function (h) {
      if (h === '浙江睿择在途数量' || h === '在途数量' || h === '在途') return true;
      return h.indexOf('睿择在途') >= 0 && h.indexOf('数量') >= 0;
    });
    col.rzNos = findCol(nh, function (h) { return h === '浙江睿择在途物流单号' || (h.indexOf('睿择') >= 0 && h.indexOf('在途物流单号') >= 0); });
    col.rzStatus = findCol(nh, function (h) { return h.indexOf('睿择物流状态') >= 0 || h.indexOf('物流状态') >= 0; });
    // 口径：中宝在途只取「中宝出库记录」文件；基础表内若带中宝在途列，只记录列名用于提示，绝不参与计算
    col.ignoredZbCols = [];
    for (var zi = 0; zi < nh.length; zi++) {
      if (nh[zi].indexOf('中宝') >= 0 && nh[zi].indexOf('在途') >= 0) col.ignoredZbCols.push(String(header[zi]));
    }
    col.zjFlag = findCol(nh, function (h) { return h === '浙江睿择' || h.indexOf('是否浙江睿择') >= 0; });
    col.wh = findCol(nh, function (h) { return h.indexOf('仓库名称') >= 0; });
    return col;
  }

  function missingRequired(col) {
    var miss = [];
    if (col.store < 0) miss.push('门店名称');
    if (col.code < 0) miss.push('睿择编码 / 商品编码');
    if (col.name < 0) miss.push('商品名称');
    if (col.s7 < 0) miss.push('安全库存(近7天销量)');
    if (col.total < 0) miss.push('库存（仓库/门店剩余可用库存）/ 总库存');
    return miss;
  }

  function detectKind(header) {
    if (!header || !header.length) return null;
    var nh = header.map(normHeader);
    var has = function (kw) { return nh.some(function (h) { return h.indexOf(kw) >= 0; }); };
    var ex = function (kw) { return nh.indexOf(kw) >= 0; };
    // 中宝出库记录（中宝在途导出）
    if (has('物流状态') && (ex('单位名称') || has('三方商品编码'))) return 'zb';
    // 乐药备货需求清单（子公司 + 睿择编码 + 备货反馈 + 预计到货时间）
    if (has('备货反馈') && has('预计到货时间') && (has('子公司') || has('需求编码'))) return 'leyao';
    // 睿择品种清单
    if ((ex('睿择编码') || has('睿择编码')) && !has('门店名称') && (has('采购负责人') || has('中宝编码'))) return 'ruize';
    // 基础表（日销售备货表 / 旧成品表）
    if (has('门店名称') && (has('安全库存') || ex('总库存'))) return 'base';
    if (has('睿择编码') && has('门店名称')) return 'base';
    return null;
  }

  /* ---------- 中宝出库记录 / 睿择清单 ---------- */

  function parseZbRows(rows) {
    var out = { map: Object.create(null), dates: Object.create(null), total: 0, keptRows: 0, unmatchedQty: 0, error: null };
    if (!rows || !rows.length) return out;
    var nh = rows[0].map(normHeader);
    var iUnit = findCol(nh, function (h) { return h === '单位名称'; });
    // 中宝出库记录优先用「三方商品编码」（对应基础表睿择编码），找不到再退回「商品编码」
    var iCode = findCol(nh, function (h) { return h === '三方商品编码'; });
    if (iCode < 0) iCode = findCol(nh, function (h) { return h === '商品编码'; });
    var iQty = findCol(nh, function (h) { return h === '出库数量' || h === '数量'; });
    var iSt = findCol(nh, function (h) { return h === '物流状态'; });
    if (iUnit < 0 || iCode < 0 || iQty < 0 || iSt < 0) {
      out.error = '缺少必需列：单位名称 / 三方商品编码 / 出库数量 / 物流状态';
      return out;
    }
    // 快递单号 -> 最早业务日期（不限物流状态、不限是否映射到门店；用于浙江睿择在途按单号计算物流天数）
    var iMail = findCol(nh, function (h) { return h === '快递单号' || h === '物流单号'; });
    var iDate = findCol(nh, function (h) { return h === '业务日期' || h === '出库日期' || h === '发货日期'; });
    if (iMail >= 0 && iDate >= 0) {
      for (var dj = 1; dj < rows.length; dj++) {
        var dr = rows[dj];
        if (!dr) continue;
        var dn = String(dr[iMail] == null ? '' : dr[iMail]).trim();
        if (!dn) continue;
        var dd = parseDateYmd(dr[iDate]);
        if (dd && (!out.dates[dn] || dd < out.dates[dn])) out.dates[dn] = dd;
      }
    }
    var storeSet = Object.create(null);
    STORE_NAMES.forEach(function (s) { storeSet[s] = true; });
    for (var i = 1; i < rows.length; i++) {
      var r = rows[i];
      if (!r) continue;
      var st = String(r[iSt] || '');
      if (!/运输中|配送中|已下发/.test(st)) continue;
      var unit = String(r[iUnit] || '').trim();
      var code = String(r[iCode] || '').trim();
      var q = num(r[iQty]);
      if (!code || q <= 0) continue;
      var store = SUPPLIER_TO_STORE[unit] || '';
      if (!store) {
        var ns = normalizeStore(unit);
        if (storeSet[ns]) store = ns;
      }
      if (!store) { out.unmatchedQty += q; continue; }
      var k = store + '|' + code;
      out.map[k] = (out.map[k] || 0) + q;
      out.total += q;
      out.keptRows++;
    }
    return out;
  }

  function parseRuizeRows(rows) {
    var out = { set: Object.create(null), count: 0, error: null };
    if (!rows || !rows.length) return out;
    var nh = rows[0].map(normHeader);
    var iCode = findCol(nh, function (h) { return h === '睿择编码'; });
    if (iCode < 0) iCode = findCol(nh, function (h) { return h.indexOf('睿择编码') >= 0; });
    if (iCode < 0) iCode = findCol(nh, function (h) { return h === '商品编码'; });
    if (iCode < 0) { out.error = '缺少必需列：睿择编码'; return out; }
    for (var i = 1; i < rows.length; i++) {
      var r = rows[i];
      if (!r) continue;
      var c = String(r[iCode] == null ? '' : r[iCode]).trim();
      if (c && !out.set[c]) { out.set[c] = true; out.count++; }
    }
    return out;
  }

  // 乐药备货需求清单：按「子公司 → 门店 + 睿择编码」建索引；ETAs 归一为 YYYY-MM-DD
  function parseLeyaoRows(rows) {
    var out = { map: Object.create(null), total: 0, canSupply: 0, etaCount: 0, badEta: 0, unknownSub: 0, error: null };
    if (!rows || !rows.length) return out;
    var nh = rows[0].map(normHeader);
    var iSub = findCol(nh, function (h) { return h === '子公司' || h === '子公司名称'; });
    var iCode = findCol(nh, function (h) { return h === '睿择编码'; });
    var iFb = findCol(nh, function (h) { return h === '备货反馈'; });
    var iEta = findCol(nh, function (h) { return h === '预计到货时间'; });
    if (iSub < 0 || iCode < 0 || iFb < 0 || iEta < 0) {
      out.error = '缺少必需列：子公司 / 睿择编码 / 备货反馈 / 预计到货时间';
      return out;
    }
    var iLy = findCol(nh, function (h) { return h === '乐药编码'; });
    var iProd = findCol(nh, function (h) { return h === '商品编码'; });
    var iLock = findCol(nh, function (h) { return h === '是否已锁库'; });
    var iDemand = findCol(nh, function (h) { return h === '新增备货需求'; });
    var iOwner = findCol(nh, function (h) { return h === '品种负责人'; });
    var iReq = findCol(nh, function (h) { return h === '需求编码'; });
    var iTime = findCol(nh, function (h) { return h === '提报时间'; });
    var iName = findCol(nh, function (h) { return h === '商品名称'; });
    var iRem = findCol(nh, function (h) { return h === '备注'; });
    var str = function (r, i) { return i >= 0 && r[i] != null ? String(r[i]).trim() : ''; };
    for (var i = 1; i < rows.length; i++) {
      var r = rows[i];
      if (!r) continue;
      var sub = str(r, iSub);
      var code = str(r, iCode);
      if (!sub || !code) continue;
      out.total++;
      var store = leyaoSubStore(sub);
      if (!store) { out.unknownSub++; continue; }
      var fb = str(r, iFb);
      var etaRaw = iEta >= 0 ? r[iEta] : '';
      var hasEtaRaw = !(etaRaw == null || String(etaRaw).trim() === '');
      var eta = hasEtaRaw ? parseDateYmd(etaRaw) : '';
      var rec = {
        sub: sub,
        store: store,
        fb: fb,
        eta: eta,
        etaBad: !!(hasEtaRaw && !eta),
        lyCode: str(r, iLy),
        prodCode: str(r, iProd),
        locked: str(r, iLock),
        demand: iDemand >= 0 ? num(r[iDemand]) : 0,
        owner: str(r, iOwner),
        reqNo: str(r, iReq),
        reqTime: str(r, iTime),
        name: str(r, iName),
        remark: str(r, iRem)
      };
      if (fb === '可备货') {
        out.canSupply++;
        if (eta) out.etaCount++;
        else if (rec.etaBad) out.badEta++;
      }
      var k = store + '|' + code;
      var prev = out.map[k];
      // 同一 子公司 + 睿择编码 出现多行时：优先「可备货」，其次保留第一行
      if (!prev || (prev.fb !== '可备货' && rec.fb === '可备货')) out.map[k] = rec;
    }
    return out;
  }

  /* ---------- 主计算 ---------- */

  function compute(input) {
    var baseRows = input && input.baseRows;
    if (!baseRows || !baseRows.length) return { ok: false, error: '没有可用的基础表数据。' };
    var header = baseRows[0] || [];
    var col = matchBaseColumns(header);
    var miss = missingRequired(col);
    if (miss.length) {
      return { ok: false, error: '基础表缺少必需列：' + miss.join('、') + '。请确认导入的是「日销售备货表」。' };
    }

    var ruize = input.ruizeRows ? parseRuizeRows(input.ruizeRows) : null;
    var zb = input.zbRows ? parseZbRows(input.zbRows) : { map: Object.create(null), dates: Object.create(null), total: 0, keptRows: 0, unmatchedQty: 0, error: null };
    var leyao = input.leyaoRows ? parseLeyaoRows(input.leyaoRows) : { map: Object.create(null), total: 0, canSupply: 0, etaCount: 0, badEta: 0, unknownSub: 0, error: null };
    var hasRuizeList = !!(ruize && !ruize.error && ruize.count > 0);
    var hasZb = !!(input.zbRows && zb && !zb.error);
    var hasLeyao = !!(input.leyaoRows && leyao && !leyao.error);
    var hasZjFlag = col.zjFlag >= 0;
    var asof = input.asof || '';

    // 1) 剔除关店/非备货门店 + 同店同码去重
    var grouped = Object.create(null);
    var skippedStores = 0, dedupSkipped = 0;
    for (var i = 1; i < baseRows.length; i++) {
      var r = baseRows[i];
      if (!r || r[col.store] == null || r[col.store] === '') continue;
      var rawStore = String(r[col.store]).trim();
      if (!rawStore) continue;
      if (SKIP_STORE.test(rawStore)) { skippedStores++; continue; }
      var stored = normalizeStore(rawStore);
      var code = String(r[col.code] == null ? '' : r[col.code]).trim();
      if (!code) continue;
      var k = stored + '|' + code;
      var score = (num(r[col.s7]) > 0 ? 2 : 0) + (rawStore.indexOf('有限公司') < 0 ? 1 : 0);
      var cur = grouped[k];
      if (cur && cur.score >= score) { dedupSkipped++; continue; }
      if (cur) dedupSkipped++;
      grouped[k] = { score: score, row: r, rawStore: rawStore, stored: stored, code: code };
    }

    // 1b) 浙江睿择在途物流追踪：单号 → 中宝出库记录业务日期 → 在途天数
    var zbDates = (hasZb && zb.dates) ? zb.dates : null;
    var rzTrack = { totalRows: 0, totalNos: 0, noDateNos: 0, noNosRows: 0, candidates: [] };
    var groups = Object.keys(grouped);
    for (var rg = 0; rg < groups.length; rg++) {
      var rit = grouped[groups[rg]];
      var rrow = rit.row;
      var rzQtyAll = col.rzTransit >= 0 ? num(rrow[col.rzTransit]) : 0;
      var stStr = col.rzStatus >= 0 ? String(rrow[col.rzStatus] == null ? '' : rrow[col.rzStatus]).trim() : '';
      if (stStr === 'null') stStr = '';
      var stMap = Object.create(null);
      stStr.split(/[,，;；]/).forEach(function (part) {
        var s = part.trim();
        if (!s) return;
        var cut = s.lastIndexOf('-');
        if (cut > 0) stMap[s.slice(0, cut).trim()] = s.slice(cut + 1).trim();
      });
      var seenNo = Object.create(null);
      var nos = [];
      var nosRaw = col.rzNos >= 0 ? String(rrow[col.rzNos] == null ? '' : rrow[col.rzNos]) : '';
      nosRaw.split(/[,，;；\s]+/).forEach(function (s) { s = s.trim(); if (s && !seenNo[s]) { seenNo[s] = 1; nos.push(s); } });
      if (!nos.length) Object.keys(stMap).forEach(function (no) { if (!seenNo[no]) { seenNo[no] = 1; nos.push(no); } });
      if (!nos.length && rzQtyAll <= 0) continue;
      rzTrack.totalRows++;
      if (!nos.length) { rzTrack.noNosRows++; continue; }
      var nosList = [];
      var maxAge = null, oldest = null, overCnt = 0, noDateCnt = 0;
      for (var ni = 0; ni < nos.length; ni++) {
        var no = nos[ni];
        var st = stMap[no] || '';
        var dt = zbDates ? (zbDates[no] || '') : '';
        var age = (dt && asof) ? dayDiff(dt, asof) : null;
        rzTrack.totalNos++;
        if (age == null) { noDateCnt++; rzTrack.noDateNos++; }
        var isOver = age != null && age > RZ_TRANSIT_LIMIT_DAYS;
        if (isOver) overCnt++;
        if (age != null && (maxAge === null || age > maxAge)) { maxAge = age; oldest = { no: no, st: st, date: dt, age: age }; }
        nosList.push({ no: no, st: st, date: dt, age: age, over: isOver });
      }
      nosList.sort(function (a, b) {
        if (a.over !== b.over) return a.over ? -1 : 1;
        var aa = a.age == null ? -1 : a.age, bb = b.age == null ? -1 : b.age;
        return bb - aa;
      });
      rzTrack.candidates.push({
        key: rit.stored + '|' + rit.code,
        it: rit,
        rzQty: rzQtyAll,
        maxAge: maxAge,
        oldest: oldest,
        overNos: overCnt,
        totalNos: nos.length,
        noDateNos: noDateCnt,
        nosList: nosList,
        anyOver: overCnt > 0
      });
    }

    // 2) 遍历计算
    var rows = [];
    var s7Sum = 0, s7Positive = 0, totalStockSum = 0;
    for (var g = 0; g < groups.length; g++) {
      var it = grouped[groups[g]];
      var row = it.row;
      var s7 = num(row[col.s7]);
      s7Sum += s7;
      if (s7 <= 0) continue;
      s7Positive++;
      var total = num(row[col.total]);
      totalStockSum += total;
      var daily = s7 / 7;
      var days = daily > 0 ? total / daily : Infinity;
      if (!(days < 20)) continue;

      var v20 = Math.round(daily * 20);
      var gap20 = Math.round(total - v20);
      var tier = s7 >= 50 ? 'S' : s7 >= 20 ? 'A' : s7 >= 5 ? 'B' : 'C';
      var urgency = days < 7 ? 'P1' : days < 14 ? 'P2' : 'P3';

      // 中宝出库在途：只来自中宝出库记录文件（zbRows），基础表内的中宝在途列不参与计算
      var zbQty = zb.map[it.stored + '|' + it.code] || 0;
      var rzQty = col.rzTransit >= 0 ? num(row[col.rzTransit]) : 0;
      var transit = Math.max(rzQty, zbQty);
      var status = col.rzStatus >= 0 ? String(row[col.rzStatus] == null ? '' : row[col.rzStatus]).trim() : '';
      if (status === 'null') status = '';
      var anomaly = /异常/.test(status);

      var daysAfter = daily > 0 ? (total + transit) / daily : Infinity;
      var need = Math.max(0, Math.round(v20 - total - transit));

      var path = isSelfPath(row, it, col, ruize, hasRuizeList, hasZjFlag) ? PATH_SELF : PATH_LEYao;

      // 乐药备货需求（子公司 ↔ 门店 + 睿择编码）：到期未到 = 可备货 且 ETA ≤ 基准日 且 当前仍在乐药仓配缺口行
      var lyRec = hasLeyao ? (leyao.map[it.stored + '|' + it.code] || null) : null;
      var lyOut = null;
      if (lyRec) {
        lyOut = {
          sub: lyRec.sub, fb: lyRec.fb, eta: lyRec.eta, etaBad: lyRec.etaBad,
          prod: lyRec.prodCode, code: lyRec.lyCode, locked: lyRec.locked,
          demand: lyRec.demand, owner: lyRec.owner, reqNo: lyRec.reqNo, reqTime: lyRec.reqTime,
          remark: lyRec.remark, ov: 0, ovd: null
        };
        if (path === PATH_LEYao && lyRec.fb === '可备货' && lyRec.eta && asof && lyRec.eta <= asof) {
          lyOut.ov = 1;
          lyOut.ovd = dayDiff(lyRec.eta, asof);
        }
      }

      rows.push({
        tier: tier,
        urgency: urgency,
        store: it.stored,
        storeRaw: it.rawStore,
        code: it.code,
        leyao: col.leyao >= 0 ? String(row[col.leyao] == null ? '' : row[col.leyao]).trim() : '',
        name: String(row[col.name] == null ? '' : row[col.name]).trim(),
        spec: col.spec >= 0 ? String(row[col.spec] == null ? '' : row[col.spec]).trim() : '',
        factory: col.factory >= 0 ? String(row[col.factory] == null ? '' : row[col.factory]).trim() : '',
        wh: col.wh >= 0 && String(row[col.wh] || '').trim() ? String(row[col.wh]).trim() : (WH_BY_STORE[it.stored] || ''),
        s7: s7,
        daily: daily,
        total: total,
        days: days,
        v20: v20,
        gap20: gap20,
        zb: zbQty,
        rz: rzQty,
        status: status,
        anomaly: anomaly,
        transit: transit,
        daysAfter: daysAfter,
        need: need,
        path: path,
        ly: lyOut
      });
    }

    // 3) 默认排序：档位 → 可用天数升序 → 缺口升序（与晨会脚本一致）
    rows.sort(function (a, b) {
      var t = TIER_RANK[a.tier] - TIER_RANK[b.tier];
      if (t !== 0) return t;
      if (a.days !== b.days) return a.days - b.days;
      return a.gap20 - b.gap20;
    });
    rows.forEach(function (row, idx) { row.idx = idx; });

    // 3b) 追进度：睿择在途超 5 天预警 + 乐药到期未到
    var gapByKey = Object.create(null);
    rows.forEach(function (r) { gapByKey[r.store + '|' + r.code] = r; });
    var rzOverdue = [];
    rzTrack.candidates.forEach(function (c) {
      if (!c.anyOver) return;
      var gr = gapByKey[c.key] || null;
      var grPath = gr ? gr.path : (isSelfPath(c.it.row, c.it, col, ruize, hasRuizeList, hasZjFlag) ? PATH_SELF : PATH_LEYao);
      rzOverdue.push({
        store: c.it.stored,
        code: c.it.code,
        leyao: col.leyao >= 0 ? String(c.it.row[col.leyao] == null ? '' : c.it.row[col.leyao]).trim() : '',
        name: String(c.it.row[col.name] == null ? '' : c.it.row[col.name]).trim(),
        spec: col.spec >= 0 ? String(c.it.row[col.spec] == null ? '' : c.it.row[col.spec]).trim() : '',
        factory: col.factory >= 0 ? String(c.it.row[col.factory] == null ? '' : c.it.row[col.factory]).trim() : '',
        wh: col.wh >= 0 && String(c.it.row[col.wh] || '').trim() ? String(c.it.row[col.wh]).trim() : (WH_BY_STORE[c.it.stored] || ''),
        path: grPath,
        rzQty: c.rzQty,
        s7: gr ? gr.s7 : num(c.it.row[col.s7]),
        total: gr ? gr.total : num(c.it.row[col.total]),
        days: gr ? gr.days : null,
        isGap: !!gr,
        need: gr ? gr.need : 0,
        transit: gr ? gr.transit : 0,
        maxAge: c.maxAge,
        overNos: c.overNos,
        totalNos: c.totalNos,
        noDateNos: c.noDateNos,
        oldest: c.oldest || null,
        nos: c.nosList
      });
    });
    rzOverdue.sort(function (a, b) { return (b.maxAge - a.maxAge) || (b.rzQty - a.rzQty); });

    var lyaoOverdue = rows.filter(function (r) { return r.ly && r.ly.ov === 1; });
    lyaoOverdue.sort(function (a, b) {
      var ea = a.ly.eta || '', eb = b.ly.eta || '';
      if (ea !== eb) return ea < eb ? -1 : 1;
      return b.need - a.need;
    });
    var lyaoMatched = 0, lyaoPast = 0, lyaoToday = 0, lyaoNeed = 0;
    rows.forEach(function (r) { if (r.ly) lyaoMatched++; });
    lyaoOverdue.forEach(function (r) {
      if (r.ly.ovd > 0) lyaoPast++; else lyaoToday++;
      lyaoNeed += r.need;
    });
    var rzOverdueNos = 0, rzOverdueQty = 0, rzGapOver = 0, rzMaxAge = 0;
    rzOverdue.forEach(function (r) {
      rzOverdueNos += r.overNos;
      rzOverdueQty += r.rzQty;
      if (r.isGap) rzGapOver++;
      if (r.maxAge > rzMaxAge) rzMaxAge = r.maxAge;
    });

    // 4) 恒等式自检
    var badV = 0, badGap = 0, badPos = 0, badNeed = 0;
    rows.forEach(function (row) {
      if (row.v20 !== Math.round(row.s7 / 7 * 20)) badV++;
      if (row.gap20 !== Math.round(row.total - row.v20)) badGap++;
      if (row.gap20 > 0) badPos++;
      if (row.need !== Math.max(0, Math.round(row.v20 - row.total - row.transit))) badNeed++;
    });
    var checks = {
      items: [
        { id: 'v20', label: '20 天预估 = round(近 7 天销量 ÷ 7 × 20)', bad: badV },
        { id: 'gap', label: '20 天缺口 = round(总库存 − 20 天预估)', bad: badGap },
        { id: 'pos', label: '缺口行 20 天缺口 ≤ 0', bad: badPos },
        { id: 'need', label: '在途后仍需补 = max(0, round(预估 − 总库存 − 在途))', bad: badNeed }
      ],
      ok: badV + badGap + badPos + badNeed === 0,
      badTotal: badV + badGap + badPos + badNeed
    };

    // 5) 汇总
    var sum = function (arr, f) { var s = 0; for (var x = 0; x < arr.length; x++) s += f(arr[x]); return s; };
    var kpi = {
      gapRows: rows.length,
      s7Rows: s7Positive,
      gapSum: Math.round(sum(rows, function (r) { return r.gap20; })),
      needSum: Math.round(sum(rows, function (r) { return r.need; })),
      transitSum: Math.round(sum(rows, function (r) { return r.transit; })),
      zbSum: Math.round(sum(rows, function (r) { return r.zb; })),
      rzSum: Math.round(sum(rows, function (r) { return r.rz; })),
      p1Count: 0, p2Count: 0, p3Count: 0,
      zeroStock: 0, lt1Day: 0, noTransit: 0,
      needRows: 0, againRows: 0, coverRows: 0,
      selfRows: 0, selfGap: 0, selfNeed: 0,
      leyaoRows: 0, leyaoGap: 0, leyaoNeed: 0,
      anomalyRows: 0, anomalyNeed: 0,
      keyRows: 0, keyGap: 0, keyNeed: 0, keyNoTransit: 0, keyZero: 0, keyS: 0, keyA: 0,
      tierCounts: { S: 0, A: 0, B: 0, C: 0 },
      totalStockSum: Math.round(totalStockSum)
    };
    var storeMap = Object.create(null);
    rows.forEach(function (r) {
      if (r.urgency === 'P1') kpi.p1Count++; else if (r.urgency === 'P2') kpi.p2Count++; else kpi.p3Count++;
      if (r.total === 0) kpi.zeroStock++;
      if (r.days < 1) kpi.lt1Day++;
      if (r.transit === 0) kpi.noTransit++;
      if (r.need <= 0) kpi.coverRows++;
      else if (r.transit > 0) kpi.againRows++;
      else kpi.needRows++;
      if (r.path === PATH_SELF) { kpi.selfRows++; kpi.selfGap += r.gap20; kpi.selfNeed += r.need; }
      else { kpi.leyaoRows++; kpi.leyaoGap += r.gap20; kpi.leyaoNeed += r.need; }
      if (r.anomaly) { kpi.anomalyRows++; kpi.anomalyNeed += r.need; }
      kpi.tierCounts[r.tier]++;
      var isKey = (r.tier === 'S' || r.tier === 'A') && r.urgency === 'P1';
      if (isKey) {
        kpi.keyRows++; kpi.keyGap += r.gap20; kpi.keyNeed += r.need;
        if (r.transit === 0) kpi.keyNoTransit++;
        if (r.total === 0) kpi.keyZero++;
        if (r.tier === 'S') kpi.keyS++; else kpi.keyA++;
      }
      var so = storeMap[r.store] || (storeMap[r.store] = { store: r.store, rows: 0, need: 0, gap: 0, noTransit: 0, s: 0, keyRows: 0, keyNeed: 0 });
      so.rows++; so.need += r.need; so.gap += r.gap20;
      if (r.transit === 0) so.noTransit++;
      if (r.tier === 'S') so.s++;
      if (isKey) { so.keyRows++; so.keyNeed += r.need; }
    });
    kpi.selfGap = Math.round(kpi.selfGap); kpi.selfNeed = Math.round(kpi.selfNeed);
    kpi.leyaoGap = Math.round(kpi.leyaoGap); kpi.leyaoNeed = Math.round(kpi.leyaoNeed);
    kpi.keyGap = Math.round(kpi.keyGap); kpi.keyNeed = Math.round(kpi.keyNeed);
    kpi.anomalyNeed = Math.round(kpi.anomalyNeed);

    var stores = Object.keys(storeMap).map(function (k) {
      var o = storeMap[k];
      return { store: o.store, rows: o.rows, need: Math.round(o.need), gap: Math.round(o.gap), noTransit: o.noTransit, s: o.s, keyRows: o.keyRows, keyNeed: Math.round(o.keyNeed) };
    }).sort(function (a, b) { return b.need - a.need || b.rows - a.rows; });

    var paths = [
      { path: PATH_SELF, rows: kpi.selfRows, gap: kpi.selfGap, need: kpi.selfNeed },
      { path: PATH_LEYao, rows: kpi.leyaoRows, gap: kpi.leyaoGap, need: kpi.leyaoNeed }
    ];

    // 6) 晨会重点：S/A 档 且 P1
    var keyRows = rows.filter(function (r) { return (r.tier === 'S' || r.tier === 'A') && r.urgency === 'P1'; });
    keyRows.sort(keyCompare);

    // 7) 跨店品种聚合（跨店或需补 ≥ 500）
    var aggMap = Object.create(null);
    rows.forEach(function (r) {
      var ak = r.name + '|' + r.spec + '|' + r.factory;
      var o = aggMap[ak] || (aggMap[ak] = { name: r.name, spec: r.spec, factory: r.factory, stores: [], need: 0, gap: 0, s7: 0, path: r.path, code: r.code });
      if (o.stores.indexOf(r.store) < 0) o.stores.push(r.store);
      o.need += r.need; o.gap += r.gap20; o.s7 += r.s7;
      aggMap[ak] = o;
    });
    var crossStore = Object.keys(aggMap).map(function (k) {
      var o = aggMap[k];
      return { name: o.name, spec: o.spec, factory: o.factory, stores: o.stores, need: Math.round(o.need), gap: Math.round(o.gap), s7: o.s7, path: o.path, code: o.code };
    }).filter(function (o) { return o.stores.length >= 2 || o.need >= 500; })
      .sort(function (a, b) { return b.need - a.need; })
      .slice(0, 12);

    var meta = {
      asof: input.asof || '',
      computedAt: new Date().toISOString(),
      sourceRows: baseRows.length - 1,
      usedRows: groups.length,
      skippedStores: skippedStores,
      dedupSkipped: dedupSkipped,
      s7Sum: Math.round(s7Sum),
      hasZb: hasZb,
      ignoredZbCols: col.ignoredZbCols || [],
      zbTotal: Math.round(zb.total || 0),
      zbKeptRows: zb.keptRows || 0,
      zbUnmatchedQty: Math.round(zb.unmatchedQty || 0),
      zbError: zb.error || null,
      hasRuizeList: hasRuizeList,
      ruizeCount: hasRuizeList ? ruize.count : 0,
      ruizeError: ruize && ruize.error ? ruize.error : null,
      hasZjFlag: hasZjFlag,
      pathBasis: hasRuizeList ? '睿择品种清单' : (hasZjFlag ? '基础表自营标记列' : '仅门店整店判定'),
      hasLeyao: hasLeyao,
      leyaoError: leyao.error || null,
      leyaoRows: leyao.total || 0,
      leyaoCanSupply: leyao.canSupply || 0,
      leyaoEta: leyao.etaCount || 0,
      leyaoBadEta: leyao.badEta || 0,
      leyaoUnknownSub: leyao.unknownSub || 0,
      leyaoMatched: lyaoMatched,
      leyaoOverdue: lyaoOverdue.length,
      leyaoOverduePast: lyaoPast,
      leyaoOverdueToday: lyaoToday,
      leyaoOverdueNeed: Math.round(lyaoNeed),
      rzLimitDays: RZ_TRANSIT_LIMIT_DAYS,
      rzTrackRows: rzTrack.totalRows,
      rzTrackNos: rzTrack.totalNos,
      rzNoDate: rzTrack.noDateNos,
      rzNoNosRows: rzTrack.noNosRows,
      rzOverdueRows: rzOverdue.length,
      rzOverdueGapRows: rzGapOver,
      rzOverdueNos: rzOverdueNos,
      rzOverdueQty: Math.round(rzOverdueQty),
      rzMaxAge: rzMaxAge
    };

    return { ok: true, rows: rows, keyRows: keyRows, crossStore: crossStore, kpi: kpi, stores: stores, paths: paths, checks: checks, meta: meta, rzOverdue: rzOverdue, lyaoOverdue: lyaoOverdue };
  }

  /* ---------- 持久化：紧凑数组 ---------- */

  var COMPACT_KEYS = ['tier', 'urgency', 'store', 'code', 'leyao', 'name', 'spec', 'factory', 'wh', 's7', 'daily', 'total', 'days', 'v20', 'gap20', 'zb', 'rz', 'status', 'transit', 'daysAfter', 'need', 'path', 'anomaly', 'ly'];

  function keyCompare(a, b) {
    var t = TIER_RANK[a.tier] - TIER_RANK[b.tier];
    if (t !== 0) return t;
    if (b.s7 !== a.s7) return b.s7 - a.s7;
    return a.days - b.days;
  }

  function serialize(result) {
    return {
      v: 1,
      meta: result.meta,
      rows: result.rows.map(toCompact),
      crossStore: result.crossStore || [],
      kpi: result.kpi,
      stores: result.stores || [],
      paths: result.paths || [],
      checks: result.checks || null,
      rzOverdue: result.rzOverdue || [],
      lyaoOverdue: result.lyaoOverdue || []
    };
  }

  function hydrate(saved) {
    if (!saved || !saved.rows || !saved.rows.length) return null;
    var rows = saved.rows.map(function (a, i) { return fromCompact(a, i); });
    var keyRows = rows.filter(function (r) { return (r.tier === 'S' || r.tier === 'A') && r.urgency === 'P1'; });
    keyRows.sort(keyCompare);
    var lyaoOverdue = Array.isArray(saved.lyaoOverdue) ? saved.lyaoOverdue : rows.filter(function (r) { return r.ly && r.ly.ov === 1; });
    return {
      ok: true,
      rows: rows,
      keyRows: keyRows,
      crossStore: saved.crossStore || [],
      kpi: saved.kpi,
      stores: saved.stores || [],
      paths: saved.paths || [],
      checks: saved.checks || { items: [], ok: true, badTotal: 0 },
      meta: saved.meta || {},
      rzOverdue: Array.isArray(saved.rzOverdue) ? saved.rzOverdue : [],
      lyaoOverdue: lyaoOverdue
    };
  }

  function packLy(ly) {
    if (!ly) return null;
    return [ly.sub || '', ly.fb || '', ly.eta || '', ly.prod || '', ly.code || '', ly.locked || '', ly.demand || 0,
      ly.owner || '', ly.reqNo || '', ly.reqTime || '', ly.etaBad ? 1 : 0, ly.remark || '', ly.ov || 0, ly.ovd == null ? null : ly.ovd];
  }

  function unpackLy(a) {
    if (!a || !a.length) return null;
    return {
      sub: a[0] || '', fb: a[1] || '', eta: a[2] || '', prod: a[3] || '', code: a[4] || '', locked: a[5] || '',
      demand: a[6] || 0, owner: a[7] || '', reqNo: a[8] || '', reqTime: a[9] || '', etaBad: !!a[10],
      remark: a[11] || '', ov: a[12] || 0, ovd: a[13] == null ? null : a[13]
    };
  }

  function toCompact(row) {
    return COMPACT_KEYS.map(function (k) {
      if (k === 'anomaly') return row.anomaly ? 1 : 0;
      if (k === 'ly') return packLy(row.ly);
      return row[k];
    });
  }

  function fromCompact(arr, idx) {
    var o = { idx: idx || 0 };
    for (var i = 0; i < COMPACT_KEYS.length; i++) {
      var k = COMPACT_KEYS[i];
      if (i >= arr.length) { o[k] = (k === 'ly') ? null : undefined; continue; }
      if (k === 'anomaly') o[k] = !!arr[i];
      else if (k === 'ly') o[k] = unpackLy(arr[i]);
      else o[k] = arr[i];
    }
    return o;
  }

  /* ---------- 快照对比 ---------- */

  function snapshotItem(row) {
    return [row.store, row.code, row.name, row.tier, row.urgency, row.s7, row.total, row.gap20, row.transit, row.need, row.days, row.path];
  }
  function snapshotItemToObj(a) {
    return { store: a[0], code: a[1], name: a[2], tier: a[3], urgency: a[4], s7: a[5], total: a[6], gap20: a[7], transit: a[8], need: a[9], days: a[10], path: a[11] };
  }

  function diffWithSnapshot(prevItems, curRows) {
    var prevMap = Object.create(null);
    (prevItems || []).forEach(function (a) {
      var o = snapshotItemToObj(a);
      prevMap[o.store + '|' + o.code] = o;
    });
    var curMap = Object.create(null);
    curRows.forEach(function (r) { curMap[r.store + '|' + r.code] = r; });

    var added = [], gone = [], worsened = [], eased = [];
    curRows.forEach(function (r) {
      var k = r.store + '|' + r.code;
      var p = prevMap[k];
      if (!p) { added.push({ row: r, prev: null, needDelta: r.need }); return; }
      var d = r.need - p.need;
      if (d > 0) worsened.push({ row: r, prev: p, needDelta: d });
      else if (d < 0) eased.push({ row: r, prev: p, needDelta: d });
    });
    (prevItems || []).forEach(function (a) {
      var o = snapshotItemToObj(a);
      if (!curMap[o.store + '|' + o.code]) gone.push({ row: null, prev: o, needDelta: -o.need });
    });
    added.sort(function (a, b) { return b.needDelta - a.needDelta; });
    gone.sort(function (a, b) { return a.needDelta - b.needDelta; });
    worsened.sort(function (a, b) { return b.needDelta - a.needDelta; });
    eased.sort(function (a, b) { return a.needDelta - b.needDelta; });
    return { added: added, gone: gone, worsened: worsened, eased: eased };
  }

  /* ---------- 导出二维表（列与 12.25 晨会表一致） ---------- */

  function adviceText(r) {
    if (r.need <= 0) return '在途/到货可覆盖，跟单';
    return (r.transit > 0 ? '再补' : '需补') + r.need;
  }

  var ALL_HEADER = ['销量档', '紧急度', '门店名称', '商品编码', '乐药编码', '商品名称', '规格', '生产厂家',
    '仓库名称_库存', '近7天销量', '日均销量', '总库存', '可用天数', '20天预估销量', '20天缺口',
    '中宝在途(含发供应商/已下发)', '浙江睿择在途', '睿择物流状态', '备注在途数量', '乐药在途(备注)', '未来到货量', '备注在途/到货',
    '在途后可用天数', '在途后仍需补货量', '补货建议', '备注', '供应路径'];

  var KEY_HEADER = ['销量档', '紧急度', '门店名称', '商品名称', '规格', '生产厂家', '近7天销量', '日均销量',
    '总库存', '可用天数', '20天缺口', '中宝在途(含发供应商/已下发)', '浙江睿择在途', '睿择物流状态', '乐药在途(备注)', '备注在途/到货',
    '在途后可用天数', '在途后仍需补货量', '补货建议', '供应路径', '备注'];

  function round1(x) { return Math.round(x * 10) / 10; }

  function toAllAoa(rows) {
    var out = [ALL_HEADER.slice()];
    rows.forEach(function (r) {
      out.push([TIER_LABEL[r.tier], URGENCY_LABEL[r.urgency], r.store, r.code, r.leyao, r.name, r.spec, r.factory, r.wh,
        r.s7, round1(r.daily), r.total, round1(r.days), r.v20, r.gap20,
        r.zb, r.rz, r.status, '', '', '', '',
        round1(r.daysAfter), r.need, adviceText(r), '', r.path]);
    });
    return out;
  }

  function toKeyAoa(keyRows) {
    var out = [KEY_HEADER.slice()];
    keyRows.forEach(function (r) {
      out.push([TIER_LABEL[r.tier], URGENCY_LABEL[r.urgency], r.store, r.name, r.spec, r.factory, r.s7, round1(r.daily),
        r.total, round1(r.days), r.gap20, r.zb, r.rz, r.status, '', '',
        round1(r.daysAfter), r.need, adviceText(r), r.path, '']);
    });
    return out;
  }

  /* ---------- 追进度导出 ---------- */

  var LEYAO_TRACK_HEADER = ['到货状态', '超期天数', '子公司', '门店名称', '商品名称', '规格', '生产厂家', '睿择编码', '商品编码(乐药内码)', '预计到货时间', '新增备货需求', '仍需补', '是否已锁库', '备货反馈', '乐药编码', '总库存', '近7天销量', '日均销量', '可用天数', '20天预估销量', '20天缺口', '在途', '需求编码', '品种负责人'];

  function toLeyaoTrackAoa(rows) {
    var out = [LEYAO_TRACK_HEADER.slice()];
    (rows || []).forEach(function (r) {
      var ly = r.ly || {};
      var ovd = ly.ovd == null ? '' : ly.ovd;
      out.push([
        ovd === '' ? '' : (ovd > 0 ? '已超期 ' + ovd + ' 天' : '今天到期'),
        ovd,
        ly.sub || '', r.store, r.name, r.spec, r.factory, r.code,
        ly.prod || '', ly.eta || '', ly.demand == null ? '' : ly.demand, r.need, ly.locked || '', ly.fb || '',
        ly.code || '', r.total, r.s7, round1(r.daily), round1(r.days), r.v20, r.gap20, r.transit,
        ly.reqNo || '', ly.owner || ''
      ]);
    });
    return out;
  }

  var RZ_TRACK_HEADER = ['最老超期天数', '门店名称', '商品名称', '规格', '生产厂家', '睿择编码', '供应路径', '乐药编码', '浙江睿择在途数量', '超期单号数', '在途单号数', '最老单号', '最老单号状态', '最老业务日期', '超期单号明细', '是否当前缺口行', '当前仍需补', '可用天数'];

  function toRzTrackAoa(rows) {
    var out = [RZ_TRACK_HEADER.slice()];
    (rows || []).forEach(function (r) {
      var oldest = r.oldest || {};
      var detail = (r.nos || []).map(function (n) {
        return n.no + ' [' + (n.st || '未知状态') + '] ' + (n.date || '无业务日期') + (n.age != null ? ' · 在途 ' + n.age + ' 天' : '') + (n.over ? ' · 超期' : '');
      }).join('；');
      out.push([
        r.maxAge, r.store, r.name, r.spec, r.factory, r.code, r.path || '', r.leyao || '', r.rzQty,
        r.overNos, r.totalNos, oldest.no || '', oldest.st || '', oldest.date || '', detail,
        r.isGap ? '是' : '否', r.isGap ? r.need : '', r.days == null ? '' : round1(r.days)
      ]);
    });
    return out;
  }

  function toCsv(aoa) {
    return aoa.map(function (row) {
      return row.map(function (c) {
        var s = c == null ? '' : String(c);
        if (/[",\n\r]/.test(s)) return '"' + s.replace(/"/g, '""') + '"';
        return s;
      }).join(',');
    }).join('\r\n');
  }

  return {
    TIER_LABEL: TIER_LABEL,
    URGENCY_LABEL: URGENCY_LABEL,
    TIER_RANK: TIER_RANK,
    PATH_SELF: PATH_SELF,
    PATH_LEYao: PATH_LEYao,
    RZ_TRANSIT_LIMIT_DAYS: RZ_TRANSIT_LIMIT_DAYS,
    LEYAO_SUB_STORE: LEYAO_SUB_STORE,
    normHeader: normHeader,
    normalizeStore: normalizeStore,
    parseDateYmd: parseDateYmd,
    dayDiff: dayDiff,
    leyaoSubStore: leyaoSubStore,
    detectKind: detectKind,
    matchBaseColumns: matchBaseColumns,
    parseZbRows: parseZbRows,
    parseRuizeRows: parseRuizeRows,
    parseLeyaoRows: parseLeyaoRows,
    compute: compute,
    toCompact: toCompact,
    fromCompact: fromCompact,
    serialize: serialize,
    hydrate: hydrate,
    snapshotItem: snapshotItem,
    snapshotItemToObj: snapshotItemToObj,
    diffWithSnapshot: diffWithSnapshot,
    adviceText: adviceText,
    toAllAoa: toAllAoa,
    toKeyAoa: toKeyAoa,
    toLeyaoTrackAoa: toLeyaoTrackAoa,
    toRzTrackAoa: toRzTrackAoa,
    toCsv: toCsv,
    round1: round1
  };
});

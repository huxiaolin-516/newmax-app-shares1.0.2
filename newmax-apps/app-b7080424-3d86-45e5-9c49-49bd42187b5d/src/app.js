/* 补货作战台 · 界面与交互 */
(function () {
  'use strict';

  var calc = window.BattleCalc;
  var demo = window.BattleDemo;
  var sdk = window.newmaxApp || null;
  var XLSX = window.XLSX;

  var SNAP_LIMIT = 8;
  var SUMMARY_SYSTEM = '你是医药零售供应链的补货分析助手。只能依据用户给出的数字写摘要，不编造任何数据；输出简体中文 Markdown，不使用代码块围栏。';

  var state = {
    view: 'overview',
    boot: null,
    result: null,
    raw: null,
    files: { base: '', zb: '', ruize: '', leyao: '' },
    source: 'import',
    asof: todayISO(),
    notice: null,
    busy: false,
    busyText: '',
    persistError: null,
    lastExport: null,
    filters: { store: '', tier: '', urgency: '', path: '', q: '', noTransit: false },
    trackFilters: { rzStore: '', rzAge: '', rzGapOnly: false, rzQ: '', lySub: '', lyStatus: '', lyQ: '' },
    trackDrawer: null,
    trackFocus: '',
    sort: 'default',
    selectedKey: null,
    lastFocusKey: null,
    snapshots: [],
    compareId: null,
    compareSnap: null,
    compareError: null,
    pendingDelete: null,
    ai: { open: false, status: 'idle', text: '', error: '', model: '', providerId: '', partialNote: '', truncated: false }
  };

  /* ---------------- 工具 ---------------- */

  function $(sel, root) { return (root || document).querySelector(sel); }

  function esc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  function fmt(n) {
    var x = Number(n);
    if (!isFinite(x)) return '—';
    return x.toLocaleString('zh-CN');
  }

  function fmtDays(x) {
    if (!isFinite(x)) return '—';
    return calc.round1(x).toFixed(1);
  }

  function pad2(n) { return String(n).padStart(2, '0'); }

  function todayISO() {
    var d = new Date();
    return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate());
  }

  function dateLabel(asof) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(String(asof || ''))) return String(asof || '');
    return asof.slice(5, 7) + '.' + asof.slice(8, 10);
  }

  function localTime(iso) {
    try {
      var d = new Date(iso);
      if (isNaN(d.getTime())) return '';
      return pad2(d.getMonth() + 1) + '.' + pad2(d.getDate()) + ' ' + pad2(d.getHours()) + ':' + pad2(d.getMinutes());
    } catch (e) { return ''; }
  }

  function msg(e) {
    if (!e) return '未知错误';
    return String(e.message || e).slice(0, 300);
  }

  function toast(text, kind) {
    var root = document.getElementById('toast-root');
    if (!root) return;
    var el = document.createElement('div');
    el.className = 'toast' + (kind === 'warn' ? ' warn' : '');
    el.textContent = text;
    root.appendChild(el);
    setTimeout(function () { if (el.parentNode) el.parentNode.removeChild(el); }, 4800);
  }

  function sourceName() {
    var parts = [];
    if (state.files.base) parts.push(state.files.base);
    if (state.files.zb) parts.push(state.files.zb);
    if (state.files.leyao) parts.push(state.files.leyao);
    if (state.files.ruize) parts.push(state.files.ruize);
    return parts.join(' + ') || (state.source === 'demo' ? '示例数据（虚构）' : '导入数据');
  }

  function badge(cls, text, title) {
    return '<span class="badge ' + cls + '"' + (title ? ' title="' + esc(title) + '"' : '') + '>' + esc(text) + '</span>';
  }
  function tierBadge(t) { return badge('b-' + t.toLowerCase(), t, calc.TIER_LABEL[t]); }
  function urgencyBadge(u) { return badge('b-' + u.toLowerCase(), u, calc.URGENCY_LABEL[u]); }
  function pathBadge(p) {
    return p === calc.PATH_SELF ? badge('b-self', '浙江睿择自营') : badge('b-leyao', '乐药仓配');
  }

  /* ---------------- 状态变化 ---------------- */

  function resetFilters() {
    state.filters = { store: '', tier: '', urgency: '', path: '', q: '', noTransit: false };
    state.sort = 'default';
  }

  function hasActiveFilter() {
    var f = state.filters;
    return !!(f.store || f.tier || f.urgency || f.path || f.q.trim() || f.noTransit);
  }

  function applyResult(res, info) {
    res.meta = Object.assign({}, res.meta, { asof: state.asof, source: info.source, files: info.files || {} });
    state.result = res;
    state.source = info.source;
    state.files = info.files || { base: '', zb: '', ruize: '', leyao: '' };
    resetFilters();
    state.trackFilters = { rzStore: '', rzAge: '', rzGapOnly: false, rzQ: '', lySub: '', lyStatus: '', lyQ: '' };
    state.trackDrawer = null;
    state.trackFocus = '';
    state.selectedKey = null;
    state.compareId = null;
    state.compareSnap = null;
    state.compareError = null;
    state.pendingDelete = null;
    state.notice = null;
    state.view = 'overview';
    state.ai = { open: false, status: 'idle', text: '', error: '', model: '', providerId: '', partialNote: '', truncated: false };
    persistCurrent();
  }

  async function persistCurrent() {
    if (!sdk || !sdk.data || !state.result) return;
    try {
      var payload = calc.serialize(state.result);
      await sdk.data.set('current', payload);
      state.persistError = null;
    } catch (e) {
      state.persistError = '当前结果未能保存到本地：' + msg(e);
    }
  }

  /* ---------------- 导入 ---------------- */

  function readFileBuffer(file) {
    return new Promise(function (resolve, reject) {
      var fr = new FileReader();
      fr.onload = function () { resolve(fr.result); };
      fr.onerror = function () { reject(new Error('文件读取失败')); };
      fr.readAsArrayBuffer(file);
    });
  }

  function decodeText(buf) {
    var bytes = new Uint8Array(buf);
    var s = '';
    try { s = new TextDecoder('utf-8').decode(bytes); } catch (e) { s = ''; }
    if (!s || s.indexOf('�') >= 0) {
      try { s = new TextDecoder('gbk').decode(bytes); } catch (e2) { /* keep utf-8 fallback */ }
    }
    return s;
  }

  async function handleFiles(fileList) {
    var files = Array.prototype.slice.call(fileList || []);
    if (!files.length || state.busy) return;
    if (!XLSX) { state.notice = { kind: 'error', text: 'xlsx 解析组件未加载，无法读取文件。' }; render(); return; }

    state.busy = true;
    state.busyText = '正在读取 ' + files.length + ' 个文件…';
    state.notice = null;
    render();

    try {
      var picks = {};
      var errors = [];
      for (var i = 0; i < files.length; i++) {
        var f = files[i];
        try {
          var buf = await readFileBuffer(f);
          var wb;
          if (/\.(csv|tsv|txt)$/i.test(String(f.name || ''))) {
            // CSV 先按 UTF-8 解码（失败或乱码时回退 GBK），再交给 SheetJS 解析，避免中文表头乱码
            wb = XLSX.read(decodeText(buf), { type: 'string' });
          } else {
            wb = XLSX.read(new Uint8Array(buf), { type: 'array' });
          }
          var sn = wb.SheetNames[0];
          if (!sn) { errors.push(f.name + '：工作表为空'); continue; }
          var rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: '', raw: true });
          if (!rows.length) { errors.push(f.name + '：工作表为空'); continue; }
          var kind = calc.detectKind(rows[0]);
          if (!kind) { errors.push(f.name + '：无法识别文件类型（表头中没有门店名称、安全库存、物流状态或睿择编码等字段）'); continue; }
          picks[kind] = { name: f.name, rows: rows };
        } catch (e) {
          errors.push(f.name + '：读取失败（' + msg(e) + '）');
        }
      }

      if (!picks.base) {
        state.notice = {
          kind: 'error',
          text: (errors.length ? errors.join('；') + '。' : '') + '没有识别到「日销售备货表」。请选择含 门店名称、安全库存(近7天销量)、库存（仓库/门店剩余可用库存）或 总库存 的导出表。'
        };
        return;
      }

      var res = calc.compute({
        baseRows: picks.base.rows,
        zbRows: picks.zb ? picks.zb.rows : null,
        ruizeRows: picks.ruize ? picks.ruize.rows : null,
        leyaoRows: picks.leyao ? picks.leyao.rows : null,
        asof: state.asof
      });
      if (!res.ok) { state.notice = { kind: 'error', text: res.error }; return; }

      var info = {
        source: 'import',
        files: {
          base: picks.base.name,
          zb: picks.zb ? picks.zb.name : '',
          ruize: picks.ruize ? picks.ruize.name : '',
          leyao: picks.leyao ? picks.leyao.name : ''
        }
      };
      state.raw = {
        baseRows: picks.base.rows,
        zbRows: picks.zb ? picks.zb.rows : null,
        ruizeRows: picks.ruize ? picks.ruize.rows : null,
        leyaoRows: picks.leyao ? picks.leyao.rows : null
      };
      applyResult(res, info);

      if (errors.length) {
        state.notice = { kind: 'info', text: errors.join('；') + '。已用其余文件完成计算。' };
      } else if (res.meta.zbError) {
        state.notice = { kind: 'info', text: '中宝出库记录文件未能解析：' + res.meta.zbError + '。中宝在途按 0 计，不会使用备货表内的中宝在途列；浙江睿择在途仍按基础表计算。' };
      } else if (res.meta.ruizeError) {
        state.notice = { kind: 'info', text: '浙江睿择品种清单未能解析：' + res.meta.ruizeError + '。供应路径已回退到基础表自营标记列。' };
      } else if (res.meta.leyaoError) {
        state.notice = { kind: 'info', text: '乐药备货需求清单未能解析：' + res.meta.leyaoError + '。乐药追货清单不可用；缺口与睿择在途不受影响。' };
      }
    } catch (e) {
      state.notice = { kind: 'error', text: '导入失败：' + msg(e) };
    } finally {
      state.busy = false;
      state.busyText = '';
      render();
    }
  }

  function loadExample() {
    if (state.busy) return;
    var d = demo.build();
    var res = calc.compute({ baseRows: d.baseRows, zbRows: d.zbRows, ruizeRows: d.ruizeRows, leyaoRows: d.lyaoRows, asof: state.asof });
    if (!res.ok) { state.notice = { kind: 'error', text: res.error }; render(); return; }
    state.raw = { baseRows: d.baseRows, zbRows: d.zbRows, ruizeRows: d.ruizeRows, leyaoRows: d.lyaoRows };
    applyResult(res, {
      source: 'demo',
      files: { base: '示例数据（虚构）', zb: '示例中宝在途（虚构）', ruize: '示例睿择清单（虚构）', leyao: '示例乐药备货需求清单（虚构）' }
    });
    render();
    toast('已载入虚构示例数据，可体验完整流程');
  }

  /* ---------------- 快照 ---------------- */

  async function saveSnapshot() {
    if (!state.result || state.busy) return;
    if (!sdk || !sdk.data) { toast('当前环境无法保存快照', 'warn'); return; }
    state.busy = true;
    state.busyText = '正在保存快照…';
    render();
    try {
      var asof = state.asof || todayISO();
      var id = 'snap-' + asof;
      var k = state.result.kpi;
      var snap = {
        id: id,
        asof: asof,
        savedAt: new Date().toISOString(),
        sourceName: sourceName(),
        kpi: {
          gapRows: k.gapRows, gapSum: k.gapSum, needSum: k.needSum, keyRows: k.keyRows, keyNeed: k.keyNeed,
          p1Count: k.p1Count, noTransit: k.noTransit, zeroStock: k.zeroStock, selfNeed: k.selfNeed, leyaoNeed: k.leyaoNeed
        },
        items: state.result.rows.map(calc.snapshotItem)
      };
      await sdk.data.set(id, snap);
      var idx = state.snapshots.filter(function (s) { return s.id !== id; });
      idx.unshift({ id: id, asof: asof, savedAt: snap.savedAt, sourceName: snap.sourceName, kpi: snap.kpi });
      while (idx.length > SNAP_LIMIT) {
        var old = idx.pop();
        try { await sdk.data.delete(old.id); } catch (e) { /* ignore */ }
      }
      await sdk.data.set('snapshots:index', idx);
      state.snapshots = idx;
      state.busy = false;
      render();
      toast('已保存 ' + asof + ' 快照：' + fmt(k.gapRows) + ' 行缺口 · 仍需补 ' + fmt(k.needSum));
    } catch (e) {
      state.busy = false;
      state.notice = { kind: 'error', text: '快照保存失败：' + msg(e) + '。当前结果仍在页面中，可稍后重试。' };
      render();
    }
  }

  async function startCompare(id) {
    if (!state.result || !sdk || !sdk.data) return;
    state.compareId = id;
    state.compareError = null;
    state.pendingDelete = null;
    try {
      var snap = await sdk.data.get(id);
      if (!snap || !Array.isArray(snap.items)) {
        state.compareSnap = null;
        state.compareError = '读取快照失败：未找到 ' + id + ' 的数据。';
      } else {
        state.compareSnap = snap;
      }
    } catch (e) {
      state.compareSnap = null;
      state.compareError = '读取快照失败：' + msg(e);
    }
    state.view = 'history';
    render();
  }

  async function deleteSnapshot(id) {
    if (!sdk || !sdk.data) return;
    try {
      await sdk.data.delete(id);
      var idx = state.snapshots.filter(function (s) { return s.id !== id; });
      await sdk.data.set('snapshots:index', idx);
      state.snapshots = idx;
      if (state.compareId === id) { state.compareId = null; state.compareSnap = null; }
      state.pendingDelete = null;
      render();
      toast('已删除快照 ' + id.replace('snap-', ''));
    } catch (e) {
      state.notice = { kind: 'error', text: '删除快照失败：' + msg(e) };
      render();
    }
  }

  /* ---------------- 导出 ---------------- */

  function triggerDownload(blob, fileName) {
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = fileName;
    a.style.display = 'none';
    document.body.appendChild(a);
    a.click();
    setTimeout(function () { if (a.parentNode) a.parentNode.removeChild(a); URL.revokeObjectURL(url); }, 5000);
  }

  async function writeExport(aoa, baseName, sheetName, colWidths) {
    var fileName = baseName + '.xlsx';
    var rowCount = aoa.length - 1;
    try {
      if (!XLSX) throw new Error('xlsx 组件未加载');
      var ws = XLSX.utils.aoa_to_sheet(aoa);
      if (colWidths && colWidths.length) ws['!cols'] = colWidths.map(function (w) { return { wch: w }; });
      ws['!autofilter'] = { ref: XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: aoa.length - 1, c: aoa[0].length - 1 } }) };
      var wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, sheetName);
      var out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
      var blob = new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });

      // 1) 真实点击且宿主支持时：用系统「另存为」保存 .xlsx
      var via = 'download';
      var pickedName = '';
      var hasActivation = !!(navigator.userActivation && navigator.userActivation.isActive);
      if (typeof window.showSaveFilePicker === 'function' && hasActivation) {
        try {
          var handle = await window.showSaveFilePicker({
            suggestedName: fileName,
            types: [{ description: 'Excel 工作簿（.xlsx）', accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'] } }]
          });
          var writable = await handle.createWritable();
          await writable.write(blob);
          await writable.close();
          via = 'picker';
          pickedName = handle.name || fileName;
        } catch (e1) {
          if (e1 && e1.name === 'AbortError') { toast('已取消导出'); return; }
          via = 'download';
        }
      }
      if (via === 'download') triggerDownload(blob, fileName);

      // 2) 同时把 CSV 与 Excel 2003 XML（.xls）写入应用数据目录 exports/，返回绝对路径作为稳定副本
      var csvPath = '', xlsPath = '';
      if (sdk && sdk.files && typeof sdk.files.writeText === 'function') {
        try {
          var r = await sdk.files.writeText('exports/' + baseName + '.csv', '﻿' + calc.toCsv(aoa));
          csvPath = (r && r.path) || ('exports/' + baseName + '.csv');
        } catch (e2) { csvPath = ''; }
        try {
          var xml = XLSX.write(wb, { bookType: 'xlml', type: 'string' });
          var r2 = await sdk.files.writeText('exports/' + baseName + '.xls', xml);
          xlsPath = (r2 && r2.path) || ('exports/' + baseName + '.xls');
        } catch (e3) { xlsPath = ''; }
      }

      state.lastExport = { name: via === 'picker' ? pickedName : fileName, baseName: baseName, rows: rowCount, xlsPath: xlsPath, csvPath: csvPath, via: via, at: Date.now() };
      render();

      var copyPath = xlsPath || csvPath;
      var note;
      if (via === 'picker') {
        note = '已保存 ' + pickedName + '（' + fmt(rowCount) + ' 行）' + (copyPath ? '；表格副本：' + copyPath : '');
      } else {
        note = '已生成 ' + fileName + '（' + fmt(rowCount) + ' 行）' + (copyPath ? '；表格副本：' + copyPath : '（表格副本写入失败）');
      }
      toast(note);
    } catch (e) {
      state.notice = { kind: 'error', text: '导出失败：' + msg(e) };
      render();
    }
  }

  function exportXlsx(kind) {
    if (!state.result || state.busy) return;
    var isKey = kind === 'key';
    var aoa = isKey ? calc.toKeyAoa(state.result.keyRows) : calc.toAllAoa(state.result.rows);
    var sheetName = isKey ? '晨会补货重点' : '补货优先级';
    var baseName = dateLabel(state.asof) + (isKey ? '晨会补货重点' : '晨会补货优先级表');
    var colWidths = isKey
      ? [8, 10, 14, 30, 18, 26, 9, 8, 9, 9, 10, 10, 11, 26, 12, 12, 12, 12, 22, 14, 14]
      : [8, 12, 14, 12, 12, 30, 18, 26, 16, 9, 8, 9, 9, 10, 10, 11, 10, 24, 10, 12, 10, 12, 11, 12, 22, 14, 14];
    return writeExport(aoa, baseName, sheetName, colWidths);
  }

  function exportTrack(kind) {
    if (!state.result || state.busy) return;
    var isLeyao = kind === 'leyao';
    var list = isLeyao ? (state.result.lyaoOverdue || []) : (state.result.rzOverdue || []);
    if (!list.length) {
      toast(isLeyao ? '没有乐药到期未到的记录可导出' : '没有睿择在途超期的记录可导出', 'warn');
      return;
    }
    var aoa = isLeyao ? calc.toLeyaoTrackAoa(list) : calc.toRzTrackAoa(list);
    var baseName = dateLabel(state.asof) + (isLeyao ? '乐药到期未到追货清单' : '睿择在途超5天预警');
    var sheetName = isLeyao ? '乐药到期未到' : '睿择在途超期';
    var colWidths = isLeyao
      ? [12, 8, 12, 14, 28, 16, 24, 12, 16, 12, 10, 8, 12, 14, 12, 9, 9, 8, 8, 10, 10, 8, 14, 10]
      : [10, 14, 28, 16, 24, 12, 12, 12, 10, 8, 8, 18, 10, 12, 60, 10, 10, 8];
    return writeExport(aoa, baseName, sheetName, colWidths);
  }

  function exportLineHtml() {
    var le = state.lastExport;
    if (!le) return '';
    var when = localTime(new Date(le.at).toISOString());
    var path = le.xlsPath || le.csvPath || '';
    var kind = le.xlsPath ? '表格副本 .xls' : (le.csvPath ? 'CSV 副本' : '');
    return '<p class="export-line">上次导出 <b>' + esc(le.name) + '</b>（' + fmt(le.rows) + ' 行，' + esc(when) + '）' +
      (path ? ' · ' + kind + ' <code>' + esc(path) + '</code> <button type="button" class="btn link" data-action="copy-export-path" data-fid="btn-copy-export">复制路径</button>' : '') +
      '</p>';
  }

  /* ---------------- AI 摘要 ---------------- */

  function buildSummaryPrompt(res, asof) {
    var k = res.kpi, meta = res.meta || {};
    var L = [];
    L.push('请根据以下“今日补货作战台”数据，写一份中文《晨会备货摘要》草稿。');
    L.push('');
    L.push('【数据基准】日期 ' + asof + '；源表 ' + fmt(meta.sourceRows || 0) + ' 行，缺口行 ' + fmt(k.gapRows) + ' 行（有销量 ' + fmt(k.s7Rows) + ' 行）。');
    L.push('【总体】20 天缺口合计 ' + k.gapSum + '；在途合计 ' + k.transitSum + '（中宝出库记录 ' + k.zbSum + ' / 浙江睿择 ' + k.rzSum + '，缺口行取大；中宝在途只取中宝出库记录文件，不使用日销售备货表内的中宝在途列）；在途后仍需补 ' + k.needSum + '。');
    L.push('【结构】销量档 S ' + k.tierCounts.S + ' / A ' + k.tierCounts.A + ' / B ' + k.tierCounts.B + ' / C ' + k.tierCounts.C + '；紧急度 P1 ' + k.p1Count + ' / P2 ' + k.p2Count + ' / P3 ' + k.p3Count + '；零库存 ' + k.zeroStock + ' 行；可用 <1 天 ' + k.lt1Day + ' 行；无任何在途 ' + k.noTransit + ' 行。');
    L.push('【补货建议】需补 ' + k.needRows + ' 行 / 再补 ' + k.againRows + ' 行 / 在途可覆盖跟单 ' + k.coverRows + ' 行。');
    L.push('【供应路径】浙江睿择自营 ' + k.selfRows + ' 行，缺口 ' + k.selfGap + '，需补 ' + k.selfNeed + '；乐药仓配 ' + k.leyaoRows + ' 行，缺口 ' + k.leyaoGap + '，需补 ' + k.leyaoNeed + '。');
    L.push('【物流异常】' + k.anomalyRows + ' 行，需补合计 ' + k.anomalyNeed + '（在途可能不可靠，需人工确认）。');
    if (meta.rzTrackRows) {
      L.push('【浙江睿择在途超 ' + (meta.rzLimitDays || 5) + ' 天】' + (meta.rzOverdueRows || 0) + ' 行（其中当前缺口行 ' + (meta.rzOverdueGapRows || 0) + ' 行），超期单号 ' + (meta.rzOverdueNos || 0) + ' 个，最老在途 ' + (meta.rzMaxAge || 0) + ' 天，超期行在途数量 ' + (meta.rzOverdueQty || 0) + ' 件（业务日期来自中宝出库记录按快递单号匹配）。');
    }
    if (meta.hasLeyao) {
      L.push('【乐药到期未到】' + (meta.leyaoOverdue || 0) + ' 行（已超期 ' + (meta.leyaoOverduePast || 0) + ' / 今天到期 ' + (meta.leyaoOverdueToday || 0) + '），需补合计 ' + (meta.leyaoOverdueNeed || 0) + ' 件（备货反馈=可备货且预计到货时间≤基准日，仍在乐药仓配缺口行；商品编码为乐药内码）。');
    }
    L.push('【门店分布（按需补降序）】');
    res.stores.forEach(function (s) {
      L.push('- ' + s.store + '：' + s.rows + ' 行，需补 ' + s.need + '，无在途 ' + s.noTransit + ' 行，S 档 ' + s.s + ' 行');
    });
    L.push('【晨会重点（S/A 档且 P1，共 ' + k.keyRows + ' 行，S ' + k.keyS + ' / A ' + k.keyA + '，缺口合计 ' + k.keyGap + '，需补合计 ' + k.keyNeed + '，无在途 ' + k.keyNoTransit + ' 行）】按需补降序列出前 20 行：');
    var key = res.keyRows.slice().sort(function (a, b) { return b.need - a.need || b.gap20 - a.gap20; }).slice(0, 20);
    key.forEach(function (r, i) {
      L.push((i + 1) + '. [' + r.tier + '·' + r.urgency + '] ' + r.store + ' | ' + r.name + (r.spec ? '(' + r.spec + ')' : '') +
        ' | 近7天 ' + r.s7 + ' | 总库存 ' + r.total + ' | 可用 ' + calc.round1(r.days) + ' 天 | 20天缺口 ' + r.gap20 +
        ' | 中宝出库 ' + r.zb + ' / 睿择在途 ' + r.rz + ' | 需补 ' + r.need + ' | ' + r.path + (r.anomaly ? ' | 物流异常' : ''));
    });
    if (res.crossStore && res.crossStore.length) {
      L.push('【跨店品种聚合（跨店或需补≥500）】');
      res.crossStore.slice(0, 8).forEach(function (o) {
        L.push('- ' + o.name + (o.spec ? '(' + o.spec + ')' : '') + '：' + o.stores.length + ' 店（' + o.stores.join('/') + '），需补 ' + o.need + '，' + o.path);
      });
    }
    L.push('');
    L.push('要求：');
    L.push('1. 只使用上面给出的数字与品种，不要编造不存在的数据；引用数字保留原值。');
    L.push('2. 结构：一、总体；二、晨会重点（先点出需补最大的品种与门店）；三、门店与路径；四、今日行动建议（3–5 条）。');
    L.push('3. 用简体中文 Markdown，小标题 + 列表，简洁紧凑，控制在 600 字以内。');
    return L.join('\n');
  }

  function openAiModal() {
    if (!state.result) return;
    state.ai.open = true;
    if (state.ai.status === 'idle' || state.ai.status === 'error') generateSummary();
    else renderModal();
  }

  function closeAiModal() {
    state.ai.open = false;
    renderModal();
    var b = document.querySelector('[data-fid="btn-ai"]');
    if (b && b.focus) b.focus();
  }

  async function generateSummary() {
    if (state.ai.status === 'loading') return;
    state.ai = { open: true, status: 'loading', text: '', error: '', model: '', providerId: '', partialNote: '', truncated: false };
    renderModal();
    render();
    try {
      if (!sdk || !sdk.ai || typeof sdk.ai.listModels !== 'function' || typeof sdk.ai.chat !== 'function') {
        throw new Error('当前宿主未提供 AI 对话能力，无法生成摘要。');
      }
      var cat = await sdk.ai.listModels();
      if (!cat || !cat.capabilities || cat.capabilities.outputBudget !== 'auto-v1' || cat.capabilities.completionMetadata !== true) {
        throw new Error('当前宿主版本未通过输出预算握手（outputBudget / completionMetadata），请更新或重启 NewMax 后再试。');
      }
      var payload = buildSummaryPrompt(state.result, state.asof);
      var res = await sdk.ai.chat({ system: SUMMARY_SYSTEM, prompt: payload, maxTokens: 'auto', timeoutMs: 180000 });
      if (res && res.ok && res.text) {
        state.ai.status = 'done';
        state.ai.text = res.text;
        state.ai.model = res.model || '';
        state.ai.providerId = res.providerId || '';
        state.ai.truncated = res.truncated === true;
      } else {
        state.ai.status = 'error';
        state.ai.text = (res && res.text) || '';
        state.ai.error = (res && res.error) || '模型未返回可用内容。';
        state.ai.partialNote = (res && res.text) ? '以下是模型返回的部分内容，可能不完整。' : '';
      }
    } catch (e) {
      state.ai.status = 'error';
      state.ai.error = msg(e);
      state.ai.text = '';
    }
    renderModal();
    render();
  }

  async function copyText(text, okMsg) {
    try {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        await navigator.clipboard.writeText(text);
        toast(okMsg || '已复制');
        return;
      }
    } catch (e) { /* fallthrough */ }
    try {
      var ta = document.createElement('textarea');
      ta.value = text;
      ta.style.position = 'fixed';
      ta.style.left = '-9999px';
      document.body.appendChild(ta);
      ta.select();
      var ok = document.execCommand('copy');
      ta.remove();
      toast(ok ? (okMsg || '已复制') : '复制失败，请手动选择文本复制', ok ? undefined : 'warn');
    } catch (e2) { toast('复制失败，请手动选择文本复制', 'warn'); }
  }

  async function copyAiText() {
    var ta = document.getElementById('ai-textarea');
    if (!ta) return;
    await copyText(ta.value, '已复制摘要全文');
  }

  /* ---------------- 渲染 ---------------- */

  function render() {
    var active = document.activeElement;
    var fid = active && active.getAttribute ? active.getAttribute('data-fid') : null;
    var app = document.getElementById('app');
    if (!app) return;

    if (state.result) app.innerHTML = renderDataHtml();
    else app.innerHTML = renderEmptyHtml();

    // 顶栏
    var asofInput = document.getElementById('asof-input');
    if (asofInput) asofInput.value = state.asof;
    var sub = document.getElementById('topbar-sub');
    if (sub) {
      if (state.result) {
        sub.textContent = '数据基准 ' + state.asof + ' · ' + fmt(state.result.kpi.gapRows) + ' 行缺口 · 仍需补 ' + fmt(state.result.kpi.needSum);
      } else {
        sub.textContent = '每日缺口 · 晨会重点';
      }
    }
    var imp = document.getElementById('btn-import');
    if (imp) { imp.disabled = state.busy; imp.textContent = state.busy ? '处理中…' : '导入数据'; }

    renderDrawer();

    if (fid) {
      var el = document.querySelector('[data-fid="' + fid.replace(/"/g, '\\"') + '"]');
      if (el && typeof el.focus === 'function') el.focus();
    }

    if (state.trackFocus) {
      var anchor = document.getElementById('track-' + state.trackFocus);
      state.trackFocus = '';
      if (anchor && anchor.scrollIntoView) {
        try { anchor.scrollIntoView({ block: 'start' }); } catch (e) { anchor.scrollIntoView(); }
      }
    }
  }

  function noticeHtml() {
    var out = '';
    if (state.busy) {
      out += '<div class="notice notice-info" role="status"><span class="spinner" style="width:14px;height:14px;border-width:2px"></span><span class="notice-text">' + esc(state.busyText || '处理中…') + '</span></div>';
    }
    if (state.notice) {
      var cls = state.notice.kind === 'error' ? 'notice-error' : 'notice-info';
      out += '<div class="notice ' + cls + '" role="' + (state.notice.kind === 'error' ? 'alert' : 'status') + '"><span class="notice-text">' + esc(state.notice.text) + '</span>' +
        '<button type="button" class="notice-close" data-action="notice-close" aria-label="关闭提示">×</button></div>';
    }
    return out;
  }

  function renderEmptyHtml() {
    return '<div class="page">' + noticeHtml() +
      '<div class="empty-wrap">' +
        '<section class="panel">' +
          '<div class="panel-head"><h2>导入今天的备货数据</h2></div>' +
          '<div class="panel-body">' +
            '<p class="empty-lead">一次选择多个文件即可，应用会按表头自动识别类型，并<strong>在本机</strong>完成解析与计算；也可以直接拖进窗口。</p>' +
            '<div class="dropzone" id="dropzone">' +
              '<div class="dz-title">把文件拖到这里</div>' +
              '<div class="dz-sub">或点击下方按钮选择文件（.xlsx / .xls / .csv）</div>' +
              '<button type="button" class="btn primary" data-action="pick-files" data-fid="pick-empty"' + (state.busy ? ' disabled' : '') + '>选择文件</button>' +
              '<div class="dz-hint">数据只在本机处理，不会上传；只有点击「生成晨会摘要」才会把汇总指标发给当前配置的模型。</div>' +
            '</div>' +
            '<div class="slot-list">' +
              '<div class="slot-row"><span class="slot-dot"></span><span><span class="slot-name">日销售备货表</span><span class="slot-req">必需</span><span class="slot-desc">含 门店名称、睿择编码、安全库存(近7天销量)、库存（仓库/门店剩余可用库存）或 总库存，例如「12.25日销售备货表.xlsx」</span></span></div>' +
              '<div class="slot-row"><span class="slot-dot optional"></span><span><span class="slot-name">中宝出库记录</span><span class="slot-req">可选</span><span class="slot-desc">中宝在途导出的出库记录（如「12.25中宝在途.xlsx」）：单位名称、三方商品编码、出库数量、物流状态；只计 运输中 / 配送中 / 已下发。<b>中宝在途只取此文件，不读取日销售备货表内的中宝在途列。</b>同时用「快递单号 + 业务日期」计算睿择在途天数。</span></span></div>' +
              '<div class="slot-row"><span class="slot-dot optional"></span><span><span class="slot-name">乐药备货需求清单</span><span class="slot-req">可选</span><span class="slot-desc">乐药「备货需求清单」（如「12.25乐药备货需求清单_20261225_10304行.xlsx」）：需求编码、子公司、睿择编码、商品编码、备货反馈、预计到货时间；用于匹配乐药到期未到并导出追货清单（商品编码 = 乐药内码）。</span></span></div>' +
              '<div class="slot-row"><span class="slot-dot optional"></span><span><span class="slot-name">浙江睿择品种清单</span><span class="slot-req">可选</span><span class="slot-desc">第一列「睿择编码」非空即视为浙江睿择自营；未导入时回退到基础表的自营标记列</span></span></div>' +
            '</div>' +
          '</div>' +
        '</section>' +
        '<aside class="panel">' +
          '<div class="panel-head"><h2>20 天口径</h2></div>' +
          '<div class="panel-body">' +
            '<ul class="formula-list">' +
              '<li>日均销量 = 近 7 天销量 ÷ 7</li>' +
              '<li>20 天预估 = 日均销量 × 20</li>' +
              '<li>20 天缺口 = 总库存 − 20 天预估</li>' +
              '<li>在途 = max(中宝出库记录, 浙江睿择在途)</li>' +
              '<li>中宝在途只统计「中宝出库记录」文件，不看备货表内的中宝在途列</li>' +
              '<li>在途后仍需补 = max(0, 20 天预估 − 总库存 − 在途)</li>' +
              '<li>缺口行 = 可用天数 &lt; 20（总库存 ÷ 日均）</li>' +
              '<li>追进度 · 睿择在途超期 = 基准日 − 中宝出库记录业务日期 &gt; 5 天（按快递单号匹配在途物流单号）</li>' +
              '<li>追进度 · 乐药到期未到 = 备货反馈「可备货」且 预计到货时间 ≤ 基准日，且当前仍在乐药仓配缺口行</li>' +
            '</ul>' +
            '<div class="empty-actions">' +
              '<button type="button" class="btn link" data-action="load-example" data-fid="btn-example"' + (state.busy ? ' disabled' : '') + '>载入示例数据（虚构）</button>' +
            '</div>' +
            '<p class="note-line">晨会重点 = 销量档 S / A 且 紧急度 P1（可用天数 &lt; 7）。S∩P1 标红，A∩P1 标黄。</p>' +
          '</div>' +
        '</aside>' +
      '</div>' +
    '</div>';
  }

  function kpiCell(label, value, sub, cls) {
    return '<div class="kpi"><span class="kpi-label">' + esc(label) + '</span>' +
      '<span class="kpi-value ' + (cls || '') + '">' + value + '</span>' +
      '<span class="kpi-sub">' + esc(sub) + '</span></div>';
  }

  function sourceLineHtml() {
    var meta = (state.result && state.result.meta) || {};
    var parts = [];
    parts.push('<span class="src">基础表 <b>' + esc(state.files.base || '—') + '</b></span>');
    if (state.files.zb) parts.push('<span class="src">中宝出库记录 <b>' + esc(state.files.zb) + '</b></span>');
    if (state.files.leyao) parts.push('<span class="src">乐药备货清单 <b>' + esc(state.files.leyao) + '</b></span>');
    if (state.files.ruize) parts.push('<span class="src">睿择清单 <b>' + esc(state.files.ruize) + '</b></span>');
    parts.push('<span>源表 ' + fmt(meta.sourceRows || 0) + ' 行 · 有效 ' + fmt(meta.usedRows || 0) + ' 行 · 缺口 ' + fmt(state.result.kpi.gapRows) + ' 行</span>');
    if (state.source === 'demo') parts.push('<span class="demo-tag">示例数据（虚构）</span>');
    if (state.source === 'restored') parts.push('<span>上次结果</span>');
    if (state.persistError) parts.push('<span style="color:var(--danger)">' + esc(state.persistError) + '</span>');
    return parts.join('');
  }

  function tabBtn(id, label) {
    var on = state.view === id;
    return '<button type="button" class="tab" role="tab" aria-selected="' + (on ? 'true' : 'false') + '" data-action="set-tab" data-tab="' + id + '" data-fid="tab-' + id + '">' + esc(label) + '</button>';
  }

  function renderDataHtml() {
    var k = state.result.kpi;
    var pctText = k.s7Rows > 0 ? (k.gapRows / k.s7Rows * 100).toFixed(1) + '%' : '0%';
    var dis = state.busy ? ' disabled' : '';
    return '<div class="page">' +
      noticeHtml() +
      '<section class="kpi-grid" aria-label="关键指标">' +
        kpiCell('缺口行', fmt(k.gapRows), '有销量 ' + fmt(k.s7Rows) + ' 行（' + pctText + '）', 'is-danger') +
        kpiCell('20 天缺口合计', fmt(k.gapSum), '单位：件', 'is-danger') +
        kpiCell('在途后仍需补', fmt(k.needSum), '需补 ' + k.needRows + ' / 再补 ' + k.againRows + ' / 跟单 ' + k.coverRows, 'is-brand') +
        kpiCell('P1 断货风险', fmt(k.p1Count), '可用天数 < 7 天', '') +
        kpiCell('零库存', fmt(k.zeroStock), '可用 < 1 天 ' + fmt(k.lt1Day) + ' 行', '') +
        kpiCell('无任何在途', fmt(k.noTransit), '采用在途合计 ' + fmt(k.transitSum), '') +
      '</section>' +
      '<div class="viewbar">' +
        '<div class="tabs" role="tablist" aria-label="视图">' + tabBtn('overview', '总览') + tabBtn('full', '缺口全量') + tabBtn('track', '追进度' + (trackCount() ? ' ' + trackCount() : '')) + tabBtn('history', '历史对比') + '</div>' +
        '<div class="view-actions">' +
          '<button type="button" class="btn" data-action="export-all" data-fid="btn-export-all"' + dis + '>导出全量 xlsx</button>' +
          '<button type="button" class="btn" data-action="export-key" data-fid="btn-export-key"' + dis + '>导出重点 xlsx</button>' +
          '<button type="button" class="btn" data-action="save-snap" data-fid="btn-snap"' + dis + '>保存 ' + esc(state.asof) + ' 快照</button>' +
          '<button type="button" class="btn primary" data-action="ai-open" data-fid="btn-ai"' + dis + '>' + (state.ai.status === 'loading' ? '生成中…' : '生成晨会摘要') + '</button>' +
        '</div>' +
      '</div>' +
      '<p class="source-line">' + sourceLineHtml() + '</p>' +
      exportLineHtml() +
      (state.view === 'overview' ? renderOverview() : state.view === 'full' ? renderFull() : state.view === 'track' ? renderTrack() : renderHistory()) +
    '</div>';
  }

  function keyRowHtml(r) {
    var key = esc(r.store + '|' + r.code);
    return '<tr class="clickable ' + (r.tier === 'S' ? 'key-s' : 'key-a') + '" tabindex="0" data-action="open-row" data-key="' + key + '">' +
      '<td>' + tierBadge(r.tier) + '</td>' +
      '<td>' + esc(r.store) + '</td>' +
      '<td>' + nameCell(r) + '</td>' +
      '<td class="num">' + fmt(r.s7) + '</td>' +
      '<td class="num">' + fmt(r.total) + '</td>' +
      '<td class="num">' + fmtDays(r.days) + '</td>' +
      '<td class="num" title="中宝出库记录 ' + fmt(r.zb) + ' / 浙江睿择在途 ' + fmt(r.rz) + '">' + (r.transit > 0 ? fmt(r.transit) : '—') + '</td>' +
      '<td class="num"><b>' + fmt(r.need) + '</b></td>' +
      '<td>' + pathBadge(r.path) + (r.anomaly ? ' ' + badge('b-anom', '物流异常', r.status) : '') + '</td>' +
    '</tr>';
  }

  function nameCell(r) {
    var meta = [r.spec, r.factory].filter(Boolean).join(' · ');
    return '<div class="cell-name"><span class="nm" title="' + esc(r.name) + '">' + esc(r.name) + '</span>' +
      (meta ? '<span class="meta" title="' + esc(meta) + '">' + esc(meta) + '</span>' : '') + '</div>';
  }

  function renderOverview() {
    var r = state.result, k = r.kpi;
    var key = r.keyRows.slice().sort(function (a, b) { return b.need - a.need || a.days - b.days; });

    var keyBody;
    if (!key.length) {
      keyBody = '<div class="empty-filter"><p>今天没有同时满足「S / A 档」且「P1 断货风险（可用天数 &lt; 7）」的品种。</p>' +
        '<button type="button" class="btn sm" data-action="set-tab" data-tab="full">查看全部缺口行</button></div>';
    } else {
      keyBody = '<div class="tbl-wrap"><table class="tbl" id="key-table">' +
        '<thead><tr><th>档位</th><th>门店</th><th>商品</th><th class="num">近 7 天</th><th class="num">总库存</th><th class="num">可用天数</th><th class="num">在途</th><th class="num">仍需补</th><th>路径</th></tr></thead>' +
        '<tbody>' + key.map(keyRowHtml).join('') + '</tbody></table></div>';
    }

    var crossBody;
    if (!r.crossStore || !r.crossStore.length) {
      crossBody = '<div class="empty-filter"><p>没有跨店或需补 ≥ 500 的品种聚合。</p></div>';
    } else {
      crossBody = '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>商品</th><th class="num">门店数</th><th class="num">近 7 天</th><th class="num">20 天缺口</th><th class="num">仍需补</th><th>路径</th></tr></thead><tbody>' +
        r.crossStore.map(function (o) {
          var meta = [o.spec, o.factory].filter(Boolean).join(' · ');
          return '<tr><td><div class="cell-name"><span class="nm" title="' + esc(o.name) + '">' + esc(o.name) + '</span>' +
            '<span class="meta" title="' + esc(o.stores.join(' / ')) + '">' + esc(o.stores.join(' / ')) + '</span></div></td>' +
            '<td class="num">' + o.stores.length + '</td><td class="num">' + fmt(o.s7) + '</td><td class="num neg">' + fmt(o.gap) + '</td>' +
            '<td class="num"><b>' + fmt(o.need) + '</b></td><td>' + pathBadge(o.path) + '</td></tr>';
        }).join('') + '</tbody></table></div>';
    }

    var maxNeed = 1;
    r.stores.forEach(function (s) { if (s.need > maxNeed) maxNeed = s.need; });
    var storeBars = r.stores.map(function (s) {
      var w = Math.max(2, Math.round(s.need / maxNeed * 100));
      return '<div class="bar-row" title="' + esc(s.store + ' · ' + s.rows + ' 行 · 缺口 ' + s.gap + ' · 无在途 ' + s.noTransit + ' 行 · S 档 ' + s.s + ' 行') + '">' +
        '<span class="bname">' + esc(s.store) + '</span>' +
        '<span class="bar-track"><span class="bar-fill" style="width:' + w + '%"></span></span>' +
        '<span class="bval"><b>' + fmt(s.need) + '</b> · ' + s.rows + '行</span></div>';
    }).join('');

    var pathRows = r.paths.map(function (p) {
      return '<div class="side-row"><span class="lbl">' + pathBadge(p.path) + '</span>' +
        '<span class="val"><b>' + fmt(p.rows) + '</b> 行 · 需补 <b>' + fmt(p.need) + '</b></span></div>';
    }).join('') +
      '<div class="note-line">缺口：自营 ' + fmt(k.selfGap) + ' · 乐药 ' + fmt(k.leyaoGap) + '（在途 = max(中宝出库记录, 浙江睿择)）</div>';

    var suggestRows =
      '<div class="side-row"><span class="lbl">需补（无在途）</span><span class="val"><b>' + fmt(k.needRows) + '</b> 行</span></div>' +
      '<div class="side-row"><span class="lbl">再补（有在途仍不够）</span><span class="val"><b>' + fmt(k.againRows) + '</b> 行</span></div>' +
      '<div class="side-row"><span class="lbl">在途/到货可覆盖，跟单</span><span class="val"><b>' + fmt(k.coverRows) + '</b> 行</span></div>';

    var checksHtml = (r.checks && r.checks.items || []).map(function (c) {
      var ok = !c.bad;
      return '<div class="check-item ' + (ok ? 'ok' : 'bad') + '"><span class="ci-mark" aria-hidden="true">' + (ok ? '✓' : '!') + '</span>' +
        '<span class="ci-label">' + esc(c.label) + '<small>' + (ok ? '异常 0' : '异常 ' + fmt(c.bad) + ' 行') + '</small></span></div>';
    }).join('');
    if (!checksHtml) checksHtml = '<div class="check-item ok"><span class="ci-mark">✓</span><span class="ci-label">尚未校验</span></div>';

    var meta = r.meta || {};
    var notes = [];
    notes.push('剔除关店/非备货门店 ' + fmt(meta.skippedStores || 0) + ' 行' + (meta.dedupSkipped ? ' · 去重 ' + fmt(meta.dedupSkipped) + ' 行' : ''));
    if (meta.hasZb) {
      notes.push('中宝出库记录 ' + fmt(meta.zbKeptRows || 0) + ' 行 / ' + fmt(meta.zbTotal || 0) + ' 件（在途只取此文件，不使用备货表内的中宝在途列）' + (meta.zbUnmatchedQty ? ' · 未匹配单位 ' + fmt(meta.zbUnmatchedQty) + ' 件' : ''));
    } else {
      notes.push('未导入中宝出库记录（中宝在途按 0 计，不回退备货表内的中宝在途列）');
    }
    if (meta.ignoredZbCols && meta.ignoredZbCols.length) notes.push('已忽略备货表内的列：' + esc(meta.ignoredZbCols.join('、')) + '（口径：中宝在途只取中宝出库记录）');
    if (meta.hasRuizeList) notes.push('睿择清单 ' + fmt(meta.ruizeCount || 0) + ' 个编码 · 路径依据：睿择品种清单');
    else notes.push('路径依据：' + esc(meta.pathBasis || '基础表自营标记列'));
    if (meta.rzTrackRows) {
      notes.push('睿择在途 ' + fmt(meta.rzTrackRows) + ' 行 / ' + fmt(meta.rzTrackNos || 0) + ' 个单号 · 超 ' + (meta.rzLimitDays || 5) + ' 天 ' + fmt(meta.rzOverdueRows || 0) + ' 行（最老 ' + fmt(meta.rzMaxAge || 0) + ' 天，其中缺口行 ' + fmt(meta.rzOverdueGapRows || 0) + ' 行）' + (meta.rzNoDate ? ' · ' + fmt(meta.rzNoDate) + ' 个单号无业务日期（需导入中宝出库记录）' : ''));
    }
    if (meta.hasLeyao) {
      notes.push('乐药备货 ' + fmt(meta.leyaoRows || 0) + ' 行（可备货 ' + fmt(meta.leyaoCanSupply || 0) + '、其中预计到货 ' + fmt(meta.leyaoEta || 0) + '）· 匹配乐药仓配缺口 ' + fmt(meta.leyaoMatched || 0) + ' 行 · 到期未到 ' + fmt(meta.leyaoOverdue || 0) + ' 行（已超期 ' + fmt(meta.leyaoOverduePast || 0) + ' / 今天到期 ' + fmt(meta.leyaoOverdueToday || 0) + '）');
    } else if (!meta.leyaoError) {
      notes.push('未导入乐药备货需求清单（乐药到期未到 / 追货清单不可用）');
    }
    if (k.anomalyRows) notes.push('物流异常 ' + fmt(k.anomalyRows) + ' 行，需补 ' + fmt(k.anomalyNeed) + '（在途可能不可靠）');
    if (meta.zbError) notes.push('中宝出库记录解析失败：' + esc(meta.zbError));
    if (meta.ruizeError) notes.push('睿择清单解析失败：' + esc(meta.ruizeError));
    if (meta.leyaoError) notes.push('乐药备货需求清单解析失败：' + esc(meta.leyaoError));

    return trackStripHtml() + '<div class="grid-overview">' +
      '<div class="col-main">' +
        '<section class="panel">' +
          '<div class="panel-head"><h2>晨会重点</h2>' + badge('b-p1', 'S/A 档 且 P1') +
            '<span class="sub">共 ' + fmt(k.keyRows) + ' 行 · 需补 ' + fmt(k.keyNeed) + ' · S ' + k.keyS + ' / A ' + k.keyA + ' · 无在途 ' + fmt(k.keyNoTransit) + ' 行</span></div>' +
          keyBody +
        '</section>' +
        '<section class="panel">' +
          '<div class="panel-head"><h2>跨店品种聚合</h2><span class="sub">跨店或需补 ≥ 500 · 前 12 组</span></div>' +
          crossBody +
        '</section>' +
      '</div>' +
      '<aside class="col-side">' +
        '<section class="panel">' +
          '<div class="panel-head"><h2>门店分布</h2><span class="sub">按需补降序</span></div>' +
          '<div class="panel-body"><div class="side-list">' + storeBars + '</div></div>' +
        '</section>' +
        '<section class="panel">' +
          '<div class="panel-head"><h2>供应路径</h2></div>' +
          '<div class="panel-body"><div class="side-list">' + pathRows + '</div></div>' +
        '</section>' +
        '<section class="panel">' +
          '<div class="panel-head"><h2>补货建议</h2></div>' +
          '<div class="panel-body"><div class="side-list">' + suggestRows + '</div></div>' +
        '</section>' +
        '<section class="panel">' +
          '<div class="panel-head"><h2>数据校验</h2>' + (r.checks && r.checks.ok ? badge('b-ok', '全部通过') : badge('b-p1', '存在异常')) + '</div>' +
          '<div class="panel-body"><div class="check-list">' + checksHtml + '</div>' +
          '<div class="note-line">' + notes.join('<br>') + '</div></div>' +
        '</section>' +
      '</aside>' +
    '</div>';
  }

  /* ---------- 追进度（物流跟进） ---------- */

  function trackCount() {
    if (!state.result) return 0;
    var m = state.result.meta || {};
    return (m.rzOverdueRows || 0) + (m.leyaoOverdue || 0);
  }

  function trackStripHtml() {
    var m = state.result.meta || {};
    var items = [];
    if (m.rzTrackRows) {
      if (m.rzOverdueRows > 0) {
        items.push('<button type="button" class="track-alert ta-rz" data-action="goto-track" data-tab="rz" data-fid="strip-rz">' +
          '<span class="ta-k">睿择在途超 ' + (m.rzLimitDays || 5) + ' 天</span>' +
          '<span class="ta-v">' + fmt(m.rzOverdueRows) + ' 行</span>' +
          '<span class="ta-s">最老 ' + fmt(m.rzMaxAge || 0) + ' 天 · 超期单号 ' + fmt(m.rzOverdueNos || 0) + ' 个 · 缺口行 ' + fmt(m.rzOverdueGapRows || 0) + ' 行</span>' +
          '<span class="ta-go">查看 ›</span></button>');
      } else if (m.rzNoDate > 0) {
        items.push('<button type="button" class="track-alert ta-muted" data-action="goto-track" data-tab="rz" data-fid="strip-rz">' +
          '<span class="ta-k">睿择在途超 ' + (m.rzLimitDays || 5) + ' 天</span>' +
          '<span class="ta-s">' + fmt(m.rzNoDate) + ' 个单号缺业务日期（导入中宝出库记录后可判断）</span><span class="ta-go">查看 ›</span></button>');
      } else {
        items.push('<div class="track-alert ta-ok"><span class="ta-k">睿择在途超 ' + (m.rzLimitDays || 5) + ' 天</span><span class="ta-s">当前没有超期的睿择在途</span></div>');
      }
    }
    if (m.hasLeyao) {
      if (m.leyaoOverdue > 0) {
        items.push('<button type="button" class="track-alert ta-ly" data-action="goto-track" data-tab="ly" data-fid="strip-ly">' +
          '<span class="ta-k">乐药到期未到</span>' +
          '<span class="ta-v">' + fmt(m.leyaoOverdue) + ' 行</span>' +
          '<span class="ta-s">已超期 ' + fmt(m.leyaoOverduePast || 0) + ' / 今天到期 ' + fmt(m.leyaoOverdueToday || 0) + ' · 需补 ' + fmt(m.leyaoOverdueNeed || 0) + ' 件</span>' +
          '<span class="ta-go">查看 ›</span></button>');
      } else {
        items.push('<div class="track-alert ta-ok"><span class="ta-k">乐药到期未到</span><span class="ta-s">当前没有到期未到的乐药备货</span></div>');
      }
    } else {
      items.push('<button type="button" class="track-alert ta-muted" data-action="goto-track" data-tab="ly" data-fid="strip-ly">' +
        '<span class="ta-k">乐药到期未到</span><span class="ta-s">未导入乐药备货需求清单，导入后可追到期未到</span><span class="ta-go">查看 ›</span></button>');
    }
    if (!items.length) return '';
    return '<div class="track-strip">' + items.join('') + '</div>';
  }

  function rzAgeBucket(age) {
    if (age == null) return '';
    if (age > 30) return '30+';
    if (age > 14) return '15-30';
    if (age > 7) return '8-14';
    if (age > 5) return '6-7';
    return '';
  }

  function hasRzFilter() {
    var f = state.trackFilters;
    return !!(f.rzStore || f.rzAge || f.rzGapOnly || f.rzQ.trim());
  }

  function hasLyFilter() {
    var f = state.trackFilters;
    return !!(f.lySub || f.lyStatus || f.lyQ.trim());
  }

  function filteredRzOverdue() {
    var f = state.trackFilters;
    var q = f.rzQ.trim().toLowerCase();
    return (state.result.rzOverdue || []).filter(function (r) {
      if (f.rzStore && r.store !== f.rzStore) return false;
      if (f.rzAge && rzAgeBucket(r.maxAge) !== f.rzAge) return false;
      if (f.rzGapOnly && !r.isGap) return false;
      if (q) {
        var hay = (r.name + ' ' + r.code + ' ' + (r.leyao || '') + ' ' + r.store + ' ' + r.spec + ' ' + r.factory + ' ' + (r.nos || []).map(function (n) { return n.no; }).join(' ')).toLowerCase();
        if (hay.indexOf(q) < 0) return false;
      }
      return true;
    });
  }

  function filteredLyaoOverdue() {
    var f = state.trackFilters;
    var q = f.lyQ.trim().toLowerCase();
    return (state.result.lyaoOverdue || []).filter(function (r) {
      var ly = r.ly || {};
      if (f.lySub && ly.sub !== f.lySub) return false;
      if (f.lyStatus === 'past' && !(ly.ovd > 0)) return false;
      if (f.lyStatus === 'today' && !(ly.ovd === 0)) return false;
      if (q) {
        var hay = (r.name + ' ' + r.code + ' ' + (r.leyao || '') + ' ' + (ly.prod || '') + ' ' + (ly.code || '') + ' ' + r.store + ' ' + (ly.sub || '') + ' ' + (ly.reqNo || '')).toLowerCase();
        if (hay.indexOf(q) < 0) return false;
      }
      return true;
    });
  }

  function rzAgeBadge(age) {
    var cls = age > 30 ? 'b-p1' : age > 14 ? 'b-p2' : 'b-p3';
    return '<span class="badge ' + cls + '">' + fmt(age) + ' 天</span>';
  }

  function lyBadge(r) {
    var ovd = r.ly && r.ly.ovd != null ? r.ly.ovd : null;
    if (ovd == null) return '';
    return ovd > 0 ? badge('b-p1', '已超期 ' + ovd + ' 天') : badge('b-p2', '今天到期');
  }

  function rzTrackTableHtml() {
    var arr = filteredRzOverdue();
    var total = (state.result.rzOverdue || []).length;
    var bar = '<div class="result-count"><span>显示 <b>' + fmt(arr.length) + '</b> / ' + fmt(total) + ' 行</span>' +
      (hasRzFilter() ? '<button type="button" class="btn link" data-action="clear-rz-filter" data-fid="clear-rz-filter">清除筛选</button>' : '') +
      '<span style="flex:1"></span><span>点击任意行查看单号明细</span></div>';
    if (!arr.length) return bar + '<div class="empty-filter"><p>没有符合当前筛选条件的超期在途行。</p></div>';
    var rows = arr.map(function (r) {
      var key = esc(r.store + '|' + r.code);
      var oldest = r.oldest || {};
      return '<tr class="clickable" tabindex="0" data-action="open-track" data-kind="rz" data-key="' + key + '">' +
        '<td>' + rzAgeBadge(r.maxAge) + '</td>' +
        '<td>' + esc(r.store) + '</td>' +
        '<td>' + nameCell(r) + '</td>' +
        '<td class="num">' + fmt(r.rzQty) + '</td>' +
        '<td class="num">' + r.overNos + ' / ' + r.totalNos + '</td>' +
        '<td>' + (oldest.no ? '<span class="mono">' + esc(oldest.no) + '</span> <span class="st-tag">' + esc(oldest.st || '—') + '</span>' : '—') + '</td>' +
        '<td>' + (r.isGap ? '<span class="badge b-p1">缺口</span> <b>' + fmt(r.need) + '</b>' : '<span style="color:var(--muted)">—</span>') + '</td>' +
        '<td>' + pathBadge(r.path) + '</td></tr>';
    }).join('');
    return bar + '<div class="tbl-wrap"><table class="tbl track-tbl" id="rz-track-table" style="min-width:920px"><thead><tr>' +
      '<th>最老超期</th><th>门店</th><th>商品</th><th class="num">在途数量</th><th class="num">超期/单号</th><th>最老单号 · 状态</th><th class="num">当前缺口 / 仍需补</th><th>路径</th>' +
      '</tr></thead><tbody>' + rows + '</tbody></table></div>';
  }

  function lyaoTrackTableHtml() {
    var arr = filteredLyaoOverdue();
    var total = (state.result.lyaoOverdue || []).length;
    var bar = '<div class="result-count"><span>显示 <b>' + fmt(arr.length) + '</b> / ' + fmt(total) + ' 行</span>' +
      (hasLyFilter() ? '<button type="button" class="btn link" data-action="clear-ly-filter" data-fid="clear-ly-filter">清除筛选</button>' : '') +
      '<span style="flex:1"></span><span>点击任意行查看乐药与计算明细</span></div>';
    if (!arr.length) return bar + '<div class="empty-filter"><p>没有符合当前筛选条件的到期未到记录。</p></div>';
    var rows = arr.map(function (r) {
      var ly = r.ly || {};
      var key = esc(r.store + '|' + r.code);
      return '<tr class="clickable" tabindex="0" data-action="open-track" data-kind="ly" data-key="' + key + '">' +
        '<td>' + lyBadge(r) + '</td>' +
        '<td>' + esc(r.store) + '</td>' +
        '<td>' + nameCell(r) + '</td>' +
        '<td class="num"><span class="mono"><b>' + esc(ly.prod || '—') + '</b></span></td>' +
        '<td>' + esc(ly.eta || '—') + '</td>' +
        '<td class="num"><b>' + fmt(r.need) + '</b></td>' +
        '<td class="num">' + (ly.demand ? fmt(ly.demand) : '—') + '</td>' +
        '<td>' + esc(ly.locked || '—') + '</td>' +
        '<td class="num"><span class="mono">' + esc(ly.code || '—') + '</span></td>' +
        '<td class="num">' + fmt(r.total) + '</td>' +
        '<td class="num">' + fmtDays(r.days) + '</td></tr>';
    }).join('');
    return bar + '<div class="tbl-wrap"><table class="tbl track-tbl" id="ly-track-table" style="min-width:980px"><thead><tr>' +
      '<th>到货状态</th><th>门店</th><th>商品</th><th class="num">商品编码（乐药内码）</th><th>预计到货</th><th class="num">仍需补</th><th class="num">新增备货需求</th><th>是否已锁库</th><th class="num">乐药编码</th><th class="num">总库存</th><th class="num">可用天数</th>' +
      '</tr></thead><tbody>' + rows + '</tbody></table></div>';
  }

  function updateTrackResults(kind) {
    if (kind === 'rz') {
      var el = document.getElementById('rz-track-results');
      if (el) el.innerHTML = rzTrackTableHtml();
    } else {
      var el2 = document.getElementById('ly-track-results');
      if (el2) el2.innerHTML = lyaoTrackTableHtml();
    }
  }

  function renderTrack() {
    var r = state.result, m = r.meta || {};
    var rz = r.rzOverdue || [], ly = r.lyaoOverdue || [];
    var f = state.trackFilters;
    var rzStores = [];
    rz.forEach(function (x) { if (rzStores.indexOf(x.store) < 0) rzStores.push(x.store); });
    var subs = [];
    ly.forEach(function (x) { if (x.ly && subs.indexOf(x.ly.sub) < 0) subs.push(x.ly.sub); });

    var rzHtml;
    if (!m.rzTrackRows) {
      rzHtml = '<div class="empty-filter"><p>当前基础表没有「浙江睿择在途」记录，无法生成在途超期预警。</p></div>';
    } else if (!rz.length && m.rzNoDate > 0) {
      rzHtml = '<div class="empty-filter"><p>共 ' + fmt(m.rzTrackRows) + ' 行睿择在途 / ' + fmt(m.rzTrackNos || 0) + ' 个物流单号，但缺少业务日期（' + fmt(m.rzNoDate) + ' 个单号未匹配到）。</p>' +
        '<p><b>请同时导入「中宝出库记录」</b>：应用用中宝出库记录的「快递单号 + 业务日期」计算每张睿择在途单号已发出多少天。</p></div>';
    } else if (!rz.length) {
      rzHtml = '<div class="empty-filter"><p>当前没有超过 ' + (m.rzLimitDays || 5) + ' 天未到的浙江睿择在途（共 ' + fmt(m.rzTrackRows) + ' 行 / ' + fmt(m.rzTrackNos || 0) + ' 个单号）。</p></div>';
    } else {
      var rzStoreOpts = '<option value="">全部门店</option>' + rzStores.map(function (s) {
        return '<option value="' + esc(s) + '"' + (f.rzStore === s ? ' selected' : '') + '>' + esc(s) + '</option>';
      }).join('');
      var rzChips = chipBtn('rz-age', '', '全部', f.rzAge) + chipBtn('rz-age', '6-7', '6–7 天', f.rzAge) + chipBtn('rz-age', '8-14', '8–14 天', f.rzAge) + chipBtn('rz-age', '15-30', '15–30 天', f.rzAge) + chipBtn('rz-age', '30+', '30 天+', f.rzAge);
      rzHtml = '<div class="filters" role="search">' +
        '<div class="filter-group"><label class="filter-label" for="rz-q-input">搜索</label><input id="rz-q-input" class="search-input" type="search" autocomplete="off" placeholder="商品 / 编码 / 门店 / 单号" value="' + esc(f.rzQ) + '" data-fid="rz-q-input"></div>' +
        '<div class="filter-group"><label class="filter-label" for="rz-store-select">门店</label><select id="rz-store-select" class="select" data-fid="rz-store-select">' + rzStoreOpts + '</select></div>' +
        '<div class="filter-group"><span class="filter-label">账龄</span>' + rzChips + '</div>' +
        '<label class="check"><input type="checkbox" data-fid="chk-rz-gap"' + (f.rzGapOnly ? ' checked' : '') + '> 仅看当前缺口行</label>' +
        '</div>' +
        '<div id="rz-track-results">' + rzTrackTableHtml() + '</div>';
    }

    var lyHtml;
    if (!m.hasLeyao) {
      lyHtml = '<div class="empty-filter"><p>未导入「乐药备货需求清单」，无法匹配乐药到期未到。</p>' +
        '<p>点右上角「导入数据」，把乐药备货需求清单（如「12.25乐药备货需求清单_20261225_10304行.xlsx」）与日销售备货表一起选上即可。匹配口径：子公司 → 门店 + 睿择编码；备货反馈=可备货；预计到货时间 ≤ 基准日；且当前仍在乐药仓配缺口行。</p>' +
        '<p>当前乐药仓配缺口行 ' + fmt(r.kpi.leyaoRows) + ' 行。</p></div>';
    } else if (!ly.length) {
      lyHtml = '<div class="empty-filter"><p>当前没有到期未到的乐药备货（乐药仓配缺口 ' + fmt(r.kpi.leyaoRows) + ' 行，匹配到乐药备货记录 ' + fmt(m.leyaoMatched || 0) + ' 行，可备货 ' + fmt(m.leyaoCanSupply || 0) + ' 条）。</p>' +
        (m.leyaoBadEta ? '<p>另有 ' + fmt(m.leyaoBadEta) + ' 条可备货记录的预计到货时间无法解析，未计入口径。</p>' : '') + '</div>';
    } else {
      var subOpts = '<option value="">全部子公司</option>' + subs.map(function (s) {
        return '<option value="' + esc(s) + '"' + (f.lySub === s ? ' selected' : '') + '>' + esc(s) + '</option>';
      }).join('');
      var lyChips = chipBtn('ly-status', '', '全部', f.lyStatus) + chipBtn('ly-status', 'past', '已超期', f.lyStatus) + chipBtn('ly-status', 'today', '今天到期', f.lyStatus);
      lyHtml = '<div class="filters" role="search">' +
        '<div class="filter-group"><label class="filter-label" for="ly-q-input">搜索</label><input id="ly-q-input" class="search-input" type="search" autocomplete="off" placeholder="商品 / 睿择编码 / 乐药内码 / 门店" value="' + esc(f.lyQ) + '" data-fid="ly-q-input"></div>' +
        '<div class="filter-group"><label class="filter-label" for="ly-sub-select">子公司</label><select id="ly-sub-select" class="select" data-fid="ly-sub-select">' + subOpts + '</select></div>' +
        '<div class="filter-group"><span class="filter-label">到货状态</span>' + lyChips + '</div>' +
        '</div>' +
        '<div id="ly-track-results">' + lyaoTrackTableHtml() + '</div>';
    }

    var rzSub = m.rzTrackRows ? ('共 ' + fmt(rz.length) + ' 行超 ' + (m.rzLimitDays || 5) + ' 天 · 超期单号 ' + fmt(m.rzOverdueNos || 0) + ' / ' + fmt(m.rzTrackNos || 0) + ' 个 · 最老 ' + fmt(m.rzMaxAge || 0) + ' 天 · 缺业务日期 ' + fmt(m.rzNoDate || 0)) : '';
    var lySub = m.hasLeyao ? ('共 ' + fmt(ly.length) + ' 行 · 已超期 ' + fmt(m.leyaoOverduePast || 0) + ' / 今天到期 ' + fmt(m.leyaoOverdueToday || 0) + ' · 仍需补 ' + fmt(m.leyaoOverdueNeed || 0) + ' 件') : '';

    return '<div class="track-page">' +
      '<section class="panel" id="track-rz">' +
        '<div class="panel-head"><h2>浙江睿择在途预警</h2>' + badge('b-p1', '超 ' + (m.rzLimitDays || 5) + ' 天未到') +
          '<span class="sub">' + esc(rzSub) + '</span><span style="flex:1"></span>' +
          (rz.length ? '<button type="button" class="btn" data-action="export-rz-track" data-fid="btn-export-rz"' + (state.busy ? ' disabled' : '') + '>导出超期清单 xlsx</button>' : '') +
        '</div>' + rzHtml +
        '<div class="panel-body"><div class="note-line">业务日期 = 中宝出库记录中同一「快递单号」的最早业务日期；在途天数 = 基准日（' + esc(state.asof) + '）− 业务日期；超过 ' + (m.rzLimitDays || 5) + ' 天未到即预警。单号状态取基础表「浙江睿择物流状态」。' + (m.rzOverdueRows ? ' 超期行在途数量合计 ' + fmt(m.rzOverdueQty || 0) + ' 件；其中当前缺口行 ' + fmt(m.rzOverdueGapRows || 0) + ' 行。' : '') + '</div></div>' +
      '</section>' +
      '<section class="panel" id="track-ly">' +
        '<div class="panel-head"><h2>乐药到期未到</h2>' + badge('b-p1', '可备货 · 预计到货已过/今天') +
          '<span class="sub">' + esc(lySub) + '</span><span style="flex:1"></span>' +
          (ly.length ? '<button type="button" class="btn primary" data-action="export-ly-track" data-fid="btn-export-ly"' + (state.busy ? ' disabled' : '') + '>导出追货清单 xlsx</button>' : '') +
        '</div>' + lyHtml +
        '<div class="panel-body"><div class="note-line">来源：乐药备货需求清单，按「子公司 → 门店 + 睿择编码」匹配当前乐药仓配缺口行；只列 备货反馈=「可备货」且 预计到货时间 ≤ 基准日（' + esc(state.asof) + '）的记录。表内「商品编码」为乐药内码（与乐药反馈表一致），「乐药编码」为乐药商品编码。' + (m.leyaoBadEta ? ' 另有 ' + fmt(m.leyaoBadEta) + ' 条可备货的预计到货时间无法解析，未计入。' : '') + '</div></div>' +
      '</section>' +
    '</div>';
  }

  /* ---------- 缺口全量 ---------- */

  function filteredRows() {
    var f = state.filters;
    var q = f.q.trim().toLowerCase();
    var arr = state.result.rows.filter(function (r) {
      if (f.store && r.store !== f.store) return false;
      if (f.tier && r.tier !== f.tier) return false;
      if (f.urgency && r.urgency !== f.urgency) return false;
      if (f.path && r.path !== f.path) return false;
      if (f.noTransit && r.transit > 0) return false;
      if (q) {
        var hay = (r.name + ' ' + r.code + ' ' + r.leyao + ' ' + r.store + ' ' + r.spec + ' ' + r.factory).toLowerCase();
        if (hay.indexOf(q) < 0) return false;
      }
      return true;
    });
    if (state.sort === 'need') arr = arr.slice().sort(function (a, b) { return b.need - a.need || a.days - b.days; });
    else if (state.sort === 'gap') arr = arr.slice().sort(function (a, b) { return a.gap20 - b.gap20; });
    else if (state.sort === 'days') arr = arr.slice().sort(function (a, b) { return a.days - b.days; });
    else if (state.sort === 's7') arr = arr.slice().sort(function (a, b) { return b.s7 - a.s7; });
    return arr;
  }

  function fullRowHtml(r) {
    var key = esc(r.store + '|' + r.code);
    var cls = ((r.tier === 'S' || r.tier === 'A') && r.urgency === 'P1') ? (r.tier === 'S' ? 'key-s' : 'key-a') : '';
    return '<tr class="clickable ' + cls + '" tabindex="0" data-action="open-row" data-key="' + key + '">' +
      '<td>' + tierBadge(r.tier) + '</td>' +
      '<td>' + urgencyBadge(r.urgency) + '</td>' +
      '<td>' + esc(r.store) + '</td>' +
      '<td>' + nameCell(r) + '</td>' +
      '<td class="num">' + fmt(r.s7) + '</td>' +
      '<td class="num">' + fmt(r.total) + '</td>' +
      '<td class="num">' + fmtDays(r.days) + '</td>' +
      '<td class="num neg">' + fmt(r.gap20) + '</td>' +
      '<td class="num" title="中宝出库记录 ' + fmt(r.zb) + ' / 浙江睿择在途 ' + fmt(r.rz) + '">' + (r.transit > 0 ? fmt(r.transit) : '—') + '</td>' +
      '<td>' + esc(calc.adviceText(r)) + '</td>' +
      '<td>' + pathBadge(r.path) + '</td>' +
      '<td>' + (r.anomaly ? badge('b-anom', '物流异常', r.status) : '<span style="color:var(--muted)">—</span>') + '</td>' +
    '</tr>';
  }

  function chipBtn(group, val, label, cur) {
    return '<button type="button" class="chip" aria-pressed="' + (cur === val ? 'true' : 'false') + '" data-action="chip-' + group + '" data-val="' + esc(val) + '" data-fid="chip-' + group + '-' + esc(val) + '">' + esc(label) + '</button>';
  }

  function renderFull() {
    var f = state.filters;
    var stores = state.result.stores.map(function (s) { return s.store; });
    var storeOpts = '<option value="">全部门店</option>' + stores.map(function (s) {
      return '<option value="' + esc(s) + '"' + (f.store === s ? ' selected' : '') + '>' + esc(s) + '</option>';
    }).join('');
    var sortOpts = [
      ['default', '默认（档位 → 可用天数）'],
      ['need', '仍需补（高 → 低）'],
      ['gap', '20 天缺口（最负在前）'],
      ['days', '可用天数（少 → 多）'],
      ['s7', '近 7 天销量（高 → 低）']
    ].map(function (o) { return '<option value="' + o[0] + '"' + (state.sort === o[0] ? ' selected' : '') + '>' + o[1] + '</option>'; }).join('');

    return '<section class="panel">' +
      '<div class="filters" role="search">' +
        '<div class="filter-group"><label class="filter-label" for="q-input">搜索</label>' +
          '<input id="q-input" class="search-input" type="search" autocomplete="off" placeholder="商品名称 / 编码 / 门店 / 规格" value="' + esc(f.q) + '" data-fid="q-input"></div>' +
        '<div class="filter-group"><label class="filter-label" for="store-select">门店</label>' +
          '<select id="store-select" class="select" data-fid="store-select">' + storeOpts + '</select></div>' +
        '<div class="filter-group"><span class="filter-label">销量档</span>' +
          chipBtn('tier', '', '全部', f.tier) + chipBtn('tier', 'S', 'S ≥50', f.tier) + chipBtn('tier', 'A', 'A 20-50', f.tier) +
          chipBtn('tier', 'B', 'B 5-20', f.tier) + chipBtn('tier', 'C', 'C <5', f.tier) + '</div>' +
        '<div class="filter-group"><span class="filter-label">紧急度</span>' +
          chipBtn('urgency', '', '全部', f.urgency) + chipBtn('urgency', 'P1', 'P1 <7天', f.urgency) + chipBtn('urgency', 'P2', 'P2 <14天', f.urgency) + chipBtn('urgency', 'P3', 'P3 <20天', f.urgency) + '</div>' +
        '<div class="filter-group"><span class="filter-label">路径</span>' +
          chipBtn('path', '', '全部', f.path) + chipBtn('path', calc.PATH_SELF, '浙江睿择自营', f.path) + chipBtn('path', calc.PATH_LEYao, '乐药仓配', f.path) + '</div>' +
        '<label class="check"><input type="checkbox" data-fid="chk-no-transit"' + (f.noTransit ? ' checked' : '') + '> 仅看无在途</label>' +
        '<div class="filter-group"><label class="filter-label" for="sort-select">排序</label>' +
          '<select id="sort-select" class="select" data-fid="sort-select">' + sortOpts + '</select></div>' +
      '</div>' +
      '<div id="full-results">' + renderFullTableHtml() + '</div>' +
    '</section>';
  }

  function renderFullTableHtml() {
    var arr = filteredRows();
    var total = state.result.rows.length;
    var active = hasActiveFilter();
    var bar = '<div class="result-count"><span>显示 <b>' + fmt(arr.length) + '</b> / ' + fmt(total) + ' 行</span>' +
      (active ? '<button type="button" class="btn link" data-action="clear-filters" data-fid="clear-filters">清除筛选</button>' : '') +
      '<span style="flex:1"></span><span>点击任意行查看计算明细</span></div>';
    if (!arr.length) {
      return bar + '<div class="empty-filter"><p>没有符合当前筛选条件的缺口行。</p>' +
        (active ? '<button type="button" class="btn sm" data-action="clear-filters">清除筛选</button>' : '') + '</div>';
    }
    return bar + '<div class="tbl-wrap"><table class="tbl" id="full-table" style="min-width:960px">' +
      '<thead><tr><th>档位</th><th>紧急度</th><th>门店</th><th>商品</th>' +
      '<th class="num">近 7 天</th><th class="num">总库存</th><th class="num">可用天数</th>' +
      '<th class="num">20 天缺口</th><th class="num">在途</th>' +
      '<th>补货建议</th><th>路径</th><th>状态</th></tr></thead>' +
      '<tbody>' + arr.map(fullRowHtml).join('') + '</tbody></table></div>';
  }

  function updateFullResults() {
    var el = document.getElementById('full-results');
    if (el) el.innerHTML = renderFullTableHtml();
  }

  /* ---------- 历史对比 ---------- */

  function renderHistory() {
    if (!state.snapshots.length) {
      return '<section class="panel"><div class="panel-head"><h2>历史快照</h2></div>' +
        '<div class="empty-filter"><p>还没有历史快照。点击「保存 ' + esc(state.asof) + ' 快照」把当前结果存下来，之后每天导入新数据就能与它对比变化。</p>' +
        '<button type="button" class="btn primary sm" data-action="save-snap"' + (state.busy ? ' disabled' : '') + '>保存当前为快照</button></div></section>';
    }
    var list = state.snapshots.map(function (s) {
      var active = state.compareId === s.id;
      var delBtn = state.pendingDelete === s.id
        ? '<button type="button" class="btn sm danger" data-action="delete-snap" data-id="' + esc(s.id) + '" data-fid="del-' + esc(s.id) + '">确认删除</button>'
        : '<button type="button" class="btn sm ghost" data-action="ask-delete" data-id="' + esc(s.id) + '" data-fid="askdel-' + esc(s.id) + '">删除</button>';
      return '<div class="snap-item' + (active ? ' active' : '') + '" data-snap-id="' + esc(s.id) + '">' +
        '<span class="snap-date">' + esc(s.asof) + '</span>' +
        '<span class="snap-meta">保存于 ' + esc(localTime(s.savedAt)) + ' · <b>' + fmt(s.kpi.gapRows) + '</b> 行缺口 · 缺口合计 <b>' + fmt(s.kpi.gapSum) + '</b> · 仍需补 <b>' + fmt(s.kpi.needSum) + '</b> · 重点 ' + fmt(s.kpi.keyRows) + ' 行<br>' + esc(s.sourceName || '') + '</span>' +
        '<span class="snap-actions">' +
          '<button type="button" class="btn sm" data-action="compare" data-id="' + esc(s.id) + '" data-fid="cmp-' + esc(s.id) + '">与当前对比</button>' + delBtn +
        '</span></div>';
    }).join('');

    var compareHtml;
    if (state.compareError) {
      compareHtml = '<div class="panel-body"><div class="notice notice-error" role="alert"><span class="notice-text">' + esc(state.compareError) + '</span></div></div>';
    } else if (state.compareSnap) {
      compareHtml = renderCompare(state.compareSnap);
    } else {
      compareHtml = '<div class="empty-filter"><p>选择上方任意快照，查看当前结果与它的变化：KPI 变化、新增缺口、已缓解、缺口扩大与缩小。</p></div>';
    }

    return '<section class="panel">' +
      '<div class="panel-head"><h2>历史快照</h2><span class="sub">最多保留 ' + SNAP_LIMIT + ' 个；同日保存会覆盖</span></div>' +
      '<div class="snap-list">' + list + '</div>' +
    '</section>' +
    '<section class="panel" id="compare-panel"><div class="panel-head"><h2>对比</h2></div>' +
      compareHtml +
    '</section>';
  }

  function deltaCell(label, value, unit, invert) {
    // invert=true: 数值变大是坏事（缺口行、需补、重点行）；缺口合计则是变小（更负）是坏事
    var cls = 'flat';
    if (value > 0) cls = invert ? 'bad' : 'good';
    else if (value < 0) cls = invert ? 'good' : 'bad';
    var sign = value > 0 ? '+' : '';
    return '<div class="delta"><div class="dl">' + esc(label) + '</div><div class="dv ' + cls + '">' + sign + fmt(value) + (unit ? ' <span style="font-size:11px;font-weight:400">' + esc(unit) + '</span>' : '') + '</div></div>';
  }

  function diffTable(list, cols, kind) {
    if (!list.length) return '<div class="empty-filter" style="padding:12px 8px">' + (kind === 'added' ? '没有新增缺口。' : kind === 'gone' ? '没有已缓解的缺口。' : kind === 'worsened' ? '没有缺口扩大的行。' : '没有缺口缩小的行。') + '</div>';
    return '<div class="tbl-wrap"><table class="tbl"><thead><tr>' + cols.map(function (c) { return '<th' + (c.num ? ' class="num"' : '') + '>' + esc(c.label) + '</th>'; }).join('') + '</tr></thead><tbody>' +
      list.map(function (d) { return '<tr>' + cols.map(function (c) { return '<td' + (c.num ? ' class="num"' : '') + '>' + c.render(d) + '</td>'; }).join('') + '</tr>'; }).join('') +
      '</tbody></table></div>';
  }

  function renderCompare(snap) {
    var cur = state.result;
    var diff = calc.diffWithSnapshot(snap.items, cur.rows);
    var pk = snap.kpi || {};
    var ck = cur.kpi;
    var dGapRows = ck.gapRows - (pk.gapRows || 0);
    var dGapSum = ck.gapSum - (pk.gapSum || 0);
    var dNeed = ck.needSum - (pk.needSum || 0);
    var dKey = ck.keyRows - (pk.keyRows || 0);

    var nameCellMin = function (o) {
      return '<div class="cell-name"><span class="nm" title="' + esc(o.name) + '">' + esc(o.name) + '</span><span class="meta">' + esc(o.store) + '</span></div>';
    };

    var addedHtml = diffTable(diff.added.slice(0, 20), [
      { label: '门店', render: function (d) { return esc(d.row.store); } },
      { label: '商品', render: function (d) { return esc(d.row.name); } },
      { label: '近 7 天', num: true, render: function (d) { return fmt(d.row.s7); } },
      { label: '可用天数', num: true, render: function (d) { return fmtDays(d.row.days); } },
      { label: '仍需补', num: true, render: function (d) { return '<b>' + fmt(d.row.need) + '</b>'; } },
      { label: '路径', render: function (d) { return pathBadge(d.row.path); } }
    ], 'added');

    var goneHtml = diffTable(diff.gone.slice(0, 20), [
      { label: '门店', render: function (d) { return esc(d.prev.store); } },
      { label: '商品', render: function (d) { return esc(d.prev.name); } },
      { label: '上次需补', num: true, render: function (d) { return fmt(d.prev.need); } },
      { label: '上次可用', num: true, render: function (d) { return fmtDays(d.prev.days) + ' 天'; } },
      { label: '状态', render: function () { return badge('b-ok', '已缓解'); } }
    ], 'gone');

    var worsenedHtml = diffTable(diff.worsened.slice(0, 12), [
      { label: '门店', render: function (d) { return esc(d.row.store); } },
      { label: '商品', render: function (d) { return esc(d.row.name); } },
      { label: '上次需补', num: true, render: function (d) { return fmt(d.prev.need); } },
      { label: '当前需补', num: true, render: function (d) { return '<b>' + fmt(d.row.need) + '</b>'; } },
      { label: '变化', num: true, render: function (d) { return '<span class="neg">+' + fmt(d.needDelta) + '</span>'; } }
    ], 'worsened');

    var easedHtml = diffTable(diff.eased.slice(0, 12), [
      { label: '门店', render: function (d) { return esc(d.row.store); } },
      { label: '商品', render: function (d) { return esc(d.row.name); } },
      { label: '上次需补', num: true, render: function (d) { return fmt(d.prev.need); } },
      { label: '当前需补', num: true, render: function (d) { return '<b>' + fmt(d.row.need) + '</b>'; } },
      { label: '变化', num: true, render: function (d) { return '<span class="pos">−' + fmt(Math.abs(d.needDelta)) + '</span>'; } }
    ], 'eased');

    return '<div class="panel-body">' +
      '<div class="diff-head"><span class="dh-title">当前（' + esc(state.asof) + '） vs 快照（' + esc(snap.asof) + '，保存于 ' + esc(localTime(snap.savedAt)) + '）</span>' +
        '<span style="flex:1"></span><button type="button" class="btn sm ghost" data-action="clear-compare" data-fid="btn-clear-compare">清除对比</button></div>' +
      '<div class="delta-grid">' +
        deltaCell('缺口行数', dGapRows, '行', true) +
        deltaCell('20 天缺口合计', dGapSum, '件', true) +
        deltaCell('在途后仍需补', dNeed, '件', true) +
        deltaCell('晨会重点行数', dKey, '行', true) +
      '</div>' +
      '<div class="diff-section"><h3>新增缺口 <span class="sub">当前有、快照没有 · ' + fmt(diff.added.length) + ' 行' + (diff.added.length > 20 ? '（显示前 20）' : '') + '</span></h3>' + addedHtml + '</div>' +
      '<div class="diff-section"><h3>已缓解 <span class="sub">快照有、当前已不在缺口行 · ' + fmt(diff.gone.length) + ' 行' + (diff.gone.length > 20 ? '（显示前 20）' : '') + '</span></h3>' + goneHtml + '</div>' +
      '<div class="diff-section"><h3>缺口扩大 <span class="sub">按仍需补增量降序 · ' + fmt(diff.worsened.length) + ' 行' + (diff.worsened.length > 12 ? '（显示前 12）' : '') + '</span></h3>' + worsenedHtml + '</div>' +
      '<div class="diff-section"><h3>缺口缩小 <span class="sub">按仍需补减量排序 · ' + fmt(diff.eased.length) + ' 行' + (diff.eased.length > 12 ? '（显示前 12）' : '') + '</span></h3>' + easedHtml + '</div>' +
    '</div>';
  }

  /* ---------- 抽屉 ---------- */

  function findRow(key) {
    if (!state.result) return null;
    for (var i = 0; i < state.result.rows.length; i++) {
      var r = state.result.rows[i];
      if (r.store + '|' + r.code === key) return r;
    }
    return null;
  }

  function openRow(key) {
    state.lastFocusKey = key;
    state.selectedKey = key;
    state.trackDrawer = null;
    renderDrawer();
    var d = document.querySelector('.drawer');
    if (d && d.focus) d.focus();
  }

  function openTrackRow(kind, key) {
    state.trackDrawer = { kind: kind, key: key };
    state.selectedKey = null;
    state.lastFocusKey = null;
    renderDrawer();
    var d = document.querySelector('.drawer');
    if (d && d.focus) d.focus();
  }

  function closeDrawer() {
    var key = state.lastFocusKey;
    var hadTrack = state.trackDrawer;
    state.selectedKey = null;
    state.trackDrawer = null;
    renderDrawer();
    if (key) {
      var tr = document.querySelector('tr[data-action="open-row"][data-key="' + String(key).replace(/"/g, '\\"') + '"]');
      if (tr && tr.focus) tr.focus();
    } else if (hadTrack) {
      var tr2 = document.querySelector('tr[data-action="open-track"][data-kind="' + hadTrack.kind + '"][data-key="' + String(hadTrack.key).replace(/"/g, '\\"') + '"]');
      if (tr2 && tr2.focus) tr2.focus();
    }
  }

  function renderDrawer() {
    var root = document.getElementById('drawer-root');
    if (!root) return;
    if (state.trackDrawer && state.result) { renderTrackDrawer(root); return; }
    if (!state.selectedKey || !state.result) { root.innerHTML = ''; return; }
    var r = findRow(state.selectedKey);
    if (!r) { root.innerHTML = ''; return; }

    var kvBase = '<dl class="kv">' +
      '<dt>门店</dt><dd>' + esc(r.store) + (r.storeRaw && r.storeRaw !== r.store ? ' <span style="color:var(--muted)">（原表：' + esc(r.storeRaw) + '）</span>' : '') + '</dd>' +
      '<dt>睿择编码</dt><dd>' + esc(r.code) + '</dd>' +
      (r.leyao ? '<dt>乐药编码</dt><dd>' + esc(r.leyao) + '</dd>' : '') +
      '<dt>规格</dt><dd>' + (r.spec ? esc(r.spec) : '—') + '</dd>' +
      '<dt>生产厂家</dt><dd>' + (r.factory ? esc(r.factory) : '—') + '</dd>' +
      '<dt>仓库</dt><dd>' + (r.wh ? esc(r.wh) : '—') + '</dd>' +
      '<dt>供应路径</dt><dd>' + pathBadge(r.path) + '</dd>' +
    '</dl>';

    var kvJudge = '<dl class="kv">' +
      '<dt>销量档</dt><dd>' + tierBadge(r.tier) + ' ' + esc(calc.TIER_LABEL[r.tier]) + '（近 7 天销量 ' + fmt(r.s7) + '）</dd>' +
      '<dt>紧急度</dt><dd>' + urgencyBadge(r.urgency) + ' ' + esc(calc.URGENCY_LABEL[r.urgency]) + '（可用 ' + fmtDays(r.days) + ' 天）</dd>' +
      '<dt>浙江睿择物流</dt><dd>' + (r.status ? esc(r.status) : '—') + (r.anomaly ? ' ' + badge('b-anom', '物流异常') : '') + '</dd>' +
      (r.total === 0 ? '<dt>库存状态</dt><dd>' + badge('b-p1', '零库存') + '</dd>' : '') +
    '</dl>';

    var steps = [
      '日均销量      = ' + fmt(r.s7) + ' ÷ 7 = ' + calc.round1(r.daily).toLocaleString('zh-CN'),
      '可用天数      = ' + fmt(r.total) + ' ÷ ' + calc.round1(r.daily).toLocaleString('zh-CN') + ' = ' + fmtDays(r.days) + ' 天',
      '20 天预估销量 = round(' + calc.round1(r.daily).toLocaleString('zh-CN') + ' × 20) = ' + fmt(r.v20),
      '20 天缺口     = round(' + fmt(r.total) + ' − ' + fmt(r.v20) + ') = ' + fmt(r.gap20),
      '采用在途      = max(中宝出库记录 ' + fmt(r.zb) + ', 浙江睿择 ' + fmt(r.rz) + ') = ' + fmt(r.transit),
      '在途后可用    = (' + fmt(r.total) + ' + ' + fmt(r.transit) + ') ÷ ' + calc.round1(r.daily).toLocaleString('zh-CN') + ' = ' + fmtDays(r.daysAfter) + ' 天',
      '在途后仍需补  = max(0, round(' + fmt(r.v20) + ' − ' + fmt(r.total) + ' − ' + fmt(r.transit) + ')) = ' + fmt(r.need),
      '补货建议      = ' + calc.adviceText(r)
    ].join('\n');

    var kvLeyao = '';
    if (r.ly) {
      var lyi = r.ly;
      var lyState = '';
      if (lyi.ov === 1) lyState = ' ' + (lyi.ovd > 0 ? badge('b-p1', '已超期 ' + lyi.ovd + ' 天') : badge('b-p2', '今天到期'));
      else if (lyi.eta) lyState = ' ' + badge('b-p3', '未到期');
      kvLeyao = '<div class="dsec"><div class="dsec-title">乐药备货需求</div><dl class="kv">' +
        '<dt>子公司 / 反馈</dt><dd>' + esc(lyi.sub || '—') + ' · ' + esc(lyi.fb || '—') + '</dd>' +
        '<dt>商品编码（乐药内码）</dt><dd>' + esc(lyi.prod || '—') + '</dd>' +
        '<dt>乐药编码</dt><dd>' + esc(lyi.code || '—') + '</dd>' +
        '<dt>预计到货</dt><dd>' + (lyi.eta ? esc(lyi.eta) + lyState : (lyi.etaBad ? '时间无法解析' : '—')) + '</dd>' +
        '<dt>新增备货需求 / 锁库</dt><dd>' + fmt(lyi.demand || 0) + ' 件 · ' + esc(lyi.locked || '—') + '</dd>' +
        (lyi.reqNo || lyi.owner ? '<dt>需求编码 / 负责人</dt><dd>' + esc(lyi.reqNo || '—') + ' · ' + esc(lyi.owner || '—') + '</dd>' : '') +
        '</dl></div>';
    }

    root.innerHTML = '<div class="drawer-mask" data-action="drawer-mask"></div>' +
      '<aside class="drawer" role="dialog" aria-modal="true" aria-labelledby="drawer-title" tabindex="-1">' +
        '<div class="drawer-head">' +
          '<div><h2 id="drawer-title">' + esc(r.name) + '</h2>' +
          '<div class="dsub">' + esc(r.store) + ' · ' + esc(r.code) + ' · ' + fmt(r.need) + ' 件仍需补</div></div>' +
          '<button type="button" class="icon-btn" data-action="close-drawer" aria-label="关闭明细">×</button>' +
        '</div>' +
        '<div class="drawer-body">' +
          '<div class="dsec"><div class="dsec-title">基础信息</div>' + kvBase + '</div>' +
          '<div class="dsec"><div class="dsec-title">判定</div>' + kvJudge + '</div>' +
          kvLeyao +
          '<div class="dsec"><div class="dsec-title">计算过程</div><div class="calc-step">' + esc(steps) + '</div></div>' +
          '<p class="note-line">中宝在途只取「中宝出库记录」文件（运输中 / 配送中 / 已下发），不使用日销售备货表内的中宝在途列。</p>' +
          '<p class="note-line">缺口反映的是仓库断货风险：总库存不足以覆盖 20 天预估销量，订单会落到云仓。在途不抵缺口，只用于计算「在途后仍需补」。</p>' +
        '</div>' +
      '</aside>';
  }

  function renderTrackDrawer(root) {
    var td = state.trackDrawer;
    if (!td || !state.result) { root.innerHTML = ''; return; }
    if (td.kind === 'rz') {
      var arr = state.result.rzOverdue || [];
      var r = null;
      for (var i = 0; i < arr.length; i++) if (arr[i].store + '|' + arr[i].code === td.key) { r = arr[i]; break; }
      if (!r) { root.innerHTML = ''; return; }
      var oldest = r.oldest || {};
      var limit = (state.result.meta && state.result.meta.rzLimitDays) || 5;
      var nos = (r.nos || []).map(function (n) {
        return '<tr><td><span class="mono">' + esc(n.no) + '</span></td><td>' + esc(n.st || '—') + '</td><td>' + esc(n.date || '无业务日期') + '</td>' +
          '<td class="num">' + (n.age != null ? fmt(n.age) + ' 天' : '—') + '</td><td>' + (n.over ? badge('b-p1', '超 ' + limit + ' 天') : badge('b-ok', '正常')) + '</td></tr>';
      }).join('');
      root.innerHTML = '<div class="drawer-mask" data-action="drawer-mask"></div>' +
        '<aside class="drawer" role="dialog" aria-modal="true" aria-labelledby="drawer-title" tabindex="-1">' +
          '<div class="drawer-head"><div><h2 id="drawer-title">' + esc(r.name) + '</h2>' +
            '<div class="dsub">' + esc(r.store) + ' · ' + esc(r.code) + ' · 最老超期 ' + fmt(r.maxAge) + ' 天</div></div>' +
            '<button type="button" class="icon-btn" data-action="close-drawer" aria-label="关闭明细">×</button></div>' +
          '<div class="drawer-body">' +
            '<div class="dsec"><div class="dsec-title">基础信息</div><dl class="kv">' +
              '<dt>门店</dt><dd>' + esc(r.store) + '</dd>' +
              '<dt>睿择编码</dt><dd>' + esc(r.code) + '</dd>' +
              (r.leyao ? '<dt>乐药编码</dt><dd>' + esc(r.leyao) + '</dd>' : '') +
              '<dt>规格</dt><dd>' + (r.spec ? esc(r.spec) : '—') + '</dd>' +
              '<dt>生产厂家</dt><dd>' + (r.factory ? esc(r.factory) : '—') + '</dd>' +
              '<dt>供应路径</dt><dd>' + pathBadge(r.path) + '</dd>' +
              '<dt>浙江睿择在途</dt><dd>' + fmt(r.rzQty) + ' 件（' + r.totalNos + ' 个物流单号，超期 ' + r.overNos + ' 个）</dd>' +
              '<dt>当前缺口</dt><dd>' + (r.isGap ? '是 · 仍需补 <b>' + fmt(r.need) + '</b> 件（总库存 ' + fmt(r.total) + '，可用 ' + fmtDays(r.days) + ' 天）' : '否（当前不在缺口行）') + '</dd>' +
            '</dl></div>' +
            '<div class="dsec"><div class="dsec-title">物流单号明细（业务日期来自中宝出库记录）</div>' +
              '<div class="tbl-wrap"><table class="tbl"><thead><tr><th>物流单号</th><th>状态</th><th>业务日期</th><th class="num">在途天数</th><th>判定</th></tr></thead><tbody>' + nos + '</tbody></table></div></div>' +
            '<p class="note-line">最老单号 ' + esc(oldest.no || '—') + '（' + esc(oldest.st || '—') + '），' + esc(oldest.date || '无业务日期') + ' 发出 → 基准日 ' + esc(state.asof) + ' 已 ' + fmt(r.maxAge) + ' 天。浙江睿择在途正常 4–5 天可到，超过 ' + limit + ' 天未到列入预警。</p>' +
          '</div>' +
        '</aside>';
      return;
    }
    if (td.kind === 'ly') {
      var arr2 = state.result.lyaoOverdue || [];
      var r2 = null;
      for (var j = 0; j < arr2.length; j++) if (arr2[j].store + '|' + arr2[j].code === td.key) { r2 = arr2[j]; break; }
      if (!r2) { root.innerHTML = ''; return; }
      var ly = r2.ly || {};
      var kvLy = '<dl class="kv">' +
        '<dt>门店</dt><dd>' + esc(r2.store) + '（' + esc(ly.sub || '—') + '）</dd>' +
        '<dt>商品</dt><dd>' + esc(r2.name) + '</dd>' +
        '<dt>规格</dt><dd>' + (r2.spec ? esc(r2.spec) : '—') + '</dd>' +
        '<dt>生产厂家</dt><dd>' + (r2.factory ? esc(r2.factory) : '—') + '</dd>' +
        '<dt>睿择编码</dt><dd>' + esc(r2.code) + '</dd>' +
        '<dt>商品编码（乐药内码）</dt><dd><b>' + esc(ly.prod || '—') + '</b></dd>' +
        '<dt>乐药编码</dt><dd>' + esc(ly.code || '—') + '</dd>' +
        '<dt>需求编码</dt><dd>' + esc(ly.reqNo || '—') + '</dd>' +
        '<dt>品种负责人</dt><dd>' + esc(ly.owner || '—') + '</dd>' +
      '</dl>';
      var kvLy2 = '<dl class="kv">' +
        '<dt>备货反馈</dt><dd>' + esc(ly.fb || '—') + '</dd>' +
        '<dt>预计到货时间</dt><dd>' + esc(ly.eta || '—') + ' ' + lyBadge(r2) + '</dd>' +
        '<dt>新增备货需求</dt><dd>' + fmt(ly.demand || 0) + ' 件</dd>' +
        '<dt>是否已锁库</dt><dd>' + esc(ly.locked || '—') + '</dd>' +
        '<dt>提报时间</dt><dd>' + esc(ly.reqTime || '—') + '</dd>' +
        (ly.remark ? '<dt>备注</dt><dd>' + esc(ly.remark) + '</dd>' : '') +
        '<dt>当前总库存</dt><dd>' + fmt(r2.total) + '</dd>' +
        '<dt>近 7 天销量 / 日均</dt><dd>' + fmt(r2.s7) + ' / ' + calc.round1(r2.daily).toLocaleString('zh-CN') + '</dd>' +
        '<dt>可用天数 / 20 天缺口</dt><dd>' + fmtDays(r2.days) + ' 天 / ' + fmt(r2.gap20) + ' 件</dd>' +
        '<dt>采用在途 / 仍需补</dt><dd>' + fmt(r2.transit) + ' / <b>' + fmt(r2.need) + '</b> 件</dd>' +
      '</dl>';
      root.innerHTML = '<div class="drawer-mask" data-action="drawer-mask"></div>' +
        '<aside class="drawer" role="dialog" aria-modal="true" aria-labelledby="drawer-title" tabindex="-1">' +
          '<div class="drawer-head"><div><h2 id="drawer-title">' + esc(r2.name) + '</h2>' +
            '<div class="dsub">' + esc(r2.store) + ' · ' + esc(r2.code) + ' · 仍需补 ' + fmt(r2.need) + ' 件</div></div>' +
            '<button type="button" class="icon-btn" data-action="close-drawer" aria-label="关闭明细">×</button></div>' +
          '<div class="drawer-body">' +
            '<div class="dsec"><div class="dsec-title">乐药备货需求</div>' + kvLy + '</div>' +
            '<div class="dsec"><div class="dsec-title">当前缺口与到货判定</div>' + kvLy2 + '</div>' +
            '<p class="note-line">到期未到 = 乐药备货需求清单中 备货反馈=可备货、预计到货时间 ≤ 基准日（' + esc(state.asof) + '），且当前仍在乐药仓配缺口行。' + (ly.ovd > 0 ? ' 已超期 ' + fmt(ly.ovd) + ' 天（预计 ' + esc(ly.eta) + ' 到货）。' : ' 今天（' + esc(ly.eta) + '）到期。') + '</p>' +
          '</div>' +
        '</aside>';
      return;
    }
    root.innerHTML = '';
  }

  /* ---------- AI 模态 ---------- */

  function renderModal() {
    var root = document.getElementById('modal-root');
    if (!root) return;
    if (!state.ai.open) { root.innerHTML = ''; return; }
    var ai = state.ai;
    var body;
    if (ai.status === 'loading') {
      body = '<div class="ai-loading"><span class="spinner"></span><span>正在生成晨会摘要草稿…（通常 10–30 秒）</span></div>';
    } else if (ai.status === 'error') {
      body = '<div class="ai-error" role="alert">生成失败：' + esc(ai.error) + '</div>' +
        (ai.text ? '<div class="ai-partial-note">' + esc(ai.partialNote || '以下是模型返回的部分内容，可能不完整。') + '</div><textarea class="ai-textarea" id="ai-textarea" readonly>' + esc(ai.text) + '</textarea>' : '');
    } else if (ai.status === 'done') {
      body = (ai.truncated ? '<div class="ai-partial-note">模型输出达到长度上限，摘要可能不完整，请检查后使用。</div>' : '') +
        '<textarea class="ai-textarea" id="ai-textarea" spellcheck="false">' + esc(ai.text) + '</textarea>';
    } else {
      body = '<div class="ai-loading"><span>点击「生成摘要」开始。</span></div>';
    }
    root.innerHTML = '<div class="modal-mask" data-action="modal-mask">' +
      '<div class="modal" role="dialog" aria-modal="true" aria-labelledby="ai-title" tabindex="-1">' +
        '<div class="modal-head"><div><h2 id="ai-title">晨会摘要草稿</h2>' +
          '<div class="msub">根据当前汇总指标与重点品种生成，草稿请核对后再使用。</div></div>' +
          '<button type="button" class="icon-btn" data-action="close-modal" aria-label="关闭摘要">×</button></div>' +
        '<div class="modal-body">' +
          '<p class="ai-privacy">生成摘要会把当前汇总指标与重点品种（最多 20 条，不含全量明细）发送给当前 NewMax 配置的文本模型，可能产生费用。结果只是草稿，不会自动写入任何数据。</p>' +
          body +
        '</div>' +
        '<div class="modal-foot"><span class="mf-note">' + (ai.model ? '模型：' + esc(ai.model) : '') + '</span>' +
          '<span class="snap-actions">' +
            (ai.status === 'done' ? '<button type="button" class="btn" data-action="ai-copy" data-fid="btn-ai-copy">复制全文</button>' : '') +
            (ai.status === 'error' ? '<button type="button" class="btn" data-action="ai-retry" data-fid="btn-ai-retry">重新生成</button>' : '') +
            '<button type="button" class="btn" data-action="close-modal" data-fid="btn-ai-close">关闭</button>' +
          '</span></div>' +
      '</div>' +
    '</div>';
    var m = root.querySelector('.modal');
    if (m && m.focus && !root.contains(document.activeElement)) m.focus();
  }

  /* ---------------- 事件 ---------------- */

  document.addEventListener('click', function (e) {
    var el = e.target.closest ? e.target.closest('[data-action]') : null;
    if (!el) return;
    var act = el.getAttribute('data-action');
    var val = el.getAttribute('data-val');
    var id = el.getAttribute('data-id');
    switch (act) {
      case 'pick-files':
        if (!state.busy) document.getElementById('file-input').click();
        break;
      case 'load-example':
        loadExample();
        break;
      case 'set-tab':
        state.view = el.getAttribute('data-tab');
        state.selectedKey = null;
        state.trackDrawer = null;
        state.trackFocus = '';
        render();
        break;
      case 'goto-track':
        state.view = 'track';
        state.trackFocus = el.getAttribute('data-tab') || '';
        state.selectedKey = null;
        state.trackDrawer = null;
        render();
        break;
      case 'chip-rz-age':
        state.trackFilters.rzAge = val || '';
        updateTrackResults('rz');
        break;
      case 'chip-ly-status':
        state.trackFilters.lyStatus = val || '';
        updateTrackResults('ly');
        break;
      case 'clear-rz-filter':
        state.trackFilters.rzStore = ''; state.trackFilters.rzAge = ''; state.trackFilters.rzGapOnly = false; state.trackFilters.rzQ = '';
        render();
        break;
      case 'clear-ly-filter':
        state.trackFilters.lySub = ''; state.trackFilters.lyStatus = ''; state.trackFilters.lyQ = '';
        render();
        break;
      case 'open-track':
        openTrackRow(el.getAttribute('data-kind'), el.getAttribute('data-key'));
        break;
      case 'export-rz-track':
        exportTrack('rz');
        break;
      case 'export-ly-track':
        exportTrack('leyao');
        break;
      case 'export-all':
        exportXlsx('all');
        break;
      case 'export-key':
        exportXlsx('key');
        break;
      case 'save-snap':
        saveSnapshot();
        break;
      case 'ai-open':
        openAiModal();
        break;
      case 'open-row':
        openRow(el.getAttribute('data-key'));
        break;
      case 'close-drawer':
        closeDrawer();
        break;
      case 'drawer-mask':
        if (e.target === el) closeDrawer();
        break;
      case 'chip-tier':
        state.filters.tier = val || '';
        render();
        break;
      case 'chip-urgency':
        state.filters.urgency = val || '';
        render();
        break;
      case 'chip-path':
        state.filters.path = val || '';
        render();
        break;
      case 'clear-filters':
        resetFilters();
        render();
        break;
      case 'compare':
        startCompare(id);
        break;
      case 'clear-compare':
        state.compareId = null;
        state.compareSnap = null;
        state.compareError = null;
        render();
        break;
      case 'ask-delete':
        state.pendingDelete = id;
        render();
        break;
      case 'delete-snap':
        if (state.pendingDelete === id) deleteSnapshot(id);
        else { state.pendingDelete = id; render(); }
        break;
      case 'notice-close':
        state.notice = null;
        render();
        break;
      case 'close-modal':
        closeAiModal();
        break;
      case 'modal-mask':
        if (e.target === el) closeAiModal();
        break;
      case 'ai-retry':
        generateSummary();
        break;
      case 'ai-copy':
        copyAiText();
        break;
      case 'copy-export-path':
        if (state.lastExport) {
          var ep = state.lastExport.xlsPath || state.lastExport.csvPath;
          if (ep) copyText(ep, '已复制导出文件路径');
        }
        break;
      default:
        break;
    }
  });

  document.addEventListener('change', function (e) {
    var t = e.target;
    if (!t) return;
    if (t.id === 'asof-input') {
      var v = /^\d{4}-\d{2}-\d{2}$/.test(t.value) ? t.value : todayISO();
      state.asof = v;
      if (state.result) {
        if (state.raw) {
          var recomputed = calc.compute({
            baseRows: state.raw.baseRows, zbRows: state.raw.zbRows, ruizeRows: state.raw.ruizeRows, leyaoRows: state.raw.leyaoRows, asof: v
          });
          if (recomputed.ok) {
            var keepFiles = state.files, keepSource = state.source;
            applyResult(recomputed, { source: keepSource, files: keepFiles });
            toast('已按基准日 ' + v + ' 重算超期天数');
            render();
            return;
          }
        }
        state.result.meta.asof = v;
        state.notice = { kind: 'info', text: '已更新基准日；当前结果是上次导入时保存的，超期天数仍按原基准日计算。如需按新基准日重算，请重新导入数据。' };
        persistCurrent();
      }
      render();
    } else if (t.id === 'store-select') {
      state.filters.store = t.value;
      render();
    } else if (t.id === 'rz-store-select') {
      state.trackFilters.rzStore = t.value;
      updateTrackResults('rz');
    } else if (t.id === 'ly-sub-select') {
      state.trackFilters.lySub = t.value;
      updateTrackResults('ly');
    } else if (t.id === 'sort-select') {
      state.sort = t.value;
      updateFullResults();
    } else if (t.getAttribute && t.getAttribute('data-fid') === 'chk-no-transit') {
      state.filters.noTransit = !!t.checked;
      render();
    } else if (t.getAttribute && t.getAttribute('data-fid') === 'chk-rz-gap') {
      state.trackFilters.rzGapOnly = !!t.checked;
      updateTrackResults('rz');
    }
  });

  document.addEventListener('input', function (e) {
    var t = e.target;
    if (t && t.id === 'q-input') {
      state.filters.q = t.value;
      updateFullResults();
    } else if (t && t.id === 'rz-q-input') {
      state.trackFilters.rzQ = t.value;
      updateTrackResults('rz');
    } else if (t && t.id === 'ly-q-input') {
      state.trackFilters.lyQ = t.value;
      updateTrackResults('ly');
    }
  });

  document.addEventListener('keydown', function (e) {
    if (e.key === 'Escape') {
      if (state.ai.open) { closeAiModal(); return; }
      if (state.selectedKey || state.trackDrawer) { closeDrawer(); return; }
    }
    if (e.key === 'Enter' || e.key === ' ') {
      var tr = e.target && e.target.closest ? e.target.closest('tr[data-action="open-row"], tr[data-action="open-track"]') : null;
      if (tr && e.target === tr) {
        e.preventDefault();
        if (tr.getAttribute('data-action') === 'open-track') openTrackRow(tr.getAttribute('data-kind'), tr.getAttribute('data-key'));
        else openRow(tr.getAttribute('data-key'));
      }
    }
  });

  // 文件输入
  var fileInput = document.getElementById('file-input');
  if (fileInput) {
    fileInput.addEventListener('change', function () {
      var files = fileInput.files ? Array.prototype.slice.call(fileInput.files) : [];
      fileInput.value = '';
      if (files.length) handleFiles(files);
    });
  }

  // 拖放
  document.addEventListener('dragover', function (e) {
    if (e.dataTransfer && Array.prototype.indexOf.call(e.dataTransfer.types || [], 'Files') >= 0) {
      e.preventDefault();
      var dz = document.getElementById('dropzone');
      if (dz) dz.classList.add('dragging');
    }
  });
  document.addEventListener('dragleave', function (e) {
    if (e.relatedTarget === null) {
      var dz = document.getElementById('dropzone');
      if (dz) dz.classList.remove('dragging');
    }
  });
  document.addEventListener('drop', function (e) {
    e.preventDefault();
    var dz = document.getElementById('dropzone');
    if (dz) dz.classList.remove('dragging');
    if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length) handleFiles(e.dataTransfer.files);
  });

  /* ---------------- 启动 ---------------- */

  async function loadCurrent() {
    if (!sdk || !sdk.data) return;
    try {
      var saved = await sdk.data.get('current');
      if (saved && saved.rows && saved.rows.length) {
        var res = calc.hydrate(saved);
        if (res) {
          state.result = res;
          state.source = (res.meta && res.meta.source) || 'restored';
          state.files = (res.meta && res.meta.files) || { base: '', zb: '', ruize: '' };
          if (res.meta && res.meta.asof) state.asof = res.meta.asof;
        }
      }
    } catch (e) { /* 恢复失败时保持空状态 */ }
  }

  async function loadSnapshots() {
    if (!sdk || !sdk.data) return;
    try {
      var idx = await sdk.data.get('snapshots:index');
      if (Array.isArray(idx)) state.snapshots = idx;
    } catch (e) { /* ignore */ }
  }

  async function init() {
    state.asof = todayISO();
    try {
      if (sdk && sdk.app && typeof sdk.app.getBootstrap === 'function') {
        var b = await sdk.app.getBootstrap();
        state.boot = b;
        if (b && b.name) {
          document.getElementById('brand-name').textContent = b.name;
          document.title = b.name;
        }
        if (b && b.iconUrl) {
          var mark = document.getElementById('brand-mark');
          if (mark) mark.innerHTML = '<img src="' + esc(b.iconUrl) + '" alt="" style="width:100%;height:100%;object-fit:cover;border-radius:8px">';
        }
      }
    } catch (e) { /* 使用默认品牌 */ }

    await loadCurrent();
    await loadSnapshots();

    try {
      if (sdk && sdk.app && typeof sdk.app.onChanged === 'function') {
        sdk.app.onChanged(function (b) {
          if (b && b.name) {
            document.getElementById('brand-name').textContent = b.name;
            document.title = b.name;
          }
        });
      }
    } catch (e) { /* ignore */ }

    render();
  }

  init();
})();

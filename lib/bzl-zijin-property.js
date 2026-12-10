/* bzl-zijin-property.js -- DMSeek ⑦ 财产结构归集 第一阶段（C2C3-DMSEEK 新功能轮，ZJ 路）。
 *
 * 架构：一个分发器 + 8 个薄解析器 + 一个公共财产记录归一化器
 * （类比 bzl-zijin.js 的 normTxn；金额/日期解析共用其 parseAmount /
 * parseDate 语义，本模块自带等价实现，不依赖加载顺序，node 单测可直跑）。
 * bzl-zijin.js 只加分发 hook（parseOneFile 内懒取本模块），绝不在
 * IIFE 顶层引用（本模块在 boot 顺序里排在 zijin.js 之后）。
 *
 * 8 类（前 6 类出自 DMSeek 可行性评估原文，后 2 类按派出所常见调证补充）：
 *   1 证券持仓 2 保险保单 3 金融理财 4 税务缴纳
 *   5 不动产登记 6 市场主体登记 7 银行存款（定期存单/大额存单） 8 车辆登记。
 * 估值口径 = 文书所载金额（登记价/持有市值以文书为准，汇总表里标注
 * “按文书所载金额汇总”）；“财产收入不匹配”疑点规则不在本轮。
 *
 * 格式不符必须明确报“格式不识别”，绝不静默错解析：表头匹配不上
 * 任何一类、或匹配上表头但 0 行有效数据，均返回 {error:'格式不识别：…'}。
 * 每类解析器 = 表头/关键字段定位 + 行映射 + 归一化；期望表头见下
 * PROPERTY_KINDS（每类列出“必须命中”的关键列：标识列 + 金额列，
 * 其余列缺失时留空，不拦）。
 *
 * 对外接口（window.__bzlZijinProperty）：KINDS / looksLikePropertyFile /
 * detectKindFromHeaders / parsePropertyText / parsePropertyRows /
 * parsePropertyFile / normalizeAsset / arm（幂等，无事可绑，返回 true）。
 */
(function () {
  'use strict';

  /* ---------- 小工具（与 bzl-zijin.js 同语义的本地副本，不依赖加载顺序） ---------- */
  function parseAmount(s) {
    if (s == null) return null;
    s = String(s).trim();
    if (!s || s === '--' || s === '-') return null;
    var neg = false;
    if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
    if (/^-/.test(s)) { neg = true; s = s.slice(1); }
    else if (/-$/.test(s)) { neg = true; s = s.slice(0, -1); }
    s = s.replace(/[¥￥元,\s]/g, '');
    if (!/^\d+(\.\d{1,4})?$/.test(s)) return null;
    var v = parseFloat(s);
    if (!isFinite(v)) return null;
    v = Math.round(v * 100) / 100;
    return neg ? -v : v;
  }
  function normYMD(y, mo, d) {
    if (y < 1900 || y > 2100 || mo < 1 || mo > 12 || d < 1 || d > 31) return '';
    function p(n) { return (n < 10 ? '0' : '') + n; }
    return y + '-' + p(mo) + '-' + p(d);
  }
  function parseDate(s) {
    if (s == null) return '';
    s = String(s).trim();
    if (!s) return '';
    var m;
    m = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/.exec(s);
    if (m) return normYMD(+m[1], +m[2], +m[3]);
    m = /^(\d{4})年(\d{1,2})月(\d{1,2})日/.exec(s);
    if (m) return normYMD(+m[1], +m[2], +m[3]);
    m = /^(\d{4})(\d{2})(\d{2})/.exec(s);
    if (m) return normYMD(+m[1], +m[2], +m[3]);
    m = /^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/.exec(s);
    if (m) { var y = +m[3]; if (y < 100) y += 2000; return normYMD(y, +m[1], +m[2]); }
    if (/^\d{5}$/.test(s)) {
      var serial = +s;
      if (serial >= 30000 && serial <= 60000) {
        var base = Date.UTC(1899, 11, 30) + serial * 86400000;
        var d = new Date(base);
        return normYMD(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate());
      }
    }
    return '';
  }
  function parseCSV(text) {
    var rows = [], row = [], cur = '', inQ = false;
    for (var i = 0; i < text.length; i++) {
      var c = text[i];
      if (inQ) {
        if (c === '"') {
          if (text[i + 1] === '"') { cur += '"'; i++; }
          else inQ = false;
        } else cur += c;
      } else if (c === '"') inQ = true;
      else if (c === ',') { row.push(cur); cur = ''; }
      else if (c === '\r') {
        if (text[i + 1] === '\n') i++;
        row.push(cur); cur = ''; rows.push(row); row = [];
      } else if (c === '\n') { row.push(cur); cur = ''; rows.push(row); row = []; }
      else cur += c;
    }
    if (cur !== '' || row.length) { row.push(cur); rows.push(row); }
    if (rows.length && rows[0].length) rows[0][0] = String(rows[0][0]).replace(/^\uFEFF/, '');
    return rows.filter(function (r) {
      for (var k = 0; k < r.length; k++) if (String(r[k]).trim() !== '') return true;
      return false;
    });
  }
  function arrayBufferToText(buf) {
    var bytes = new Uint8Array(buf);
    var text;
    if (bytes[0] === 0xEF && bytes[1] === 0xBB && bytes[2] === 0xBF)
      text = new TextDecoder('utf-8').decode(buf.slice(3));
    else if (bytes[0] === 0xFF && bytes[1] === 0xFE)
      text = new TextDecoder('utf-16le').decode(buf);
    else {
      text = new TextDecoder('utf-8').decode(buf);
      var bad = 0, lim = Math.min(text.length, 5000);
      for (var i = 0; i < lim; i++) if (text.charCodeAt(i) === 0xFFFD) bad++;
      if (bad > 10) {
        try { text = new TextDecoder('gbk').decode(buf); } catch (e) {}
      }
    }
    return text;
  }

  /* ---------- 8 类定义 ----------
   * cols：每列一组“命中词”（表头含任一词即命中该列）。required：解析
   * 一行必须同时命中的列（标识列 + 金额列；其余列缺失留空）。
   * keywords：文件名关键词（分发 hook 用）。 */
  var PROPERTY_KINDS = [
    { id: 'securities', label: '证券持仓', keywords: ['证券', '持仓', '股票'],
      cols: { identifier: ['证券代码', '股票代码'], itemName: ['证券名称', '股票名称'],
        holder: ['持有人', '股东', '姓名', '账户名称'], amount: ['持仓市值', '市值', '持有市值'],
        acquiredDate: ['买入日期', '持仓日期', '交易日期', '日期'] },
      required: ['identifier', 'amount'], note: '期望表头：证券代码、证券名称、持有数量、持仓市值' },
    { id: 'insurance', label: '保险保单', keywords: ['保险', '保单'],
      cols: { identifier: ['保单号', '保险单号', '合同号'], itemName: ['险种', '产品名称', '保险名称'],
        holder: ['投保人', '被保险人', '姓名'], amount: ['保险金额', '保额', '基本保额'],
        acquiredDate: ['生效日期', '承保日期', '投保日期', '日期'] },
      required: ['identifier', 'amount'], note: '期望表头：保单号、投保人、险种、保险金额' },
    { id: 'wealth', label: '金融理财', keywords: ['理财', '基金', '信托'],
      cols: { identifier: ['产品代码', '产品编号', '合同号', '账号'], itemName: ['产品名称', '理财产品', '基金名称'],
        holder: ['持有人', '客户姓名', '姓名'], amount: ['持有金额', '投资金额', '持有份额', '市值'],
        acquiredDate: ['购买日期', '成立日期', '起息日', '日期'] },
      required: ['identifier', 'amount'], note: '期望表头：产品名称、持有金额、购买日期' },
    { id: 'tax', label: '税务缴纳', keywords: ['税务', '纳税', '完税'],
      cols: { identifier: ['完税证明号', '凭证号', '申报号', '税票号'], itemName: ['税种', '征收项目'],
        holder: ['纳税人', '纳税人名称', '姓名'], amount: ['实缴税额', '应纳税额', '税额', '缴纳金额'],
        acquiredDate: ['缴税日期', '税款所属期', '入库日期', '日期'] },
      required: ['identifier', 'amount'], note: '期望表头：纳税人、税种、实缴税额、缴税日期' },
    { id: 'realestate', label: '不动产登记', keywords: ['不动产', '房产', '房屋'],
      cols: { identifier: ['不动产权证号', '证书号', '权证号', '不动产单元号'], itemName: ['坐落', '地址', '房屋坐落'],
        holder: ['权利人', '产权人', '姓名'], amount: ['登记价', '成交价', '评估价', '金额'],
        acquiredDate: ['登记日期', '发证日期', '交易日期', '日期'] },
      required: ['identifier', 'amount'], note: '期望表头：不动产权证号、权利人、坐落、登记价' },
    { id: 'business', label: '市场主体登记', keywords: ['市场主体', '工商', '企业登记', '营业执照'],
      cols: { identifier: ['统一社会信用代码', '注册号', '信用代码'], itemName: ['企业名称', '名称', '主体名称'],
        holder: ['法定代表人', '负责人', '经营者'], amount: ['注册资本', '认缴出资额', '注册资金'],
        acquiredDate: ['成立日期', '注册日期', '核准日期', '日期'] },
      required: ['identifier', 'itemName'], note: '期望表头：统一社会信用代码、企业名称、法定代表人、注册资本' },
    { id: 'deposit', label: '银行存款', keywords: ['存单', '存款', '大额存单'],
      cols: { identifier: ['存单号', '账号', '卡号', '存款账号'], itemName: ['存款种类', '产品名称', '存期'],
        holder: ['户名', '存款人', '姓名'], amount: ['存款金额', '存单金额', '本金', '金额'],
        acquiredDate: ['存入日期', '开户日期', '起存日', '到期日', '日期'] },
      required: ['identifier', 'amount'], note: '期望表头：存单号、户名、存款金额、存入日期' },
    { id: 'vehicle', label: '车辆登记', keywords: ['车辆', '机动车', '车牌'],
      cols: { identifier: ['车牌号', '号牌号码', '车牌'], itemName: ['品牌型号', '车辆品牌', '厂牌型号'],
        holder: ['所有人', '车主', '姓名'], amount: ['购置价', '发票价', '登记价', '金额'],
        acquiredDate: ['登记日期', '初次登记日期', '注册登记日期', '日期'] },
      required: ['identifier', 'itemName'], note: '期望表头：车牌号、所有人、品牌型号、登记日期' }
  ];
  function kindById(id) {
    for (var i = 0; i < PROPERTY_KINDS.length; i++)
      if (PROPERTY_KINDS[i].id === id) return PROPERTY_KINDS[i];
    return null;
  }
  function kindLabel(id) {
    var k = kindById(id);
    return k ? k.label : String(id || '');
  }

  /* 文件名是否像财产文书（分发 hook 第一道门；表头是第二道门）。 */
  function looksLikePropertyFile(name) {
    var n = String(name || '');
    for (var i = 0; i < PROPERTY_KINDS.length; i++) {
      var kws = PROPERTY_KINDS[i].keywords;
      for (var j = 0; j < kws.length; j++) if (n.indexOf(kws[j]) >= 0) return true;
    }
    return /财产/.test(n);
  }

  /* 表头定位：返回 {kindId, cols:{列名:下标}} 或 null。判定：某类的
   * required 列全部命中才算该类；多类同时命中取命中列数最多的。 */
  function detectKindFromHeaders(header) {
    header = (header || []).map(function (c) { return String(c == null ? '' : c).trim(); });
    var best = null, bestScore = -1;
    PROPERTY_KINDS.forEach(function (kind) {
      var cols = {}, ok = true, score = 0;
      Object.keys(kind.cols).forEach(function (field) {
        var idx = -1;
        var words = kind.cols[field];
        for (var w = 0; w < words.length && idx < 0; w++) {
          for (var i = 0; i < header.length; i++) {
            if (header[i] && header[i].indexOf(words[w]) >= 0) { idx = i; break; }
          }
        }
        cols[field] = idx;
        if (idx >= 0) score++;
      });
      kind.required.forEach(function (f) { if (cols[f] < 0) ok = false; });
      if (ok && score > bestScore) { bestScore = score; best = { kindId: kind.id, cols: cols }; }
    });
    return best;
  }

  /* 归一化器（类比 normTxn）：金额存元（2 位小数）；日期只取 YYYY-MM-DD。 */
  function normalizeAsset(a) {
    a = a || {};
    var amt = parseFloat(a.amount);
    if (!isFinite(amt)) amt = 0;
    return {
      kind: String(a.kind || ''), holder: String(a.holder || ''),
      itemName: String(a.itemName || ''), identifier: String(a.identifier || ''),
      amount: Math.round(Math.abs(amt) * 100) / 100,
      acquiredDate: String(parseDate(a.acquiredDate || '') || ''),
      source: String(a.source || ''), fileName: String(a.fileName || ''),
      fileLine: +a.fileLine || 0
    };
  }

  /* 行映射：rows 为二维数组（含表头行，headerIdx 为表头下标）。
   * 返回 {assets, skipped, errors}；表头不匹配返回 {error}。 */
  function parsePropertyRows(rows, headerIdx, fileName) {
    rows = rows || [];
    if (!rows.length) return { error: '格式不识别：文件为空或无法解析' };
    var hi = (typeof headerIdx === 'number' && headerIdx >= 0) ? headerIdx : 0;
    /* 表头行自动定位：前 30 行内找能定类的行（账单说明行在前，容忍）。 */
    var det = null, detIdx = hi;
    if (typeof headerIdx !== 'number' || headerIdx < 0) {
      for (var s = 0; s < Math.min(rows.length, 30); s++) {
        var d = detectKindFromHeaders(rows[s]);
        if (d) { det = d; detIdx = s; break; }
      }
      if (!det) return { error: '格式不识别：表头与 8 类财产文书（证券持仓/保险保单/金融理财/税务缴纳/不动产登记/市场主体登记/银行存款/车辆登记）均不匹配' };
    } else {
      det = detectKindFromHeaders(rows[hi]);
      if (!det) return { error: '格式不识别：表头与 8 类财产文书（证券持仓/保险保单/金融理财/税务缴纳/不动产登记/市场主体登记/银行存款/车辆登记）均不匹配' };
    }
    var kind = kindById(det.kindId);
    var cols = det.cols;
    var assets = [], skipped = 0, errors = [];
    function get(r, ci) { return ci >= 0 && ci < r.length ? String(r[ci] == null ? '' : r[ci]).trim() : ''; }
    for (var i = detIdx + 1; i < rows.length; i++) {
      var r = rows[i];
      if (!r || !r.length) continue;
      var allEmpty = true;
      r.forEach(function (c) { if (String(c == null ? '' : c).trim() !== '') allEmpty = false; });
      if (allEmpty) continue;
      var identifier = get(r, cols.identifier);
      var itemName = get(r, cols.itemName);
      var holder = get(r, cols.holder);
      var amtRaw = get(r, cols.amount);
      var amount = parseAmount(amtRaw);
      var dateRaw = get(r, cols.acquiredDate);
      /* required 列缺失的行跳过（记入 skipped，不静默编造）。 */
      var missing = false;
      kind.required.forEach(function (f) {
        if (f === 'identifier' && !identifier) missing = true;
        if (f === 'itemName' && !itemName) missing = true;
        if (f === 'amount' && (amount == null || amount === 0)) missing = true;
      });
      if (missing) {
        skipped++;
        if (errors.length < 5)
          errors.push('第 ' + (i + 1) + ' 行：缺少' + kind.required.join('/') + '（标识或金额无法解析），已跳过');
        continue;
      }
      assets.push(normalizeAsset({
        kind: kind.id, holder: holder, itemName: itemName, identifier: identifier,
        amount: amount == null ? 0 : amount, acquiredDate: dateRaw,
        source: 'property', fileName: fileName || '', fileLine: i + 1
      }));
    }
    if (!assets.length)
      return { error: '格式不识别：表头为“' + kind.label + '”，但 0 行有效数据（标识/金额列均无法解析）', assets: [], skipped: skipped, errors: errors };
    return { kind: kind.id, kindLabel: kind.label, assets: assets, skipped: skipped, errors: errors, rows: rows.length };
  }

  /* 文本（CSV）入口：返回 {kind, assets, skipped, errors} 或 {error}。 */
  function parsePropertyText(text, fileName) {
    var rows = parseCSV(String(text || ''));
    if (!rows.length) return { error: '格式不识别：文件为空或无法解析' };
    return parsePropertyRows(rows, -1, fileName || '');
  }

  /* 单文件分发：CSV 走文本解析；XLSX 走 window.XLSX（未加载则明确报错）；
   * 其他扩展名直接报格式不识别。返回 Promise（与 bzl-zijin.js parseOneFile 同款）。 */
  function parsePropertyFile(name, arrayBuffer) {
    var lower = String(name || '').toLowerCase();
    if (/\.csv$/.test(lower)) {
      try {
        var text = arrayBufferToText(arrayBuffer);
        return Promise.resolve(parsePropertyText(text, name));
      } catch (e) {
        return Promise.resolve({ error: '格式不识别：读取文件失败：' + (e && e.message ? e.message : e) });
      }
    }
    if (/\.xlsx?$/.test(lower)) {
      if (typeof window === 'undefined' || typeof window.XLSX === 'undefined' || !window.XLSX.read)
        return Promise.resolve({ error: '格式不识别：Excel 解析库未加载（vendor/xlsx.full.min.js），请重装本版本' });
      var wb;
      try { wb = window.XLSX.read(arrayBuffer, { type: 'array' }); }
      catch (e) { return Promise.resolve({ error: '格式不识别：Excel 文件无法打开：' + (e && e.message ? e.message : e) }); }
      if (!wb || !wb.SheetNames || !wb.SheetNames.length)
        return Promise.resolve({ error: '格式不识别：Excel 文件中没有工作表' });
      var ws = wb.Sheets[wb.SheetNames[0]];
      var rows;
      try { rows = window.XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: '' }); }
      catch (e) { return Promise.resolve({ error: '格式不识别：Excel 工作表读取失败：' + (e && e.message ? e.message : e) }); }
      rows = (rows || []).filter(function (r) {
        if (!Array.isArray(r)) return false;
        for (var k = 0; k < r.length; k++) if (String(r[k]).trim() !== '') return true;
        return false;
      });
      return Promise.resolve(parsePropertyRows(rows, -1, name));
    }
    return Promise.resolve({ error: '格式不识别：财产文书只支持 .csv / .xlsx / .xls：' + name });
  }

  var _armed = false;
  function arm() {
    if (_armed) return true;
    _armed = true;
    return true;
  }

  if (typeof window !== 'undefined') {
    window.__bzlZijinProperty = {
      KINDS: PROPERTY_KINDS, kindLabel: kindLabel,
      looksLikePropertyFile: looksLikePropertyFile,
      detectKindFromHeaders: detectKindFromHeaders,
      parsePropertyText: parsePropertyText,
      parsePropertyRows: parsePropertyRows,
      parsePropertyFile: parsePropertyFile,
      normalizeAsset: normalizeAsset,
      parseAmount: parseAmount, parseDate: parseDate,
      arm: arm
    };
  }
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = {
      KINDS: PROPERTY_KINDS, kindLabel: kindLabel,
      looksLikePropertyFile: looksLikePropertyFile,
      detectKindFromHeaders: detectKindFromHeaders,
      parsePropertyText: parsePropertyText,
      parsePropertyRows: parsePropertyRows,
      parsePropertyFile: parsePropertyFile,
      normalizeAsset: normalizeAsset,
      parseAmount: parseAmount, parseDate: parseDate,
      arm: arm
    };
  }
})();

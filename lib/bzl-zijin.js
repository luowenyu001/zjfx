/* bzl-zijin.js -- 资金分析 Round 63 + Round 78（目标版本，未发布）.
 *
 * R63（v1.0.13 目标）：挂在案件下面，一个案件一份资金分析（用户
 * 2026-11-28 11:26 定）：导入微信 / 支付宝 / 银行账单（CSV + Excel，
 * 自动识别列），本地离线；分析：汇总卡片 + 中心账户流向图 + 对手方表
 * + 交易明细表；异常只做大额（单笔 >= 阈值，默认 50000 元，阈值可在
 * 页面上改）；导出 Word / PDF 分析报告。
 *
 * R78（并行轮，与打印页脚+字体轮并行，用户 2026-11-29 12:44 定）：
 * 第一批 8 项 + 证据溯源横切（范围草案 zijin-research/R78-SCOPE-DRAFT.md
 * §一；§二第二批 9 项本轮不做）：① 批量导入（多文件 / 整个目录 /
 * zip 解包；7z/rar 由 R79 接入）；② 导入报告
 * （每批：分步耗时、成功与跳过分项、失败原因逐条）；③ 去重规则
 * （整文件 SHA-256 去重 + 行级精确/2 秒窗口去重，可配、可审计）；
 * ④ 多节点资金关系图（全部对手方成节点，进/出/时间/TopN/查找筛选，
 * 点节点钻取，导出 SVG/PNG/PDF）；⑤ 人/卡资金流图 + 时间递推/逆推
 * （多跳链路追踪，窗口 72h/层数 4 层/比值 0.8 可调）；⑥ TOP 排行
 * （进账/出账/笔数/净额）；⑦ 案件整体报告导出（Word/PDF/Excel，
 * 报告前质检门控：R92 起未通过直接拦截不出文件，草稿版路径已关闭）；
 * ⑧ 银行 PDF 导入
 * （pdf.js 文本抽取 + 行解析；解析不可靠时报明确错误，绝不静默失败）。
 * 证据溯源：每笔交易记来源文件 + 行号，结论可点回原始凭证；汇总
 * 勾稽：每笔可溯源、总数可勾稽（DMSeek 实测教训：丙出账漏记
 * ¥120,000 夜转与 ¥78,000 回流两笔大额，见 DMSEEK-RDP-STATUS.md §十）。
 *
 * R79（用户 2026-11-29 13:47 定，下一轮做）：批量导入接 7z/rar。
 * 用 libarchive.js 2.0.2（MIT，libarchive 的 WASM 版）本地解包，
 * 不联网、不上传；支持 7z（LZMA/LZMA2/BZIP2/DEFLATE/PPMd）与
 * RAR/RAR5（v3/v4/v5，含固实包）；带密码的包、分卷包明确报错，
 * 绝不静默失败。选 libarchive.js 而不用 archive-wasm（GPL-3.0），
 * 是为了不把 copyleft 带进本软件。
 *
 * R89-ZJ-HEADER（用户 2026-11-30 14:07/14:09 定，资金分析第二批 + 带密码 7z/rar +
 * 重命名 + 分卷包）：只改本文件。① 9 条异常规则（DMSeek 2026-11-25 版，
 * 阈值全可调）+ 打散归集（D4）+ 侦查建议（模板化文字）+ 人员画像
 * （D5 标签/D6 深夜占比/高频时段）+ 回流闭环（D1 自定评分）+ 导入校验
 * 与预览 + 对手方归一化（别名映射/卡号去空格横杠）+ 账号筛选/分析时段
 * （时段 R78 已有，本轮把规则/画像/回流都按时段与账号算）；② 带密码
 * 7z/rar：查过 libarchive.js 2.0.2 的 Archive.usePassword（直通
 * libarchive archive_read_add_passphrase）——实测正确密码仍解不开
 * 7z/RAR 加密包（libarchive 3.8.x 的 7z/RAR 读器没有 AES 解密，只支持
 * 加密 ZIP；同一引擎加密 ZIP 用正确密码可字节精确解出），所以本轮
 * 不加一个永远打不开的密码框，加密 7z/rar 报错文案改为点名引擎限制；
 * ③ 重命名（列表 + 详情，内联输入改名——window.prompt 在 Electron 里不支持，列表/详情/报告文件名一致）；[R89-ZJ-HEADER-F]
 * ④ 分卷包：7z 分卷与 RAR 分卷一次选齐后在 JS 里按卷拼接再解包
 * （v79 样例拼接后与源文件 md5 一致；缺卷报错；缺最后一卷无法从
 * 文件名判断，见 groupVolumeFiles 注释）。命中一律“待核线索，
 * 不构成认定”，自定口径处注明。
 *
 * C2C3-DMSEEK ZJ 路（v1.0.19 未发布）：DMSeek ①案情确认 ②人物画像
 * ③往来任务 ④线索清单 ⑤初筛 R10/R11 ⑥圈选出明细 ⑦财产结构归集
 * 第一阶段 + C2 资金侧（rec.clues 共享 sink、KIND 'clue'、确认走
 * importTxns、报告文案）。设计见 bugfix/C2C3-DMSEEK-DESIGN.md。
 * 口径（JINGZHEN-METHODS.md §六自定默认值，全部可调；命中一律写
 * “待核线索，不构成认定”；报告措辞用“宜”不用“应”）：
 * 多跳窗口默认 72h（可调 24–168h）、最大层数默认 4 层（可调 2–10）、
 * 相邻金额比值默认 0.8–1.25、回流吻合度自定公式（本轮第二批，不做）。
 *
 * 从头写，不抄 DMSeek/K·BOX 界面与代码，不留后门（不嵌人家东西、
 * 不留隐藏入口、不回传）。所有按钮直接跳转，不模拟点击；按钮 UI
 * 与软件其他按钮一致（.btn / .btn primary / .btn sm）。
 *
 * 数据模型：一条资金分析 = {id, caseId, caseName, threshold,
 *   sources:[{id, name, kind, fileName, importedAt, count, inCount,
 *     outCount, fileHash, rows, inAmtC, outAmtC}],
 *   txns:[{date, time, dir:'in'|'out', amount, counterparty, account,
 *     note, source, fileName, fileLine}],
 *   analysisStart, analysisEnd, settings:{dedupMode, dedupWindowSec,
 *     chainWindowH, chainMaxLayers, chainRatio, topN},
 *   importReports:[{batchId, startedAt, finishedAt, durationMs,
 *     files:[{name, kind, rows, parsed, added, dup, dupExact, dupWindow,
 *     skipped, errors[], durationMs}], totals}],
 *   createdAt, updatedAt}。存在 userData/bzl-zijin.json（IPC
 * bilu:bzl-zijin-load/save）；localStorage 只做同会话镜像，文件为准。
 * 旧记录（R63）无新字段时按缺省补齐，可正常打开；删除案件时只清
 * caseId（记录本身保留，与现勘一致）。
 * 金额存元（number，2 位小数）；汇总用分累加再回元，避免浮点误差。
 *
 * 对外接口（window.__bzlZijin）：list/listSync/get/getByCase/create/
 * remove/save/setCase/clearCase/createForCase、parseBillText/parseBillXlsx/
 * parseBillPdf（async）/readZipEntries（async）/readArchiveEntries（async，
 * 7z/rar）/importTxns/importFiles
 * （async）、removeSource/clearAll、analyze/topRankings/buildRelationGraph/
 * traceChain/runQualityCheck/buildXlsxModel、buildWordModel/buildPdfHtml/
 * buildGraphPdfHtml、showZijinPage/hideZijinPage/showZijinListPage。
 */
(function () {
  'use strict';

  /* ---------- 小工具 ---------- */
  function $(id) { return document.getElementById(id); }
  function el(tag, cls, text) {
    var e = document.createElement(tag);
    if (cls) e.className = cls;
    if (text != null) e.appendChild(document.createTextNode(text));
    return e;
  }
  function mkBtn(text, cls) {
    var b = document.createElement('button');
    b.type = 'button';
    if (cls) b.className = cls;
    b.appendChild(document.createTextNode(text));
    return b;
  }
  function escHtml(s) {
    return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;')
      .replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }
  function confirmAsync(msg, opts) {
    var cm = (typeof window !== 'undefined') ? window.__bzlCommon : null;
    if (cm && typeof cm.confirm === 'function') return cm.confirm(msg, opts || {});
    return Promise.resolve(true);
  }
  function neutralizeFormulaCell(v) {
    if (typeof v !== 'string' || !v) return v;
    var cm = (typeof window !== 'undefined') ? window.__bzlCommon : null;
    if (cm && typeof cm.neutralizeFormula === 'function') return cm.neutralizeFormula(v);
    return /^[=+\-@\t\r]/.test(v) ? "'" + v : v;
  }
  function uid(p) {
    return p + '-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 7);
  }
  function todayStr() {
    var d = new Date();
    function p(n) { return (n < 10 ? '0' : '') + n; }
    return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate());
  }
  function fmtDate(s) {
    s = String(s || '');
    var m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s);
    if (m) return m[1] + '年' + (+m[2]) + '月' + (+m[3]) + '日';
    return s;
  }
  function fmtMoney(n) {
    n = (typeof n === 'number' && isFinite(n)) ? n : 0;
    var neg = n < 0;
    var a = Math.abs(Math.round(n * 100));
    var ip = String(Math.floor(a / 100)), fp = (a % 100 < 10 ? '0' : '') + (a % 100);
    var out = '';
    while (ip.length > 3) { out = ',' + ip.slice(-3) + out; ip = ip.slice(0, -3); }
    out = ip + out + '.' + fp;
    return (neg ? '-' : '') + out;
  }
  function moneyStr(n) { return '¥' + fmtMoney(n); }
  function toast(msg) {
    try {
      if (typeof window.__bzlShowToast === 'function') { window.__bzlShowToast(msg); return; }
    } catch (e) {}
    try {
      var t = document.createElement('div');
      t.className = 'bzl-case-toast';
      t.textContent = msg;
      document.body.appendChild(t);
      setTimeout(function () { if (t.parentNode) t.parentNode.removeChild(t); }, 2200);
    } catch (e) {}
  }
  /* 下载文件：沿用 bzl-hash.js / bzl-zhengju.js 已有的 a[download] 写法
   * （这是浏览器下载机制，不是页面导航，不触发“模拟点击跳转”禁令）。 */
  function downloadBlob(blob, filename) {
    try {
      var url = URL.createObjectURL(blob);
      var a = document.createElement('a');
      a.href = url; a.download = filename;
      document.body.appendChild(a); a.click();
      setTimeout(function () { try { URL.revokeObjectURL(url); } catch (e) {} if (a.parentNode) a.parentNode.removeChild(a); }, 500);
      return true;
    } catch (e) { toast('导出失败：' + String(e && e.message || e)); return false; }
  }
  function downloadText(filename, text, mime) {
    return downloadBlob(new Blob([text], { type: mime || 'text/plain;charset=utf-8' }), filename);
  }
  /* R93 AU-L13：经 bilu:save-blob IPC 走 Electron 原生另存为框（与 Word/PDF
   * 导出一致），替代浏览器下载（进 Downloads）。preload 未提供 saveBlob 时
   * （如纯浏览器环境）回落 downloadBlob，保证导出仍可用。 */
  function saveBlobNative(blob, filename, filterName, ext) {
    var b = window.biluDesktop;
    if (!b || typeof b.saveBlob !== 'function') return downloadBlob(blob, filename);
    try {
      var r = new FileReader();
      r.onload = function () {
        var du = String(r.result || '');
        var b64 = du.indexOf(',') >= 0 ? du.slice(du.indexOf(',') + 1) : '';
        b.saveBlob(b64, filename, filterName, ext).then(function (res) {
          if (res && res.ok) { /* 已保存 */ }
          else if (res && res.canceled) { /* 用户取消，不提示 */ }
          else toast('导出失败：' + (res && res.error ? res.error : '未知错误'));
        }, function (e) { toast('导出失败：' + (e && e.message ? e.message : e)); });
      };
      r.onerror = function () { toast('导出失败：读取数据失败'); };
      r.readAsDataURL(blob);
      return true;
    } catch (e) { return downloadBlob(blob, filename); }
  }

  /* ---------- 金额 / 日期解析 ---------- */
  /* 金额：去 ¥￥元、逗号、空格；(1,234.56) 与尾部 - 视为负数；返回 number 或 null。 */
  function parseAmount(s) {
    if (s == null) return null;
    s = String(s).trim();
    if (!s || s === '--' || s === '-') return null;
    var neg = false;
    if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1).trim(); }
    s = s.replace(/[¥￥元,\s]/g, '');
    if (!s || s === '--' || s === '-') return null;
    if (/^-/.test(s)) { neg = true; s = s.slice(1); }
    else if (/^\+/.test(s)) { s = s.slice(1); }
    else if (/-$/.test(s)) { neg = true; s = s.slice(0, -1); }
    if (!/^\d+(\.\d{1,4})?$/.test(s)) return null;
    var v = parseFloat(s);
    if (!isFinite(v)) return null;
    v = Math.round(v * 100) / 100;
    return neg ? -v : v;
  }
  /* 日期：2026-11-01 / 2026/11/01 / 2026.11.01 / 2026年11月1日 / 20261101 /
   * Excel 序列号（30000–60000，1899-12-30 起）/ M/D/YYYY；带时间只取日期。 */
  function parseDate(s) {
    var r = extractDateTime(s);
    return r.date;
  }
  /* 从一格文本里同时取日期与时间：返回 {date:'YYYY-MM-DD'|'' , time:'HH:MM:SS'|''}。
   * 时间支持 HH:MM 与 HH:MM:SS；只有时间没有日期时 date 为空。 */
  function extractDateTime(s) {
    if (s == null) return { date: '', time: '' };
    s = String(s).trim();
    if (!s) return { date: '', time: '' };
    var time = '';
    var tm = /(\d{1,2}):(\d{2})(?::(\d{2}))?/.exec(s);
    if (tm) {
      var hh = +tm[1], mm = +tm[2], ss = tm[3] == null ? 0 : +tm[3];
      if (hh >= 0 && hh <= 23 && mm <= 59 && ss <= 59)
        time = (hh < 10 ? '0' : '') + hh + ':' + (mm < 10 ? '0' : '') + mm + ':' + (ss < 10 ? '0' : '') + ss;
    }
    var m;
    m = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/.exec(s);
    if (m) return { date: normYMD(+m[1], +m[2], +m[3]), time: time };
    m = /^(\d{4})年(\d{1,2})月(\d{1,2})日/.exec(s);
    if (m) return { date: normYMD(+m[1], +m[2], +m[3]), time: time };
    m = /^(\d{4})(\d{2})(\d{2})/.exec(s);
    if (m) return { date: normYMD(+m[1], +m[2], +m[3]), time: time };
    m = /^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/.exec(s);
    if (m) {
      var y = +m[3]; if (y < 100) y += 2000;
      return { date: normYMD(y, +m[1], +m[2]), time: time }; /* 月/日/年（Excel 美式格式） */
    }
    if (/^\d{5}$/.test(s)) {
      var serial = +s;
      if (serial >= 30000 && serial <= 60000) {
        var base = Date.UTC(1899, 11, 30) + serial * 86400000;
        var d = new Date(base);
        return { date: normYMD(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate()), time: time };
      }
    }
    /* 纯月-日（银行 PDF 常见，如 11-24）：年份无法确定，返回空日期，
     * 由调用方按上下文补年（parseBillPdf 里用文件年份/起止时段推断）。 */
    return { date: '', time: time };
  }
  function normYMD(y, mo, d) {
    if (y < 1900 || y > 2100 || mo < 1 || mo > 12 || d < 1 || d > 31) return '';
    function p(n) { return (n < 10 ? '0' : '') + n; }
    return y + '-' + p(mo) + '-' + p(d);
  }
  /* 交易时间戳（毫秒），用于去重窗口与链路追踪；缺时间时按当天 00:00 计。 */
  var _txnTsCache = (typeof WeakMap !== 'undefined') ? new WeakMap() : null;
  function txnTimeMs(t) {
    if (!t || !t.date) return NaN;
    var key = String(t.date) + '|' + String(t.time || '');
    if (_txnTsCache) {
      var hit = _txnTsCache.get(t);
      if (hit && hit.key === key) return hit.ms;
    }
    var parts = String(t.date).split('-');
    var ms = Date.UTC(+parts[0], +parts[1] - 1, +parts[2]);
    if (t.time) {
      var tp = String(t.time).split(':');
      ms += (+tp[0] || 0) * 3600000 + (+tp[1] || 0) * 60000 + (+tp[2] || 0) * 1000;
    }
    if (_txnTsCache) _txnTsCache.set(t, { key: key, ms: ms });
    return ms;
  }

  /* ---------- CSV 解析 ---------- */
  function parseCSV(text) {
    var rows = [], row = [], cur = '', inQ = false, line = 1, startLine = 1;
    function finishRow() {
      row.push(cur);
      row.sourceLine = startLine;
      rows.push(row);
      row = [];
      cur = '';
      startLine = ++line;
    }
    for (var i = 0; i < text.length; i++) {
      var c = text[i];
      if (inQ) {
        if (c === '"') {
          if (text[i + 1] === '"') { cur += '"'; i++; }
          else inQ = false;
        } else {
          cur += c;
          if (c === '\n' || (c === '\r' && text[i + 1] !== '\n')) line++;
        }
      } else if (c === '"') inQ = true;
      else if (c === ',') { row.push(cur); cur = ''; }
      else if (c === '\r') {
        if (text[i + 1] === '\n') i++;
        finishRow();
      } else if (c === '\n') finishRow();
      else cur += c;
    }
    if (cur !== '' || row.length) finishRow();
    /* 去 BOM、去全空行 */
    if (rows.length && rows[0].length) rows[0][0] = String(rows[0][0]).replace(/^\uFEFF/, '');
    return rows.filter(function (r) {
      for (var k = 0; k < r.length; k++) if (String(r[k]).trim() !== '') return true;
      return false;
    });
  }
  /* 文件读文本：UTF-8（含 BOM / UTF-16LE）优先；替换符过多时回退 GBK。 */
  function readFileAsText(file) {
    return file.arrayBuffer().then(function (buf) {
      return arrayBufferToText(buf);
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

  /* ---------- SHA-256（整文件去重用） ---------- */
  function fnv1aHex(buf) {
    var bytes = new Uint8Array(buf);
    var h = 0x811c9dc5;
    for (var i = 0; i < bytes.length; i++) { h ^= bytes[i]; h = Math.imul(h, 0x01000193) >>> 0; }
    return 'fnv:' + ('0000000' + h.toString(16)).slice(-8);
  }
  function sha256Hex(buf) {
    try {
      var subtle = (window.crypto && window.crypto.subtle) ||
        (window.msCrypto && window.msCrypto.subtle);
      if (subtle && subtle.digest) {
        return subtle.digest('SHA-256', buf).then(function (dg) {
          var arr = new Uint8Array(dg), out = '';
          for (var i = 0; i < arr.length; i++) out += ('0' + arr[i].toString(16)).slice(-2);
          return 'sha256:' + out;
        }).catch(function () { return fnv1aHex(buf); });
      }
    } catch (e) {}
    return Promise.resolve(fnv1aHex(buf));
  }

  /* ---------- 列识别 ---------- */
  var HDR_DATE = ['交易日期', '交易时间', '交易日', '日期'];
  var HDR_AMOUNT = ['交易金额', '发生金额', '金额'];
  var HDR_IN = ['贷方发生额', '贷方金额', '存入金额', '收入金额'];
  var HDR_OUT = ['借方发生额', '借方金额', '支取金额', '支出金额'];
  var HDR_DIR = ['收/支', '收支', '借贷标志', '借贷', '收付标志', '方向'];
  var HDR_CP = ['交易对方', '对方户名', '对手方', '交易对象', '收款方', '付款方', '对方'];
  var HDR_NOTE = ['商品说明', '商品', '摘要', '备注', '用途', '交易说明', '附言'];
  var HDR_ACCT = ['对方账号', '对方卡号', '对方账户', '收款账号', '付款账号', '卡号', '账号'];
  var HDR_REFERENCE = ['银行流水号', '交易流水号', '交易参考号', '支付交易号', '流水编号', '流水号', '交易单号', '交易订单号'];
  var HDR_METHOD = ['交易方式', '交易渠道', '支付方式', '渠道']; /* DMSeek ②：现金/转账占比，不把来源 kind 当划分 */
  function headerScore(row) {
    var hits = 0;
    var all = [HDR_DATE, HDR_AMOUNT, HDR_IN, HDR_OUT, HDR_DIR, HDR_CP, HDR_NOTE, HDR_ACCT, HDR_METHOD];
    row.forEach(function (cell) {
      var c = String(cell || '').trim();
      if (!c) return;
      for (var i = 0; i < all.length; i++) {
        for (var j = 0; j < all[i].length; j++) {
          if (c.indexOf(all[i][j]) >= 0) { hits++; return; }
        }
      }
    });
    return hits;
  }
  /* 找表头行：第一行含“交易时间”，或命中 >=2 个已知列名；否则 null。 */
  function findHeaderRow(rows) {
    for (var i = 0; i < rows.length; i++) {
      var row = rows[i];
      var hasTime = false;
      row.forEach(function (cell) { if (String(cell).indexOf('交易时间') >= 0) hasTime = true; });
      if (hasTime || headerScore(row) >= 2) return i;
      if (i > 30) break; /* 账单说明行一般在前 30 行内 */
    }
    return -1;
  }
  function pickCol(header, keys, exclude) {
    for (var k = 0; k < keys.length; k++) {
      for (var i = 0; i < header.length; i++) {
        var c = String(header[i] || '').trim();
        if (!c) continue;
        if (exclude && exclude(c)) continue;
        if (c.indexOf(keys[k]) >= 0) return i;
      }
    }
    return -1;
  }
  function detectColumns(header) {
    var cols = {
      date: pickCol(header, HDR_DATE),
      amount: pickCol(header, HDR_AMOUNT, function (c) { return c.indexOf('余额') >= 0; }),
      inAmt: pickCol(header, HDR_IN),
      outAmt: pickCol(header, HDR_OUT),
      dir: pickCol(header, HDR_DIR),
      cp: pickCol(header, HDR_CP),
      note: pickCol(header, HDR_NOTE),
      explicitAccount: pickCol(header, ['对方账号', '对方卡号', '对方账户']),
      payerAccount: pickCol(header, ['付款账号', '付款方账号', '付款账户', '付款方账户']),
      receiverAccount: pickCol(header, ['收款账号', '收款方账号', '收款账户', '收款方账户']),
      account: pickCol(header, HDR_ACCT, function (c) {
        /* “账号”别误撞“账号余额/账户余额”那类余额列；对方账号列优先 */
        return c.indexOf('余额') >= 0;
      }),
      method: pickCol(header, HDR_METHOD),
      reference: pickCol(header, HDR_REFERENCE)
    };
    if (cols.amount < 0 && cols.inAmt < 0 && cols.outAmt < 0) return null;
    if (cols.date < 0) return null;
    return cols;
  }
  /* 按表头推断账单来源：商户单号→微信；商家订单号→支付宝；借/贷方发生额或余额→银行。 */
  function detectKind(header) {
    var joined = header.join('|');
    if (joined.indexOf('商户单号') >= 0) return 'wechat';
    if (joined.indexOf('商家订单号') >= 0) return 'alipay';
    if (joined.indexOf('借方发生额') >= 0 || joined.indexOf('贷方发生额') >= 0 || joined.indexOf('余额') >= 0) return 'bank';
    if (joined.indexOf('交易单号') >= 0) return 'wechat';
    if (joined.indexOf('交易订单号') >= 0) return 'alipay';
    return 'bank';
  }
  var KIND_LABEL = { wechat: '微信', alipay: '支付宝', bank: '银行', auto: '自动识别', clue: '笔录线索' };
  /* R93 AU-L3：报告“账单来源”按 kind 去重（保留首次出现顺序），同一
   * 种类多个来源（如两个银行）只写一次。 */
  function sourceKindLabels(rec) {
    var seen = {}, out = [];
    (rec.sources || []).forEach(function (s) {
      var label = KIND_LABEL[s.kind] || s.kind;
      if (!seen[label]) { seen[label] = true; out.push(label); }
    });
    return out.join('、');
  }
  function dirFromValue(v) {
    v = String(v || '').trim();
    if (!v) return '';
    if (v.indexOf('不计') >= 0) return 'skip';
    if (v.indexOf('收入') >= 0 || v.indexOf('存入') >= 0 || v === '贷' || v.indexOf('贷方') >= 0) return 'in';
    if (v.indexOf('支出') >= 0 || v.indexOf('支取') >= 0 || v === '借' || v.indexOf('借方') >= 0) return 'out';
    if (v === '+' || v.indexOf('进账') >= 0) return 'in';
    if (v === '-' || v.indexOf('出账') >= 0) return 'out';
    return '';
  }
  /* 行 → 交易：返回 {txns, skipped}；skipped 含无法识别方向/金额的行数。
   * fileName：来源文件名（溯源用）；行号 = 文件内 1-based 行号（表头之后
   * 的数据行按其在 rows 里的位置 +1 计，与文件实际行号一致）。 */
  function rowsToTxns(rows, headerIdx, cols, sourceId, fileName, sheet) {
    var txns = [], skipped = 0;
    for (var i = headerIdx + 1; i < rows.length; i++) {
      var r = rows[i];
      var get = function (ci) { return ci >= 0 && ci < r.length ? String(r[ci] == null ? '' : r[ci]).trim() : ''; };
      var dt = extractDateTime(get(cols.date));
      var date = dt.date, time = dt.time;
      if (!date) {
        /* 有些银行把日期和时间分两列（交易日期 / 交易时间），表头
         * 选中的列可能是纯时间；整行扫一遍找能解析成日期的格子。 */
        for (var ci = 0; ci < r.length; ci++) {
          var d2 = extractDateTime(get(ci));
          if (d2.date) { date = d2.date; if (!time) time = d2.time; break; }
        }
      }
      if (!time) {
        /* 日期列没时间、另有纯时间列时补时间（分列的银行流水常见）。 */
        for (var cj = 0; cj < r.length; cj++) {
          if (cj === cols.date) continue;
          var t2 = extractDateTime(get(cj));
          if (!t2.date && t2.time) { time = t2.time; break; }
        }
      }
      if (!date) {
        /* R78：无日期的行跳过（无法排入时间线，也过不了质检 QC4；
         * 计入 skipped，导入报告里可见。R63 是留下来显示“（无日期）”。） */
        skipped++;
        continue;
      }
      var cp = get(cols.cp);
      var note = get(cols.note);
      var channel = cols.method >= 0 ? get(cols.method) : ''; /* DMSeek ②：交易方式列原文，不归一化、不推断 */
      var dir = '', amount = null;
      if (cols.inAmt >= 0 || cols.outAmt >= 0) {
        var ia = cols.inAmt >= 0 ? parseAmount(get(cols.inAmt)) : null;
        var oa = cols.outAmt >= 0 ? parseAmount(get(cols.outAmt)) : null;
        if (ia != null && ia > 0) { dir = 'in'; amount = ia; }
        else if (oa != null && oa > 0) { dir = 'out'; amount = oa; }
        else { skipped++; continue; }
      } else {
        amount = parseAmount(get(cols.amount));
        if (amount == null || amount === 0) { skipped++; continue; }
        if (cols.dir >= 0) {
          var d = dirFromValue(get(cols.dir));
          if (d === 'skip' || d === '') { skipped++; continue; }
          dir = d;
          amount = Math.abs(amount);
        } else {
          dir = amount < 0 ? 'out' : 'in';
          amount = Math.abs(amount);
        }
      }
      var directionalAccount = dir === 'in' ? cols.payerAccount : cols.receiverAccount;
      var account = get(cols.explicitAccount) || get(directionalAccount);
      if (!account && cols.payerAccount < 0 && cols.receiverAccount < 0) account = get(cols.account);
      txns.push({
        date: date, time: time, dir: dir, amount: amount, counterparty: cp,
        account: account, channel: channel, note: note, source: sourceId, reference: get(cols.reference),
        fileName: fileName || '', fileLine: r.sourceLine || i + 1, sheet: sheet || '',
        originalFields: r.map(function (value, column) {
          return [String(rows[headerIdx][column] || ''), String(value == null ? '' : value)];
        }).filter(function (field) { return field[1] !== ''; })
      });
    }
    return { txns: txns, skipped: skipped };
  }
  /* 文本账单（CSV）解析：返回 {kind, txns, skipped} 或 {error}。 */
  function parseBillText(text, kindHint, fileName) {
    var rows = parseCSV(text);
    if (!rows.length) return { error: '文件为空或无法解析' };
    var hi = findHeaderRow(rows);
    if (hi < 0) return { error: '找不到表头行（未识别到“交易时间”等列名），请确认是微信/支付宝/银行导出的账单文件' };
    var cols = detectColumns(rows[hi]);
    if (!cols) return { error: '表头缺少必要的列（需要交易时间与金额列），请确认文件格式' };
    var kind = (kindHint && kindHint !== 'auto') ? kindHint : detectKind(rows[hi]);
    var res = rowsToTxns(rows, hi, cols, '', fileName || '');
    return { kind: kind, txns: res.txns, skipped: res.skipped, rows: rows.length, headerRow: hi + 1 };
  }
  /* R95 OCR 票据：把 OCR 文本行解析成交易行
   * {date, time, dir, amount, counterparty, note, fileLine, conf, yearGuessed}。
   * 复用 PDF 行正则（借/贷方词）+ extractDateTime + parseAmount。
   * 只有月-日（无年）时按当年补年（OCR 票据无文件年份上下文，确认框写明请核对）。
   * 方向词：借方/支出/支取 → out；贷方/收入/存入 → in；无方向词按金额符号定。
   * 对方户名：去掉日期/金额/方向词/常见标签后剩下的最长一段。无日期或无金额的行跳过
   * （与 rowsToTxns 口径一致，计入 skipped，由确认框展示）。 */
  /* OCR 行里的日期常带标签（“交易日期 2026-11-20”），extractDateTime 是
   * ^ 锚定的，只认行首日期；这里先行首、再全文找 YYYY-MM-DD。 */
  function ocrExtractDate(s) {
    var dt = extractDateTime(s);
    if (dt.date) return dt;
    var m = /(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})[日]?/.exec(String(s || ''));
    if (m) {
      var d = normYMD(+m[1], +m[2], +m[3]);
      if (d) return { date: d, time: dt.time };
    }
    return dt;
  }
  function parseOcrBillLines(text, lines) {
    var out = [];
    var curYear = new Date().getFullYear();
    /* tesseract 中文识别在字间插空格（“交 易 金 额”），而本函数的
     * 日期/标签/金额正则都要求连续字符：逐行先去全部空白再解析，
     * 否则回单兜底的标签匹配恒失败、0 笔（F4 实测）。行号/置信度仍
     * 按原行下标取，不受影响。 */
    var rawLines = String(text || '').split(/\r?\n/).map(function (l) { return String(l || '').replace(/[　\s]+/g, ''); });
    rawLines.forEach(function (raw, idx) {
      var s = String(raw || '').replace(/[　\s]+/g, ' ').trim();
      if (!s) return;
      var conf = (lines && lines[idx]) ? (lines[idx].confidence || 0) : 0;
      var dt = ocrExtractDate(s);
      var date = dt.date, time = dt.time, yearGuessed = false;
      if (!date) {
        var md = /(\d{1,2})[-月](\d{1,2})[日]?/.exec(s);
        if (md) { date = normYMD(curYear, +md[1], +md[2]); yearGuessed = !!date; }
      }
      if (!date) return;
      var dir = '';
      if (pdfHasWord(s, PDF_DEBIT_WORDS)) dir = 'out';
      else if (pdfHasWord(s, PDF_CREDIT_WORDS)) dir = 'in';
      /* 金额：先去掉日期/时间串，取第一个有效金额（设计 §5.2：一行多金额
       * 取第一个，其余进问题列表；余额列在后，取最后一个会错取余额）。 */
      var sNoDate = s.replace(/(\d{4}[-/.年]\d{1,2}[-/.月]\d{1,2}[日]?|\d{1,2}[-月]\d{1,2}[日]?|\d{1,2}:\d{2}(:\d{2})?)/g, ' ');
      var amount = null, amtIdx = -1;
      var mAmt = /-?\(?[¥￥]?[\d,]+\.\d{1,4}\)?|-?\(?[¥￥]?[\d,]+\)?/.exec(sNoDate);
      if (mAmt) {
        amount = parseAmount(mAmt[0]);
        amtIdx = mAmt.index;
      }
      if (amount == null || amount === 0) return;
      if (!dir) dir = amount < 0 ? 'out' : 'in';
      amount = Math.abs(amount);
      /* 对手方（设计 §5.2）：标签后取值 → 金额后第一个 2–10 字中文段 →
       * 金额前最后一个中文段。 */
      var cp = '';
      var mLab = /(?:付款户名|收款户名|对方户名|交易对方|收款方|付款方|对方)[:：\s]*([\u4e00-\u9fa5·]{2,20})/.exec(s);
      if (mLab) cp = mLab[1];
      if (!cp && amtIdx >= 0) {
        var after = sNoDate.slice(amtIdx + mAmt[0].length);
        after = after.replace(/(元|人民币|整|金额|余额)/g, ' ');
        var mAfter = /[\u4e00-\u9fa5·]{2,10}/.exec(after.replace(/[^\u4e00-\u9fa5·]/g, ' '));
        if (mAfter) cp = mAfter[0];
      }
      if (!cp && amtIdx >= 0) {
        var before = sNoDate.slice(0, amtIdx);
        before = before.replace(/(转账给|转给|付给|支付给|转账|转入|转出|收到|来自|借方|贷方|支出|收入|支取|存入|交易金额|发生金额|摘要|备注|余额|借|贷)/g, ' ');
        var runs = before.match(/[\u4e00-\u9fa5·]{2,10}/g) || [];
        if (runs.length) cp = runs[runs.length - 1];
      }
      if (cp.length > 30) cp = cp.slice(0, 30);
      out.push({ date: date, time: time, dir: dir, amount: amount, counterparty: cp, note: '', fileLine: idx + 1, conf: conf, yearGuessed: yearGuessed });
    });
    /* 回单模式（设计 §5.2：银行回单的日期/金额/户名在不同行，逐行解析
     * 得 0 笔时跨行兜底）：取首个日期、首个“交易金额/金额”行金额、
     * 收款户名（无则付款户名）为对手方；方向无方向词时按付款户名判
     * 为支出（dirGuessed，确认框写明请核对，用户可在 CSV 里改）。 */
    if (!out.length) {
      var rec = parseOcrBillReceipt(rawLines, curYear);
      if (rec) out.push(rec);
    }
    return out;
  }
  function parseOcrBillReceipt(rawLines, curYear) {
    var date = '', time = '', yearGuessed = false;
    for (var i = 0; i < rawLines.length; i++) {
      var dt = ocrExtractDate(String(rawLines[i] || '').trim());
      if (dt.date) { date = dt.date; time = dt.time; break; }
    }
    if (!date) {
      for (var j = 0; j < rawLines.length; j++) {
        var md = /(\d{1,2})[-月](\d{1,2})[日]?/.exec(String(rawLines[j] || ''));
        if (md) { date = normYMD(curYear, +md[1], +md[2]); yearGuessed = !!date; break; }
      }
    }
    if (!date) return null;
    var amount = null, amountLine = 0;
    for (var k = 0; k < rawLines.length; k++) {
      var ln = String(rawLines[k] || '');
      if (!/交易金额|金额|发生额/.test(ln)) continue;
      var mAmt = /-?\(?[¥￥]?[\d,]+\.\d{1,4}\)?|-?\(?[¥￥]?[\d,]+\)?/.exec(ln);
      if (mAmt) {
        var v = parseAmount(mAmt[0]);
        if (v != null && v !== 0) { amount = v; amountLine = k + 1; break; }
      }
    }
    if (amount == null || amount === 0) return null;
    var cp = '', dirGuessed = false;
    var joined = rawLines.join('\n');
    var mCp = /(?:收款户名|对方户名|交易对方|收款方)[:：\s]*([\u4e00-\u9fa5·]{2,20})/.exec(joined);
    if (mCp) cp = mCp[1];
    if (!cp) {
      var mCp2 = /(?:付款户名|付款方)[:：\s]*([\u4e00-\u9fa5·]{2,20})/.exec(joined);
      if (mCp2) cp = mCp2[1];
    }
    var dir = 'out';
    if (/收入|贷方|存入|进账/.test(joined)) dir = 'in';
    else dirGuessed = true;
    return { date: date, time: time, dir: dir, amount: Math.abs(amount), counterparty: cp, note: '', fileLine: amountLine, conf: 0, yearGuessed: yearGuessed, dirGuessed: dirGuessed };
  }
  function csvCell(s) {
    s = String(s == null ? '' : s);
    if (/^[\t\r\n ]*[=+\-@]/.test(s) || /^[\t\r]/.test(s)) s = "'" + s;
    if (/[",\r\n]/.test(s)) return '"' + s.replace(/"/g, '""') + '"';
    return s;
  }
  function billRowsToCsv(rows) {
    var out = ['交易日期,方向,金额,对方户名'];
    (rows || []).forEach(function (r) {
      if (!r || typeof r !== 'object') return;
      /* 日期格带上时间（有则写），rowsToTxns 会拆出 time；去重键含 time，
       * 与文字层 PDF 导入的同一笔才能对上（F5）。 */
      var dateCell = String(r.date || '') + (r.time ? ' ' + r.time : '');
      out.push([csvCell(dateCell), r.dir === 'in' ? '收入' : '支出', Number(r.amount).toFixed(2), csvCell(r.counterparty)].join(','));
    });
    return out.join('\n');
  }
  /* Excel 账单解析：保留每个可识别工作表和物理行号。 */
  function parseBillXlsx(arrayBuffer, kindHint, fileName) {
    if (typeof window.XLSX === 'undefined' || !window.XLSX.read)
      return { error: 'Excel 解析库未加载（vendor/xlsx.full.min.js），请重装本版本' };
    var wb;
    try { wb = window.XLSX.read(arrayBuffer, { type: 'array' }); }
    catch (e) { return { error: 'Excel 文件无法打开：' + (e && e.message ? e.message : e) }; }
    if (!wb || !wb.SheetNames || !wb.SheetNames.length) return { error: 'Excel 文件中没有工作表' };
    var result = { kind: '', txns: [], sheets: [], skipped: 0, rows: 0, headerRow: 0, errors: [] };
    var xlsx = window.XLSX.utils;
    wb.SheetNames.forEach(function (name) {
      var ws = wb.Sheets[name];
      if (!ws || !ws['!ref']) return;
      var rows;
      try {
        var offset = xlsx.decode_range(ws['!ref']).s.r;
        rows = xlsx.sheet_to_json(ws, { header: 1, raw: false, defval: '', blankrows: true }).filter(function (row, i) {
          row.sourceLine = offset + i + 1;
          return row.some(function (value) { return String(value).trim() !== ''; });
        });
      } catch (e) {
        result.errors.push(name + '：工作表读取失败');
        return;
      }
      if (!rows.length) return;
      var hi = findHeaderRow(rows);
      var cols = hi >= 0 && detectColumns(rows[hi]);
      if (!cols) {
        result.errors.push(name + '：未识别到可导入的流水表头');
        return;
      }
      var kind = kindHint && kindHint !== 'auto' ? kindHint : detectKind(rows[hi]);
      var parsed = rowsToTxns(rows, hi, cols, '', fileName || '', name);
      result.kind = result.kind || kind;
      result.headerRow = result.headerRow || rows[hi].sourceLine;
      result.rows += rows.length;
      result.skipped += parsed.skipped;
      result.sheets.push({ name: name, kind: kind, txns: parsed.txns, rows: rows.length, skipped: parsed.skipped });
      parsed.txns.forEach(function (txn) { result.txns.push(txn); });
    });
    return result.headerRow ? result : { error: 'Excel 中未找到包含交易时间和金额的流水工作表' };
  }

  /* ---------- ZIP 解包（纯 JS，无第三方库） ----------
   * 只支持标准 ZIP（stored / deflate，不支持 ZIP64、加密、分卷）。
   * 解压用浏览器 DecompressionStream('deflate-raw')（Chromium 80+，
   * Electron 36 有；Node 18+ 单元测试也有）。返回 [{name, data}]，
   * 只保留 .csv/.xlsx/.xls/.pdf 条目，跳过目录与隐藏文件。 */
  var ZIP_MAX_ENTRIES = 200;
  var ZIP_MAX_ENTRY_BYTES = 100 * 1024 * 1024;
  var ZIP_MAX_TOTAL_BYTES = 300 * 1024 * 1024;
  var ZIP_MAX_RATIO = 100;
  var ZIP_RATIO_MIN_BYTES = 1024 * 1024;
  function zipReadEntries(arrayBuffer) {
    return new Promise(function (resolve, reject) {
      try {
        var bytes = new Uint8Array(arrayBuffer);
        if (bytes.length < 22) { reject(new Error('不是有效的 ZIP 文件（文件过短）')); return; }
        var view = new DataView(arrayBuffer);
        function u16(o) { return view.getUint16(o, true); }
        function u32(o) { return view.getUint32(o, true); }
        /* 找 EOCD（PK\x05\x06），从尾部 64KB 往前扫。 */
        var eocd = -1;
        var start = Math.max(0, bytes.length - 65557);
        for (var i = bytes.length - 22; i >= start; i--) {
          if (view.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
        }
        if (eocd < 0) { reject(new Error('不是有效的 ZIP 文件（找不到结束记录；ZIP64/加密/分卷暂不支持）')); return; }
        var cdCount = u16(eocd + 10), cdOff = u32(eocd + 16);
        if (!cdCount) { resolve([]); return; }
        if (cdCount > ZIP_MAX_ENTRIES) { reject(new Error('ZIP 内文件过多（超过 ' + ZIP_MAX_ENTRIES + ' 个上限），已拒绝解包')); return; }
        if (cdOff >= bytes.length) { reject(new Error('ZIP 中央目录偏移越界')); return; }
        var entries = [], p = cdOff;
        for (var n = 0; n < cdCount; n++) {
          if (p + 46 > bytes.length || view.getUint32(p, true) !== 0x02014b50) { reject(new Error('ZIP 中央目录损坏')); return; }
          var method = u16(p + 10), cSize = u32(p + 20), uSize = u32(p + 24);
          var nameLen = u16(p + 28), extraLen = u16(p + 30), commentLen = u16(p + 32);
          var lhOff = u32(p + 42);
          if (p + 46 + nameLen + extraLen + commentLen > bytes.length) { reject(new Error('ZIP 中央目录记录越界')); return; }
          var nameBytes = bytes.subarray(p + 46, p + 46 + nameLen);
          var name = new TextDecoder('utf-8').decode(nameBytes);
          entries.push({ name: name, method: method, cSize: cSize, uSize: uSize, lhOff: lhOff });
          p += 46 + nameLen + extraLen + commentLen;
        }
        var out = [];
        var totalBytes = 0;
        var chain = Promise.resolve();
        entries.forEach(function (en) {
          chain = chain.then(function () {
            var nm = en.name;
            if (/\/$/.test(nm)) return; /* 目录 */
            var base = nm.split('/').pop();
            if (!base || base.charAt(0) === '.' || base === '__MACOSX') return;
            if (!/\.(csv|xlsx|xls|pdf)$/i.test(base)) return;
            if (en.lhOff + 30 > bytes.length || view.getUint32(en.lhOff, true) !== 0x04034b50) throw new Error('ZIP 本地文件头损坏：' + nm);
            var nl = u16(en.lhOff + 26), el = u16(en.lhOff + 28);
            var dataOff = en.lhOff + 30 + nl + el;
            if (dataOff + en.cSize > bytes.length) throw new Error('ZIP 条目数据越界：' + nm);
            if (en.uSize > ZIP_MAX_ENTRY_BYTES) throw new Error('ZIP 条目解压后超过单文件上限（100MB）：' + nm);
            if (en.uSize > ZIP_RATIO_MIN_BYTES && en.cSize > 0 && (en.uSize / en.cSize) > ZIP_MAX_RATIO) {
              throw new Error('ZIP 条目压缩比异常（疑似压缩炸弹），已拒绝：' + nm);
            }
            var comp = arrayBuffer.slice(dataOff, dataOff + en.cSize);
            if (en.method === 0) {
              if (en.cSize > ZIP_MAX_ENTRY_BYTES) throw new Error('ZIP 条目超过单文件上限（100MB）：' + nm);
              totalBytes += en.cSize;
              if (totalBytes > ZIP_MAX_TOTAL_BYTES) throw new Error('ZIP 解压总量超过上限（300MB），已拒绝');
              out.push({ name: nm, data: comp });
              return Promise.resolve();
            }
            if (en.method === 8) {
              var ds = new DecompressionStream('deflate-raw');
              var w = ds.writable.getWriter();
              var reader = ds.readable.getReader();
              var chunks = [];
              var entryBytes = 0;
              var writeP = w.write(comp).then(function () { return w.close(); }).catch(function (we) {
                /* 若读端因配额超限主动 cancel，写端抛错是预期行为 */
                return { __writeErr: we };
              });
              function readLoop() {
                return reader.read().then(function (step) {
                  if (step.done) return;
                  var chunk = step.value;
                  if (chunk && chunk.byteLength) {
                    entryBytes += chunk.byteLength;
                    if (entryBytes > ZIP_MAX_ENTRY_BYTES) {
                      return reader.cancel().then(function () { throw new Error('ZIP 条目解压后超过单文件上限（100MB）：' + nm); });
                    }
                    if (totalBytes + entryBytes > ZIP_MAX_TOTAL_BYTES) {
                      return reader.cancel().then(function () { throw new Error('ZIP 解压总量超过上限（300MB），已拒绝'); });
                    }
                    if (entryBytes > ZIP_RATIO_MIN_BYTES && en.cSize > 0 && (entryBytes / en.cSize) > ZIP_MAX_RATIO) {
                      return reader.cancel().then(function () { throw new Error('ZIP 条目压缩比异常（疑似压缩炸弹），已拒绝：' + nm); });
                    }
                    chunks.push(chunk);
                  }
                  return readLoop();
                });
              }
              return Promise.all([readLoop(), writeP]).then(function (res) {
                if (res[1] && res[1].__writeErr) throw res[1].__writeErr;
                totalBytes += entryBytes;
                var merged = new Uint8Array(entryBytes);
                var off = 0;
                for (var ci = 0; ci < chunks.length; ci++) {
                  merged.set(chunks[ci], off);
                  off += chunks[ci].byteLength;
                }
                out.push({ name: nm, data: merged.buffer });
              });
            }
            throw new Error('ZIP 条目使用了不支持的压缩方式（' + en.method + '）：' + nm);
          });
        });
        chain.then(function () { resolve(out); }).catch(reject);
      } catch (e) { reject(e); }
    });
  }
  function readZipEntries(arrayBuffer) { return zipReadEntries(arrayBuffer); }

  /* ---------- 7z / rar 解包（libarchive.js，懒加载） ----------
   * libarchive.js 2.0.2（MIT，libarchive 的 WASM 版）已随包放在 vendor/
   * 下（libarchive.js + worker-bundle.js + libarchive.wasm），只在用户
   * 导入 7z/rar 时才动态 import，不拖启动速度；解包全在本地 Worker
   * 里跑，不联网、不上传。支持 7z（LZMA/LZMA2/BZIP2/DEFLATE/PPMd）
   * 与 RAR/RAR5（v3/v4/v5，含固实包）；带密码的包解不开（libarchive
   * 不支持加密的 7z/RAR 解密），分卷包（.part01.rar / .7z.001 / .r00）
   * 须先合并——这两类都报明确错误，绝不静默失败。注意两点：① 引擎
   * 读分卷第一卷会静默吐出残缺内容（实测 multi.part01.rar 读出
   * 1143516 字节的半截 big.csv 且不报错），所以分卷必须在打开引擎
   * 之前按文件名先拦住；② 加密的 RAR（尤其 -hp 头加密）与损坏包
   * 都是 0 条目静默返回，extractFiles 不抛错，所以 0 条目总数时
   * 必须当错误报，绝不能当成功。extractFiles 返回按目录嵌套的
   * 对象，须 flattenArchiveFiles 拍平；Worker 在 extractFiles 结束
   * 时由库自行 terminate，close() 只是兜底。 */
  var _libArchiveLoading = null;
  function loadLibArchive() {
    if (typeof window.__bzlLibArchive !== 'undefined' && window.__bzlLibArchive) return Promise.resolve(window.__bzlLibArchive);
    if (_libArchiveLoading) return _libArchiveLoading;
    /* 主窗口脚本经 loader 以 blob: URL 注入：裸相对路径 import 会
     * 以 blob: 为基址解析，直接报 "Failed to resolve module
     * specifier"。改用 location.href 拼出应用根的绝对 file:// URL
     * 再 import（asar 包与解包安装都适用：main.html 的路径就是
     * 应用根）。workerUrl 不传——库默认按 import.meta.url 找同目
     * 录 worker-bundle.js，绝对 URL 下默认路径即正确（Electron 36
     * 真机验证过；Electron 22 待真机验证）。 */
    var href = String((typeof window !== 'undefined' && window.location && window.location.href) || '');
    var base = /main\.html/i.test(href) ? href.replace(/main\.html.*$/i, '') : '';
    _libArchiveLoading = import(base + 'vendor/libarchivejs/libarchive.js').then(function (mod) {
      var Archive = mod.Archive || (mod.default && mod.default.Archive);
      if (!Archive || !Archive.open) throw new Error('解包库加载后未找到入口');
      Archive.init();
      window.__bzlLibArchive = Archive;
      return Archive;
    }).catch(function (e) {
      _libArchiveLoading = null;
      if (e && /解包库加载后未找到入口/.test(e.message || '')) throw e;
      throw new Error('解包库加载失败（vendor/libarchivejs 缺失），请重装本版本');
    });
    return _libArchiveLoading;
  }
  /* 分卷包判定：RAR 分卷（.part01.rar / .part1.rar / 老式 .r00）、
   * 7z 分卷（.7z.001）与裸分卷后缀（.001——7z/HJSplit 分卷常以
   * .001、.002 结尾，不带原扩展名）。注意：纯 3 位数字后缀即判
   * 分卷，极少数形如 data.001 的正常文件会被误判——但账单文件
   * 不会以 3 位数字结尾，误判代价只是提示用户先解压，可接受。 */
  function isMultiVolumeArchive(fileName) {
    var lower = String(fileName || '').toLowerCase();
    if (/\.part\d+\.rar$/.test(lower)) return true;
    if (/\.7z\.\d{3}$/.test(lower)) return true;
    if (/\.r\d{2}$/.test(lower)) return true;
    if (/\.\d{3}$/.test(lower)) return true;
    return false;
  }

  /* ---------- R89-ZJ-VOL：分卷包（7z 分卷 / RAR 分卷） ----------
   * 实测结论（v89 探针，同款引擎）：把各卷按卷号顺序拼接成一个完整
   * 包再解，7z 分卷（split.7z.001–.004）与 RAR 分卷（multi.part01–05）
   * 解出的 big.csv 都与源文件 md5 一致；单卷读出的是残缺内容（part01
   * 单独读出 1,143,516 字节、只到第 1986 行，与源 md5 不同），所以
   * 绝不能只读第一卷。实现：importFiles 先按文件名分组——卷号连续
   * 且 ≥2 卷才算“选齐”，一次选齐的在 JS 里拼接后走正常 7z/rar 分支；
   * 缺卷的直接记一条错误，不解包。残留边界：缺“最后一卷”无法从
   * 文件名判断（卷名不含总数），若用户只选了前几卷，拼接后解包可能
   * 失败或读出残缺内容——本轮以“一次选齐全部卷”的提示 + 导入报告
   * 的解析笔数核对缓解，不静默当成功。老式 RAR（x.rar + x.r00…）
   * 里 .rar 是第 0 卷，.r00 是第 1 卷。 */
  function parseVolumeSetName(fileName) {
    var base = String(fileName || '').split('/').pop();
    var m = /^(.*)\.7z\.(\d{3})$/i.exec(base);
    if (m) return { kind: '7z', stem: m[1], index: parseInt(m[2], 10), oldStyle: false };
    m = /^(.*)\.part(\d+)\.rar$/i.exec(base);
    if (m) return { kind: 'rar', stem: m[1], index: parseInt(m[2], 10), oldStyle: false };
    m = /^(.*)\.r(\d{2})$/i.exec(base);
    if (m) return { kind: 'rar', stem: m[1], index: parseInt(m[2], 10) + 1, oldStyle: true };
    return null;
  }
  function groupVolumeFiles(items) {
    var singles = [], groupsMap = {}, order = [];
    function gkey(kind, stem) { return kind + '\n' + String(stem).toLowerCase(); }
    function ensure(kind, stem) {
      var k = gkey(kind, stem);
      if (!groupsMap[k]) { groupsMap[k] = { kind: kind, stem: stem, parts: [], oldStyle: false }; order.push(k); }
      return groupsMap[k];
    }
    var pendingRar = [];
    (items || []).forEach(function (it) {
      var name = it.displayName || (it.file && it.file.name) || '';
      var base = String(name).split('/').pop();
      var v = parseVolumeSetName(base);
      if (v) {
        var g = ensure(v.kind, v.stem);
        if (v.oldStyle) g.oldStyle = true;
        g.parts.push({ index: v.index, item: it });
        return;
      }
      if (/\.rar$/i.test(base)) { pendingRar.push(it); return; }
      singles.push(it);
    });
    /* 老式分卷首卷 x.rar：仅当同茎已有 .rNN 组时才算分卷成员（第 0 卷）。 */
    pendingRar.forEach(function (it) {
      var name = it.displayName || (it.file && it.file.name) || '';
      var base = String(name).split('/').pop();
      var stem = base.slice(0, -4);
      var k = gkey('rar', stem);
      if (groupsMap[k] && groupsMap[k].oldStyle) groupsMap[k].parts.push({ index: 0, item: it });
      else singles.push(it);
    });
    var groups = order.map(function (k) {
      var g = groupsMap[k];
      g.parts.sort(function (a, b) { return a.index - b.index; });
      var idx = g.parts.map(function (p) { return p.index; });
      var startIdx = (g.kind === 'rar' && g.oldStyle) ? 0 : 1;
      var maxIdx = idx.length ? idx[idx.length - 1] : 0;
      var missing = [];
      for (var i = startIdx; i <= maxIdx; i++) if (idx.indexOf(i) < 0) missing.push(i);
      var contiguous = idx.length >= 2 && idx[0] === startIdx && missing.length === 0;
      g.displayName = g.stem + (g.kind === '7z' ? '.7z' : '.rar');
      g.haveIndices = idx;
      g.missing = missing;
      g.complete = contiguous;
      return g;
    });
    return { singles: singles, groups: groups };
  }
  function concatVolumeParts(group) {
    var chain = Promise.resolve([]);
    group.parts.forEach(function (p) {
      chain = chain.then(function (bufs) {
        return p.item.file.arrayBuffer().then(function (buf) { bufs.push(new Uint8Array(buf)); return bufs; });
      });
    });
    return chain.then(function (bufs) {
      var total = 0;
      bufs.forEach(function (b) { total += b.length; });
      var out = new Uint8Array(total);
      var off = 0;
      bufs.forEach(function (b) { out.set(b, off); off += b.length; });
      return { name: group.displayName, data: out.buffer };
    });
  }
  /* 把 extractFiles 返回的嵌套对象拍平为 [{path, file}]（目录层级用
   * '/' 拼回完整路径；叶子是 File，中间节点是普通对象）。 */
  function flattenArchiveFiles(obj, prefix, out) {
    out = out || [];
    if (!obj || typeof obj !== 'object') return out;
    Object.keys(obj).forEach(function (k) {
      var v = obj[k];
      var p = prefix ? prefix + '/' + k : k;
      if (!v || typeof v !== 'object') return;
      if ((typeof File !== 'undefined' && v instanceof File) || (typeof Blob !== 'undefined' && v instanceof Blob)) { out.push({ path: p, file: v }); return; }
      /* Node vm 沙箱里的 File/Blob 与外层不是同一 realm：按鸭子类型认
       * （有 arrayBuffer 方法且 size 是数字即当文件）。 */
      if (typeof v.arrayBuffer === 'function' && typeof v.size === 'number') { out.push({ path: p, file: v }); return; }
      flattenArchiveFiles(v, p, out);
    });
    return out;
  }
  /* 解包错误的中文映射（只做如实转述，不猜原因）：含 encrypted 字样
   * → 请先解压；其余原样报“解包失败：…”；hasEncryptedData 只能确定
   * true，false 与 null 都只表示“未确定为加密”，不作无加密的证明。 */
  function mapArchiveError(e) {
    var msg = (e && e.message) ? String(e.message) : String(e || '未知错误');
    if (/incorrect passphrase/i.test(msg)) return '密码错误：压缩包密码不正确，请重新输入'; /* R89-ZJ-PW-ERR */
    if (/encrypted/i.test(msg)) return '带密码的压缩包暂不支持解密：本机解包库 libarchive 3.8.x 不支持 7z/RAR 加密解密（只支持加密 ZIP），请先解压再导入'; /* R89-ZJ-PW4 */
    return '解包失败：' + msg;
  }
  /* 读 7z/rar：file 为 File 对象。返回 [{name, data}]（只保留账单
   * 文件，与 readZipEntries 同款过滤：跳过目录、隐藏文件与
   * __MACOSX，只留 .csv/.xlsx/.xls/.pdf）。0 条目总数时抛错（空包、
   * 损坏包、带头加密的 RAR 都是 0 条目静默返回，绝不能当成功）；
   * 有条目但无账单文件时返回 []，由调用方报“没有可导入的账单文件”。 */
  /* R89-ZJ-PW：密码口子。libarchive.js 2.0.2 的 Archive.usePassword(pw)
   * 直通 worker 的 setPassphrase → wasm archive_open 的 passphrase 参数
   * （上游文档用法：open 后 hasEncryptedData() 为 true 时调 usePassword
   * 再 extractFiles）。实测结论（v89/v89-zj-probe-password.mjs，同款
   * wasm md5 6eeb2ad1…）：加密 ZIP 用正确密码可字节精确解出（错密码报
   * "Incorrect passphrase"）；但 7z/RAR 加密包正确密码仍解不开——
   * libarchive 3.8.x 的 7z/RAR 读器没有 AES 解密（只支持加密 ZIP），
   * 7z 数据加密报 "The file content is encrypted, but currently not
   * supported"，RAR5 数据加密报校验错、头加密 0 条目静默。所以本轮
   * 只把 password 参数接进来（usePassword 照调，未来换引擎即生效），
   * 不加一个对 7z/rar 永远打不开的密码框；加密 7z/rar 的报错文案点名
   * 引擎限制（见 mapArchiveError 与下文 enc===true 分支）。 */
  function readArchiveEntries(file, password) {
    return loadLibArchive().then(function (Archive) {
      return Archive.open(file).then(function (archive) {
        var closed = false;
        function closeQuietly() {
          if (closed) return; closed = true;
          try { var r = archive.close(); if (r && r.catch) r.catch(function () {}); } catch (e) {}
        }
        var pwP = Promise.resolve();
        if (password) {
          try {
            var _r = archive.usePassword(password);
            if (_r && typeof _r.then === 'function') pwP = _r;
          } catch (e) { pwP = Promise.reject(e); }
        }
        return pwP.then(function () {
          return archive.hasEncryptedData().then(function (enc) {
            var _fn = String((file && file.name) || '');
            var _isZip = /\.zip$/i.test(_fn);
            if (enc === true && !_isZip) { closeQuietly(); throw new Error('带密码的压缩包暂不支持解密：本机解包库 libarchive 3.8.x 不支持 7z/RAR 加密解密（只支持加密 ZIP），请先解压再导入'); } /* R89-ZJ-PW2 */
            if (enc === true && _isZip && !password) { closeQuietly(); throw new Error('带密码的压缩包需要密码：请重新导入并输入正确密码'); }
            return archive.extractFiles().then(function (obj) {
              closeQuietly();
              var flat = flattenArchiveFiles(obj, '', []);
              if (!flat.length) throw new Error(_isZip ? '压缩包内没有可导入的内容（文件可能为空或已损坏；带密码的压缩包请先解压）' : '压缩包内没有可导入的内容（带密码的 7z/rar 本机解包库不支持 7z/RAR 加密解密，请先解压再导入；也可能是空包或已损坏）');
              var out = [];
              var chain = Promise.resolve();
              flat.forEach(function (it) {
                chain = chain.then(function () {
                  var nm = it.path;
                  var base = nm.split('/').pop();
                  if (!base || base.charAt(0) === '.' || base === '__MACOSX') return;
                  if (!/\.(csv|xlsx|xls|pdf)$/i.test(base)) return;
                  return it.file.arrayBuffer().then(function (buf) { out.push({ name: nm, data: buf }); });
                });
              });
              return chain.then(function () { return out; });
            }, function (e) { closeQuietly(); throw new Error(mapArchiveError(e)); });
          }, function (e) { closeQuietly(); throw new Error(mapArchiveError(e)); });
        }, function (e) { closeQuietly(); throw new Error(mapArchiveError(e)); });
      });
    });
  } /* R89-ZJ-PW3 */

  /* ---------- 银行 PDF 导入（pdf.js，懒加载） ----------
   * pdf.js（Mozilla pdfjs-dist 3.11.174，MIT）已随包放在 vendor/ 下，
   * 只在用户导入 PDF 时才加载，不拖启动速度。worker 用同目录的
   * vendor/pdf.worker.min.js（file:// 页面在 Electron 内可建 Worker，
   * 实验室会验证；若建 Worker 失败则报明确错误，不静默）。
   * 解析策略：按页取文本项 → 按 y 坐标拼成行 → 行解析：
   * 每行须含日期（YYYY-MM-DD 或 MM-DD 补年）与至少一个金额；
   * 借/贷方向按“借方/支出”列位置或借/贷字样判定，无法判定则跳过
   * 并计入 skipped；解析出的有效行 < 1 或找不到任何含日期的行时，
   * 返回明确错误（绝不静默失败、绝不返回空成功）。 */
  var _pdfjsLoading = null;
  function loadPdfJs() {
    if (typeof window.pdfjsLib !== 'undefined' && window.pdfjsLib.getDocument) {
      /* 已加载时也要补 workerSrc：pdf.js 的 PDFWorker 构造时读
       * GlobalWorkerOptions.workerSrc，未设置会直接抛错。 */
      try { window.pdfjsLib.GlobalWorkerOptions.workerSrc = 'vendor/pdf.worker.min.js'; } catch (e) {}
      return Promise.resolve(window.pdfjsLib);
    }
    if (_pdfjsLoading) return _pdfjsLoading;
    _pdfjsLoading = new Promise(function (resolve, reject) {
      var s = document.createElement('script');
      s.src = 'vendor/pdf.min.js';
      s.onload = function () {
        try {
          var lib = window['pdfjs-dist/build/pdf'] || window.pdfjsLib;
          if (!lib || !lib.getDocument) { reject(new Error('PDF 解析库加载后未找到入口')); return; }
          lib.GlobalWorkerOptions.workerSrc = 'vendor/pdf.worker.min.js';
          resolve(lib);
        } catch (e) { reject(e); }
      };
      s.onerror = function () { reject(new Error('PDF 解析库加载失败（vendor/pdf.min.js 缺失），请重装本版本')); };
      document.head.appendChild(s);
    }).catch(function (e) { _pdfjsLoading = null; throw e; });
    return _pdfjsLoading;
  }
  /* 把一页的 text items 按 y 拼成行：返回 [{y, text}]（y 越大越靠上，
   * 按从上到下排；同一行内按 x 排序，词间补一个空格）。 */
  function pdfPageLines(items) {
    var rows = {};
    items.forEach(function (it) {
      var str = String(it.str || '');
      if (!str.trim()) return;
      var tr = it.transform || [1, 0, 0, 1, 0, 0];
      var x = tr[4], y = Math.round(tr[5]);
      var w = (typeof it.width === 'number') ? it.width : 0;
      var key = y;
      if (!rows[key]) rows[key] = [];
      rows[key].push({ x: x, x1: x + w, str: str });
    });
    var ys = Object.keys(rows).map(function (k) { return +k; }).sort(function (a, b) { return b - a; });
    return ys.map(function (y) {
      var parts = rows[y].sort(function (a, b) { return a.x - b.x; });
      return { y: y, text: parts.map(function (p) { return p.str; }).join(' '), tokens: parts };
    });
  }
  /* 找银行明细表的表头行（含“借方”“贷方”），取各列标题的 x 位置，
   * 供金额列定位用。返回 null 表示没找到表头（走位置顺序兜底）。 */
  /* R92-⑩：表头列对扩充——除借方/贷方外，也认收入/支出、存入/
   * 支取两列（同一家行不同模板写法不同）；另认单金额列 + 方向
   * 标志列（借贷标志/收付标志/收支/方向，见 CSV 侧 HDR_DIR），
   * 金额列标题记 amtX，供行解析时按位置取金额。 */
  var PDF_DEBIT_WORDS = ['借方', '支出', '支取'];
  var PDF_CREDIT_WORDS = ['贷方', '收入', '存入'];
  var PDF_DIRFLAG_WORDS = ['借贷标志', '借贷', '收付标志', '收付', '收支', '收/支'];
  function pdfHasWord(s, words) {
    for (var i = 0; i < words.length; i++) if (s.indexOf(words[i]) >= 0) return true;
    return false;
  }
  function findPdfColumns(lines) {
    for (var i = 0; i < lines.length; i++) {
      var toks = lines[i].tokens || [];
      var hasDebit = false, hasCredit = false, hasDirFlag = false, hasAmt = false;
      toks.forEach(function (tk) {
        if (pdfHasWord(tk.str, PDF_DEBIT_WORDS)) hasDebit = true;
        if (pdfHasWord(tk.str, PDF_CREDIT_WORDS)) hasCredit = true;
        if (pdfHasWord(tk.str, PDF_DIRFLAG_WORDS) || tk.str.indexOf('方向') >= 0) hasDirFlag = true;
        if ((tk.str.indexOf('金额') >= 0 || tk.str.indexOf('发生额') >= 0) &&
          !pdfHasWord(tk.str, PDF_DEBIT_WORDS) && !pdfHasWord(tk.str, PDF_CREDIT_WORDS) &&
          tk.str.indexOf('余额') < 0) hasAmt = true;
      });
      if (!((hasDebit && hasCredit) || (hasDirFlag && hasAmt))) continue;
      var col = { headerLine: i, roles: [] };
      toks.forEach(function (tk) {
        var s = tk.str;
        var cx = tk.x + (tk.x1 - tk.x) / 2;
        if (pdfHasWord(s, PDF_DEBIT_WORDS) && col.debitX == null) { col.debitX = tk.x; col.roles.push({ role: 'debit', cx: cx }); }
        if (pdfHasWord(s, PDF_CREDIT_WORDS) && col.creditX == null) { col.creditX = tk.x; col.roles.push({ role: 'credit', cx: cx }); }
        if (s.indexOf('余额') >= 0 && col.balanceX == null) { col.balanceX = tk.x; col.roles.push({ role: 'balance', cx: cx }); }
        if ((pdfHasWord(s, PDF_DIRFLAG_WORDS) || s.indexOf('方向') >= 0) && col.dirFlagX == null) col.dirFlagX = tk.x;
        if ((s.indexOf('金额') >= 0 || s.indexOf('发生额') >= 0) &&
          !pdfHasWord(s, PDF_DEBIT_WORDS) && !pdfHasWord(s, PDF_CREDIT_WORDS) &&
          s.indexOf('余额') < 0 && col.amtX == null) col.amtX = tk.x;
        if (s.indexOf('对方户名') >= 0 && col.cpX == null) col.cpX = tk.x;
        if (s.indexOf('对方账号') >= 0 && col.acctX == null) col.acctX = tk.x;
        if (s.indexOf('摘要') >= 0 && col.noteX == null) col.noteX = tk.x;
      });
      col.roles.sort(function (a, b) { return a.cx - b.cx; });
      return col;
    }
    return null;
  }
  /* 金额右端 x 聚类：同一列的金额右对齐，右端 x 几乎相同。返回按
   * 右端从左到右排的簇 [{end, n}]。 */
  function clusterAmountEnds(amts) {
    var ends = amts.map(function (a) { return a.x1; }).sort(function (a, b) { return a - b; });
    var clusters = [];
    ends.forEach(function (e) {
      var c = clusters[clusters.length - 1];
      if (c && Math.abs(e - c.end) <= 10) { c.end = (c.end * c.n + e) / (c.n + 1); c.n++; }
      else clusters.push({ end: e, n: 1 });
    });
    return clusters;
  }
  var PDF_DATE_RE = /(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?/;
  var PDF_MD_RE = /(?:^|[^\d])(\d{1,2})[-/.月](\d{1,2})日?(?=[^\d]|$)/;
  var PDF_TIME_RE = /(\d{1,2}):(\d{2})(?::(\d{2}))?/;
  /* R92-⑩：金额接受 1 位小数（\.\d{1,2}；parseAmount 本就接受
   * 1–4 位小数）。无小数点的纯整数金额仍不认（误认账号/序号风险
   * 高，须走 CSV/Excel）。 */
  var PDF_AMT_RE = /-?\d{1,3}(?:,\d{3})*\.\d{1,2}|-?\d+\.\d{1,2}/g;
  /* 从 PDF 抽出的行里解析交易。yearHint：MM-DD 补年用（取文件起止
   * 时段的年份或当年）。cols：findPdfColumns 找到的表头列定位（可空）。
   * 方向判定（关键）：国内银行明细表是借方/贷方两列，金额都是正数，
   * 不能靠正负号定方向——必须按列定位：先把全部金额按右端 x 聚类
   * （同列右对齐，右端 x 几乎相同），簇按表头标题顺序标成借方/贷方/
   * 余额；无表头时按通用顺序（借方在前、贷方在后、最后是余额）兜底。
   * 返回 {txns, skipped, dateLines, errors[]}。 */
  function parsePdfLines(lines, fileName, yearHint, cols) {
    var txns = [], skipped = 0, dateLines = 0, errors = [];
    var year = yearHint || new Date().getFullYear();
    var AMT_TOK = /^-?\d{1,3}(?:,\d{3})*\.\d{1,2}$|^-?\d+\.\d{1,2}$/;
    /* 全文档金额聚类 → 列角色表（簇下标 → debit/credit/balance）。 */
    var allAmts = [];
    lines.forEach(function (ln) {
      (ln.tokens || []).forEach(function (tk) {
        if (AMT_TOK.test(tk.str)) allAmts.push({ x: tk.x, x1: tk.x1, val: parseAmount(tk.str) });
      });
    });
    var clusters = clusterAmountEnds(allAmts);
    var clusterRole = {};
    if (cols && cols.roles && cols.roles.length) {
      /* 簇与表头标题按左右顺序一一对应（标题数与簇数一致时最准）。 */
      if (cols.roles.length === clusters.length) {
        for (var ri = 0; ri < clusters.length; ri++) clusterRole[ri] = cols.roles[ri].role;
      } else {
        /* 数不一致时：按标题中心 x 与簇右端 x 的距离最近匹配。贪心
         * 一一对应（每簇/每角色只用一次，距离从小到大）：单金额列 +
         * 方向标志列时，金额簇离余额标题也可能 <120px，旧式“每簇各
         * 取最近角色”会把金额簇误标成余额，导致方向标志列失效。 */
        var pairs = [];
        clusters.forEach(function (c, ci) {
          cols.roles.forEach(function (r) {
            var d = Math.abs(r.cx - c.end);
            if (d < 120) pairs.push({ ci: ci, role: r.role, d: d });
          });
        });
        pairs.sort(function (a, b) { return a.d - b.d; });
        var usedC = {}, usedR = {};
        pairs.forEach(function (p) {
          if (usedC[p.ci] || usedR[p.role]) return;
          usedC[p.ci] = true; usedR[p.role] = true;
          clusterRole[p.ci] = p.role;
        });
      }
    }
    if (!Object.keys(clusterRole).length) {
      /* 无表头：按通用顺序标（借方、贷方、余额从左到右）。单金额列
       * + 方向标志列时不套用（方向由标志列定，见行解析的 else 分支）。 */
      if (!(cols && cols.dirFlagX != null)) {
        var std = ['debit', 'credit', 'balance'];
        clusters.forEach(function (c, ci) { if (ci < 3) clusterRole[ci] = std[ci]; });
      }
    }
    function roleOf(a) {
      for (var ci = 0; ci < clusters.length; ci++) {
        if (Math.abs(a.x1 - clusters[ci].end) <= 10) return clusterRole[ci] || '';
      }
      return '';
    }
    lines.forEach(function (ln, li) {
      var text = String(ln.text || '').trim();
      if (!text) return;
      var dm = PDF_DATE_RE.exec(text), md = null, date = '';
      if (dm) date = normYMD(+dm[1], +dm[2], +dm[3]);
      else { md = PDF_MD_RE.exec(text); if (md) date = normYMD(year, +md[1], +md[2]); }
      if (!date) return; /* 不是交易行（标题/合计/说明行） */
      dateLines++;
      var tm = PDF_TIME_RE.exec(text);
      var time = '';
      if (tm) {
        var hh = +tm[1], mm = +tm[2], ss = tm[3] == null ? 0 : +tm[3];
        if (hh <= 23 && mm <= 59 && ss <= 59)
          time = (hh < 10 ? '0' : '') + hh + ':' + (mm < 10 ? '0' : '') + mm + ':' + (ss < 10 ? '0' : '') + ss;
      }
      var toks = ln.tokens || [];
      var amts = [];
      toks.forEach(function (tk) {
        if (AMT_TOK.test(tk.str)) {
          var v = parseAmount(tk.str);
          if (v != null) amts.push({ x: tk.x, x1: tk.x1, val: v, role: roleOf({ x1: tk.x1 }) });
        }
      });
      if (!amts.length) { skipped++; errors.push('第 ' + (li + 1) + ' 行无金额，已跳过'); return; }
      var debit = null, credit = null;
      amts.forEach(function (a) {
        if (a.role === 'debit' && debit == null) debit = a.val;
        if (a.role === 'credit' && credit == null) credit = a.val;
      });
      var dir = '', amount = null;
      if (debit != null || credit != null) {
        if (debit != null && debit !== 0) { dir = 'out'; amount = Math.abs(debit); }
        else if (credit != null && credit !== 0) { dir = 'in'; amount = Math.abs(credit); }
        else { skipped++; errors.push('第 ' + (li + 1) + ' 行借/贷金额均为 0，已跳过'); return; }
      } else if (cols && cols.dirFlagX != null) {
        /* R92-⑩：单金额列 + 方向标志列——方向取标志列的值（借/贷/
         * 收/支/收入/支出/存入/支取/+/-，复用 CSV 侧 dirFromValue），
         * 金额取金额列（amtX 定位；无 amtX 时取余额之外的第一个非零
         * 金额）。标志认不出时落到下面的正负号兜底。 */
        var flagDir = '';
        var bestFlag = null, bestFlagD = 1e9;
        toks.forEach(function (tk) {
          var cx = tk.x + (tk.x1 - tk.x) / 2;
          var d = Math.abs(cx - cols.dirFlagX);
          if (d < bestFlagD) { bestFlagD = d; bestFlag = tk; }
        });
        if (bestFlag && bestFlagD < 60) flagDir = dirFromValue(bestFlag.str);
        var flagAmt = null;
        if (cols.amtX != null) {
          var bestAmt = null, bestAmtD = 1e9;
          amts.forEach(function (a) {
            if (a.role === 'balance') return;
            var d = Math.abs(a.x - cols.amtX);
            if (d < bestAmtD) { bestAmtD = d; bestAmt = a; }
          });
          if (bestAmt && bestAmtD < 120) flagAmt = bestAmt;
        }
        if (!flagAmt) {
          for (var fk = 0; fk < amts.length; fk++) {
            if (amts[fk].role !== 'balance' && amts[fk].val !== 0) { flagAmt = amts[fk]; break; }
          }
        }
        if ((flagDir === 'in' || flagDir === 'out') && flagAmt && flagAmt.val !== 0) {
          dir = flagDir; amount = Math.abs(flagAmt.val);
        } else {
          /* 标志或金额缺失：落到正负号兜底（与无表头路径同款）。 */
          var nz = null;
          for (var k = 0; k < amts.length - 1; k++) {
            if (amts[k].val !== 0) { nz = amts[k]; break; }
          }
          if (!nz) { skipped++; errors.push('第 ' + (li + 1) + ' 行金额全为 0，已跳过'); return; }
          amount = Math.abs(nz.val);
          dir = nz.val < 0 ? 'out' : 'in';
        }
      } else {
        /* 列角色未标出时：取余额之外的第一个非零金额，金额为负记支出，
         * 正数无法区分时记收入并在备注标明（兜底，不静默丢行）。 */
        var nz = null;
        for (var k = 0; k < amts.length - 1; k++) {
          if (amts[k].val !== 0) { nz = amts[k]; break; }
        }
        if (!nz) { skipped++; errors.push('第 ' + (li + 1) + ' 行金额全为 0，已跳过'); return; }
        amount = Math.abs(nz.val);
        dir = nz.val < 0 ? 'out' : 'in';
      }
      if (amount == null || amount === 0) { skipped++; return; }
      /* 对方户名 / 账号 / 摘要：有表头列定位时按 x 取；无表头时退回文本法。 */
      var cp = '', acct = '', note = '';
      if (cols && cols.cpX != null && cols.debitX != null) {
        var cpToks = [], acctToks = [], noteToks = [];
        toks.forEach(function (tk) {
          if (cols.acctX != null && tk.x >= cols.cpX && tk.x < cols.acctX) cpToks.push(tk.str);
          else if (cols.acctX != null && tk.x >= cols.acctX && tk.x < cols.debitX) acctToks.push(tk.str);
          else if (cols.noteX != null && tk.x >= cols.noteX) noteToks.push(tk.str);
        });
        cp = cpToks.join('').trim();
        acct = acctToks.join('').trim();
        note = noteToks.join(' ').trim();
      } else {
        var rest = text.replace(PDF_DATE_RE, ' ').replace(PDF_MD_RE, ' ').replace(PDF_TIME_RE, ' ')
          .replace(/-?\d{1,3}(?:,\d{3})*\.\d{2}|-?\d+\.\d{2}/g, ' ')
          .replace(/借方|贷方|借|贷|收入|支出|存入|支取|转入|转出|余额|摘要|对方|户名|账号|卡号/g, ' ')
          .replace(/\s+/g, ' ').trim();
        var words = rest.split(' ').filter(function (w) { return w.length >= 2 && !/^\d+$/.test(w); });
        cp = words[0] || '';
        var acctM = /(\d{10,})/.exec(text);
        if (acctM) acct = acctM[1];
        note = words.length > 1 ? words[words.length - 1] : '';
      }
      if (dir === 'in' && !cols) note = note ? note + '（方向未注明，按正数记收入）' : '方向未注明，按正数记收入';
      txns.push({
        date: date, time: time, dir: dir, amount: amount, counterparty: cp,
        account: acct, note: note, source: '', fileName: fileName || '', fileLine: li + 1,
        originalFields: [['PDF 提取文本', text]]
      });
    });
    return { txns: txns, skipped: skipped, dateLines: dateLines, errors: errors.slice(0, 20) };
  }
  /* PDF 账单解析（async）：返回 {kind:'bank', txns, skipped, rows,
   * dateLines, errors[]} 或 {error}。kind 固定 bank。 */
  function parseBillPdf(arrayBuffer, fileName, yearHint) {
    return loadPdfJs().then(function (lib) {
      return lib.getDocument({ data: new Uint8Array(arrayBuffer) }).promise.then(function (doc) {
        var jobs = [];
        for (var p = 1; p <= doc.numPages; p++) {
          jobs.push(doc.getPage(p).then(function (page) {
            return page.getTextContent().then(function (tc) { return pdfPageLines(tc.items || []); });
          }));
        }
        return Promise.all(jobs).then(function (pages) {
          var lines = [];
          pages.forEach(function (ls) { lines = lines.concat(ls); });
          if (!lines.length) return { error: 'PDF 中没有可提取的文字（可能是扫描件图片型 PDF），请导出 CSV 或 Excel 再导入' };
          var cols = findPdfColumns(lines);
          var res = parsePdfLines(lines, fileName || '', yearHint, cols);
          if (!res.dateLines) return { error: '未能识别该 PDF 的交易明细表（未找到交易日期列），请导出 CSV 或 Excel 再导入' };
          if (!res.txns.length)
            return { error: 'PDF 中找到 ' + res.dateLines + ' 行含日期的记录，但没有解析出有效交易（金额/方向无法识别），请导出 CSV 或 Excel 再导入' };
          return { kind: 'bank', txns: res.txns, skipped: res.skipped, rows: lines.length, dateLines: res.dateLines, errors: res.errors };
        });
      }).catch(function (e) {
        return { error: 'PDF 解析失败：' + (e && e.message ? e.message : e) };
      });
    }).catch(function (e) {
      return { error: 'PDF 解析库加载失败：' + (e && e.message ? e.message : e) };
    });
  }

  /* ---------- 分析 ---------- */
  /* 时段过滤：start/end 为 'YYYY-MM-DD' 或空；返回过滤后的交易数组。 */
  function filterByPeriod(txns, start, end) {
    if (!start && !end) return (txns || []).slice();
    return (txns || []).filter(function (t) {
      if (!t.date) return false;
      if (start && t.date < start) return false;
      if (end && t.date > end) return false;
      return true;
    });
  }
  function analyze(rec, opts) {
    rec = normRec(rec) || normRec({ id: 'tmp' });
    opts = opts || {};
    var start = opts.startDate !== undefined ? opts.startDate : (rec.analysisStart || '');
    var end = opts.endDate !== undefined ? opts.endDate : (rec.analysisEnd || '');
    var list = scopedTxns(rec, opts); /* R89-ZJ-ANALYZE */
    var th = rec.threshold;
    var totalInC = 0, totalOutC = 0, inCount = 0, outCount = 0, bigCount = 0, bigTotalC = 0;
    var cpMap = {};
    var bigTxns = [];
    list.forEach(function (t) {
      var cents = Math.round(t.amount * 100);
      var name = canonicalCp(t.counterparty, rec); /* R89-ZJ-ANALYZE-CP */
      var cp = cpMap[name];
      if (!cp) cp = cpMap[name] = { name: name, inAmt: 0, inCount: 0, outAmt: 0, outCount: 0 };
      if (t.dir === 'in') { totalInC += cents; inCount++; cp.inAmt += cents; cp.inCount++; }
      else { totalOutC += cents; outCount++; cp.outAmt += cents; cp.outCount++; }
      if (t.amount >= th) { bigCount++; bigTotalC += cents; bigTxns.push(t); }
    });
    var cps = Object.keys(cpMap).map(function (k) {
      var c = cpMap[k];
      return {
        name: c.name, inAmt: c.inAmt / 100, inCount: c.inCount,
        outAmt: c.outAmt / 100, outCount: c.outCount, net: (c.inAmt - c.outAmt) / 100
      };
    });
    cps.sort(function (a, b) { return Math.abs(b.net) - Math.abs(a.net); });
    bigTxns.sort(function (a, b) {
      if (a.date !== b.date) return String(b.date) < String(a.date) ? -1 : 1;
      return b.amount - a.amount;
    });
    return {
      totalIn: totalInC / 100, totalOut: totalOutC / 100, net: (totalInC - totalOutC) / 100,
      count: list.length, inCount: inCount, outCount: outCount,
      bigCount: bigCount, bigTotal: bigTotalC / 100,
      counterparties: cps, bigTxns: bigTxns
    };
  }
  function txnKey(t) {
    /* 精确键含时间：同一天同一对方同一金额、但时间不同（例如相隔
     * 2 秒的银行回单）不是精确重复，那是窗口去重的范围；不含时间
     * 会把它们误判成同一笔（dedup-test.csv 第 3–4 行、第 5–6 行）。 */
    return [t.date || '', t.time || '', t.dir || '', (Math.round(t.amount * 100) / 100).toFixed(2),
      String(t.counterparty || ''), String(t.note || '')].join('|');
  }
  /* 窗口去重键：方向 + 金额（分）+ 对方；时间窗口内出现即算重复。
   * 只有双方都有完整时间戳（日期+时间）时才按窗口判，否则退回精确键。 */
  function txnWindowKey(t) {
    return [t.dir || '', (Math.round(t.amount * 100) / 100).toFixed(2),
      String(t.counterparty || '')].join('|');
  }
  /* ---------- R89-ZJ-CANON：对手方归一化 + 账号/时段过滤 ----------
   * 归一规则：① 别名映射（rec.aliases，{标准名:[别名...]}，界面
   * “别名=标准名”，如“小张=张三；阿李=李四”，多别名可写“小张,张小三=张三”）；
   * ② 卡号去空格/横杠后相同视为同一账号（normAccount）；③ 同名不同卡号
   * 按人归一（canonicalCp 按名归一，账号只用于 R7 同人多卡判定）；
   * ④ 名字内部空格忽略（“王 五”=“王五”）。归一后 analyze / TOP /
   * 关系图 / 明细 / 规则 / 画像按同一人汇总；去重键仍用原始值（行级
   * 身份不变），溯源仍显示原始文件名与行号。 */
  function normAccount(a) {
    return String(a == null ? '' : a).replace(/[\s\-]/g, '').toUpperCase();
  }
  function upstreamAccount(value) {
    var account = normAccount(value);
    return /^[A-Z0-9_.@+]+$/.test(account) && !/X{3,}/.test(account) ? account : '';
  }
  function normAliases(a) {
    if (typeof a === 'string') return parseAliasText(a);
    var out = {};
    if (!a || typeof a !== 'object') return out;
    Object.keys(a).forEach(function (k) {
      var key = String(k || '').replace(/\s+/g, '');
      if (!key) return;
      var vs = a[k];
      if (!Array.isArray(vs)) vs = [vs];
      var arr = [];
      vs.forEach(function (v) { var s = String(v == null ? '' : v).replace(/\s+/g, ''); if (s && arr.indexOf(s) < 0) arr.push(s); });
      if (arr.length) out[key] = arr;
    });
    return out;
  }
  function parseAliasText(text) {
    var out = {};
    String(text || '').split(/[；;]/).forEach(function (g) {
      var parts = String(g || '').split('=');
      if (parts.length < 2) return;
      var canon = String(parts[parts.length - 1] || '').replace(/\s+/g, '');
      if (!canon) return;
      var vs = String(parts.slice(0, -1).join('=') || '').split(/[,，、]/).map(function (x) { return String(x || '').replace(/\s+/g, ''); }).filter(function (x) { return !!x && x !== canon; });
      if (!vs.length) return;
      if (!out[canon]) out[canon] = [];
      vs.forEach(function (v) { if (out[canon].indexOf(v) < 0) out[canon].push(v); });
    });
    return out;
  }
  function aliasesToText(aliases) {
    var gs = [];
    Object.keys(aliases || {}).forEach(function (k) {
      (aliases[k] || []).forEach(function (v) { gs.push(v + '=' + k); });
    });
    return gs.join('；');
  }
  function canonicalCp(name, rec) {
    var raw = String(name || '').replace(/\s+/g, '') || '（未注明对方）';
    var aliases = normAliases((rec && rec.aliases) || {});
    var keys = Object.keys(aliases);
    for (var i = 0; i < keys.length; i++) {
      var k = keys[i];
      if (raw === k) return k;
      var vs = aliases[k] || [];
      for (var j = 0; j < vs.length; j++) if (raw === vs[j]) return k;
    }
    return raw;
  }
  function monthKey(date) { return String(date || '').slice(0, 7); }
  function hourOfTxn(t) {
    if (!t || !t.time) return -1;
    var p = String(t.time).split(':');
    var h = parseInt(p[0], 10);
    return isFinite(h) ? h : -1;
  }
  function scopedTxns(rec, opts) {
    opts = opts || {};
    var start = opts.startDate !== undefined ? opts.startDate : (rec.analysisStart || '');
    var end = opts.endDate !== undefined ? opts.endDate : (rec.analysisEnd || '');
    var acct = opts.account !== undefined ? opts.account : (rec.acctFilter || '');
    /* R93 AU-M6：“只看大额”全局筛选——屏幕渲染点经 opts.onlyBig 传入
     * （renderRelGraph / renderTop / renderAll→analyze→renderCp / renderDetail）；
     * 导出（Word/PDF/Excel/关系图 PDF）不传 onlyBig，保持全量。 */
    var normalizedAccount = acct ? normAccount(acct) : '';
    return (rec.txns || []).filter(function (t) {
      if ((start || end) && (!t.date || (start && t.date < start) || (end && t.date > end))) return false;
      if (acct && normAccount(t.account || '') !== normalizedAccount) return false;
      return !opts.onlyBig || t.amount >= rec.threshold;
    });
  }

  /* ---------- 持久化 ---------- */
  var LS_KEY = 'bzlZijinV1'; /* R88 D36：业务数据全账号共享，LS 镜像键去 uid 化。一次性迁移见下。 */
  /* R88 D36 一次性迁移：把各账号遗留的 u:<uid>:bzlZijinV1 合并进共享键
   * （同 id 以 updatedAt/createdAt 较新者为准），迁完删遗留键。注意：
   * Electron 下文件（主进程 userDir/<uid>/bzl-zijin.json）为准、LS 只做
   * 同会话镜像，真正的跨账号共享还须主进程侧把 bzlUserFile 改回全局路径
   * （本轮未动 electron-main.js，见报告）。 */
  (function _bzlMigrateSharedZijin() {
    try {
      var ls = window.localStorage; if (!ls) return;
      var re = /^u:[^:]+:bzlZijinV1$/;
      var keys = [];
      for (var i = 0; i < ls.length; i++) { var k = ls.key(i); if (k && re.test(k)) keys.push(k); }
      if (!keys.length) return;
      var shared = [];
      try { var _s = JSON.parse(ls.getItem(LS_KEY) || '[]'); if (Array.isArray(_s)) shared = _s; } catch (e) {}
      var byId = {};
      shared.forEach(function (c) { if (c && c.id) byId[c.id] = c; });
      function _ts(c) { return Date.parse(String(c.updatedAt || c.createdAt || '')) || 0; }
      keys.forEach(function (key) {
        try {
          var arr = JSON.parse(ls.getItem(key) || '[]');
          if (!Array.isArray(arr)) return;
          arr.forEach(function (c) {
            if (!c || !c.id) return;
            var old = byId[c.id];
            if (!old || _ts(c) > _ts(old)) byId[c.id] = c;
          });
        } catch (e) {}
      });
      var out = Object.keys(byId).map(function (id) { return byId[id]; });
      try { ls.setItem(LS_KEY, JSON.stringify(out)); } catch (e) {}
      keys.forEach(function (key) { try { ls.removeItem(key); } catch (e) {} });
    } catch (e) {}
  })();
  var _cache = null, _cacheLoaded = false;
  function loadLS() {
    try {
      var raw = window.localStorage && window.localStorage.getItem(LS_KEY);
      var arr = raw ? JSON.parse(raw) : [];
      _cache = Array.isArray(arr) ? arr : [];
    } catch (e) { _cache = []; }
    _cacheLoaded = true;
    return _cache;
  }
  function normSettings(s) {
    s = s || {};
    function num(v, def, lo, hi) {
      var n = parseFloat(v);
      if (!isFinite(n)) return def;
      if (n < lo) return lo;
      if (n > hi) return hi;
      return n;
    }
    return {
      dedupMode: (s.dedupMode === 'window' || s.dedupMode === 'exact') ? s.dedupMode : 'exact',
      dedupWindowSec: num(s.dedupWindowSec, 2, 0, 3600),
      chainWindowH: num(s.chainWindowH, 72, 1, 720),
      chainMaxLayers: Math.round(num(s.chainMaxLayers, 4, 2, 10)),
      chainRatio: num(s.chainRatio, 0.8, 0.5, 1),
      topN: Math.round(num(s.topN, 10, 5, 50)),
      /* R89-ZJ-SETTINGS：9 条规则 + 回流 + 打散归集 + 画像阈值（全可调；
       * 默认值取 DMSeek 2026-11-25 版逐条阈值与 JINGZHEN-METHODS.md §六 D1–D6）。 */
      rule1FreqCount: Math.round(num(s.rule1FreqCount, 30, 1, 1000)),
      rule1BigAmt: num(s.rule1BigAmt, 100000, 1000, 100000000),
      rule1MonthAmt: num(s.rule1MonthAmt, 500000, 1000, 1000000000),
      rule1GatherCount: Math.round(num(s.rule1GatherCount, 10, 1, 1000)),
      rule2SingleAmt: num(s.rule2SingleAmt, 50000, 1000, 100000000),
      rule2MonthCount: Math.round(num(s.rule2MonthCount, 3, 1, 100)),
      rule2MonthAmt: num(s.rule2MonthAmt, 10000, 100, 100000000),
      rule2DaysBefore: Math.round(num(s.rule2DaysBefore, 30, 1, 365)),
      rule3MonthCount: Math.round(num(s.rule3MonthCount, 10, 1, 1000)),
      rule3MonthAmt: num(s.rule3MonthAmt, 10000, 100, 100000000),
      rule3RepeatCp: Math.round(num(s.rule3RepeatCp, 5, 1, 100)),
      rule4MonthCount: Math.round(num(s.rule4MonthCount, 10, 1, 1000)),
      rule4MonthAmt: num(s.rule4MonthAmt, 5000, 100, 100000000),
      rule4MinDays: Math.round(num(s.rule4MinDays, 5, 1, 31)),
      rule5SmallAmt: num(s.rule5SmallAmt, 1000, 10, 100000),
      rule5BigAmt: num(s.rule5BigAmt, 100000, 1000, 100000000),
      rule5OutH: num(s.rule5OutH, 2, 0.25, 72),
      rule6MinIn: Math.round(num(s.rule6MinIn, 5, 2, 1000)),
      rule6Concentration: num(s.rule6Concentration, 0.7, 0.1, 1),
      rule7WindowH: num(s.rule7WindowH, 2, 0.25, 72),
      rule8MonthCount: Math.round(num(s.rule8MonthCount, 5, 1, 1000)),
      rule8TestAmt: num(s.rule8TestAmt, 10, 1, 1000),
      rule8TestH: num(s.rule8TestH, 1, 0.25, 72),
      rule8BigAmt: num(s.rule8BigAmt, 10000, 100, 100000000),
      rule8AfterH: num(s.rule8AfterH, 1, 0.25, 72),
      rule9MonthCount: Math.round(num(s.rule9MonthCount, 10, 1, 1000)),
      rule9MonthAmt: num(s.rule9MonthAmt, 5000, 100, 100000000),
      rule9WindowH: num(s.rule9WindowH, 2, 0.25, 72),
      rule9RatioStd: num(s.rule9RatioStd, 0.1, 0.01, 1),
      rule10MinAmt: num(s.rule10MinAmt, 50000, 1000, 100000000), /* DMSeek ⑤ R10 周末大额 */
      rule11MinAmt: num(s.rule11MinAmt, 50000, 1000, 100000000), /* DMSeek ⑤ R11 节日窗口大额 */
      refluxScoreHit: Math.round(num(s.refluxScoreHit, 70, 0, 100)),
      refluxScoreHot: Math.round(num(s.refluxScoreHot, 85, 0, 100)),
      gatherRateHit: num(s.gatherRateHit, 70, 1, 100),
      nightStartH: Math.round(num(s.nightStartH, 0, 0, 23)),
      nightEndH: Math.round(num(s.nightEndH, 6, 0, 23)),
      nightPctHit: num(s.nightPctHit, 30, 1, 100),
      tagInMax: Math.round(num(s.tagInMax, 3, 1, 100)),
      tagOutMin: Math.round(num(s.tagOutMin, 10, 1, 1000)),
      tagRatio: num(s.tagRatio, 5, 1, 100),
      tagTransDiffPct: num(s.tagTransDiffPct, 10, 1, 100),
      tagTransMin: Math.round(num(s.tagTransMin, 5, 1, 1000))
    };
  }
  function normSource(s) {
    s = s || {};
    return {
      id: String(s.id || ''), name: String(s.name || ''), kind: String(s.kind || 'bank'),
      fileName: String(s.fileName || ''), sheet: String(s.sheet || ''), importedAt: s.importedAt || '',
      ownerAccount: upstreamAccount(s.ownerAccount),
      count: +s.count || 0, inCount: +s.inCount || 0, outCount: +s.outCount || 0,
      fileHash: String(s.fileHash || ''), rows: +s.rows || 0,
      inAmtC: +s.inAmtC || 0, outAmtC: +s.outAmtC || 0
    };
  }
  function normTxn(t) {
    t = t || {};
    var amt = parseFloat(t.amount);
    if (!isFinite(amt)) amt = 0;
    return {
      date: String(t.date || ''), time: String(t.time || ''),
      dir: t.dir === 'out' ? 'out' : 'in',
      amount: Math.round(Math.abs(amt) * 100) / 100,
      counterparty: String(t.counterparty || ''), account: String(t.account || ''),
      channel: String(t.channel || ''), reference: String(t.reference || '').trim(),
      note: String(t.note || ''), source: String(t.source || ''),
      fileName: String(t.fileName || ''), fileLine: +t.fileLine || 0, sheet: String(t.sheet || ''),
      originalFields: Array.isArray(t.originalFields) ? t.originalFields.filter(function (field) {
        return Array.isArray(field) && field.length === 2;
      }).map(function (field) { return [String(field[0]), String(field[1])]; }) : []
    };
  }
  function normImportReport(r) {
    r = r || {};
    return {
      batchId: String(r.batchId || ''), startedAt: r.startedAt || '', finishedAt: r.finishedAt || '',
      durationMs: +r.durationMs || 0,
      files: Array.isArray(r.files) ? r.files.map(function (f) {
        return {
          name: String(f.name || ''), kind: String(f.kind || ''),
          rows: +f.rows || 0, parsed: +f.parsed || 0, added: +f.added || 0,
          dup: +f.dup || 0, dupExact: +f.dupExact || 0, dupWindow: +f.dupWindow || 0,
          skipped: +f.skipped || 0, skippedFile: !!f.skippedFile, errors: Array.isArray(f.errors) ? f.errors.slice(0, 20) : [],
          amounts: f.amounts ? { parsedIn: +f.amounts.parsedIn || 0, parsedOut: +f.amounts.parsedOut || 0,
            addedIn: +f.amounts.addedIn || 0, addedOut: +f.amounts.addedOut || 0 } : null,
          durationMs: +f.durationMs || 0
        };
      }) : [],
      totals: r.totals || { files: 0, parsed: 0, added: 0, dup: 0, skipped: 0, errors: 0, skippedFiles: 0 }
    };
  }
  function normRec(r) {
    if (!r || typeof r !== 'object') return null;
    var th = parseFloat(r.threshold);
    if (!isFinite(th) || th < 0) th = 50000;
    return {
      id: String(r.id || ''), caseId: String(r.caseId || ''), caseName: String(r.caseName || ''),
      threshold: th,
      sources: Array.isArray(r.sources) ? r.sources.map(normSource).filter(function (s) { return s.id; }) : [],
      txns: Array.isArray(r.txns) ? r.txns.map(normTxn) : [],
      analysisStart: String(r.analysisStart || ''), analysisEnd: String(r.analysisEnd || ''),
      name: String(r.name || ''), closeDate: String(r.closeDate || ''),
      aliases: normAliases(r.aliases), acctFilter: String(r.acctFilter || ''), /* R89-ZJ-REC */
      settings: normSettings(r.settings),
      clues: Array.isArray(r.clues) ? r.clues.map(normClue) : [], /* DMSeek ④ + C2 §0.3 共享 sink */
      tasks: Array.isArray(r.tasks) ? r.tasks.map(normTask) : [], /* DMSeek ③ */
      confirm: normConfirm(r.confirm), /* DMSeek ① */
      cpTypes: normCpTypes(r.cpTypes), /* DMSeek ② 人员类型手动标注 */
      assets: Array.isArray(r.assets) ? r.assets.map(normAsset) : [], /* DMSeek ⑦ */
      importReports: Array.isArray(r.importReports) ? r.importReports.map(normImportReport).slice(0, 10) : [],
      analysisTemplate: Object.hasOwn(ANALYSIS_TEMPLATES, r.analysisTemplate) ? r.analysisTemplate : 'all',
      accountPeople: Array.isArray(r.accountPeople) ? r.accountPeople.map(normAccountPerson).filter(Boolean) : [],
      upstreamTraces: Array.isArray(r.upstreamTraces) ? r.upstreamTraces.filter(function (trace) {
        return trace && typeof trace.id === 'string' && typeof trace.startKey === 'string' && Array.isArray(trace.rows);
      }) : [],
      createdAt: r.createdAt || '', updatedAt: r.updatedAt || ''
    };
  }
  /* ---------- DMSeek ④ + C2 §0.3：共享线索 sink rec.clues[] ----------
   * 容量上限 500；超限先删最旧 rejected，再删最旧 confirmed，永不删 pending。
   * 合并规则：资金侧行按 counterparty（canonicalCp 归一）合并为一行
   * （笔数/金额求和，firstDate 取最小、lastDate 取最大，sources 并集）；
   * C2 行（source 'c2-qa' 或 qaIndex>=0）不参与资金侧合并，以 id 独立存在。 */
  var CLUE_STATUS_LABEL = { pending: '待核', confirmed: '已核实', rejected: '已驳回' };
  var CLUE_MAX = 500;
  function normClue(c) {
    c = c || {};
    var amt = (c.amount == null || c.amount === '') ? null : parseFloat(c.amount);
    if (amt != null && !isFinite(amt)) amt = null;
    var st = c.status;
    if (st !== 'confirmed' && st !== 'rejected') st = 'pending';
    var dk = c.dateKind;
    if (dk !== 'absolute' && dk !== 'relative') dk = 'none';
    return {
      id: String(c.id || uid('clue')), source: String(c.source || ''),
      sources: Array.isArray(c.sources) && c.sources.length ? c.sources.map(function (x) { return String(x); }) : [String(c.source || '')],
      counterparty: String(c.counterparty || ''), status: st,
      note: String(c.note || ''), createdAt: c.createdAt || new Date().toISOString(),
      docId: String(c.docId || ''), docName: String(c.docName || ''),
      caseId: String(c.caseId || ''), qaIndex: (typeof c.qaIndex === 'number' && isFinite(c.qaIndex)) ? c.qaIndex : -1,
      q: String(c.q || '').slice(0, 200), a: String(c.a || '').slice(0, 200),
      cardNo: String(c.cardNo || ''), cardRaw: String(c.cardRaw || ''),
      amount: amt, amountRaw: String(c.amountRaw || ''),
      date: String(c.date || ''), time: String(c.time || ''), dateKind: dk,
      relativeRaw: String(c.relativeRaw || ''), anchorDate: String(c.anchorDate || ''),
      dir: (c.dir === 'in' || c.dir === 'out') ? c.dir : '',
      confirmedTxnKey: String(c.confirmedTxnKey || ''),
      count: +c.count || 0, totalAmt: +c.totalAmt || 0,
      inAmt: +c.inAmt || 0, outAmt: +c.outAmt || 0,
      firstDate: String(c.firstDate || ''), lastDate: String(c.lastDate || '')
    };
  }
  function normTask(t) {
    t = t || {};
    var st = t.status;
    if (st !== '执行中' && st !== '已完成') st = '待执行';
    return {
      id: String(t.id || uid('task')), name: String(t.name || ''),
      subjectCp: String(t.subjectCp || ''),
      counterparties: Array.isArray(t.counterparties) ? t.counterparties.map(function (x) { return String(x); }).filter(function (x) { return !!x; }) : [],
      startDate: String(t.startDate || ''), endDate: String(t.endDate || ''),
      minTotalAmt: Math.max(0, parseFloat(t.minTotalAmt) || 0),
      status: st, createdAt: t.createdAt || new Date().toISOString(),
      resultSummary: String(t.resultSummary || '')
    };
  }
  /* DMSeek ⑦ 财产归一化（与 lib/bzl-zijin-property.js 的 normalizeAsset 同字段；
   * 本函数是 normRec 侧的本地副本，property 模块未加载时也能归一化）。 */
  function normAsset(a) {
    a = a || {};
    var amt = parseFloat(a.amount);
    if (!isFinite(amt)) amt = 0;
    return {
      kind: String(a.kind || ''), holder: String(a.holder || ''),
      itemName: String(a.itemName || ''), identifier: String(a.identifier || ''),
      amount: Math.round(Math.abs(amt) * 100) / 100,
      acquiredDate: String(a.acquiredDate || ''),
      source: String(a.source || ''), fileName: String(a.fileName || ''),
      fileLine: +a.fileLine || 0
    };
  }
  function normConfirm(c) {
    if (!c || typeof c !== 'object') return null;
    var items = c.items || {};
    return {
      items: { rel: !!items.rel, tags: !!items.tags, infer: !!items.infer },
      subjects: Array.isArray(c.subjects) ? c.subjects.map(function (x) { return String(x); }) : [],
      confirmedAt: c.confirmedAt || ''
    };
  }
  var CP_TYPES = ['个人', '个体工商户', '企业', '机关事业单位', '未知'];
  function normCpTypes(m) {
    var out = {};
    if (!m || typeof m !== 'object') return out;
    Object.keys(m).forEach(function (k) {
      var v = String(m[k] || '');
      if (CP_TYPES.indexOf(v) >= 0) out[String(k)] = v;
    });
    return out;
  }
  function isConfirmed(rec) { return !!(rec && rec.confirm && rec.confirm.confirmedAt); }
  function confirmItemOn(rec, key) {
    return !!(rec && rec.confirm && rec.confirm.items && rec.confirm.items[key]);
  }
  function hasClueSource(rec) {
    return ((rec && rec.sources) || []).some(function (s) { return s.kind === 'clue'; });
  }
  function _clueEnforceCap(rec, target) {
    if (target == null) target = CLUE_MAX;
    var clues = rec.clues || [];
    while (clues.length > target) {
      var idx = -1, oldest = Infinity;
      for (var i = 0; i < clues.length; i++) {
        if (clues[i].status !== 'rejected') continue;
        var ts = Date.parse(clues[i].createdAt || '') || 0;
        if (ts < oldest) { oldest = ts; idx = i; }
      }
      if (idx < 0) {
        oldest = Infinity;
        for (var j = 0; j < clues.length; j++) {
          if (clues[j].status !== 'confirmed') continue;
          var ts2 = Date.parse(clues[j].createdAt || '') || 0;
          if (ts2 < oldest) { oldest = ts2; idx = j; }
        }
      }
      if (idx < 0) return false; /* 全是 pending，永不删：调用方不写入 */
      clues.splice(idx, 1);
    }
    return true;
  }
  /* 写入一条线索（不保存，调用方 saveRec）。资金侧行按对手方合并；
   * C2 行独立存在。同一写入键（来源+对手方）重复写入时跳过（幂等，
   * 不重复计笔数/金额，行保持第一次写入的值）；不同来源仍按对手方
   * 合并。返回写入/合并后的行；满 500 且全 pending 时返回 null。 */
  function addClue(rec, clue) {
    rec = rec || {};
    if (!Array.isArray(rec.clues)) rec.clues = [];
    var c = normClue(clue);
    if (!c.caseId) c.caseId = String(rec.caseId || '');
    var isC2 = (c.source === 'c2-qa' || c.qaIndex >= 0);
    if (!isC2) {
      var canon = canonicalCp(c.counterparty, rec);
      for (var i = 0; i < rec.clues.length; i++) {
        var ex = rec.clues[i];
        if (ex.source === 'c2-qa' || ex.qaIndex >= 0) continue;
        if (canonicalCp(ex.counterparty, rec) !== canon) continue;
        /* 小修轮（设计定夺：重复点不重复计）：同一写入键已存在时
         * 直接返回原行，不累加笔数/金额、不改其它字段。 */
        if (c.source && ex.source === c.source) return ex;
        ex.count += c.count; ex.totalAmt += c.totalAmt;
        ex.inAmt += c.inAmt; ex.outAmt += c.outAmt;
        if (c.firstDate && (!ex.firstDate || c.firstDate < ex.firstDate)) ex.firstDate = c.firstDate;
        if (c.lastDate && (!ex.lastDate || c.lastDate > ex.lastDate)) ex.lastDate = c.lastDate;
        (c.sources || []).forEach(function (s) { if (s && ex.sources.indexOf(s) < 0) ex.sources.push(s); });
        if (!ex.source && c.source) ex.source = c.source;
        if (c.note && ex.note.indexOf(c.note) < 0) ex.note = ex.note ? ex.note + '；' + c.note : c.note;
        return ex;
      }
    }
    if (rec.clues.length >= CLUE_MAX && !_clueEnforceCap(rec, CLUE_MAX - 1)) return null;
    rec.clues.push(c);
    return c;
  }
  function setClueStatus(rec, id, status) {
    if (!rec || !Array.isArray(rec.clues)) return false;
    if (status !== 'confirmed' && status !== 'rejected') status = 'pending';
    for (var i = 0; i < rec.clues.length; i++) {
      if (rec.clues[i].id === id) { rec.clues[i].status = status; return true; }
    }
    return false;
  }
  function _clueAggTxns(rec, txns) {
    var agg = { count: 0, totalAmt: 0, inAmt: 0, outAmt: 0, firstDate: '', lastDate: '' };
    (txns || []).forEach(function (t) {
      var cents = Math.round((t.amount || 0) * 100);
      agg.count++;
      agg.totalAmt += cents / 100;
      if (t.dir === 'in') agg.inAmt += cents / 100; else agg.outAmt += cents / 100;
      if (t.date) {
        if (!agg.firstDate || t.date < agg.firstDate) agg.firstDate = t.date;
        if (!agg.lastDate || t.date > agg.lastDate) agg.lastDate = t.date;
      }
    });
    agg.totalAmt = Math.round(agg.totalAmt * 100) / 100;
    agg.inAmt = Math.round(agg.inAmt * 100) / 100;
    agg.outAmt = Math.round(agg.outAmt * 100) / 100;
    return agg;
  }
  function addClueFromCp(rec, cp, source) {
    var list = scopedTxns(rec, {}).filter(function (t) { return canonicalCp(t.counterparty, rec) === canonicalCp(cp, rec); });
    var agg = _clueAggTxns(rec, list);
    return addClue(rec, {
      source: source || 'zijin-top', counterparty: canonicalCp(cp, rec),
      count: agg.count, totalAmt: agg.totalAmt, inAmt: agg.inAmt, outAmt: agg.outAmt,
      firstDate: agg.firstDate, lastDate: agg.lastDate, note: '对手方汇总'
    });
  }
  function addClueFromAnom(rec, ruleId, hit) {
    if (!hit) return null;
    var def = null;
    R89_RULE_DEFS.forEach(function (d) { if (d.id === ruleId) def = d; });
    var byCp = {};
    (hit.txns || []).forEach(function (t) {
      var k = canonicalCp(t.counterparty, rec);
      byCp[k] = (byCp[k] || 0) + 1;
    });
    var cp = '', best = 0;
    Object.keys(byCp).forEach(function (k) { if (byCp[k] > best) { best = byCp[k]; cp = k; } });
    if (!cp) cp = String(hit.key || '');
    var agg = _clueAggTxns(rec, hit.txns || []);
    return addClue(rec, {
      source: 'zijin-anom', counterparty: cp,
      count: agg.count, totalAmt: agg.totalAmt, inAmt: agg.inAmt, outAmt: agg.outAmt,
      firstDate: agg.firstDate, lastDate: agg.lastDate,
      note: (ruleId + ' ' + (def ? def.name : '') + '：' + (hit.label || '')).slice(0, 100)
    });
  }
  function addClueFromReflux(rec, loop) {
    if (!loop) return null;
    var agg = _clueAggTxns(rec, loop.txns || []);
    return addClue(rec, {
      source: 'zijin-reflux', counterparty: loop.startCp || '',
      count: agg.count, totalAmt: agg.totalAmt, inAmt: agg.inAmt, outAmt: agg.outAmt,
      firstDate: agg.firstDate, lastDate: agg.lastDate,
      note: ('回流闭环 ' + loop.segments + ' 段 ' + loop.score + ' 分（' + loop.level + '）').slice(0, 100)
    });
  }
  function addClueFromTask(rec, task, row) {
    if (!task || !row) return null;
    return addClue(rec, {
      source: 'task', counterparty: row.cp || '',
      count: row.count || 0, totalAmt: row.totalAmt || 0,
      inAmt: row.inAmt || 0, outAmt: row.outAmt || 0,
      firstDate: row.firstDate || '', lastDate: row.lastDate || '',
      note: ('往来任务“' + (task.name || '') + '”').slice(0, 100)
    });
  }
  /* C2 资金侧确认（§0.3）：调 importTxns 写一笔 txns。note 固定写
   * “笔录线索”+ 线索 id，不塞自由引文（否则 txnKey 去重失效）；引文只活在
   * 线索记录的 q/a 快照里，溯源凭 confirmedTxnKey 反查。重复确认幂等：
   * 已有 confirmedTxnKey 直接返回（added 0）。 */
  function confirmClue(rec, clueId) {
    rec = rec || {};
    var clue = null;
    (rec.clues || []).forEach(function (c) { if (c.id === clueId) clue = c; });
    if (!clue) return Promise.resolve({ ok: false, error: '线索不存在' });
    if (clue.confirmedTxnKey) return Promise.resolve({ ok: true, added: 0, dup: 1, txnKey: clue.confirmedTxnKey, already: true });
    if (!clue.date || clue.amount == null || !clue.dir)
      return Promise.resolve({ ok: false, error: '线索缺少日期、金额或方向，无法确认（结构门）' });
    if (clue.amount === 0) return Promise.resolve({ ok: false, error: '金额为 0，无法确认' });
    var txn = normTxn({
      date: clue.date, time: clue.time || '', dir: clue.dir, amount: clue.amount,
      counterparty: clue.counterparty || '', account: clue.cardNo || '',
      note: '笔录线索' + clue.id, source: '', fileName: clue.docName || '', fileLine: (clue.qaIndex >= 0 ? clue.qaIndex + 1 : 0)
    });
    var key = txnKey(txn);
    return importTxns(rec, 'clue', clue.docName || '笔录线索', { kind: 'clue', txns: [txn] }, {}).then(function (r) {
      clue.confirmedTxnKey = key;
      clue.status = 'confirmed';
      return saveRec(rec).then(function () {
        return { ok: true, added: r.added, dup: r.dup, txnKey: key };
      });
    });
  }
  /* ---------- DMSeek ③ 往来任务 ---------- */
  function createTask(rec, fields) {
    rec = rec || {};
    if (!Array.isArray(rec.tasks)) rec.tasks = [];
    if (rec.tasks.length >= 10) return null; /* 上限 10，参照 importReports */
    var t = normTask(fields);
    if (!t.name) t.name = '往来任务' + (rec.tasks.length + 1);
    rec.tasks.push(t);
    return t;
  }
  /* 执行任务（纯算 + 写线索，不保存；调用方 saveRec）：
   * 时间窗复用 scopedTxns；合计金额下限 = 该对手在窗内 inAmt+outAmt ≥ 下限才入结果；
   * 多对手按合计排序。返回 {task, results:[{cp,count,inAmt,outAmt,totalAmt,firstDate,lastDate}]}。 */
  function runTask(rec, task) {
    rec = rec || {};
    task = normTask(task);
    var list = scopedTxns(rec, { startDate: task.startDate, endDate: task.endDate });
    var want = (task.counterparties || []).map(function (c) { return canonicalCp(c, rec); });
    var byCp = {};
    list.forEach(function (t) {
      var cp = canonicalCp(t.counterparty, rec);
      if (want.length && want.indexOf(cp) < 0) return;
      if (!byCp[cp]) byCp[cp] = [];
      byCp[cp].push(t);
    });
    var results = Object.keys(byCp).map(function (cp) {
      var agg = _clueAggTxns(rec, byCp[cp]);
      return { cp: cp, count: agg.count, inAmt: agg.inAmt, outAmt: agg.outAmt, totalAmt: agg.totalAmt, firstDate: agg.firstDate, lastDate: agg.lastDate };
    }).filter(function (r) { return r.totalAmt >= task.minTotalAmt; });
    results.sort(function (a, b) { return b.totalAmt - a.totalAmt; });
    return { task: task, results: results };
  }
  function executeTask(rec, taskId) {
    rec = rec || {};
    var task = null;
    (rec.tasks || []).forEach(function (t) { if (t.id === taskId) task = t; });
    if (!task) return Promise.resolve({ ok: false, error: '任务不存在' });
    task.status = '执行中';
    var out = runTask(rec, task);
    task.status = '已完成';
    var totalCents = 0, totalCount = 0;
    out.results.forEach(function (r) {
      totalCents += Math.round(r.totalAmt * 100);
      totalCount += r.count;
      addClueFromTask(rec, task, r);
    });
    task.resultSummary = '命中 ' + out.results.length + ' 个对手方，共 ' + totalCount + ' 笔、合计 ' + (totalCents / 100).toFixed(2) + ' 元';
    return saveRec(rec).then(function () { return { ok: true, task: task, results: out.results }; });
  }
  function setCpType(rec, cp, type) {
    if (!rec) return false;
    if (CP_TYPES.indexOf(type) < 0) return false;
    if (!rec.cpTypes) rec.cpTypes = {};
    rec.cpTypes[canonicalCp(cp, rec)] = type;
    return true;
  }
  /* DMSeek ⑦：财产文书批量导入（分发 hook 的另一端：显式导入按钮走这里，
   * 不经过账单 importFiles）。返回 {added, errors:[{file, message}]}。 */
  function importPropertyFiles(rec, files) {
    rec = rec || {};
    if (!Array.isArray(rec.assets)) rec.assets = [];
    var mod = (typeof window !== 'undefined') ? window.__bzlZijinProperty : null;
    if (!mod || typeof mod.parsePropertyFile !== 'function')
      return Promise.resolve({ added: 0, errors: [{ file: '', message: '财产解析模块未加载（lib/bzl-zijin-property.js），请重装本版本' }] });
    var added = 0, errors = [];
    var chain = Promise.resolve();
    (files || []).forEach(function (f) {
      chain = chain.then(function () {
        return f.arrayBuffer().then(function (buf) {
          return mod.parsePropertyFile(f.name, buf);
        }).then(function (r) {
          if (r.error) { errors.push({ file: f.name, message: r.error }); return; }
          (r.assets || []).forEach(function (a) { rec.assets.push(normAsset(a)); added++; });
        }).catch(function (e) {
          errors.push({ file: f.name, message: '格式不识别：' + (e && e.message ? e.message : e) });
        });
      });
    });
    return chain.then(function () {
      return saveRec(rec).then(function () { return { added: added, errors: errors }; });
    });
  }
  function validRecs(arr) {
    if (!Array.isArray(arr)) return [];
    var out = [];
    arr.forEach(function (r) { var n = normRec(r); if (n && n.id) out.push(n); });
    return out;
  }
  function loadList() {
    if (_cacheLoaded) return Promise.resolve(_cache || []);
    var b = window.biluDesktop;
    if (b && typeof b.bzlZijinLoad === 'function') {
      return b.bzlZijinLoad().then(function (v) {
        var arr = validRecs(v);
        _cache = arr; _cacheLoaded = true;
        return arr;
      });
    }
    return Promise.resolve(loadLS());
  }
  function saveList(arr) {
    arr = validRecs(arr);
    _cache = arr;
    var b = window.biluDesktop;
    if (b && typeof b.bzlZijinSave === 'function') {
      try {
        var p = b.bzlZijinSave(arr);
        if (p && typeof p.then === 'function') {
          return p.then(function (result) {
            if (!result || result.ok !== true) throw new Error(result && result.error || '数据未写入');
            return true;
          }).catch(function (e) {
            toast('保存资金分析失败：' + (e && e.message ? e.message : e));
            return false;
          });
        }
      } catch (e) {
        toast('保存资金分析失败：' + (e && e.message ? e.message : e));
        return Promise.resolve(false);
      }
      return Promise.resolve(true);
    }
    try {
      window.localStorage.setItem(LS_KEY, JSON.stringify(arr));
      return Promise.resolve(true);
    } catch (e) {
      toast('保存资金分析失败，请检查存储空间。');
      return Promise.resolve(false);
    }
  }
  function listSync() { return _cacheLoaded ? (_cache || []).slice() : []; }
  function getRec(id) {
    return loadList().then(function (arr) {
      for (var i = 0; i < arr.length; i++) if (arr[i].id === id) return arr[i];
      return null;
    });
  }
  function getByCase(caseId) {
    return loadList().then(function (arr) {
      for (var i = 0; i < arr.length; i++)
        if (String(arr[i].caseId || '') === String(caseId)) return arr[i];
      return null;
    });
  }
  function saveRec(rec, confirmed) {
    rec = normRec(rec);
    if (!rec || !rec.id) return Promise.resolve(null);
    rec.updatedAt = new Date().toISOString();
    return loadList().then(function (previous) {
      var arr = previous.slice();
      var found = false;
      for (var i = 0; i < arr.length; i++) {
        if (arr[i].id === rec.id) {
          if (!rec.createdAt && arr[i].createdAt) rec.createdAt = arr[i].createdAt;
          arr[i] = rec; found = true; break;
        }
      }
      if (!found) arr.unshift(rec);
      var write = saveList(arr);
      var pending = _cache;
      return write.then(function (ok) {
        if (ok || !confirmed) return rec;
        if (_cache === pending) _cache = previous;
        return null;
      });
    });
  }
  function createRec(fields) {
    var now = new Date().toISOString();
    var rec = normRec({
      id: uid('zj'), caseId: '', caseName: '', threshold: 50000,
      sources: [], txns: [], createdAt: now, updatedAt: now
    });
    if (fields) {
      if (fields.caseId !== undefined) rec.caseId = String(fields.caseId || '');
      if (fields.caseName !== undefined) rec.caseName = String(fields.caseName || '');
      if (fields.threshold !== undefined) {
        var th = parseFloat(fields.threshold);
        if (isFinite(th) && th >= 0) rec.threshold = th;
      }
    }
    return saveRec(rec).then(function () { return rec; });
  }
  function removeRec(id) {
    return loadList().then(function (arr) {
      var next = arr.filter(function (r) { return !r || r.id !== id; });
      return saveList(next);
    });
  }
  function setCase(zjId, caseId, caseName) {
    return getRec(zjId).then(function (rec) {
      if (!rec) return false;
      rec.caseId = String(caseId || '');
      rec.caseName = String(caseName || '');
      return saveRec(rec).then(function () { return true; });
    });
  }
  /* R89-ZJ-RENAME：分析名称（用户自定名，独立于案件名）。 */
  function displayName(rec) {
    if (!rec) return '';
    return String(rec.name || rec.caseName || '');
  }
  function renameRec(id, newName) {
    newName = String(newName || '').trim();
    if (!newName) return Promise.resolve(false);
    return getRec(id).then(function (rec) {
      if (!rec) return false;
      rec.name = newName;
      return saveRec(rec).then(function () { return true; });
    });
  }

  function clearCase(caseId) {
    return loadList().then(function (arr) {
      var changed = false;
      var next = arr.map(function (r) {
        if (r && String(r.caseId || '') === String(caseId)) {
          changed = true;
          return Object.assign({}, r, { caseId: '', caseName: '' });
        }
        return r;
      });
      if (!changed) return false;
      var write = saveList(next);
      var pending = _cache;
      return write.then(function (ok) {
        if (ok) return true;
        if (_cache === pending) _cache = arr;
        throw new Error('资金分析归属写入失败');
      });
    });
  }
  function createForCase(caseId, caseName) {
    return getByCase(caseId).then(function (ex) {
      if (ex) { showZijinPage(ex.id); return ex; }
      return createRec({ caseId: caseId, caseName: caseName }).then(function (rec) {
        showZijinPage(rec.id);
        return rec;
      });
    });
  }

  /* ---------- 导入：去重 + 批量 ---------- */
  /* 导入一批交易（去重）：返回 {added, dup, dupExact, dupWindow, inCount,
   * outCount, inAmtC, outAmtC}。settings 可配：dedupMode 'exact'（默认，
   * 精确键：日期+方向+金额+对方+备注）或 'window'（2 秒窗口：同方向、
   * 同金额、同对方、时间差 ≤ windowSec 的记一笔；无完整时间戳的退回
   * 精确键）。fileMeta：{fileHash, rows}，用于整文件去重与勾稽。 */
  function importTxns(rec, kind, fileName, parsed, opts) {
    opts = opts || {};
    var ownerAccount = upstreamAccount(opts.ownerAccount);
    var owners = new Map((rec.sources || []).map(function (source) {
      return [source.id, upstreamAccount(source.ownerAccount)];
    }));
    var settings = normSettings((rec && rec.settings) || {});
    if (opts.settings) settings = normSettings(opts.settings);
    var now = new Date().toISOString();
    var srcId = uid('src');
    var exactSeen = new Map(), winSeen = {};
    var matchingUnassigned = new Set((rec.sources || []).filter(function (source) {
      return source.fileHash === opts.fileHash && source.sheet === opts.sheet;
    }).map(function (source) { return source.id; }));
    function rememberExact(key, reference) {
      if (!exactSeen.has(key)) exactSeen.set(key, new Set());
      exactSeen.get(key).add(reference || '');
    }
    (rec.txns || []).forEach(function (t) {
      if ((owners.get(t.source) || '') !== ownerAccount) return;
      if (!ownerAccount && opts.sheet && !matchingUnassigned.has(t.source)) return;
      rememberExact(txnKey(t), t.reference);
      var ms = txnTimeMs(t);
      if (isFinite(ms)) {
        var wk = txnWindowKey(t);
        if (!winSeen[wk]) winSeen[wk] = [];
        winSeen[wk].push({ ms: ms, reference: t.reference });
      }
    });
    var added = 0, dup = 0, dupExact = 0, dupWindow = 0, inC = 0, outC = 0, inAmtC = 0, outAmtC = 0;
    (parsed.txns || []).forEach(function (t) {
      t = normTxn(t);
      t.source = srcId;
      var key = txnKey(t);
      var refs = exactSeen.get(key);
      if (refs && (!t.reference || refs.has('') || refs.has(t.reference))) { dup++; dupExact++; return; }
      if (settings.dedupMode === 'window') {
        var ms = txnTimeMs(t);
        if (isFinite(ms)) {
          var wk = txnWindowKey(t);
          var list = winSeen[wk] || [];
          var hit = false;
          for (var i = 0; i < list.length; i++) {
            var prior = list[i];
            if (t.reference && prior.reference && t.reference !== prior.reference) continue;
            if (Math.abs(prior.ms - ms) <= settings.dedupWindowSec * 1000) { hit = true; break; }
          }
          if (hit) { dup++; dupWindow++; return; }
          if (!winSeen[wk]) winSeen[wk] = [];
          winSeen[wk].push({ ms: ms, reference: t.reference });
        }
      }
      rememberExact(key, t.reference);
      rec.txns.push(t);
      added++;
      var cents = Math.round(t.amount * 100);
      if (t.dir === 'in') { inC++; inAmtC += cents; } else { outC++; outAmtC += cents; }
    });
    /* 全部重复（added===0）时不记一条空来源，否则同一文件每导一次
     * 就多一条 0 笔的来源记录。 */
    if (added > 0) {
      rec.sources.push(normSource({
        id: srcId, name: fileName, kind: parsed.kind || kind, fileName: fileName,
        ownerAccount: ownerAccount, sheet: opts.sheet || '',
        importedAt: now, count: added, inCount: inC, outCount: outC,
        fileHash: opts.fileHash || '', rows: opts.rows || 0,
        inAmtC: inAmtC, outAmtC: outAmtC
      }));
    }
    var resObj = {
      added: added, dup: dup, dupExact: dupExact, dupWindow: dupWindow,
      inCount: inC, outCount: outC, inAmtC: inAmtC, outAmtC: outAmtC,
      skipped: parsed.skipped || 0, kind: parsed.kind || kind, sourceId: added > 0 ? srcId : ''
    };
    if (opts.skipSave) return Promise.resolve(resObj);
    return saveRec(rec).then(function () { return resObj; });
  }
  function removeSource(rec, sourceId) {
    rec.sources = (rec.sources || []).filter(function (s) { return s.id !== sourceId; });
    rec.txns = (rec.txns || []).filter(function (t) { return String(t.source || '') !== String(sourceId); });
    return saveRec(rec);
  }
  function clearAll(rec) {
    rec.sources = [];
    rec.txns = [];
    return saveRec(rec);
  }
  /* 单文件解析分发：按扩展名选解析器。返回 parsed（{kind, txns,
   * skipped, rows, errors?}）或 {error}。 */
  function parseOneFile(name, arrayBuffer, kindHint) {
    /* DMSeek ⑦ 分发 hook（2–3 行级）：文件名像财产文书时走财产解析器；
     * 表头不符时解析器返回明确的“格式不识别”错误，绝不静默错解析。 */
    var _propMod = (typeof window !== 'undefined') ? window.__bzlZijinProperty : null;
    if (_propMod && _propMod.looksLikePropertyFile && _propMod.looksLikePropertyFile(name)) {
      return _propMod.parsePropertyFile(name, arrayBuffer).then(function (pr) {
        if (pr.error) return { error: pr.error };
        return { property: true, kind: 'property', assets: pr.assets || [], rows: pr.rows || 0, skipped: pr.skipped || 0, errors: pr.errors || [] };
      });
    }
    var lower = String(name || '').toLowerCase();
    if (/\.csv$/.test(lower)) {
      try {
        var text = arrayBufferToText(arrayBuffer);
        return Promise.resolve(parseBillText(text, kindHint, name));
      } catch (e) { return Promise.resolve({ error: '读取文件失败：' + (e && e.message ? e.message : e) }); }
    }
    if (/\.xlsx?$/.test(lower)) {
      return Promise.resolve(parseBillXlsx(arrayBuffer, kindHint, name));
    }
    if (/\.pdf$/.test(lower)) {
      return parseBillPdf(arrayBuffer, name);
    }
    return Promise.resolve({ error: '不支持的文件类型（只支持 .csv / .xlsx / .xls / .pdf / .zip / .7z / .rar）：' + name });
  }
  /* 批量导入（R78 ①②③）：files 为 File 数组（多选 / 目录递归），
   * kindHint 为来源选择。zip 展开后逐条目导入；7z/rar 明确报错；
   * 整文件 SHA-256 重复时整文件跳过并明示。返回导入报告对象
   * （同时写进 rec.importReports，保留最近 10 批）。 */
  function importFiles(rec, files, kindHint, opts) { /* R89-ZJ-IMPORT-OPTS */
    opts = opts || {};
    var target = rec;
    rec = Object.assign({}, rec, {
      sources: (rec.sources || []).slice(),
      txns: (rec.txns || []).slice(),
      assets: (rec.assets || []).slice()
    });
    var existedAtStart = listSync().some(function (r) { return r && r.id === rec.id; });
    var startedAt = new Date().toISOString();
    var t0 = Date.now();
    var report = {
      batchId: uid('imp'), startedAt: startedAt, finishedAt: '', durationMs: 0,
      files: [], totals: { files: 0, parsed: 0, added: 0, dup: 0, skipped: 0, errors: 0, skippedFiles: 0 }
    };
    var queue = [];
    (files || []).forEach(function (f) { queue.push({ file: f, displayName: f.webkitRelativePath || f.name || '账单' }); });
    var volRes = groupVolumeFiles(queue); /* R89-ZJ-VOL-USE */
    queue = volRes.singles;
    volRes.groups.forEach(function (g) {
      if (g.complete) {
        queue.push({ file: null, displayName: g.displayName, volumeGroup: g });
      } else {
        var missTxt = g.missing.length ? '缺第 ' + g.missing.join('、') + ' 卷' : '只选了 1 卷（至少需要 2 卷才能确认完整）';
        pushFileResult({
          name: g.displayName, kind: g.kind, rows: 0, parsed: 0, added: 0, dup: 0,
          dupExact: 0, dupWindow: 0, skipped: 0,
          errors: ['分卷不完整：' + g.displayName + ' 已选第 ' + g.haveIndices.join('、') + ' 卷，' + missTxt + '，请一次选齐全部卷再导入，或先解压再导入'],
          durationMs: 0
        });
      }
    });
    var chain = Promise.resolve();
    function checkCancelled() {
      if (opts.signal && opts.signal.aborted) {
        var error = new Error('已取消导入，本批未保存。');
        error.name = 'AbortError';
        throw error;
      }
    }
    function pushFileResult(fr) {
      report.files.push(fr);
      report.totals.files++;
      report.totals.parsed += fr.parsed || 0;
      report.totals.added += fr.added || 0;
      report.totals.dup += fr.dup || 0;
      report.totals.skipped += fr.skipped || 0;
      if (fr.skippedFile) report.totals.skippedFiles++;
      else if (fr.errors && fr.errors.length) report.totals.errors += fr.errors.length;
    }
    function importSingle(displayName, arrayBuffer, kind) {
      checkCancelled();
      var ft0 = Date.now();
      return sha256Hex(arrayBuffer).then(function (hash) {
        var dupFile = (rec.sources || []).find(function (source) {
        return !source.sheet && source.fileHash === hash && source.ownerAccount === upstreamAccount(opts.ownerAccount);
      });
        if (dupFile) {
          pushFileResult({
            name: displayName, kind: kind || '', rows: 0, parsed: 0, added: 0,
            dup: 0, dupExact: 0, dupWindow: 0, skipped: 0, skippedFile: true,
            errors: ['整文件内容与已导入的“' + (dupFile.fileName || dupFile.name) + '”重复，已跳过'],
            durationMs: Date.now() - ft0
          });
          return;
        }
        return parseOneFile(displayName, arrayBuffer, kindHint).then(function (parsed) {
          if (parsed.error) {
            pushFileResult({
              name: displayName, kind: kind || '', rows: 0, parsed: 0, added: 0,
              dup: 0, dupExact: 0, dupWindow: 0, skipped: 0,
              errors: [parsed.error], durationMs: Date.now() - ft0
            });
            return;
          }
          if (parsed.property) {
            (parsed.assets || []).forEach(function (a) { rec.assets.push(normAsset(a)); });
            pushFileResult({
              name: displayName, kind: 'property', rows: parsed.rows || 0,
              parsed: (parsed.assets || []).length, added: (parsed.assets || []).length, dup: 0,
              dupExact: 0, dupWindow: 0, skipped: parsed.skipped || 0,
              errors: (parsed.errors || []).slice(0, 5), durationMs: Date.now() - ft0
            });
            return;
          }
          if (!parsed.txns.length) {
            pushFileResult({
              name: displayName, kind: parsed.kind || kind || '', rows: parsed.rows || 0,
              parsed: 0, added: 0, dup: 0, dupExact: 0, dupWindow: 0,
              skipped: parsed.skipped || 0,
              errors: ['解析完成，但没有可导入的交易（共跳过 ' + (parsed.skipped || 0) + ' 笔无法识别的行）'],
              durationMs: Date.now() - ft0
            });
            return;
          }
          var parsedAmounts = parsed.txns.reduce(function (amounts, txn) {
            amounts[txn.dir === 'in' ? 'parsedIn' : 'parsedOut'] += Math.round(txn.amount * 100);
            return amounts;
          }, { parsedIn: 0, parsedOut: 0 });
          var totals = { added: 0, dup: 0, dupExact: 0, dupWindow: 0, skipped: parsed.skipped || 0, inAmtC: 0, outAmtC: 0 };
          var statements = parsed.sheets || [parsed];
          var importing = Promise.resolve();
          statements.forEach(function (statement) {
            importing = importing.then(function () {
              checkCancelled();
              var source = statement.name && rec.sources.find(function (existing) {
                return existing.fileHash === hash && existing.sheet === statement.name &&
                  (!opts.ownerAccount || existing.ownerAccount === upstreamAccount(opts.ownerAccount));
              });
              if (source) {
                totals.dup += statement.txns.length;
                totals.dupExact += statement.txns.length;
                return;
              }
              return importTxns(rec, kindHint, displayName, statement, {
                fileHash: hash, sheet: statement.name, rows: statement.rows || 0, ownerAccount: opts.ownerAccount, skipSave: true
              }).then(function (added) {
                ['added', 'dup', 'dupExact', 'dupWindow', 'inAmtC', 'outAmtC'].forEach(function (key) {
                  totals[key] += added[key];
                });
              });
            });
          });
          return importing.then(function () {
            var r = totals;
            pushFileResult({
              name: displayName, kind: parsed.kind || '', rows: parsed.rows || 0,
              parsed: parsed.txns.length, added: r.added, dup: r.dup,
              dupExact: r.dupExact, dupWindow: r.dupWindow, skipped: r.skipped,
              amounts: Object.assign(parsedAmounts, { addedIn: r.inAmtC, addedOut: r.outAmtC }),
              errors: (parsed.errors || []).slice(0, 5), durationMs: Date.now() - ft0
            });
          });
        });
      });
    }
    function importArchiveEntriesList(displayName, arcKind, entries) { /* R89-ZJ-ARCH-HELPER */
      if (!entries.length) {
        pushFileResult({
          name: displayName, kind: arcKind, rows: 0, parsed: 0, added: 0, dup: 0,
          dupExact: 0, dupWindow: 0, skipped: 0,
          errors: ['压缩包内没有可导入的账单文件（只支持 .csv / .xlsx / .xls / .pdf）'],
          durationMs: 0
        });
        return Promise.resolve();
      }
      var sub = Promise.resolve();
      entries.forEach(function (en) {
        sub = sub.then(function () {
          return importSingle(displayName + ' / ' + en.name, en.data);
        });
      });
      return sub;
    }
    queue.forEach(function (q, i) {
      chain = chain.then(function () {
        checkCancelled();
        if (opts.onProgress) opts.onProgress(i + 1, queue.length, q.displayName);
        var f = q.file, name = q.displayName;
        var lower = String(name || '').toLowerCase();
        /* 分卷包先按文件名拦住（放所有分支之前：split.7z.001 这类
         * 文件名本身不以 .7z/.rar 结尾，走不到压缩包分支；引擎读
         * 第一卷会静默吐残缺内容，见 readArchiveEntries 注释）。 */
        if (q.volumeGroup) { /* R89-ZJ-VOL-CHAIN */
          return concatVolumeParts(q.volumeGroup).then(function (joined) {
            var pseudo = (typeof File !== 'undefined') ? new File([joined.data], joined.name) : { name: joined.name, arrayBuffer: function () { return Promise.resolve(joined.data); } };
            return readArchiveEntries(pseudo, opts.password).then(function (entries) {
              return importArchiveEntriesList(name, q.volumeGroup.kind, entries);
            });
          }).catch(function (e) {
            pushFileResult({
              name: name, kind: q.volumeGroup.kind, rows: 0, parsed: 0, added: 0, dup: 0,
              dupExact: 0, dupWindow: 0, skipped: 0,
              errors: [e && e.message ? e.message : '分卷解包失败'], durationMs: 0
            });
          });
        }
        if (isMultiVolumeArchive(name)) {
          var mvKind = (/\.rar$/.test(lower) || /\.part\d+\.rar$/.test(lower) || /\.r\d{2}$/.test(lower)) ? 'rar'
            : ((/\.7z$/.test(lower) || /\.7z\.\d{3}$/.test(lower)) ? '7z' : '');
          pushFileResult({
            name: name, kind: mvKind, rows: 0, parsed: 0, added: 0, dup: 0,
            dupExact: 0, dupWindow: 0, skipped: 0,
            errors: ['分卷压缩包请一次选齐全部卷再导入（已选单个卷无法单独解包），或先解压再导入'], /* R89-ZJ-MV-MSG */
            durationMs: 0
          });
          return Promise.resolve();
        }
        if (/\.zip$/.test(lower)) {
          return f.arrayBuffer().then(function (buf) {
            return readZipEntries(buf).then(function (entries) {
              if (!entries.length) {
                pushFileResult({
                  name: name, kind: 'zip', rows: 0, parsed: 0, added: 0, dup: 0,
                  dupExact: 0, dupWindow: 0, skipped: 0,
                  errors: ['压缩包内没有可导入的账单文件（只支持 .csv / .xlsx / .xls / .pdf）'],
                  durationMs: 0
                });
                return;
              }
              var sub = Promise.resolve();
              entries.forEach(function (en) {
                sub = sub.then(function () {
                  return importSingle(name + ' / ' + en.name, en.data);
                });
              });
              return sub;
            }).catch(function (e) {
              /* R89-ZJ-ZIP-FB：纯 JS 解包器只支持 stored/deflate，AES 加密
               * ZIP（方式 99）到这里会报错；改走 libarchive 再试（密码经
               * opts.password；错密码由 mapArchiveError 转“密码错误”）。 */
              var em = e && e.message ? e.message : String(e);
              if (/不支持的压缩方式（99）|方式 99|加密|AES/i.test(em)) {
                return readArchiveEntries(f, opts.password).then(function (entries) {
                  return importArchiveEntriesList(name, 'zip', entries);
                }).catch(function (e2) {
                  pushFileResult({
                    name: name, kind: 'zip', rows: 0, parsed: 0, added: 0, dup: 0,
                    dupExact: 0, dupWindow: 0, skipped: 0,
                    errors: [e2 && e2.message ? e2.message : '解包失败'], durationMs: 0
                  });
                });
              }
              pushFileResult({
                name: name, kind: 'zip', rows: 0, parsed: 0, added: 0, dup: 0,
                dupExact: 0, dupWindow: 0, skipped: 0,
                errors: ['解包失败：' + em], durationMs: 0
              });
            });
          }).catch(function (e) {
            pushFileResult({
              name: name, kind: 'zip', rows: 0, parsed: 0, added: 0, dup: 0,
              dupExact: 0, dupWindow: 0, skipped: 0,
              errors: ['读取文件失败：' + (e && e.message ? e.message : e)], durationMs: 0
            });
          });
        }
        if (/\.7z$/.test(lower) || /\.rar$/.test(lower)) {
          var arcKind = /\.7z$/.test(lower) ? '7z' : 'rar';
          return readArchiveEntries(f, opts.password).then(function (entries) { /* R89-ZJ-ARCH-PW */
            if (!entries.length) {
              pushFileResult({
                name: name, kind: arcKind, rows: 0, parsed: 0, added: 0, dup: 0,
                dupExact: 0, dupWindow: 0, skipped: 0,
                errors: ['压缩包内没有可导入的账单文件（只支持 .csv / .xlsx / .xls / .pdf）'],
                durationMs: 0
              });
              return;
            }
            var sub = Promise.resolve();
            entries.forEach(function (en) {
              sub = sub.then(function () {
                return importSingle(name + ' / ' + en.name, en.data);
              });
            });
            return sub;
          }).catch(function (e) {
            pushFileResult({
              name: name, kind: arcKind, rows: 0, parsed: 0, added: 0, dup: 0,
              dupExact: 0, dupWindow: 0, skipped: 0,
              errors: [e && e.message ? e.message : '解包失败'], durationMs: 0
            });
          });
        }
        return f.arrayBuffer().then(function (buf) {
          return importSingle(name, buf);
        }).catch(function (e) {
          pushFileResult({
            name: name, kind: '', rows: 0, parsed: 0, added: 0, dup: 0,
            dupExact: 0, dupWindow: 0, skipped: 0,
            errors: ['读取文件失败：' + (e && e.message ? e.message : e)], durationMs: 0
          });
        });
      });
    });
    return chain.then(async function () {
      checkCancelled();
      report.finishedAt = new Date().toISOString();
      report.durationMs = Date.now() - t0;
      rec.importReports = [normImportReport(report)].concat(rec.importReports || []).slice(0, 10);
      if (existedAtStart && !await getRec(rec.id)) throw new Error('原分析记录已删除');
      checkCancelled();
      if (!await saveRec(rec, true)) throw new Error('数据未写入，请重试；导入文件仍可重新选择。');
      Object.assign(target, rec);
      return normImportReport(report);
    });
  }
  /* 证据溯源：给一笔交易定位到原始文件与行号。返回
   * {fileName, fileLine, sourceName, sourceKind} 或 null。 */
  function traceTxn(rec, txn) {
    if (!rec || !txn) return null;
    var srcs = rec.sources || [];
    var src = null;
    for (var i = 0; i < srcs.length; i++) if (srcs[i].id === txn.source) { src = srcs[i]; break; }
    return {
      fileName: txn.fileName || (src ? src.fileName : '') || '',
      fileLine: txn.fileLine || 0, sheet: txn.sheet || '',
      sourceName: src ? (src.fileName || src.name || '') : '',
      sourceKind: src ? src.kind : ''
    };
  }

  function upstreamTxnKey(txn) {
    var fields = [txn.source, txn.fileLine, txn.date, txn.time, txn.dir,
      txn.amount, txn.account, txn.counterparty, txn.note, txn.reference];
    if (txn.sheet) fields.push(txn.sheet);
    return JSON.stringify(fields);
  }
  function describeUpstreamPair(txn, groups, owners) {
    var origin = owners.get(txn.source);
    var other = upstreamAccount(txn.account);
    if (!origin || !other || origin === other || !(txn.amount > 0)) {
      return { status: 'single', matches: [] };
    }
    function reference(t) {
      var value = String(t.reference || '').trim();
      return /^[A-Z0-9][A-Z0-9._\/-]{3,}$/i.test(value) && !/^(0+|X+)$/i.test(value) ? value : '';
    }
    function lookup(t, from, to) {
      var opposing = t.dir === 'in' ? 'out' : 'in';
      return groups.get(JSON.stringify([to, from, opposing, Math.round(t.amount * 100)])) || [];
    }
    function classify(t, list) {
      var ref = reference(t);
      var refs = [], timed = [], different = [];
      list.forEach(function (candidate) {
        var candidateRef = reference(candidate);
        var gap = t.time && candidate.time ? Math.abs(txnTimeMs(t) - txnTimeMs(candidate)) : NaN;
        if (ref && ref === candidateRef && ((t.date && t.date === candidate.date) || gap <= 86400000)) {
          refs.push(candidate);
        } else if (gap <= 120000) {
          if (ref && candidateRef) different.push(candidate);
          else timed.push(candidate);
        }
      });
      return { refs: refs, timed: timed, different: different };
    }
    var found = classify(txn, lookup(txn, origin, other));
    var conflicts = found.different;
    var matches = found.refs.length ? found.refs : found.timed;
    if (!matches.length) {
      return { status: conflicts.length ? 'conflict' : 'single', matches: conflicts.slice(0, 5), count: conflicts.length };
    }
    var reverse = classify(matches[0], lookup(matches[0], other, origin));
    var reciprocal = reverse.refs.length ? reverse.refs : reverse.timed;
    if (matches.length !== 1 || reciprocal.length !== 1 || reciprocal[0] !== txn ||
        (!found.refs.length && conflicts.length) || (!reverse.refs.length && reverse.different.length)) {
      return { status: 'ambiguous', matches: matches.concat(conflicts).slice(0, 5), count: matches.length + conflicts.length };
    }
    return { status: found.refs.length ? 'reference' : 'time', matches: matches, count: 1 };
  }

  function upstreamCombinations(credits, debits, txn, mirror, minimum, timestamp, cents) {
    var halfHour = 30 * 60000;
    var feePattern = /手续费|交易费|提现费|服务费/;
    function nearby(rows, from, to) {
      return rows.filter(function (row) {
        var ms = row.date && row.time ? txnTimeMs(row) : NaN;
        return row !== txn && mirror.indexOf(row) < 0 && row.amount > 0 && ms >= from && ms < to;
      }).sort(function (a, b) {
        return Math.abs(txnTimeMs(a) - timestamp) - Math.abs(txnTimeMs(b) - timestamp);
      });
    }
    var incoming = nearby(credits, minimum, timestamp);
    var outgoing = nearby(debits, timestamp - halfHour, timestamp + halfHour);
    var matches = [];
    var counts = new Map();
    var limited = false;
    function add(type, items) {
      var count = counts.get(type) || 0;
      if (count >= 6) { limited = true; return; }
      counts.set(type, count + 1);
      matches.push({ type: type, txns: items });
    }
    function amount(row) { return Math.round(row.amount * 100); }
    function spread(rows) {
      var dates = rows.map(txnTimeMs);
      return Math.max.apply(null, dates) - Math.min.apply(null, dates);
    }
    var smaller = incoming.filter(function (row) { return amount(row) < cents; });
    var larger = incoming.filter(function (row) { return amount(row) > cents; });
    limited = smaller.length > 32 || larger.length > 32 || outgoing.length > 32;
    smaller = smaller.slice(0, 32);
    larger = larger.slice(0, 32);
    outgoing = outgoing.slice(0, 32);
    for (var i = 0; i < smaller.length; i++) {
      for (var j = i + 1; j < smaller.length; j++) {
        var first = smaller[i], second = smaller[j];
        var sum = amount(first) + amount(second);
        if (sum === cents && spread([first, second]) <= halfHour) add('合并入账', [first, second]);
        if (sum >= cents) continue;
        for (var k = j + 1; k < smaller.length; k++) {
          var third = smaller[k];
          if (sum + amount(third) === cents && spread([first, second, third]) <= halfHour) add('合并入账', [first, second, third]);
        }
      }
    }
    larger.forEach(function (receipt) {
      var rest = amount(receipt) - cents;
      var usable = outgoing.filter(function (row) { return txnTimeMs(row) >= txnTimeMs(receipt) && amount(row) <= rest; });
      usable.forEach(function (row, index) {
        var fee = feePattern.test([row.note, row.counterparty, row.channel].join(' '));
        if (amount(row) === rest) {
          if (fee && Math.abs(txnTimeMs(row) - timestamp) <= 120000) add('手续费差额', [receipt, row]);
          else if (!fee) add('拆分转账', [receipt, row]);
        }
        if (fee || amount(row) >= rest) return;
        usable.slice(index + 1).forEach(function (other) {
          if (!feePattern.test([other.note, other.counterparty, other.channel].join(' ')) &&
              amount(row) + amount(other) === rest && spread([txn, row, other]) <= halfHour) add('拆分转账', [receipt, row, other]);
        });
      });
    });
    return { matches: matches, limited: limited };
  }

  /* 对账核对单次转账；同一账户内的前后资金承接仍须人工复核。 */
  var ANALYSIS_TEMPLATES = {
    all: { label: '全部规则', rules: [] },
    fraud: { label: '涉诈流水初筛', rules: ['R1', 'R5', 'R6', 'R8', 'R9'] },
    fundraising: { label: '非法集资流向初筛', rules: ['R1', 'R3', 'R4', 'R6', 'R7'] }
  };
  var ACCOUNT_PERSON_ROLES = { holder: '开户人', operator: '实际使用人', candidate: '待核关联' };
  function normAccountPerson(link) {
    if (!link) return null;
    var account = upstreamAccount(link.account);
    var person = String(link.person || '').trim();
    var evidence = String(link.evidence || '').trim();
    if (!account || !person || !evidence || !Object.hasOwn(ACCOUNT_PERSON_ROLES, link.role)) return null;
    return { account: account, person: person, role: link.role, evidence: evidence };
  }

  function accountFlowProfile(rec, account) {
    if (!upstreamAccount(account)) return null;
    account = upstreamAccount(account);
    var index = indexTraceAccounts(rec);
    if (!index.inbound.has(account)) return null;
    var opposite = new Set();
    var profile = { inCents: 0, outCents: 0, inCount: 0, outCount: 0, inboundAccounts: 0, outboundAccounts: 0, sample: [] };
    [['in', index.inbound.get(account)], ['out', index.outbound.get(account)]].forEach(function (side) {
      var direction = side[0], rows = side[1];
      profile[direction + 'Count'] = rows.length;
      opposite.clear();
      rows.forEach(function (txn) {
        profile[direction + 'Cents'] += Math.round(txn.amount * 100);
        var other = upstreamAccount(txn.account);
        if (other && other !== account) opposite.add(other);
      });
      profile[direction + 'boundAccounts'] = opposite.size;
      profile.sample = profile.sample.concat(rows.slice().sort(function (a, b) { return b.amount - a.amount; }).slice(0, 3));
    });
    return profile;
  }

  function indexTraceAccounts(rec) {
    var owners = new Map();
    var inbound = new Map();
    var outbound = new Map();
    var groups = new Map();
    (rec.sources || []).forEach(function (source) {
      var owner = upstreamAccount(source.ownerAccount);
      if (!owner) return;
      owners.set(source.id, owner);
      if (!inbound.has(owner)) inbound.set(owner, []);
      if (!outbound.has(owner)) outbound.set(owner, []);
    });
    (rec.txns || []).forEach(function (txn) {
      var owner = owners.get(txn.source);
      if (owner && txn.dir === 'in') inbound.get(owner).push(txn);
      if (owner && txn.dir === 'out') outbound.get(owner).push(txn);
      var counterparty = upstreamAccount(txn.account);
      if (!owner || !counterparty || owner === counterparty) return;
      var key = JSON.stringify([owner, counterparty, txn.dir, Math.round(txn.amount * 100)]);
      if (!groups.has(key)) groups.set(key, []);
      groups.get(key).push(txn);
    });
    return { owners: owners, inbound: inbound, outbound: outbound, groups: groups };
  }

  function downstreamCombinations(rows, txn, payer, timestamp, maximum, cents) {
    var feePattern = /手续费|交易费|提现费|服务费/;
    var rowsAfter = rows.filter(function (row) {
      var ms = row.date && row.time ? txnTimeMs(row) : NaN;
      return row !== txn && ms > timestamp && ms <= maximum && row.amount > 0;
    }).sort(function (a, b) { return txnTimeMs(a) - txnTimeMs(b); });
    var matches = [], limited = rowsAfter.length > 32;
    var sample = rowsAfter.slice(0, 32);
    function add(type, txns) {
      if (matches.length >= 18) { limited = true; return; }
      matches.push({ type: type, txns: txns });
    }
    sample.forEach(function (row, i) {
      var amount = Math.round(row.amount * 100);
      if (amount === cents && payer && upstreamAccount(row.account) === payer &&
          /退款|退回|冲正/.test(row.note || '')) add('退款候选', [row]);
      if (amount >= cents) return;
      for (var j = i + 1; j < sample.length; j++) {
        var next = sample[j];
        if (txnTimeMs(next) - txnTimeMs(row) > 1800000) break;
        var combined = amount + Math.round(next.amount * 100);
        if (combined === cents) {
          add(feePattern.test([row.note, next.note, row.counterparty, next.counterparty].join(' ')) ?
            '手续费差额' : '拆分转账', [row, next]);
        }
        if (combined >= cents) continue;
        for (var k = j + 1; k < sample.length; k++) {
          var third = sample[k];
          if (txnTimeMs(third) - txnTimeMs(row) > 1800000) break;
          if (combined + Math.round(third.amount * 100) === cents) {
            add(feePattern.test([row.note, next.note, third.note, row.counterparty, next.counterparty,
              third.counterparty].join(' ')) ? '手续费差额' : '拆分转账', [row, next, third]);
          }
        }
      }
    });
    return { matches: matches, limited: limited };
  }

  function traceTransfer(rec, start, opts, index) {
    opts = opts || {};
    index = index || indexTraceAccounts(rec);
    var owners = index.owners, inbound = index.inbound, outbound = index.outbound, groups = index.groups;
    var downstream = opts.direction === 'downstream';
    var settings = normSettings(Object.assign({}, rec.settings, opts));
    var result = {
      direction: downstream ? 'downstream' : 'upstream',
      steps: [], candidates: [], incompleteCandidates: [], candidatePairs: [], incompletePairs: [],
      candidateCount: 0, undatedCount: 0, windowStart: null, windowEnd: null,
      windowH: settings.chainWindowH, maxLayers: settings.chainMaxLayers, stop: '', account: '', combinations: [], combinationLimited: false
    };
    var seenAccounts = new Set();
    var txn = start;
    var picked = false;
    for (var depth = 0; depth < settings.chainMaxLayers; depth++) {
      var owner = owners.get(txn.source) || '';
      var credit = txn.dir === 'in';
      var payer = credit ? upstreamAccount(txn.account) : owner;
      result.steps.push({
        txn: txn,
        payer: payer,
        payerName: credit ? txn.counterparty : '',
        receiver: credit ? owner : upstreamAccount(txn.account),
        receiverName: credit ? '' : txn.counterparty,
        evidence: traceTxn(rec, txn), pair: describeUpstreamPair(txn, groups, owners),
        picked: picked
      });
      var account = downstream ? result.steps[result.steps.length - 1].receiver : payer;
      var directionRows = downstream ? outbound : inbound;
      result.account = account;
      var timestamp = txn.date && txn.time ? txnTimeMs(txn) : NaN;
      var pair = result.steps[result.steps.length - 1].pair;
      if (['reference', 'time'].includes(pair.status)) {
        var mirror = pair.matches[0];
        var mirrorTime = mirror.date && mirror.time ? txnTimeMs(mirror) : NaN;
        if (isFinite(mirrorTime)) {
          timestamp = isFinite(timestamp) ? (downstream ? Math.max(timestamp, mirrorTime) : Math.min(timestamp, mirrorTime)) : mirrorTime;
        }
      }
      var window = settings.chainWindowH * 3600000;
      var minimum = downstream ? timestamp : timestamp - window;
      var maximum = downstream ? timestamp + window : timestamp;
      result.windowStart = isFinite(minimum) ? minimum : null;
      result.windowEnd = isFinite(maximum) ? maximum : null;
      if (!account) {
        result.stop = (downstream ? !credit : credit) ? 'missing-counterparty' : 'missing-owner';
        break;
      }
      if (!directionRows.has(account)) { result.stop = 'missing-statement'; break; }
      if (seenAccounts.has(account)) { result.stop = 'revisited-account'; break; }
      seenAccounts.add(account);
      if (!isFinite(timestamp)) { result.stop = 'missing-time'; break; }
      var cents = Math.round(txn.amount * 100);
      if (!(cents > 0)) { result.stop = 'missing-amount'; break; }
      var candidates = [], incomplete = 0, incompleteSample = [];
      function markIncomplete(candidate) {
        incomplete++;
        if (incompleteSample.length < 20) incompleteSample.push(candidate);
      }
      directionRows.get(account).forEach(function (candidate) {
        if (candidate === txn || Math.round(candidate.amount * 100) !== cents) return;
        var ms = txnTimeMs(candidate);
        if (!candidate.time || !isFinite(ms)) {
          if (!isFinite(ms) || (ms <= maximum && ms + 86400000 >= minimum)) markIncomplete(candidate);
          return;
        }
        if (ms >= minimum && ms <= maximum && ms !== timestamp) candidates.push(candidate);
        else if (ms === timestamp) markIncomplete(candidate);
      });
      var selections = opts.selections;
      var choice = selections && selections.get(upstreamTxnKey(txn));
      var chosen = choice && candidates.find(function (candidate) { return upstreamTxnKey(candidate) === choice; });
      var combined = downstream ? downstreamCombinations(outbound.get(account), txn, payer, timestamp, maximum, cents) : null;
      if (!chosen && (candidates.length !== 1 || incomplete || (combined && combined.matches.length))) {
        candidates.sort(function (a, b) { return downstream ? txnTimeMs(a) - txnTimeMs(b) : txnTimeMs(b) - txnTimeMs(a); });
        result.candidates = candidates.slice(0, 20);
        result.incompleteCandidates = incompleteSample;
        result.candidatePairs = result.candidates.map(function (candidate) { return describeUpstreamPair(candidate, groups, owners); });
        result.incompletePairs = incompleteSample.map(function (candidate) { return describeUpstreamPair(candidate, groups, owners); });
        result.checkpoint = upstreamTxnKey(txn);
        result.candidateCount = candidates.length;
        result.undatedCount = incomplete;
        combined = combined || upstreamCombinations(inbound.get(account), outbound.get(account), txn,
          result.steps[result.steps.length - 1].pair.matches, minimum, timestamp, cents);
        result.stop = candidates.length > 1 || incomplete || (downstream && combined.matches.length) ? 'ambiguous' : 'no-match';
        result.combinations = combined.matches;
        result.combinationLimited = combined.limited;
        break;
      }
      txn = chosen || candidates[0];
      picked = Boolean(chosen);
    }
    if (!result.stop) result.stop = 'depth-limit';
    return result;
  }

  function traceUpstream(rec, start, opts) {
    return traceTransfer(rec, start, Object.assign({}, opts, { direction: 'upstream' }));
  }

  function findAccountAcrossCases(records, currentCase, account) {
    if (!currentCase || !upstreamAccount(account)) return [];
    account = upstreamAccount(account);
    var hits = [];
    records.forEach(function (rec) {
      if (!rec.caseId || rec.caseId === currentCase) return;
      var sources = new Map((rec.sources || []).map(function (source) { return [source.id, source]; }));
      (rec.txns || []).forEach(function (txn) {
        var source = sources.get(txn.source);
        var owner = source && upstreamAccount(source.ownerAccount);
        var counterparty = upstreamAccount(txn.account);
        if (owner !== account && counterparty !== account) return;
        hits.push({ caseId: rec.caseId, caseName: rec.caseName || rec.name || rec.caseId, txn: txn,
          role: owner === account ? '账单归属账户' : '交易对方账户', evidence: traceTxn(rec, txn) });
      });
    });
    return hits;
  }

  function traceResultKey(result) {
    var steps = result.steps.map(function (step) {
      return [upstreamTxnKey(step.txn), step.payer, step.receiver, step.pair.status, step.pair.matches.map(upstreamTxnKey)];
    });
    return JSON.stringify([steps, result.stop, result.candidateCount, result.undatedCount,
      result.candidates.map(upstreamTxnKey), result.incompleteCandidates.map(upstreamTxnKey),
      result.combinations.map(function (group) { return [group.type, group.txns.map(upstreamTxnKey)]; })]);
  }

  function calculateMixedFlow(openingCents, principalCents, events) {
    var total = openingCents + principalCents, minimum = principalCents, maximum = principalCents;
    var payouts = [];
    if (!Number.isSafeInteger(openingCents) || openingCents < 0 || !Number.isSafeInteger(principalCents) ||
        principalCents <= 0 || !Number.isSafeInteger(total)) throw new Error('期初余额或来款金额无效。');
    events.forEach(function (event) {
      var cents = Math.round(event.txn.amount * 100);
      if (!(cents > 0) || !Number.isSafeInteger(cents)) throw new Error('期间流水金额异常，请先核对账单。');
      if (event.txn.dir === 'in') {
        total += cents;
        if (!Number.isSafeInteger(total)) throw new Error('期间流水金额超出可计算范围。');
        return;
      }
      if (cents > total) throw new Error('期间支出超过可用余额，请核对期初金额和账单完整性。');
      payouts.push({ txn: event.txn, minCents: Math.max(0, cents - (total - minimum)), maxCents: Math.min(cents, maximum) });
      total -= cents;
      minimum = Math.max(0, minimum - cents);
      maximum = Math.min(maximum, total);
    });
    return { payouts: payouts, remainingMin: minimum, remainingMax: maximum };
  }

  function mixedFlowModel(rec, result, openingCents) {
    var step = result.steps[0];
    var root = step.txn;
    var credit = root.dir === 'in' ? root : ['reference', 'time'].includes(step.pair.status) ? step.pair.matches[0] : null;
    var index = indexTraceAccounts(rec);
    if (!credit || !step.receiver || index.owners.get(credit.source) !== step.receiver) {
      throw new Error('请使用收款账户的归属账单来款，或先补齐并核对对侧入账。');
    }
    var start = credit.date && credit.time ? txnTimeMs(credit) : NaN;
    if (!isFinite(start)) throw new Error('起点入账缺少完整日期和时间。');
    var end = start + result.windowH * 3600000;
    var events = [];
    var rows = index.inbound.get(step.receiver).concat(index.outbound.get(step.receiver));
    rows.forEach(function (txn) {
      if (txn === credit) return;
      var timestamp = txn.date && txnTimeMs(txn);
      if (!isFinite(timestamp) || !txn.date || (!txn.time && timestamp <= end && timestamp + 86400000 >= start)) {
        throw new Error('该账户在测算时段存在日期或时间不完整的流水。');
      }
      if (timestamp === start) throw new Error('起点同一时刻另有交易，请核定先后顺序。');
      if (timestamp > start && timestamp <= end) events.push({ txn: txn, timestamp: timestamp });
    });
    events.sort(function (a, b) { return a.timestamp - b.timestamp; });
    if (events.some(function (event, i) { return i > 0 && event.timestamp === events[i - 1].timestamp; })) {
      throw new Error('期间存在同一时刻交易，请核定先后顺序后再测算。');
    }
    return calculateMixedFlow(openingCents, Math.round(credit.amount * 100), events);
  }

  function mixedFlowSection() {
    return '<details><summary>混同资金归属区间测算</summary>' +
      '<p class="bzl-doc-note">用收款账户在起点入账前的余额及随后账单，估算每笔支出中可能来自起点的金额区间。各笔上限不可相加。</p>' +
      '<p><label>起点入账前余额 <input data-zj-opening-balance inputmode="decimal" maxlength="15"></label> ' +
      '<label><input type="checkbox" data-zj-complete-balance>已核实该余额和测算时段的账单完整</label> ' +
      '<button type="button" class="btn sm" data-zj-mixed-run>测算区间</button></p><div data-zj-mixed-result aria-live="polite"></div></details>';
  }

  function bindMixedFlow(panel, rec, result) {
    var action = panel.querySelector('[data-zj-mixed-run]');
    if (!action) return;
    action.addEventListener('click', function () {
      var host = panel.querySelector('[data-zj-mixed-result]');
      host.replaceChildren();
      var opening = reviewedCents(panel.querySelector('[data-zj-opening-balance]').value);
      if (opening === null || !panel.querySelector('[data-zj-complete-balance]').checked) {
        host.textContent = '请填写入账前余额，并确认测算时段账单完整。';
        return;
      }
      try {
        var model = mixedFlowModel(rec, result, opening);
        host.appendChild(el('p', null, '时段末剩余起点资金的可能范围 ' +
          moneyStr(model.remainingMin / 100) + ' 至 ' + moneyStr(model.remainingMax / 100) + ' 元。'));
        var rows = [['日期时间', '交易对方账号', '支出金额', '可能归属下限', '可能归属上限', '原始位置']];
        model.payouts.forEach(function (item, i) {
          var txn = item.txn;
          var location = provenanceLine(traceTxn(rec, txn));
          rows.push([txn.date + ' ' + txn.time, txn.account, txn.amount, item.minCents / 100, item.maxCents / 100, location]);
          if (i < 50) host.appendChild(el('div', null, [txn.date + ' ' + txn.time, location, '支出 ' + moneyStr(txn.amount),
            '可能归属 ' + moneyStr(item.minCents / 100) + ' 至 ' + moneyStr(item.maxCents / 100) + ' 元'].join(' · ')));
        });
        if (model.payouts.length > 50) host.appendChild(el('p', null, '页面列出前 50 笔，导出含全部区间。'));
        var download = mkBtn('导出测算区间', 'btn sm');
        download.addEventListener('click', function () {
          exportTraceSheet([['入账前余额', opening / 100], ['观察窗口（小时）', result.windowH],
            ['计算口径', '依据输入余额和已导入流水计算可能范围，各笔上限不可相加。']].concat(rows),
            '混同资金区间', '混同资金区间-' + new Date().toISOString().slice(0, 10));
        });
        host.appendChild(download);
      } catch (error) { host.textContent = error.message || String(error); }
    });
  }

  function traceAmounts(result) {
    var seen = new Set();
    var pathCents = 0;
    result.steps.forEach(function (step) {
      var key = upstreamTxnKey(step.txn);
      var mirror = ['reference', 'time'].includes(step.pair.status) ? step.pair.matches[0] : null;
      var mirrorKey = mirror && upstreamTxnKey(mirror);
      if (seen.has(key) || (mirrorKey && seen.has(mirrorKey))) return;
      seen.add(key);
      if (mirrorKey) seen.add(mirrorKey);
      pathCents += Math.round(step.txn.amount * 100);
    });
    return { rootCents: Math.round(result.steps[0].txn.amount * 100), pathCents: pathCents };
  }

  /* ---------- 多节点资金关系图（R78 ④） ----------
   * 节点 = 全部对手方（不是只取前 6 的中心流向图），中心为本案账户。
   * opts: {dirFilter:'all'|'in'|'out', startDate, endDate, topN, query}。
   * 返回 {nodes:[{name,inAmt,outAmt,net,count}], edges:[{name,dir,amount,count}],
   * svg}；节点按净额绝对值取 TopN，query 子串筛选。SVG 节点是
   * <g class="bzl-zj-node" data-name="...">，点击钻取由页面绑定。 */
  function buildRelationGraph(rec, opts) {
    rec = normRec(rec) || normRec({ id: 'tmp' });
    opts = opts || {};
    var settings = rec.settings;
    var topN = Math.round(parseFloat(opts.topN) || settings.topN || 10);
    if (topN < 1) topN = 1;
    var start = opts.startDate !== undefined ? opts.startDate : (rec.analysisStart || '');
    var end = opts.endDate !== undefined ? opts.endDate : (rec.analysisEnd || '');
    var query = String(opts.query || '').trim();
    var list = scopedTxns(rec, opts); /* R89-ZJ-REL */
    if (Array.isArray(opts.counterparties) && opts.counterparties.length) { /* DMSeek ③ 任务结果复用关系图：只含指定对手方 */
      var _want = opts.counterparties.map(function (c) { return canonicalCp(c, rec); });
      list = list.filter(function (t) { return _want.indexOf(canonicalCp(t.counterparty, rec)) >= 0; });
    }
    var map = {};
    list.forEach(function (t) {
      var name = canonicalCp(t.counterparty, rec); /* R89-ZJ-REL-CP */
      if (query && name.indexOf(query) < 0) return;
      var n = map[name];
      if (!n) n = map[name] = { name: name, inAmtC: 0, outAmtC: 0, inCount: 0, outCount: 0 };
      var cents = Math.round(t.amount * 100);
      if (t.dir === 'in') { n.inAmtC += cents; n.inCount++; }
      else { n.outAmtC += cents; n.outCount++; }
    });
    var nodes = Object.keys(map).map(function (k) {
      var n = map[k];
      return {
        name: n.name, inAmt: n.inAmtC / 100, outAmt: n.outAmtC / 100,
        inCount: n.inCount, outCount: n.outCount,
        net: (n.inAmtC - n.outAmtC) / 100, count: n.inCount + n.outCount
      };
    });
    var dirFilter = opts.dirFilter || 'all';
    nodes = nodes.filter(function (n) {
      if (dirFilter === 'in') return n.inAmt > 0;
      if (dirFilter === 'out') return n.outAmt > 0;
      return true;
    });
    nodes.sort(function (a, b) { return Math.abs(b.net) - Math.abs(a.net); });
    var shown = nodes.slice(0, topN);
    var edges = [];
    shown.forEach(function (n) {
      if (n.inAmt > 0) edges.push({ name: n.name, dir: 'in', amount: n.inAmt, count: n.inCount });
      if (n.outAmt > 0) edges.push({ name: n.name, dir: 'out', amount: n.outAmt, count: n.outCount });
    });
    var svg = buildRelationSvg(rec, shown, edges);
    return { nodes: shown, totalNodes: nodes.length, edges: edges, svg: svg, geom: _relGeom, width: _relSvgSize.w, height: _relSvgSize.h };
  }
  var _relGeom = [], _relSvgSize = { w: 880, h: 320 }; /* DMSeek ⑥ 圈选：节点几何（左上角 x/y + 150×44） */
  function buildRelationSvg(rec, nodes, edges) {
    var W = 880, H = Math.max(320, 120 + nodes.length * 46);
    var cx = W / 2, cy = H / 2;
    var maxAmt = 0;
    edges.forEach(function (e) { if (e.amount > maxAmt) maxAmt = e.amount; });
    function wFor(amt) { return maxAmt > 0 ? 1 + 7 * (amt / maxAmt) : 1; }
    function sideY(i, total) {
      if (total <= 1) return H / 2;
      return 60 + (H - 120) * (i / (total - 1));
    }
    var inNodes = nodes.filter(function (n) { return n.inAmt > 0; });
    var outNodes = nodes.filter(function (n) { return n.outAmt > 0; });
    _relSvgSize = { w: W, h: H };
    _relGeom = [];
    inNodes.forEach(function (n, i) { _relGeom.push({ name: n.name, x: 150 - 75, y: sideY(i, inNodes.length) - 22, w: 150, h: 44 }); });
    outNodes.forEach(function (n, i) { _relGeom.push({ name: n.name, x: (W - 150) - 75, y: sideY(i, outNodes.length) - 22, w: 150, h: 44 }); });
    var parts = [];
    parts.push('<svg class="bzl-zj-rel-svg" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ' + W + ' ' + H + '" width="100%">');
    parts.push('<style>.bzl-zj-rel-svg text{font-family:inherit;font-size:13px;fill:#333}.bzl-zj-rel-svg .bzl-zj-node{cursor:pointer}.bzl-zj-rel-svg .bzl-zj-node:hover rect{stroke:#1677ff;stroke-width:2}</style>');
    edges.forEach(function (e) {
      var n = null;
      for (var i = 0; i < nodes.length; i++) if (nodes[i].name === e.name) { n = nodes[i]; break; }
      if (!n) return;
      var x1, y1, x2 = cx, y2 = cy;
      if (e.dir === 'in') {
        var idx = inNodes.indexOf(n);
        x1 = 150; y1 = sideY(idx, inNodes.length);
      } else {
        var idx2 = outNodes.indexOf(n);
        x1 = W - 150; y1 = sideY(idx2, outNodes.length);
      }
      var col = e.dir === 'in' ? '#2f9e44' : '#e03131';
      parts.push('<line x1="' + x1 + '" y1="' + y1 + '" x2="' + x2 + '" y2="' + y2 +
        '" stroke="' + col + '" stroke-width="' + wFor(e.amount).toFixed(1) +
        '" stroke-opacity="0.55"><title>' + escHtml(e.name) + ' ' + (e.dir === 'in' ? '流入' : '流出') + ' ' + moneyStr(e.amount) + '（' + e.count + ' 笔）</title></line>');
    });
    parts.push('<g class="bzl-zj-node" data-name="__center__"><rect x="' + (cx - 90) + '" y="' + (cy - 26) + '" width="180" height="52" rx="8" fill="#1677ff" stroke="#0b5ed7"/>');
    parts.push('<text x="' + cx + '" y="' + (cy - 4) + '" text-anchor="middle" fill="#fff" font-weight="bold">' + escHtml(rec.caseName || '本案账户') + '</text>');
    parts.push('<text x="' + cx + '" y="' + (cy + 14) + '" text-anchor="middle" fill="#e6f0ff">中心账户</text></g>');
    function drawNode(n, x, y) {
      var label = n.name.length > 12 ? n.name.slice(0, 12) + '…' : n.name;
      var net = n.net >= 0 ? '+' + fmtMoney(n.net) : fmtMoney(n.net);
      parts.push('<g class="bzl-zj-node" data-name="' + escHtml(n.name) + '"><rect x="' + (x - 75) + '" y="' + (y - 22) + '" width="150" height="44" rx="6" fill="#fff" stroke="#ced4da"/>');
      parts.push('<text x="' + x + '" y="' + (y - 4) + '" text-anchor="middle">' + escHtml(label) + '</text>');
      parts.push('<text x="' + x + '" y="' + (y + 13) + '" text-anchor="middle" fill="#666" font-size="11">净 ' + net + ' · ' + n.count + ' 笔</text></g>');
    }
    inNodes.forEach(function (n, i) { drawNode(n, 150, sideY(i, inNodes.length)); });
    outNodes.forEach(function (n, i) { drawNode(n, W - 150, sideY(i, outNodes.length)); });
    parts.push('</svg>');
    return parts.join('');
  }

  /* ---------- 资金链追踪：时间递推 / 逆推（R78 ⑤） ----------
   * 星形模型下的多跳：每笔交易都是中心账户 ↔ 对方。链路沿时间单向
   * 走，相邻两跳方向相反（钱经过中心账户中转），金额比值在
   * [ratio, 1/ratio] 内，时间间隔 ≤ 窗口。贪心取比值最接近 1、时间
   * 最近的一笔；层数上限 chainMaxLayers。返回 {steps:[{txn, gapH,
   * ratio}], reached}。起笔为用户从大额交易里选的一笔。 */
  function traceChain(rec, startTxn, direction, opts) {
    rec = normRec(rec) || normRec({ id: 'tmp' });
    opts = opts || {};
    var settings = rec.settings;
    var windowH = parseFloat(opts.windowH) || settings.chainWindowH || 72;
    var maxLayers = Math.round(parseFloat(opts.maxLayers) || settings.chainMaxLayers || 4);
    var ratio = parseFloat(opts.ratio) || settings.chainRatio || 0.8;
    if (ratio <= 0 || ratio > 1) ratio = 0.8;
    var dir = direction === 'back' ? 'back' : 'fwd';
    var startMs = txnTimeMs(startTxn);
    if (!isFinite(startMs)) return { steps: [], reached: 0, error: '起始交易缺少日期，无法追踪' };
    var pool = (rec.txns || []).slice();
    if (rec.analysisStart || rec.analysisEnd)
      pool = filterByPeriod(pool, rec.analysisStart, rec.analysisEnd);
    var used = {};
    var steps = [{ txn: normTxn(startTxn), gapH: 0, ratio: 1 }];
    var cur = normTxn(startTxn);
    var curMs = startMs;
    for (var layer = 1; layer < maxLayers; layer++) {
      var best = null, bestScore = null;
      for (var i = 0; i < pool.length; i++) {
        var t = pool[i];
        var key = t.date + '|' + t.time + '|' + t.dir + '|' + t.amount + '|' + t.counterparty;
        if (used[key]) continue;
        if (t.dir === cur.dir) continue;
        var ms = txnTimeMs(t);
        if (!isFinite(ms)) continue;
        var gapH = dir === 'fwd' ? (ms - curMs) / 3600000 : (curMs - ms) / 3600000;
        if (gapH <= 0 || gapH > windowH) continue;
        var r = Math.min(t.amount, cur.amount) / Math.max(t.amount, cur.amount);
        if (r < ratio) continue;
        /* 评分：比值越近 1 越好、间隔越短越好；同名对方优先排除
         * （避免同一人在中心账户上反复进出形成的假链）。 */
        var score = (1 - r) * 100 + gapH / windowH * 10;
        if (t.counterparty === cur.counterparty) score += 50;
        if (bestScore === null || score < bestScore) { bestScore = score; best = { txn: normTxn(t), gapH: gapH, ratio: r }; }
      }
      if (!best) break;
      var bk = best.txn.date + '|' + best.txn.time + '|' + best.txn.dir + '|' + best.txn.amount + '|' + best.txn.counterparty;
      used[bk] = true;
      steps.push(best);
      cur = best.txn;
      curMs = txnTimeMs(cur);
    }
    return { steps: steps, reached: steps.length, windowH: windowH, maxLayers: maxLayers, ratio: ratio, direction: dir };
  }

  /* ---------- TOP 排行（R78 ⑥） ---------- */
  function topRankings(rec, opts) {
    rec = normRec(rec) || normRec({ id: 'tmp' });
    opts = opts || {};
    var settings = rec.settings;
    var n = Math.round(parseFloat(opts.topN) || settings.topN || 10);
    if (n < 1) n = 1;
    var start = opts.startDate !== undefined ? opts.startDate : (rec.analysisStart || '');
    var end = opts.endDate !== undefined ? opts.endDate : (rec.analysisEnd || '');
    var list = scopedTxns(rec, opts); /* R89-ZJ-TOP */
    var map = {};
    var totalInC = 0, totalOutC = 0;
    list.forEach(function (t) {
      var name = canonicalCp(t.counterparty, rec); /* R89-ZJ-TOP-CP */
      var m = map[name];
      if (!m) m = map[name] = { name: name, inAmtC: 0, outAmtC: 0, inCount: 0, outCount: 0 };
      var cents = Math.round(t.amount * 100);
      if (t.dir === 'in') { m.inAmtC += cents; totalInC += cents; m.inCount++; }
      else { m.outAmtC += cents; totalOutC += cents; m.outCount++; }
    });
    var all = Object.keys(map).map(function (k) {
      var m = map[k];
      return {
        name: m.name, inAmt: m.inAmtC / 100, outAmt: m.outAmtC / 100,
        inCount: m.inCount, outCount: m.outCount,
        count: m.inCount + m.outCount, net: (m.inAmtC - m.outAmtC) / 100,
        absNet: Math.abs(m.inAmtC - m.outAmtC) / 100,
        inShare: totalInC ? m.inAmtC / totalInC : 0,
        outShare: totalOutC ? m.outAmtC / totalOutC : 0
      };
    });
    function take(arr, key) {
      return arr.slice().sort(function (a, b) { return b[key] - a[key]; }).slice(0, n);
    }
    return {
      topN: n, totalIn: totalInC / 100, totalOut: totalOutC / 100,
      byIn: take(all, 'inAmt'), byOut: take(all, 'outAmt'),
      byCount: take(all, 'count'), byNet: take(all, 'absNet')
    };
  }
  /* ---------- R89-ZJ-ENGINE：9 条异常规则 + 回流闭环 + 打散归集 + 画像 + 校验预览 ----------
   * 规则来源：DMSeek 9 条异常研判规则 2026-11-25 版（DMSEEK-RDP-STATUS.md §3.6
   * 更正），阈值全部可调（settings，界面“异常规则阈值”）；判定口径补充见
   * JINGZHEN-METHODS.md §六 D1–D6（本软件自定口径，界面与报告注明）。
   * 评估口径：① 按对手方（归一后标准名）或按本案账户（中心账户）分层评估，
   * 规则头写明评估对象；② 全部按当前分析时段与账号筛选算（scopedTxns）；
   * ③ 每条命中都带命中的交易明细（txns，含来源文件/行号，可点开看）；
   * ④ 数据缺字段时（IP、境外标识、销户日期、账号列）写明“未评估”，不硬判；
   * ⑤ 命中一律“待核线索，不构成认定”。
   * R1 同 IP 交易卡 / 海外消费卡：流水无 IP 与境外标识字段，未评估（写明）。
   * R2 须先填销户日期（界面“销户日期”），否则未评估。
   * R6 第二段（固定卡再向多卡转出）须调取该卡账单核对，本案数据未覆盖，写明。
   * R7 须账单有账号列（银行对账单“对方账号”），否则未评估。
   * D4 归集率/分散率：§六 D4 原文公式按字面是 0%/100% 二值（对手方≥5 个时
   * 分子即总额），本软件按“去最大单户后的分散度”运算：对手方≥5 个时，
   * 归集率 =（转入总额 − 最大单户转入）/ 转入总额 ×100%，分散率同理；
   * ≥70% 列为集中/分散特征（可调）。 */
  var R89_RULE_DEFS = [
    { id: 'R1', name: '标签分析', desc: '按金额/频次打标签：高频卡、高额卡、汇聚卡；同 IP 交易卡与海外消费卡无 IP/境外标识字段，未评估。' },
    { id: 'R2', name: '交易后销户异常卡', desc: '销户前 1 个月内单笔超 5 万元，或月内 3 笔以上超 1 万元。须先填销户日期。' },
    { id: 'R3', name: '定时交易的洗钱卡', desc: '每月超 10 次转账超 1 万元，且对手固定、重复对手账号 5 个以上。按本案账户评估。' },
    { id: 'R4', name: '日常进出的异常卡', desc: '每月多日超 10 次交易超 5000 元，分 0–12 点、12–24 点两区间看峰谷。按本案账户评估。' },
    { id: 'R5', name: '异常大金额交易卡', desc: '平时 1000 元以内小额，偶然一笔 10 万以上大额；只出疑似受害人卡，转入后 2 小时内转出疑似嫌疑人卡。' },
    { id: 'R6', name: '金额汇总和打散卡', desc: '多笔转入汇总集中后转出到一张卡，再从该固定卡转出到其他多张卡。按本案账户评估；第二段须调取该卡账单核对。' },
    { id: 'R7', name: '同人多卡的周转卡', desc: '同一人在不同账号间频繁互转，多笔内转集中在 2 小时以内。须账单有账号列。' },
    { id: 'R8', name: '购买的洗钱交易卡', desc: '每月大于 5 笔“测后即跑”：转入前 1 小时内 1 元/10 元测试，测试后 1 小时内出现 1 万元以上交易。' },
    { id: 'R9', name: '固定的佣金交易卡', desc: '每月多次超 10 次交易超 5000 元，转出与留下比例有规律，每笔 2 小时内完成。' },
    { id: 'R10', name: '周末大额', desc: '交易日为周六/日且单笔 ≥ 阈值（默认 50000 元）。DMSeek ⑤ 新增。' },
    { id: 'R11', name: '端午/中秋窗口大额', desc: '交易日落在端午或中秋当天 ±3 天窗口内且单笔 ≥ 阈值（默认 50000 元）。DMSeek ⑤ 新增；节日表见 ZJ_HOLIDAY_WINDOWS，2031 年及以后须补表。' }
  ];
  var R89_RULE_SETTINGS = [
    { key: 'rule1FreqCount', label: 'R1 高频：月笔数 ≥', min: 1, max: 1000, step: 1 },
    { key: 'rule1BigAmt', label: 'R1 高额：单笔 ≥（元）', min: 1000, max: 100000000, step: 10000 },
    { key: 'rule2SingleAmt', label: 'R2 销户前单笔 >（元）', min: 1000, max: 100000000, step: 10000 },
    { key: 'rule2MonthCount', label: 'R2 月内笔数 ≥', min: 1, max: 100, step: 1 },
    { key: 'rule2MonthAmt', label: 'R2 月内单笔 >（元）', min: 100, max: 100000000, step: 1000 },
    { key: 'rule3MonthCount', label: 'R3 月笔数 >', min: 1, max: 1000, step: 1 },
    { key: 'rule3MonthAmt', label: 'R3 单笔 >（元）', min: 100, max: 100000000, step: 1000 },
    { key: 'rule3RepeatCp', label: 'R3 重复对手 ≥', min: 1, max: 100, step: 1 },
    { key: 'rule4MonthCount', label: 'R4 月笔数 >', min: 1, max: 1000, step: 1 },
    { key: 'rule4MonthAmt', label: 'R4 单笔 >（元）', min: 100, max: 100000000, step: 1000 },
    { key: 'rule5SmallAmt', label: 'R5 平时小额 ≤（元）', min: 10, max: 100000, step: 100 },
    { key: 'rule5BigAmt', label: 'R5 大额 ≥（元）', min: 1000, max: 100000000, step: 10000 },
    { key: 'rule6MinIn', label: 'R6 最少转入笔数', min: 2, max: 1000, step: 1 },
    { key: 'rule6Concentration', label: 'R6 集中占比 ≥', min: 0.1, max: 1, step: 0.05 },
    { key: 'rule8MonthCount', label: 'R8 每月测后即跑 >', min: 1, max: 1000, step: 1 },
    { key: 'rule9MonthCount', label: 'R9 月笔数 >', min: 1, max: 1000, step: 1 },
    { key: 'rule9MonthAmt', label: 'R9 单笔 >（元）', min: 100, max: 100000000, step: 1000 },
    { key: 'refluxScoreHit', label: '回流疑似分 ≥', min: 0, max: 100, step: 1 },
    { key: 'refluxScoreHot', label: '回流重点分 ≥', min: 0, max: 100, step: 1 },
    { key: 'gatherRateHit', label: '归集/分散提示线 ≥（%）', min: 1, max: 100, step: 5 },
    { key: 'nightPctHit', label: '深夜占比提示线 >（%）', min: 1, max: 100, step: 5 },
    { key: 'rule10MinAmt', label: 'R10 周末大额：单笔 ≥（元）', min: 1000, max: 100000000, step: 10000 },
    { key: 'rule11MinAmt', label: 'R11 节日窗口大额：单笔 ≥（元）', min: 1000, max: 100000000, step: 10000 }
  ];
  /* DMSeek ⑤ R11 节日表（2026-2028 已核实，三源一致）：端午 2026-06-19 /
   * 2027-06-09 / 2028-05-28，中秋 2026-09-25 / 2027-09-15 / 2028-10-03。
   * 2029/2030 补表（两源核对一致：studycli 中国节假日历 + 台湾人事行政
   * 行事历预排；2029 另有农历日格验证五月初五=06-16、八月十五=09-22）：
   * 端午 2029-06-16（六）/ 2030-06-05（三），中秋 2029-09-22（六）/
   * 2030-09-12（四）。窗口 = 节日当天 ±3 天（共 7 天）。2031 年及以后
   * 须补表，否则该年节日窗口无命中。 */
  var ZJ_HOLIDAY_WINDOWS = {
    '端午': ['2026-06-19', '2027-06-09', '2028-05-28', '2029-06-16', '2030-06-05'],
    '中秋': ['2026-09-25', '2027-09-15', '2028-10-03', '2029-09-22', '2030-09-12']
  };
  function _zjDateToMs(ds) {
    var p = String(ds || '').split('-');
    if (p.length !== 3) return NaN;
    return Date.UTC(+p[0], +p[1] - 1, +p[2]);
  }
  /* 返回节日名（'端午'/'中秋'）或 ''；纯函数，可单测。 */
  function zjInHolidayWindow(date) {
    var ms = _zjDateToMs(date);
    if (!isFinite(ms)) return '';
    var names = Object.keys(ZJ_HOLIDAY_WINDOWS);
    for (var i = 0; i < names.length; i++) {
      var days = ZJ_HOLIDAY_WINDOWS[names[i]];
      for (var j = 0; j < days.length; j++) {
        var fms = _zjDateToMs(days[j]);
        if (!isFinite(fms)) continue;
        var diff = Math.round((ms - fms) / 86400000);
        if (diff >= -3 && diff <= 3) return names[i];
      }
    }
    return '';
  }
  function _zjByMonth(txns) {
    var m = {};
    (txns || []).forEach(function (t) {
      var k = monthKey(t.date || '');
      if (!k) return;
      if (!m[k]) m[k] = [];
      m[k].push(t);
    });
    return m;
  }
  function _zjGroupByCp(txns, rec) {
    var m = {};
    (txns || []).forEach(function (t) {
      var k = canonicalCp(t.counterparty, rec);
      if (!m[k]) m[k] = [];
      m[k].push(t);
    });
    return m;
  }
  function _zjDistinctDays(txns) {
    var d = {};
    (txns || []).forEach(function (t) { if (t.date) d[t.date] = true; });
    return Object.keys(d).length;
  }
  function _zjSum(txns) {
    var s = 0;
    (txns || []).forEach(function (t) { s += t.amount || 0; });
    return s;
  }
  function _zjCap(txns, n) { return (txns || []).slice(0, n || 50); }
  function _zjMaxAmt(txns) {
    var m = 0;
    (txns || []).forEach(function (t) { if (t.amount > m) m = t.amount; });
    return m;
  }
  /* 9 条异常规则：返回 {rules:[{id,name,desc,hits:[{key,label,tags,txns,detail}],notEvaluated}],totalHits,count}。 */
  function analyzeAnomalies(rec, opts) {
    rec = normRec(rec) || normRec({ id: 'tmp' });
    var s = rec.settings;
    var list = scopedTxns(rec, opts);
    var byCp = _zjGroupByCp(list, rec);
    var byMonth = _zjByMonth(list);
    var rules = [];
    function mkRule(def) {
      var r = { id: def.id, name: def.name, desc: def.desc, hits: [], notEvaluated: '' };
      rules.push(r);
      return r;
    }
    /* R1 标签分析（按对手方 + 本案账户汇聚） */
    (function () {
      var r = mkRule(R89_RULE_DEFS[0]);
      r.notEvaluated = '同 IP 交易卡、海外消费卡：本案数据无 IP/境外标识字段，未评估';
      Object.keys(byCp).forEach(function (cp) {
        var txns = byCp[cp];
        var months = _zjByMonth(txns);
        Object.keys(months).sort().forEach(function (mo) {
          var mtx = months[mo];
          var tags = [];
          var inTx = mtx.filter(function (t) { return t.dir === 'in'; });
          var inAmt = _zjSum(inTx);
          if (mtx.length >= s.rule1FreqCount) tags.push('高频卡');
          var bigOne = false;
          mtx.forEach(function (t) { if (t.amount >= s.rule1BigAmt) bigOne = true; });
          if (bigOne || _zjSum(mtx) >= s.rule1MonthAmt) tags.push('高额卡');
          if (inTx.length >= s.rule1GatherCount && inAmt >= s.rule1BigAmt) tags.push('汇聚卡');
          if (tags.length) {
            r.hits.push({
              key: cp + '（' + mo + '）', label: cp + '：' + tags.join('、'),
              tags: tags,
              txns: _zjCap(mtx),
              detail: mo + '共 ' + mtx.length + ' 笔、转入 ' + moneyStr(inAmt) + ' 元；单笔最大 ' + moneyStr(_zjMaxAmt(mtx)) + ' 元。'
            });
          }
        });
      });
      Object.keys(byMonth).sort().forEach(function (mo) {
        var mtx = byMonth[mo];
        var inTx = mtx.filter(function (t) { return t.dir === 'in'; });
        var cps = {};
        inTx.forEach(function (t) { cps[canonicalCp(t.counterparty, rec)] = true; });
        if (Object.keys(cps).length >= 5 && _zjSum(inTx) >= s.rule1MonthAmt) {
          r.hits.push({
            key: '本案账户（' + mo + '）', label: '本案账户：汇聚卡',
            tags: ['汇聚卡'],
            txns: _zjCap(inTx),
            detail: mo + '从 ' + Object.keys(cps).length + ' 个对手方转入共 ' + moneyStr(_zjSum(inTx)) + ' 元。'
          });
        }
      });
    })();
    /* R2 销户异常（须销户日期）——R36 口径：按本案账户只报一次，对手方作证据明细（旧口径按对手方逐名报，组合样本曾报 8 名）。 */
    (function () {
      var r = mkRule(R89_RULE_DEFS[1]);
      if (!rec.closeDate) { r.notEvaluated = '未设置销户日期（在“账号筛选”行填写），未评估'; return; }
      var closeMs = Date.parse(rec.closeDate + 'T00:00:00Z');
      if (!isFinite(closeMs)) { r.notEvaluated = '销户日期无法解析，未评估'; return; }
      var fromMs = closeMs - s.rule2DaysBefore * 86400000;
      var allW = list.filter(function (t) {
        var ms = txnTimeMs(t);
        return isFinite(ms) && ms >= fromMs && ms <= closeMs + 86399999;
      });
      if (!allW.length) return;
      var single = allW.filter(function (t) { return t.amount > s.rule2SingleAmt; });
      var many = allW.filter(function (t) { return t.amount > s.rule2MonthAmt; });
      if (single.length || many.length >= s.rule2MonthCount) {
        var cpAgg = {};
        allW.forEach(function (t) { var k = canonicalCp(t.counterparty, rec); if (!cpAgg[k]) cpAgg[k] = { n: 0, amt: 0 }; cpAgg[k].n++; cpAgg[k].amt += (t.amount || 0); });
        var cpList = Object.keys(cpAgg).sort(function (a, b) { return cpAgg[b].n - cpAgg[a].n || cpAgg[b].amt - cpAgg[a].amt; }).map(function (k) { return k + ' ' + cpAgg[k].n + '笔'; }).join('、');
        r.hits.push({
          key: '本案账户', label: '本案账户：销户前大额交易',
          txns: _zjCap(allW),
          detail: '销户日 ' + rec.closeDate + ' 前 ' + s.rule2DaysBefore + ' 天内共 ' + allW.length + ' 笔；单笔超 ' + moneyStr(s.rule2SingleAmt) + ' 元 ' + single.length + ' 笔，超 ' + moneyStr(s.rule2MonthAmt) + ' 元 ' + many.length + ' 笔。对手方：' + cpList + '。'
        });
      }
    })();
    /* R3 定时洗钱卡（本案账户，月） */
    (function () {
      var r = mkRule(R89_RULE_DEFS[2]);
      Object.keys(byMonth).sort().forEach(function (mo) {
        var big = byMonth[mo].filter(function (t) { return t.amount > s.rule3MonthAmt; });
        if (big.length <= s.rule3MonthCount) return;
        var rep = {};
        big.forEach(function (t) { var k = canonicalCp(t.counterparty, rec); rep[k] = (rep[k] || 0) + 1; });
        var repCps = Object.keys(rep).filter(function (k) { return rep[k] >= 2; });
        if (repCps.length >= s.rule3RepeatCp) {
          r.hits.push({
            key: mo, label: mo + '：定时大额往来',
            txns: _zjCap(big),
            detail: mo + '超 ' + moneyStr(s.rule3MonthAmt) + ' 元的交易 ' + big.length + ' 笔；重复对手 ' + repCps.length + ' 个（' + repCps.slice(0, 5).join('、') + '）。'
          });
        }
      });
    })();
    /* R4 日常进出异常（本案账户，月） */
    (function () {
      var r = mkRule(R89_RULE_DEFS[3]);
      Object.keys(byMonth).sort().forEach(function (mo) {
        var big = byMonth[mo].filter(function (t) { return t.amount > s.rule4MonthAmt; });
        if (big.length <= s.rule4MonthCount) return;
        if (_zjDistinctDays(big) < s.rule4MinDays) return;
        var am = 0, pm = 0, unk = 0;
        big.forEach(function (t) {
          var h = hourOfTxn(t);
          if (h < 0) unk++;
          else if (h < 12) am++;
          else pm++;
        });
        r.hits.push({
          key: mo, label: mo + '：日常进出异常',
          txns: _zjCap(big),
          detail: mo + '超 ' + moneyStr(s.rule4MonthAmt) + ' 元的交易 ' + big.length + ' 笔、分布 ' + _zjDistinctDays(big) + ' 天；0–12 点 ' + am + ' 笔，12–24 点 ' + pm + ' 笔' + (unk ? '，无时间 ' + unk + ' 笔' : '') + '。'
        });
      });
    })();
    /* 二分查找：已按时间升序的数组中，找第一条 txnTimeMs > targetMs 的元素 */
    function firstAfterMs(sortedArr, sortedMs, targetMs) {
      var lo = 0, hi = sortedMs.length;
      while (lo < hi) {
        var mid = (lo + hi) >>> 1;
        if (sortedMs[mid] <= targetMs) lo = mid + 1;
        else hi = mid;
      }
      return lo < sortedArr.length ? sortedArr[lo] : null;
    }
    /* R5 异常大额（按对手方） */
    (function () {
      var r = mkRule(R89_RULE_DEFS[4]);
      var winMs = s.rule5OutH * 3600000;
      Object.keys(byCp).forEach(function (cp) {
        var txns = byCp[cp].slice().sort(function (a, b) { return txnTimeMs(a) - txnTimeMs(b); });
        var small = txns.filter(function (t) { return t.amount <= s.rule5SmallAmt; });
        var big = txns.filter(function (t) { return t.amount >= s.rule5BigAmt; });
        if (small.length < 3 || !big.length) return;
        var hasIn = txns.some(function (t) { return t.dir === 'in'; });
        var outs = [], outMs = [];
        for (var oi = 0; oi < txns.length; oi++) {
          if (txns[oi].dir === 'out') {
            var oms = txnTimeMs(txns[oi]);
            if (isFinite(oms)) { outs.push(txns[oi]); outMs.push(oms); }
          }
        }
        big.forEach(function (b) {
          var cls = '';
          var rel = [b];
          if (b.dir === 'out' && !hasIn) cls = '疑似受害人卡（只有转出）';
          else if (b.dir === 'in') {
            var bMs = txnTimeMs(b);
            var follow = null;
            if (isFinite(bMs) && outs.length) {
              var cand = firstAfterMs(outs, outMs, bMs);
              if (cand && (txnTimeMs(cand) - bMs) <= winMs) follow = cand;
            }
            if (follow) { cls = '疑似嫌疑人卡（转入后 ' + s.rule5OutH + ' 小时内转出）'; rel.push(follow); }
            else cls = '方向未定（大额转入后 ' + s.rule5OutH + ' 小时内无转出）';
          } else cls = '方向未定（大额转出，但该对手方也有转入）';
          r.hits.push({
            key: cp + ' ' + (b.date || '') + ' ' + moneyStr(b.amount),
            label: cp + '：' + cls,
            txns: _zjCap(rel.concat(small.slice(0, 3))),
            detail: '平时小额 ' + small.length + ' 笔（≤' + moneyStr(s.rule5SmallAmt) + ' 元），偶然一笔 ' + moneyStr(b.amount) + ' 元（' + (b.dir === 'in' ? '转入' : '转出') + '，' + (b.date || '') + ' ' + (b.time || '') + '）。'
          });
        });
      });
    })();
    /* R6 汇总打散（本案账户，月） */
    (function () {
      var r = mkRule(R89_RULE_DEFS[5]);
      Object.keys(byMonth).sort().forEach(function (mo) {
        var mtx = byMonth[mo];
        var ins = mtx.filter(function (t) { return t.dir === 'in'; });
        if (ins.length < s.rule6MinIn) return;
        var sumIn = _zjSum(ins);
        if (sumIn <= 0) return;
        var outBy = {};
        mtx.filter(function (t) { return t.dir === 'out'; }).forEach(function (t) {
          var k = canonicalCp(t.counterparty, rec);
          if (!outBy[k]) outBy[k] = [];
          outBy[k].push(t);
        });
        var best = null, bestAmt = 0;
        Object.keys(outBy).forEach(function (k) {
          var a = _zjSum(outBy[k]);
          if (a > bestAmt) { bestAmt = a; best = k; }
        });
        if (best && bestAmt >= s.rule6Concentration * sumIn) {
          r.hits.push({
            key: mo + ' → ' + best, label: mo + '：汇总后向“' + best + '”集中转出',
            txns: _zjCap(ins.concat(outBy[best])),
            detail: mo + ins.length + ' 笔转入共 ' + moneyStr(sumIn) + ' 元，后向“' + best + '”集中转出 ' + moneyStr(bestAmt) + ' 元（占转入 ' + Math.round(bestAmt / sumIn * 100) + '%）；该卡再向多卡转出一段须调取“' + best + '”账单核对，本案数据未覆盖。'
          });
        }
      });
    })();
    /* R7 同人多卡周转（按对手方，须账号列） */
    (function () {
      var r = mkRule(R89_RULE_DEFS[6]);
      var anyAcct = list.some(function (t) { return String(t.account || '').trim(); });
      if (!anyAcct) { r.notEvaluated = '账单无账号列（银行对账单“对方账号”），未评估'; return; }
      var winMs = s.rule7WindowH * 3600000;
      Object.keys(byCp).forEach(function (cp) {
        var accts = {};
        var valid = [];
        byCp[cp].forEach(function (t) {
          var a = normAccount(t.account || '');
          if (a) accts[a] = true;
          var ms = txnTimeMs(t);
          if (isFinite(ms)) valid.push({ t: t, ms: ms, acct: a });
        });
        if (Object.keys(accts).length < 2) return;
        valid.sort(function (a, b) { return a.ms - b.ms; });
        /* 统计完整命中数，明细只保留原遍历顺序下的前 25 对（50 条）。 */
        var count = 0, sample = [], end = 0;
        var totals = { in: 0, out: 0 };
        var accounts = { in: new Map(), out: new Map() };
        for (var i = 0; i < valid.length; i++) {
          var vi = valid[i];
          while (end < valid.length && valid[end].ms - vi.ms <= winMs) {
            var entry = valid[end++];
            var direction = entry.t.dir;
            var inWindow = accounts[direction];
            inWindow.set(entry.acct, (inWindow.get(entry.acct) || 0) + 1);
            totals[direction]++;
          }
          var own = accounts[vi.t.dir];
          var remaining = own.get(vi.acct) - 1;
          if (remaining) own.set(vi.acct, remaining);
          else own.delete(vi.acct);
          totals[vi.t.dir]--;
          var opposite = vi.t.dir === 'in' ? 'out' : 'in';
          var matches = totals[opposite] - (accounts[opposite].get(vi.acct) || 0);
          count += matches;
          for (var j = i + 1; matches && sample.length < 50 && j < end; j++) {
            var vj = valid[j];
            if (vj.t.dir !== vi.t.dir && vj.acct !== vi.acct) {
              sample.push(vi.t, vj.t);
              matches--;
            }
          }
        }
        if (count >= 2) {
          r.hits.push({
            key: cp, label: cp + '：同人多卡周转',
            txns: sample,
            detail: '名下 ' + Object.keys(accts).length + ' 个账号间 ' + count + ' 对进出在 ' + s.rule7WindowH + ' 小时内发生。'
          });
        }
      });
    })();
    /* R8 测后即跑（按对手方，月） */
    (function () {
      var r = mkRule(R89_RULE_DEFS[7]);
      var winMs = s.rule8AfterH * 3600000;
      Object.keys(byCp).forEach(function (cp) {
        var months = _zjByMonth(byCp[cp]);
        Object.keys(months).sort().forEach(function (mo) {
          var mtx = months[mo].slice().sort(function (a, b) { return txnTimeMs(a) - txnTimeMs(b); });
          var bigs = [], bigMs = [];
          for (var bi = 0; bi < mtx.length; bi++) {
            if (mtx[bi].amount >= s.rule8BigAmt) {
              var bms = txnTimeMs(mtx[bi]);
              if (isFinite(bms)) { bigs.push(mtx[bi]); bigMs.push(bms); }
            }
          }
          if (!bigs.length) return;
          var events = [];
          for (var ti = 0; ti < mtx.length; ti++) {
            var t = mtx[ti];
            if (t.amount > s.rule8TestAmt) continue;
            var tMs = txnTimeMs(t);
            if (!isFinite(tMs)) continue;
            var cand = firstAfterMs(bigs, bigMs, tMs);
            if (cand && (txnTimeMs(cand) - tMs) <= winMs) events.push([t, cand]);
          }
          if (events.length > s.rule8MonthCount) {
            var flat = [];
            events.forEach(function (ev) { flat.push(ev[0]); flat.push(ev[1]); });
            r.hits.push({
              key: cp + '（' + mo + '）', label: cp + '：测后即跑 ' + events.length + ' 笔',
              txns: _zjCap(flat),
              detail: mo + '小额测试（≤' + moneyStr(s.rule8TestAmt) + ' 元）后 ' + s.rule8AfterH + ' 小时内出现 ≥' + moneyStr(s.rule8BigAmt) + ' 元交易共 ' + events.length + ' 笔。'
            });
          }
        });
      });
    })();
    /* R9 固定佣金卡（按对手方，月） */
    (function () {
      var r = mkRule(R89_RULE_DEFS[8]);
      var winMs = s.rule9WindowH * 3600000;
      Object.keys(byCp).forEach(function (cp) {
        var months = _zjByMonth(byCp[cp]);
        Object.keys(months).sort().forEach(function (mo) {
          var mtx = months[mo].slice().sort(function (a, b) { return txnTimeMs(a) - txnTimeMs(b); });
          var big = mtx.filter(function (t) { return t.amount > s.rule9MonthAmt; });
          if (big.length <= s.rule9MonthCount) return;
          var outs = [], outMs = [];
          for (var oi = 0; oi < mtx.length; oi++) {
            if (mtx[oi].dir === 'out') {
              var oms = txnTimeMs(mtx[oi]);
              if (isFinite(oms)) { outs.push(mtx[oi]); outMs.push(oms); }
            }
          }
          if (!outs.length) return;
          var ratios = [], pairTx = [];
          for (var ti = 0; ti < mtx.length; ti++) {
            var t = mtx[ti];
            if (t.dir !== 'in') continue;
            var tMs = txnTimeMs(t);
            if (!isFinite(tMs)) continue;
            var out = firstAfterMs(outs, outMs, tMs);
            if (out && (txnTimeMs(out) - tMs) <= winMs) {
              ratios.push(out.amount / t.amount); pairTx.push(t); pairTx.push(out);
            }
          }
          if (ratios.length < 5) return;
          var mean = 0;
          ratios.forEach(function (x) { mean += x; });
          mean /= ratios.length;
          var va = 0;
          ratios.forEach(function (x) { va += (x - mean) * (x - mean); });
          var sd = Math.sqrt(va / ratios.length);
          var cv = mean > 0 ? sd / mean : 9;
          if (cv <= s.rule9RatioStd) {
            r.hits.push({
              key: cp + '（' + mo + '）', label: cp + '：固定佣金特征',
              txns: _zjCap(pairTx),
              detail: mo + '超 ' + moneyStr(s.rule9MonthAmt) + ' 元的交易 ' + big.length + ' 笔；' + ratios.length + ' 对进出每笔 ' + s.rule9WindowH + ' 小时内完成，转出/转入比均值 ' + mean.toFixed(2) + '、离散系数 ' + cv.toFixed(2) + '（≤' + s.rule9RatioStd + ' 视为比例规律），留下比例约 ' + Math.round((1 - mean) * 100) + '%。'
            });
          }
        });
      });
    })();
    /* DMSeek ⑤ R10 周末大额：交易日为周六/日且单笔 ≥ rule10MinAmt。 */
    (function () {
      var r = mkRule(R89_RULE_DEFS[9]);
      list.forEach(function (t) {
        if (!t.date || !(t.amount >= s.rule10MinAmt)) return;
        var d = new Date(t.date + 'T00:00:00');
        var wd = d.getDay();
        if (wd !== 0 && wd !== 6) return;
        r.hits.push({
          key: canonicalCp(t.counterparty, rec) + ' ' + t.date + ' ' + moneyStr(t.amount),
          label: canonicalCp(t.counterparty, rec) + '：周末大额 ' + moneyStr(t.amount) + ' 元',
          txns: [t],
          detail: t.date + '（' + (wd === 0 ? '周日' : '周六') + '）单笔 ' + (t.dir === 'in' ? '转入' : '转出') + ' ' + moneyStr(t.amount) + ' 元。'
        });
      });
    })();
    /* DMSeek ⑤ R11 端午/中秋窗口大额：交易日落在节日当天 ±3 天且单笔 ≥ rule11MinAmt。 */
    (function () {
      var r = mkRule(R89_RULE_DEFS[10]);
      list.forEach(function (t) {
        if (!t.date || !(t.amount >= s.rule11MinAmt)) return;
        var fest = zjInHolidayWindow(t.date);
        if (!fest) return;
        r.hits.push({
          key: canonicalCp(t.counterparty, rec) + ' ' + t.date + ' ' + moneyStr(t.amount),
          label: canonicalCp(t.counterparty, rec) + '：' + fest + '窗口大额 ' + moneyStr(t.amount) + ' 元',
          txns: [t],
          detail: t.date + '（' + fest + '前后 3 天窗口内）单笔 ' + (t.dir === 'in' ? '转入' : '转出') + ' ' + moneyStr(t.amount) + ' 元。'
        });
      });
    })();
    var totalHits = 0;
    rules.forEach(function (r) { totalHits += r.hits.length; });
    return { rules: rules, totalHits: totalHits, count: list.length };
  }
  /* 侦查建议（模板化文字，按命中规则逐条给下一步建议，不做大模型）。 */
  function buildAdvice(rec, anom) {
    rec = normRec(rec) || normRec({ id: 'tmp' });
    anom = anom || analyzeAnomalies(rec, {});
    var out = [];
    anom.rules.forEach(function (r) {
      r.hits.forEach(function (h) {
        var text = '';
        if (r.id === 'R1') text = '“' + h.key + '”命中' + (h.tags || []).join('、') + '：宜核对该对手方是否本案重点对象，结合业务背景确认交易性质；高频/高额本身不构成认定。';
        else if (r.id === 'R2') text = '“' + h.key + '”在销户前有大额交易：宜调取该账户销户申请与销户前完整流水，核对销户原因与资金去向。';
        else if (r.id === 'R3') text = '本案账户 ' + h.key + ' 有定时大额往来：宜调取重复对手的账单，核对固定时间、大额转账的业务背景。';
        else if (r.id === 'R4') text = '本案账户 ' + h.key + ' 日常进出异常：宜核对高频时段交易是否与业务时间吻合。';
        else if (r.id === 'R5') text = '“' + h.key + '”' + (String(h.label).split('：')[1] || '') + '：宜核对该笔大额交易的业务背景与对手方身份；受害人卡方向宜结合报案材料确认。';
        else if (r.id === 'R6') text = '“' + h.key + '”汇总后集中转出：宜调取该卡的账单，核对该卡再向多卡转出的去向。';
        else if (r.id === 'R7') text = '“' + h.key + '”多卡间短时互转：宜归并该人名下全部账号再分析，核对内转用途。';
        else if (r.id === 'R8') text = '“' + h.key + '”测后即跑：宜核对小额测试的对手方与随后大额的去向，调取测试前后完整流水。';
        else if (r.id === 'R9') text = '“' + h.key + '”佣金特征：宜核对固定比例的业务背景，调取该对手方完整流水。';
        else if (r.id === 'R10') text = '“' + h.key + '”周末大额：宜核对该笔周末大额交易的业务背景与对手方身份。';
        else if (r.id === 'R11') text = '“' + h.key + '”节日窗口大额：宜核对该笔节日前后大额交易的业务背景与对手方身份。';
        if (text) out.push({ ruleId: r.id, key: h.key, text: text });
      });
    });
    return out;
  }
  /* 回流闭环评分（§六 D1 自定口径）：A=各段相邻金额比值 min(r,1/r) 均值×100；
   * T=间隔≤24h 计 100，24–72h 线性递减到 60；L=min(段数,5)/5×100；
   * 总分 = round(0.5A + 0.3T + 0.2L)。验算：3 段比值 0.95/0.92/0.97、
   * 间隔 12h/20h/8h → 89；2 段比值 0.90/0.88、间隔 30h/36h → 80。 */
  function refluxScore(ratios, gapsH) {
    ratios = ratios || []; gapsH = gapsH || [];
    if (!ratios.length) return 0;
    var aSum = 0;
    ratios.forEach(function (r) { aSum += Math.min(r, 1 / r) * 100; });
    var A = aSum / ratios.length;
    var tSum = 0;
    gapsH.forEach(function (g) {
      var t = g <= 24 ? 100 : (g >= 72 ? 60 : 100 - (g - 24) / 48 * 40);
      tSum += t;
    });
    var T = gapsH.length ? tSum / gapsH.length : 100;
    var segs = ratios.length;
    var L = Math.min(segs, 5) / 5 * 100;
    return Math.round(0.5 * A + 0.3 * T + 0.2 * L);
  }
  /* 回流闭环检测：起点须为转出（本案账户出钱），贪心沿金额比≥chainRatio、
   * 间隔≤chainWindowH（默认 72h）的边走，最多 6 段；回到起点对手方且
   * 最后一段为转入即闭环。返回 {loops:[{txns,segments,ratios,gapsH,score,level,startCp}],total}。 */
  function detectReflux(rec, opts) {
    rec = normRec(rec) || normRec({ id: 'tmp' });
    var s = rec.settings;
    var list = scopedTxns(rec, opts).slice().sort(function (a, b) { return txnTimeMs(a) - txnTimeMs(b); });
    var loops = [], seen = {};
    function txnId(t) { return [t.date, t.time, t.dir, t.amount, t.counterparty].join('|'); }
    for (var si = 0; si < list.length; si++) {
      var start = list[si];
      if (start.dir !== 'out') continue;
      var startCp = canonicalCp(start.counterparty, rec);
      var curMs = txnTimeMs(start);
      if (!isFinite(curMs)) continue;
      var seq = [start];
      var used = {};
      used[si] = true;
      var cur = start;
      for (var layer = 1; layer < 6; layer++) {
        var best = null, bestScore = null, bestIdx = -1;
        /* list 已按时间排序：二分定位到 cur 之后，从窗口内开始扫，超出窗口即停。 */
        var lo = 0, hi = list.length;
        while (lo < hi) { var mid = (lo + hi) >> 1; if (txnTimeMs(list[mid]) <= curMs) lo = mid + 1; else hi = mid; }
        for (var i = lo; i < list.length; i++) {
          if (used[i]) continue;
          var t = list[i];
          if (t.dir === cur.dir) continue;
          var ms = txnTimeMs(t);
          if (!isFinite(ms)) continue;
          var gapH = (ms - curMs) / 3600000;
          if (gapH > s.chainWindowH) break;
          if (gapH <= 0) continue;
          var rr = Math.min(t.amount, cur.amount) / Math.max(t.amount, cur.amount);
          if (rr < s.chainRatio) continue;
          var sc = (1 - rr) * 100 + gapH / s.chainWindowH * 10;
          var isClose = canonicalCp(t.counterparty, rec) === startCp;
          if (!isClose && canonicalCp(t.counterparty, rec) === canonicalCp(cur.counterparty, rec)) sc += 50;
          if (bestScore === null || sc < bestScore) { bestScore = sc; best = t; bestIdx = i; }
        }
        if (!best) break;
        seq.push(best);
        used[bestIdx] = true;
        cur = best; curMs = txnTimeMs(cur);
        if (canonicalCp(best.counterparty, rec) === startCp && best.dir === 'in' && seq.length >= 3) { /* 闭环至少 2 段（§六 D1：2–6 段） */
          var ratios = [], gaps = [];
          for (var k = 1; k < seq.length; k++) {
            ratios.push(Math.min(seq[k].amount, seq[k - 1].amount) / Math.max(seq[k].amount, seq[k - 1].amount));
            gaps.push((txnTimeMs(seq[k]) - txnTimeMs(seq[k - 1])) / 3600000);
          }
          var score = refluxScore(ratios, gaps);
          var key = seq.map(txnId).sort().join(';;');
          if (!seen[key]) {
            seen[key] = true;
            loops.push({
              txns: seq.slice(),
              segments: seq.length - 1,
              ratios: ratios, gapsH: gaps, score: score,
              level: score >= s.refluxScoreHot ? '重点' : (score >= s.refluxScoreHit ? '疑似' : '一般'),
              startCp: startCp
            });
          }
          break;
        }
      }
    }
    loops.sort(function (a, b) { return b.score - a.score; });
    return { loops: loops.slice(0, 20), total: loops.length };
  }
  /* 打散归集（§六 D4 自定口径，见本文件 R89-ZJ-ENGINE 头注释）：
   * 归集：对手方≥5 个时 rate =（转入总额 − 最大单户转入）/ 转入总额 ×100；
   * 分散：对手方≥5 个时 rate =（转出总额 − 最大单户转出）/ 转出总额 ×100；
   * 否则 0。返回 {gather:{rate,hit},disperse:{rate,hit}}，hit 为 rate ≥ gatherRateHit。 */
  function computeGatherRates(rec, opts) {
    rec = normRec(rec) || normRec({ id: 'tmp' });
    var s = rec.settings;
    var list = scopedTxns(rec, opts);
    function rateOf(dir) {
      var by = {};
      var total = 0;
      list.filter(function (t) { return t.dir === dir; }).forEach(function (t) {
        var k = canonicalCp(t.counterparty, rec);
        by[k] = (by[k] || 0) + t.amount;
        total += t.amount;
      });
      var cps = Object.keys(by);
      if (cps.length < 5 || total <= 0) return { rate: 0, cps: cps.length, total: total, maxCp: '', maxAmt: 0 };
      var maxCp = '', maxAmt = 0;
      cps.forEach(function (k) { if (by[k] > maxAmt) { maxAmt = by[k]; maxCp = k; } });
      return { rate: Math.round((total - maxAmt) / total * 1000) / 10, cps: cps.length, total: total, maxCp: maxCp, maxAmt: maxAmt };
    }
    var g = rateOf('in'), d = rateOf('out');
    g.hit = g.rate >= s.gatherRateHit;
    d.hit = d.rate >= s.gatherRateHit;
    return { gather: g, disperse: d };
  }
  /* 人员画像：按归一后对手方汇总进出总额/笔数、特征标签 5 类（§六 D5 自定口径）、
   * 深夜占比（§六 D6，0–6 点）与高频时段。标签：
   * 只进不出（出≤tagOutMin）、只出不进（进≤tagInMax）、整进散出
   * （进总额 ≥5×出总额、进笔数少、出笔数多）、散进整出（反之）、
   * 过渡账户（进出总额差 ≤10% 且笔数 ≥tagTransMin）。 */
  function buildProfiles(rec, opts) {
    rec = normRec(rec) || normRec({ id: 'tmp' });
    var s = rec.settings;
    var list = scopedTxns(rec, opts);
    var byCp = _zjGroupByCp(list, rec);
    var out = Object.keys(byCp).map(function (cp) {
      var txns = byCp[cp];
      var inTx = txns.filter(function (t) { return t.dir === 'in'; });
      var outTx = txns.filter(function (t) { return t.dir === 'out'; });
      var inAmt = _zjSum(inTx), outAmt = _zjSum(outTx);
      var night = txns.filter(function (t) { var h = hourOfTxn(t); return h >= s.nightStartH && h < s.nightEndH; }).length;
      var hourCount = {};
      txns.forEach(function (t) { var h = hourOfTxn(t); if (h >= 0) hourCount[h] = (hourCount[h] || 0) + 1; });
      var peakH = -1, peakN = 0;
      Object.keys(hourCount).forEach(function (h) { if (hourCount[h] > peakN) { peakN = hourCount[h]; peakH = Number(h); } });
      var byMonth = {};
      txns.forEach(function (t) {
        var mk = monthKey(t.date || '');
        if (!mk) return;
        if (!byMonth[mk]) byMonth[mk] = { month: mk, inAmt: 0, outAmt: 0, count: 0 };
        byMonth[mk].count++;
        if (t.dir === 'in') byMonth[mk].inAmt += t.amount || 0;
        else byMonth[mk].outAmt += t.amount || 0;
      });
      var byMonthArr = Object.keys(byMonth).sort().map(function (k) {
        var b = byMonth[k];
        return { month: b.month, inAmt: Math.round(b.inAmt * 100) / 100, outAmt: Math.round(b.outAmt * 100) / 100, count: b.count };
      });
      /* DMSeek ② 现金/转账占比：只认交易方式列原文含“现金”/“转账（转帐）”，
       * 其余一律“未知”；不把来源 kind（银行/微信/支付宝）当划分。 */
      var chStats = { cash: { count: 0, amt: 0 }, transfer: { count: 0, amt: 0 }, unknown: { count: 0, amt: 0 } };
      txns.forEach(function (t) {
        var ch = String(t.channel || '');
        var bucket = /现金/.test(ch) ? 'cash' : (/转账|转帐/.test(ch) ? 'transfer' : 'unknown');
        chStats[bucket].count++;
        chStats[bucket].amt = Math.round((chStats[bucket].amt + (t.amount || 0)) * 100) / 100;
      });
      var tags = [];
      if (outAmt <= s.tagOutMin) tags.push('只进不出');
      if (inAmt <= s.tagInMax) tags.push('只出不进');
      if (inAmt >= s.tagRatio * Math.max(outAmt, 1) && inTx.length && outTx.length >= 3 && inTx.length < outTx.length) tags.push('整进散出');
      if (outAmt >= s.tagRatio * Math.max(inAmt, 1) && outTx.length && inTx.length >= 3 && outTx.length < inTx.length) tags.push('散进整出');
      var tot = inAmt + outAmt;
      if (tot > 0 && Math.abs(inAmt - outAmt) / tot * 100 <= s.tagTransDiffPct && txns.length >= s.tagTransMin) tags.push('过渡账户');
      return {
        cp: cp, count: txns.length, inCount: inTx.length, outCount: outTx.length,
        inAmt: inAmt, outAmt: outAmt, netAmt: inAmt - outAmt, tags: tags,
        nightCount: night, nightPct: txns.length ? Math.round(night / txns.length * 1000) / 10 : 0,
        nightHit: txns.length >= 3 && night / txns.length * 100 > s.nightPctHit,
        peakHour: peakH, peakCount: peakN,
        byMonth: byMonthArr, channelStats: chStats,
        cpType: ((rec.cpTypes || {})[cp] || '未知')
      };
    });
    out.sort(function (a, b) { return (b.inAmt + b.outAmt) - (a.inAmt + a.outAmt); });
    return out;
  }
  /* 导入校验与预览：对 CSV/TXT 文本逐行校验并返回前 N 笔预览。
   * 返回 {ok, preview:[{date,time,dir,amount,counterparty}], problems:[{line,message,kind}], skipped, rows, headerRow}。
   * 硬问题：日期无法解析、金额无法解析或为 0；警告：对方为空。 */
  function validateImportText(text, kindHint, fileName, previewN) {
    var p = parseBillText(text, kindHint);
    if (p.error) return { ok: false, error: p.error, preview: [], problems: [{ line: 0, message: p.error, kind: 'error' }], skipped: 0, rows: 0, headerRow: 0, totalTxns: 0, fileName: fileName || '' };
    var problems = [];
    var rows = parseCSV(text);
    var hdr = (p.headerRow || 1) - 1;
    var cols = detectColumns(rows[hdr] || []);
    for (var i = hdr + 1; i < rows.length; i++) {
      var r = rows[i];
      if (!r || !r.length) continue;
      var lineNo = i + 1;
      var allEmpty = true;
      r.forEach(function (c) { if (String(c == null ? '' : c).trim() !== '') allEmpty = false; });
      if (allEmpty) continue;
      var get = function (ci) { return ci >= 0 && ci < r.length ? String(r[ci] == null ? '' : r[ci]).trim() : ''; };
      var dt = extractDateTime(get(cols.date));
      var date = dt.date;
      if (!date) {
        for (var ci = 0; ci < r.length; ci++) { var d2 = extractDateTime(get(ci)); if (d2.date) { date = d2.date; break; } }
      }
      if (!date) { problems.push({ line: lineNo, message: '日期无法解析', kind: 'error' }); continue; }
      var amt = null;
      if (cols.inAmt >= 0 || cols.outAmt >= 0) {
        var ia = cols.inAmt >= 0 ? parseAmount(get(cols.inAmt)) : null;
        var oa = cols.outAmt >= 0 ? parseAmount(get(cols.outAmt)) : null;
        if (ia != null && ia > 0) amt = ia;
        else if (oa != null && oa > 0) amt = oa;
        else amt = 0;
      } else if (cols.amount >= 0) {
        var a2 = parseAmount(get(cols.amount));
        amt = a2 == null ? null : Math.abs(a2);
      }
      if (amt == null) problems.push({ line: lineNo, message: '金额无法解析', kind: 'error' });
      else if (amt === 0) problems.push({ line: lineNo, message: '金额为 0，已跳过', kind: 'warn' });
      if (cols.cp >= 0 && !get(cols.cp)) problems.push({ line: lineNo, message: '对方为空', kind: 'warn' });
    }
    var preview = (p.txns || []).slice(0, previewN || 5).map(function (t) {
      return { date: t.date, time: t.time, dir: t.dir, amount: t.amount, counterparty: t.counterparty, account: t.account, source: t.source, fileLine: t.fileLine };
    });
    var errors = problems.filter(function (x) { return x.kind === 'error'; });
    return { ok: errors.length === 0, preview: preview, problems: problems, skipped: p.skipped || 0, rows: p.rows || 0, headerRow: p.headerRow || 0, totalTxns: (p.txns || []).length, fileName: fileName || '' };
  }
  /* 导入校验（文件）：CSV/TXT 直接校验文本；xlsx 用 parseBillXlsx 汇总 skipped；
   * 银行 PDF 校验暂不支持（须导入后看导入报告），如实返回 notSupported。 */
  function validateImportFile(name, arrayBuffer, kindHint) {
    var lower = String(name || '').toLowerCase();
    if (lower.indexOf('.pdf') > -1) return { ok: false, notSupported: true, message: '银行 PDF 暂不支持导入前校验，导入后请看导入报告。', preview: [], problems: [] };
    if (lower.indexOf('.xls') > -1) {
      var res = parseBillXlsx(arrayBuffer, kindHint);
      if (res.error) return { ok: false, error: res.error, preview: [], problems: [{ line: 0, message: res.error, kind: 'error' }], totalTxns: 0, fileName: name };
      var problems = [];
      if (res.skipped) problems.push({ line: 0, message: '跳过 ' + res.skipped + ' 行（无法解析）', kind: 'warn' });
      return { ok: true, preview: (res.txns || []).slice(0, 5).map(function (t) { return { date: t.date, time: t.time, dir: t.dir, amount: t.amount, counterparty: t.counterparty, account: t.account, source: t.source, fileLine: t.fileLine }; }), problems: problems, totalTxns: (res.txns || []).length, fileName: name };
    }
    var text = new TextDecoder('utf-8').decode(arrayBuffer);
    return validateImportText(text, kindHint, name, 5);
  }
  /* 异常研判一句话摘要（用于详情页/列表/报告汇总行）。 */
  function anomalySummaryText(rec) {
    var anom = analyzeAnomalies(rec, {});
    var parts = [];
    anom.rules.forEach(function (r) { if (r.hits.length) parts.push(r.id + ' ' + r.name + ' ' + r.hits.length + ' 命中'); });
    var rf = detectReflux(rec, {});
    if (rf.loops.length) parts.push('回流闭环 ' + rf.loops.length + ' 个（最高 ' + rf.loops[0].score + ' 分·' + rf.loops[0].level + '）');
    return parts.length ? parts.join('；') : '无命中';
  }
  /* 报告附录（PDF，插在结论 note 之前；Word 见 appendWordAnomalyAppendix）。 */
  function buildPdfAnomalyAppendix(rec) {
    var anom = analyzeAnomalies(rec, {});
    var adv = buildAdvice(rec, anom);
    var rf = detectReflux(rec, {});
    var h = '<h3>附：异常研判与侦查建议（本软件自定口径）</h3>';
    h += '<p>命中均为待核线索，不构成认定。异常规则阈值为本软件自定口径，可在“异常规则阈值”中调整。</p>';
    var rows = anom.rules.filter(function (r) { return r.hits.length; }).map(function (r) {
      return '<tr><td>' + escHtml(r.id + ' ' + r.name) + '</td><td>' + r.hits.length + ' 命中</td><td>' + escHtml(r.hits.map(function (x) { return x.label; }).slice(0, 3).join('；')) + (r.hits.length > 3 ? '……' : '') + '</td></tr>';
    });
    if (rows.length) h += '<table><thead><tr><th>规则</th><th>命中</th><th>明细</th></tr></thead><tbody>' + rows.join('') + '</tbody></table>';
    else h += '<p>本次分析无规则命中。</p>';
    if (rf.loops.length) h += '<p>回流闭环 ' + rf.loops.length + ' 个：最高 ' + rf.loops[0].score + ' 分（' + escHtml(rf.loops[0].level) + '），起点“' + escHtml(rf.loops[0].startCp) + '”，' + rf.loops[0].segments + ' 段。</p>';
    if (adv.length) {
      h += '<h3>侦查建议</h3><ol>' + adv.map(function (a) { return '<li>' + escHtml(a.text) + '</li>'; }).join('') + '</ol>';
    }
    return h;
  }
  /* 报告附录（Word，插在 §八质检表之后、结论 note 之前；不用 heading()，不占编号节）。 */
  function appendWordAnomalyAppendix(blocks, rec) {
    var anom = analyzeAnomalies(rec, {});
    var adv = buildAdvice(rec, anom);
    var rf = detectReflux(rec, {});
    blocks.push(cellPara('附：异常研判与侦查建议（本软件自定口径）', { bold: true }));
    blocks.push(cellPara('命中均为待核线索，不构成认定。异常规则阈值为本软件自定口径，可在“异常规则阈值”中调整。', {}));
    var hitRules = anom.rules.filter(function (r) { return r.hits.length; });
    if (hitRules.length) {
      var rows = [['规则', '命中数', '明细']];
      hitRules.forEach(function (r) {
        rows.push([r.id + ' ' + r.name, String(r.hits.length), r.hits.map(function (x) { return x.label; }).slice(0, 3).join('；') + (r.hits.length > 3 ? '……' : '')]);
      });
      blocks.push(tableBlock([2200, 1000, 5112], ['规则', '命中数', '明细'], rows));
    } else {
      blocks.push(cellPara('本次分析无规则命中。', {}));
    }
    if (rf.loops.length) {
      blocks.push(cellPara('回流闭环 ' + rf.loops.length + ' 个：最高 ' + rf.loops[0].score + ' 分（' + rf.loops[0].level + '），起点“' + rf.loops[0].startCp + '”，' + rf.loops[0].segments + ' 段。', {}));
    }
    if (adv.length) {
      blocks.push(cellPara('侦查建议：', { bold: true }));
      adv.forEach(function (a, i) { blocks.push(cellPara(String(i + 1) + '、' + a.text, {})); });
    }
  }


  /* ---------- 质检门控（R78 ⑦） ----------
   * 5 项检查：QC1 总额勾稽（来源金额和 = 交易金额和）、QC2 笔数勾稽
   * （来源笔数 = 交易笔数）、QC3 金额/方向完整、QC4 日期完整、
   * QC5 溯源完整（R78 导入的交易须有文件+行号）。旧数据缺少来源
   * 金额/文件哈希时对应项记“跳过（旧数据未记录）”，不判失败。
   * passed = 无失败项。未通过时报告只能出“草稿”版。 */
  function runQualityCheck(rec) {
    rec = normRec(rec) || normRec({ id: 'tmp' });
    var checks = [];
    var txns = rec.txns || [];
    var newSources = (rec.sources || []).filter(function (s) { return s.fileHash; });
    var hasNewSources = newSources.length > 0;
    var newSrcIds = {};
    newSources.forEach(function (s) { newSrcIds[s.id] = true; });
    /* 勾稽只在 R78 导入子集内做：旧数据没有来源金额/文件哈希，混
     * 在一起比会误判；旧记录只看 QC3/QC4。 */
    var sumInC = 0, sumOutC = 0, newCount = 0;
    txns.forEach(function (t) {
      if (!newSrcIds[t.source]) return;
      newCount++;
      var cents = Math.round(t.amount * 100);
      if (t.dir === 'in') sumInC += cents; else sumOutC += cents;
    });
    var srcInC = 0, srcOutC = 0, srcCount = 0;
    newSources.forEach(function (s) {
      srcCount += s.count || 0;
      srcInC += s.inAmtC || 0; srcOutC += s.outAmtC || 0;
    });
    if (!hasNewSources) {
      checks.push({ id: 'QC1', name: '总额勾稽', status: 'skip', detail: '无 R78 导入记录（旧数据未记录来源金额），跳过' });
      checks.push({ id: 'QC2', name: '笔数勾稽', status: 'skip', detail: '无 R78 导入记录（旧数据未记录来源笔数），跳过' });
    } else {
      var amtOk = (srcInC === sumInC && srcOutC === sumOutC);
      checks.push({
        id: 'QC1', name: '总额勾稽', status: amtOk ? 'pass' : 'fail',
        detail: amtOk ? ('来源流入 ' + moneyStr(srcInC / 100) + ' = 交易流入 ' + moneyStr(sumInC / 100) +
          '；来源流出 ' + moneyStr(srcOutC / 100) + ' = 交易流出 ' + moneyStr(sumOutC / 100))
          : ('来源流入 ' + moneyStr(srcInC / 100) + ' ≠ 交易流入 ' + moneyStr(sumInC / 100) +
            '；来源流出 ' + moneyStr(srcOutC / 100) + ' ≠ 交易流出 ' + moneyStr(sumOutC / 100))
      });
      var cntOk = srcCount === newCount;
      checks.push({
        id: 'QC2', name: '笔数勾稽', status: cntOk ? 'pass' : 'fail',
        detail: cntOk ? ('来源笔数 ' + srcCount + ' = 交易笔数 ' + newCount)
          : ('来源笔数 ' + srcCount + ' ≠ 交易笔数 ' + newCount + '（可能有手动删除或旧数据）')
      });
    }
    var badAmt = 0;
    txns.forEach(function (t) { if (!(t.amount > 0) || (t.dir !== 'in' && t.dir !== 'out')) badAmt++; });
    checks.push({
      id: 'QC3', name: '金额/方向完整', status: badAmt === 0 ? 'pass' : 'fail',
      detail: badAmt === 0 ? ('共 ' + txns.length + ' 笔，金额与方向均完整') : (badAmt + ' 笔金额或方向缺失')
    });
    var noDate = 0;
    txns.forEach(function (t) { if (!t.date) noDate++; });
    checks.push({
      id: 'QC4', name: '日期完整', status: noDate === 0 ? 'pass' : 'fail',
      detail: noDate === 0 ? ('共 ' + txns.length + ' 笔，日期均完整') : (noDate + ' 笔缺失日期，无法排入时间线')
    });
    if (!hasNewSources) {
      checks.push({ id: 'QC5', name: '溯源完整', status: 'skip', detail: '无 R78 导入记录（旧数据未记录来源文件与行号），跳过' });
    } else {
      var noTrace = 0;
      txns.forEach(function (t) {
        var isNew = false;
        for (var i = 0; i < newSources.length; i++) if (newSources[i].id === t.source) { isNew = true; break; }
        if (isNew && (!t.fileName || !t.fileLine)) noTrace++;
      });
      checks.push({
        id: 'QC5', name: '溯源完整', status: noTrace === 0 ? 'pass' : 'fail',
        detail: noTrace === 0 ? 'R78 导入的交易均可溯源到来源文件与行号'
          : (noTrace + ' 笔 R78 导入交易缺少来源文件或行号')
      });
    }
    var failed = checks.filter(function (c) { return c.status === 'fail'; });
    return {
      passed: failed.length === 0, failedCount: failed.length,
      checkedAt: new Date().toISOString(), checks: checks,
      summary: failed.length === 0 ? '质检通过，可出正式报告'
        : ('质检未通过（' + failed.length + ' 项），不能出报告')
    };
  }

  /* ---------- 流向图（SVG：中心账户，左绿流入，右红流出；R63 原样） ---------- */
  function buildFlowSvg(rec, st) {
    var TOPN = 6;
    var ins = [], outs = [];
    st.counterparties.forEach(function (c) {
      if (c.inAmt > 0) ins.push(c);
      if (c.outAmt > 0) outs.push(c);
    });
    ins.sort(function (a, b) { return b.inAmt - a.inAmt; });
    outs.sort(function (a, b) { return b.outAmt - a.outAmt; });
    ins = ins.slice(0, TOPN);
    outs = outs.slice(0, TOPN);
    var n = Math.max(ins.length, outs.length, 1);
    var H = Math.max(300, 40 + n * 56 + 20);
    var W = 960, cx0 = 405, cx1 = 555, cy = H / 2;
    var maxIn = ins.length ? ins[0].inAmt : 1;
    var maxOut = outs.length ? outs[0].outAmt : 1;
    function shortName(s) {
      s = String(s || '');
      return s.length > 8 ? s.slice(0, 8) + '…' : s;
    }
    var h = '<svg class="bzl-zj-flow" viewBox="0 0 ' + W + ' ' + H + '" role="img" aria-label="资金流向图">';
    function node(x, y, w, name, amt, cls) {
      return '<g class="bzl-zj-node ' + cls + '">' +
        '<rect x="' + x + '" y="' + y + '" width="' + w + '" height="44" rx="7"></rect>' +
        '<text x="' + (x + w / 2) + '" y="' + (y + 18) + '" text-anchor="middle">' + escHtml(shortName(name)) + '</text>' +
        '<text x="' + (x + w / 2) + '" y="' + (y + 36) + '" text-anchor="middle" class="bzl-zj-node-amt">' + escHtml(moneyStr(amt)) + '</text>' +
        '</g>';
    }
    ins.forEach(function (c, i) {
      var y = 20 + i * 56;
      var w = 2 + 7 * Math.sqrt(c.inAmt / maxIn);
      h += '<path class="bzl-zj-edge in" d="M170,' + (y + 22) + ' C290,' + (y + 22) + ' 285,' + cy + ' ' + cx0 + ',' + cy + '" stroke-width="' + w.toFixed(1) + '"></path>';
      h += node(20, y, 150, c.name, c.inAmt, 'in');
    });
    outs.forEach(function (c, i) {
      var y = 20 + i * 56;
      var w = 2 + 7 * Math.sqrt(c.outAmt / maxOut);
      h += '<path class="bzl-zj-edge out" d="M' + cx1 + ',' + cy + ' C675,' + cy + ' 670,' + (y + 22) + ' 790,' + (y + 22) + '" stroke-width="' + w.toFixed(1) + '"></path>';
      h += node(790, y, 150, c.name, c.outAmt, 'out');
    });
    h += '<g class="bzl-zj-node center"><rect x="' + cx0 + '" y="' + (cy - 32) + '" width="150" height="64" rx="9"></rect>' +
      '<text x="480" y="' + (cy - 8) + '" text-anchor="middle">' + escHtml(shortName(rec.caseName || '本案账户')) + '</text>' +
      '<text x="480" y="' + (cy + 14) + '" text-anchor="middle" class="bzl-zj-node-amt">净额 ' + escHtml(moneyStr(st.net)) + '</text>' +
      '</g>';
    h += '</svg>';
    if (!ins.length && !outs.length)
      h += '<div class="bzl-zj-empty">还没有交易数据。点上方“导入账单”，导入微信 / 支付宝 / 银行账单后，这里会显示资金流向图。</div>';
    return h;
  }

  /* ---------- Word / PDF / Excel 导出 ---------- */
  function cellPara(text, opts) {
    opts = opts || {};
    return {
      type: 'p', size: opts.size || 12, font: 'SimSun',
      line: opts.line || 300, lineRule: 'auto',
      align: opts.align || 'center', bold: !!opts.bold,
      runs: [{ text: String(text == null ? '' : text) }]
    };
  }
  function tableBlock(cols, headers, rows) {
    var out = [];
    var headCells = headers.map(function (hh) {
      return { span: 1, blocks: [cellPara(hh, { bold: true })] };
    });
    out.push({ height: 600, hRule: 'atLeast', header: true, cells: headCells });
    rows.forEach(function (vals) {
      var cells = vals.map(function (v, ci) {
        return { span: 1, blocks: [cellPara(v, { align: ci === 0 ? 'left' : 'center' })] };
      });
      out.push({ height: 800, hRule: 'atLeast', cells: cells });
    });
    return { type: 'table', cols: cols.slice(), borders: { sz: 6 }, ind: 0, rows: out };
  }
  function heading(text) {
    return {
      type: 'p', size: 14, font: 'SimSun', line: 360, lineRule: 'auto',
      align: 'left', runs: [{ text: text }]
    };
  }
  function periodLabel(rec) {
    if (rec.analysisStart || rec.analysisEnd)
      return '分析时段：' + (rec.analysisStart ? fmtDate(rec.analysisStart) : '开始') +
        ' 至 ' + (rec.analysisEnd ? fmtDate(rec.analysisEnd) : '至今');
    return '分析时段：全部';
  }
  function qcStatusLabel(s) { return s === 'pass' ? '通过' : (s === 'fail' ? '未通过' : '跳过'); }
  /* 案件整体报告（R78 ⑦）：R63 的四节扩展为八节，增加 TOP 排行、
   * 关系图节点表、导入报告摘要、质检表；质检未通过时标题与正文
   * 标注“草稿·未通过质检”，仅供内部核对。 */
  function assetSummaryRows(rec) {
    var byKind = {};
    (rec.assets || []).forEach(function (a) {
      var k = a.kind || 'unknown';
      if (!byKind[k]) byKind[k] = { kind: k, count: 0, total: 0 };
      byKind[k].count++;
      byKind[k].total += a.amount || 0;
    });
    return Object.keys(byKind).sort().map(function (k) {
      return { kind: byKind[k].kind, count: byKind[k].count, total: Math.round(byKind[k].total * 100) / 100 };
    });
  }
  function buildWordModel(rec, qc) {
    rec = normRec(rec) || normRec({ id: 'tmp' });
    if (!qc || !Array.isArray(qc.checks)) qc = runQualityCheck(rec);
    var st = analyze(rec);
    var tops = topRankings(rec, { topN: 10 });
    var rel = buildRelationGraph(rec, { topN: 20 });
    var title = '资金分析报告' + (qc.passed ? '' : '（草稿·未通过质检）');
    var blocks = [];
    blocks.push({
      type: 'p', align: 'center', size: 20, bold: true, font: 'SimHei',
      line: 360, lineRule: 'auto', runs: [{ text: title }]
    });
    var info = [];
    if (rec.caseName) info.push('案件名称：' + rec.caseName);
    if (rec.name) info.push('分析名称：' + rec.name); /* R89-ZJ-WORD-INFO */
    info.push('账单来源：' + sourceKindLabels(rec) || '未导入'); /* R93 AU-L3：按 kind 去重 */
    info.push('大额阈值：单笔 ≥ ' + moneyStr(rec.threshold) + ' 元');
    info.push(periodLabel(rec));
    blocks.push({
      type: 'p', size: 14, font: 'SimSun', line: 360, lineRule: 'auto',
      align: 'left', runs: [{ text: info.join('　') }]
    });
    if (!qc.passed)
      blocks.push(cellPara('本报告未通过质检（' + qc.failedCount + ' 项），仅出草稿版供内部核对，不得作为正式结论。质检表见第八节。', { size: 12, align: 'left' }));
    blocks.push(heading('一、汇总'));
    blocks.push(tableBlock([4156, 4156], ['项目', '数值'], [
      ['总流入', moneyStr(st.totalIn) + ' 元（' + st.inCount + ' 笔）'],
      ['总流出', moneyStr(st.totalOut) + ' 元（' + st.outCount + ' 笔）'],
      ['净额', moneyStr(st.net) + ' 元'],
      ['交易笔数', String(st.count) + ' 笔'],
      ['大额交易', st.bigCount + ' 笔，共 ' + moneyStr(st.bigTotal) + ' 元']
    ]));
    blocks.push(heading('二、对手方（按净额绝对值排序，前 30 名）'));
    var cpRows = st.counterparties.slice(0, 30).map(function (c) {
      return [c.name, moneyStr(c.inAmt) + '（' + c.inCount + ' 笔）', moneyStr(c.outAmt) + '（' + c.outCount + ' 笔）', moneyStr(c.net)];
    });
    if (!cpRows.length) cpRows = [['（无）', '', '', '']];
    blocks.push(tableBlock([2600, 1904, 1904, 1904], ['对手方', '收入', '支出', '净额'], cpRows));
    blocks.push(heading('三、TOP 排行（前 10 名）'));
    var topInRows = tops.byIn.map(function (c, i) {
      return [String(i + 1), c.name, moneyStr(c.inAmt) + '（' + c.inCount + ' 笔）', (c.inShare * 100).toFixed(1) + '%'];
    });
    if (!topInRows.length) topInRows = [['（无）', '', '', '']];
    blocks.push(cellPara('进账金额前 10 名', { size: 12, align: 'left', bold: true }));
    blocks.push(tableBlock([1200, 2800, 2600, 1712], ['排名', '对手方', '进账金额', '占比'], topInRows));
    var topOutRows = tops.byOut.map(function (c, i) {
      return [String(i + 1), c.name, moneyStr(c.outAmt) + '（' + c.outCount + ' 笔）', (c.outShare * 100).toFixed(1) + '%'];
    });
    if (!topOutRows.length) topOutRows = [['（无）', '', '', '']];
    blocks.push(cellPara('出账金额前 10 名', { size: 12, align: 'left', bold: true }));
    blocks.push(tableBlock([1200, 2800, 2600, 1712], ['排名', '对手方', '出账金额', '占比'], topOutRows));
    blocks.push(heading('四、资金关系图节点（按净额绝对值排序，前 20 个）'));
    var relRows = rel.nodes.slice(0, 20).map(function (n) {
      return [n.name, moneyStr(n.inAmt) + '（' + n.inCount + ' 笔）', moneyStr(n.outAmt) + '（' + n.outCount + ' 笔）', moneyStr(n.net), String(n.count)];
    });
    if (!relRows.length) relRows = [['（无）', '', '', '', '']];
    blocks.push(tableBlock([2400, 1900, 1900, 1500, 612], ['对手方', '流入', '流出', '净额', '笔数'], relRows));
    blocks.push(cellPara('注：关系图以本案账户为中心，节点为对手方；完整图形见软件内“资金关系图”。', { size: 12, align: 'left' }));
    blocks.push(heading('五、大额交易（单笔 ≥ ' + moneyStr(rec.threshold) + ' 元）'));
    var bigRows = st.bigTxns.slice(0, 100).map(function (t) {
      var tr = traceTxn(rec, t);
      return [t.date || '（无日期）', t.counterparty || '（未注明）', t.dir === 'in' ? '收入' : '支出', moneyStr(t.amount), t.note || '', (tr.fileName || '') + (tr.fileLine ? ' 第 ' + tr.fileLine + ' 行' : '')];
    });
    if (!bigRows.length) bigRows = [['（无）', '', '', '', '', '']];
    blocks.push(tableBlock([1300, 1900, 900, 1500, 1400, 1312], ['日期', '交易对方', '收支', '金额（元）', '备注', '来源'], bigRows));
    if (st.bigTxns.length > 100)
      blocks.push(cellPara('注：大额交易共 ' + st.bigTxns.length + ' 笔，本表仅列出前 100 笔。', { size: 12, align: 'left' }));
    blocks.push(heading('六、交易明细（按时间倒序，前 200 笔）'));
    var sorted = (rec.txns || []).slice().sort(function (a, b) {
      if (a.date !== b.date) return String(b.date) < String(a.date) ? -1 : 1;
      return b.amount - a.amount;
    });
    var detRows = sorted.slice(0, 200).map(function (t) {
      var tr = traceTxn(rec, t);
      return [t.date || '（无日期）', t.counterparty || '（未注明）', t.dir === 'in' ? '收入' : '支出', moneyStr(t.amount), t.note || '', (tr.fileName || '') + (tr.fileLine ? ' 第 ' + tr.fileLine + ' 行' : '')];
    });
    if (!detRows.length) detRows = [['（无）', '', '', '', '', '']];
    blocks.push(tableBlock([1300, 1900, 900, 1500, 1400, 1312], ['日期', '交易对方', '收支', '金额（元）', '备注', '来源'], detRows));
    if (sorted.length > 200)
      blocks.push(cellPara('注：交易明细共 ' + sorted.length + ' 笔，本表仅列出前 200 笔；完整明细请在软件内查看。', { size: 12, align: 'left' }));
    blocks.push(heading('七、导入报告摘要'));
    var lastRep = (rec.importReports || [])[0];
    if (!lastRep) {
      blocks.push(cellPara('本分析暂无 R78 批量导入记录（为旧版导入或尚未导入）。', { size: 12, align: 'left' }));
    } else {
      blocks.push(cellPara('最近一批导入：' + lastRep.startedAt.slice(0, 19).replace('T', ' ') + '，耗时 ' + (lastRep.durationMs / 1000).toFixed(1) + ' 秒；文件 ' + lastRep.totals.files + ' 个，解析 ' + lastRep.totals.parsed + ' 笔，新增 ' + lastRep.totals.added + ' 笔，重复 ' + lastRep.totals.dup + ' 笔，跳过 ' + lastRep.totals.skipped + ' 笔，错误 ' + lastRep.totals.errors + ' 条' + skippedFilesSuffix(lastRep.totals) + '。', { size: 12, align: 'left' }));
      var repRows = lastRep.files.map(function (f) {
        return [f.name, String(f.parsed), String(f.added), String(f.dup), String(f.skipped), (f.errors || []).join('；') || '—'];
      });
      if (!repRows.length) repRows = [['（无）', '', '', '', '', '']];
      blocks.push(tableBlock([2600, 1000, 1000, 1000, 1000, 1712], ['文件', '解析', '新增', '重复', '跳过', '错误'], repRows));
    }
    blocks.push(heading('八、质检表'));
    var qcRows = (qc.checks || []).map(function (c) {
      return [c.id, c.name, qcStatusLabel(c.status), c.detail];
    });
    blocks.push(tableBlock([1000, 1800, 1200, 4312], ['编号', '检查项', '结果', '说明'], qcRows));
    blocks.push(cellPara((qc.summary || '') + '。', { size: 12, align: 'left' }));
    appendWordAnomalyAppendix(blocks, rec); /* R89-ZJ-WORD-APP */
    blocks.push(heading('九、线索清单'));
    var _clueRows = (rec.clues || []).map(function (c) {
      return [((c.sources || [c.source]).join('、')), c.counterparty || '—', CLUE_STATUS_LABEL[c.status] || c.status, String(c.count), moneyStr(c.totalAmt), (c.note || '').slice(0, 40)];
    });
    if (!_clueRows.length) _clueRows = [['（无）', '', '', '', '', '']];
    blocks.push(tableBlock([1500, 1700, 900, 700, 1400, 2112], ['来源', '对手方', '状态', '笔数', '合计（元）', '备注'], _clueRows.slice(0, 100)));
    if ((rec.clues || []).length > 100) blocks.push(cellPara('注：线索清单共 ' + rec.clues.length + ' 条，本表仅列出前 100 条。', { size: 12, align: 'left' }));
    blocks.push(heading('十、财产汇总（按文书所载金额汇总）'));
    var _assetSumRows = assetSummaryRows(rec).map(function (b) { return [kindLabelOf(b.kind), String(b.count), moneyStr(b.total)]; });
    if (!_assetSumRows.length) _assetSumRows = [['（无）', '', '']];
    blocks.push(tableBlock([3000, 2000, 3312], ['类别', '件数', '合计金额（元）'], _assetSumRows));
    var _assetRows = (rec.assets || []).slice(0, 100).map(function (a) {
      return [kindLabelOf(a.kind), a.holder || '—', a.itemName || '—', a.identifier || '—', moneyStr(a.amount), a.acquiredDate || '—', (a.fileName || '') + (a.fileLine ? ' 第 ' + a.fileLine + ' 行' : '')];
    });
    if (!_assetRows.length) _assetRows = [['（无）', '', '', '', '', '', '']];
    blocks.push(tableBlock([1200, 1200, 1800, 1500, 1200, 1000, 412], ['类别', '持有人', '名称', '标识', '金额（元）', '日期', '来源'], _assetRows));
    blocks.push(cellPara('本报告结论均为待核线索，不构成认定。数据来源于导入的账单文件' + (hasClueSource(rec) ? '及笔录线索（笔录线索经人工逐条确认后记入）' : '') + '，未上传；报告措辞中的“宜”为建议性表述。', { size: 12, align: 'left' }));
    blocks.push(cellPara('本报告由“不做笔录”资金分析生成。', { size: 12, align: 'left' }));
    return {
      title: title, font: 'SimSun', size: 14,
      page: { w: 11906, h: 16838 },
      margins: { top: 1440, right: 1797, bottom: 1440, left: 1797, header: 720, footer: 720 },
      images: [], footerBlocks: [/* D84：资金分析报告 Word 加页脚（与 D70 文书模板同款：第__页 共__页，数字 Times New Roman 带下划线）。原 footerBlocks:[] 致 docx.js 不出 footer*.xml，解包 NO_FOOTER。 */ {type: 'p', align: 'right', size: 12, font: 'SimSun', line: 360, lineRule: 'auto', runs: [{text: '第 '}, {field: 'PAGE', font: 'Times New Roman', underline: true}, {text: ' 页 共 '}, {field: 'NUMPAGES', font: 'Times New Roman', underline: true}, {text: ' 页'}]}], footerFirstBlocks: null, rules: null,
      headerFrames: null, sections: null, blocks: blocks
    };
  }
  function pdfTableHtml(cols, headers, rows) {
    var h = '<table><thead><tr>' + headers.map(function (x) { return '<th>' + escHtml(x) + '</th>'; }).join('') + '</tr></thead><tbody>';
    rows.forEach(function (vals) {
      h += '<tr>' + vals.map(function (v, ci) {
        return '<td class="' + (ci === 0 ? 'l' : 'c') + '">' + escHtml(v) + '</td>';
      }).join('') + '</tr>';
    });
    return h + '</tbody></table>';
  }
  function buildPdfHtml(rec, qc) {
    rec = normRec(rec) || normRec({ id: 'tmp' });
    if (!qc || !Array.isArray(qc.checks)) qc = runQualityCheck(rec);
    var st = analyze(rec);
    var tops = topRankings(rec, { topN: 10 });
    var rel = buildRelationGraph(rec, { topN: 20 });
    var title = '资金分析报告' + (qc.passed ? '' : '（草稿·未通过质检）');
    var info = [];
    if (rec.caseName) info.push('案件名称：' + escHtml(rec.caseName));
    if (rec.name) info.push('分析名称：' + escHtml(rec.name)); /* R89-ZJ-PDF-INFO */
    info.push('账单来源：' + escHtml(sourceKindLabels(rec) || '未导入')); /* R93 AU-L3：按 kind 去重 */
    info.push('大额阈值：单笔 ≥ ' + escHtml(moneyStr(rec.threshold)) + ' 元');
    info.push(escHtml(periodLabel(rec)));
    var h = '<h1>' + escHtml(title) + '</h1>';
    h += '<p class="info">' + info.join('　') + '</p>';
    if (!qc.passed)
      h += '<p class="note"><b>本报告未通过质检（' + (qc.failedCount || 0) + ' 项），仅出草稿版供内部核对，不得作为正式结论。质检表见第八节。</b></p>';
    h += '<h2>一、汇总</h2>';
    h += pdfTableHtml(null, ['项目', '数值'], [
      ['总流入', moneyStr(st.totalIn) + ' 元（' + st.inCount + ' 笔）'],
      ['总流出', moneyStr(st.totalOut) + ' 元（' + st.outCount + ' 笔）'],
      ['净额', moneyStr(st.net) + ' 元'],
      ['交易笔数', String(st.count) + ' 笔'],
      ['大额交易', st.bigCount + ' 笔，共 ' + moneyStr(st.bigTotal) + ' 元']
    ]);
    h += '<h2>二、对手方（按净额绝对值排序，前 30 名）</h2>';
    var cpRows = st.counterparties.slice(0, 30).map(function (c) {
      return [c.name, moneyStr(c.inAmt) + '（' + c.inCount + ' 笔）', moneyStr(c.outAmt) + '（' + c.outCount + ' 笔）', moneyStr(c.net)];
    });
    if (!cpRows.length) cpRows = [['（无）', '', '', '']];
    h += pdfTableHtml(null, ['对手方', '收入', '支出', '净额'], cpRows);
    h += '<h2>三、TOP 排行（前 10 名）</h2>';
    var topInRows = tops.byIn.map(function (c, i) {
      return [String(i + 1), c.name, moneyStr(c.inAmt) + '（' + c.inCount + ' 笔）', (c.inShare * 100).toFixed(1) + '%'];
    });
    if (!topInRows.length) topInRows = [['（无）', '', '', '']];
    h += '<p class="note"><b>进账金额前 10 名</b></p>';
    h += pdfTableHtml(null, ['排名', '对手方', '进账金额', '占比'], topInRows);
    var topOutRows = tops.byOut.map(function (c, i) {
      return [String(i + 1), c.name, moneyStr(c.outAmt) + '（' + c.outCount + ' 笔）', (c.outShare * 100).toFixed(1) + '%'];
    });
    if (!topOutRows.length) topOutRows = [['（无）', '', '', '']];
    h += '<p class="note"><b>出账金额前 10 名</b></p>';
    h += pdfTableHtml(null, ['排名', '对手方', '出账金额', '占比'], topOutRows);
    h += '<h2>四、资金关系图节点（按净额绝对值排序，前 20 个）</h2>';
    var relRows = rel.nodes.slice(0, 20).map(function (n) {
      return [n.name, moneyStr(n.inAmt) + '（' + n.inCount + ' 笔）', moneyStr(n.outAmt) + '（' + n.outCount + ' 笔）', moneyStr(n.net), String(n.count)];
    });
    if (!relRows.length) relRows = [['（无）', '', '', '', '']];
    h += pdfTableHtml(null, ['对手方', '流入', '流出', '净额', '笔数'], relRows);
    h += '<p class="note">注：关系图以本案账户为中心，节点为对手方；完整图形见软件内“资金关系图”。</p>';
    h += '<h2>五、大额交易（单笔 ≥ ' + escHtml(moneyStr(rec.threshold)) + ' 元）</h2>';
    var bigRows = st.bigTxns.slice(0, 100).map(function (t) {
      var tr = traceTxn(rec, t);
      return [t.date || '（无日期）', t.counterparty || '（未注明）', t.dir === 'in' ? '收入' : '支出', moneyStr(t.amount), t.note || '', (tr.fileName || '') + (tr.fileLine ? ' 第 ' + tr.fileLine + ' 行' : '')];
    });
    if (!bigRows.length) bigRows = [['（无）', '', '', '', '', '']];
    h += pdfTableHtml(null, ['日期', '交易对方', '收支', '金额（元）', '备注', '来源'], bigRows);
    if (st.bigTxns.length > 100) h += '<p class="note">注：大额交易共 ' + st.bigTxns.length + ' 笔，本表仅列出前 100 笔。</p>';
    h += '<h2>六、交易明细（按时间倒序，前 200 笔）</h2>';
    var sorted = (rec.txns || []).slice().sort(function (a, b) {
      if (a.date !== b.date) return String(b.date) < String(a.date) ? -1 : 1;
      return b.amount - a.amount;
    });
    var detRows = sorted.slice(0, 200).map(function (t) {
      var tr = traceTxn(rec, t);
      return [t.date || '（无日期）', t.counterparty || '（未注明）', t.dir === 'in' ? '收入' : '支出', moneyStr(t.amount), t.note || '', (tr.fileName || '') + (tr.fileLine ? ' 第 ' + tr.fileLine + ' 行' : '')];
    });
    if (!detRows.length) detRows = [['（无）', '', '', '', '', '']];
    h += pdfTableHtml(null, ['日期', '交易对方', '收支', '金额（元）', '备注', '来源'], detRows);
    if (sorted.length > 200) h += '<p class="note">注：交易明细共 ' + sorted.length + ' 笔，本表仅列出前 200 笔；完整明细请在软件内查看。</p>';
    h += '<h2>七、导入报告摘要</h2>';
    var lastRep = (rec.importReports || [])[0];
    if (!lastRep) {
      h += '<p class="note">本分析暂无 R78 批量导入记录（为旧版导入或尚未导入）。</p>';
    } else {
      h += '<p class="note">最近一批导入：' + escHtml(lastRep.startedAt.slice(0, 19).replace('T', ' ')) + '，耗时 ' + (lastRep.durationMs / 1000).toFixed(1) + ' 秒；文件 ' + lastRep.totals.files + ' 个，解析 ' + lastRep.totals.parsed + ' 笔，新增 ' + lastRep.totals.added + ' 笔，重复 ' + lastRep.totals.dup + ' 笔，跳过 ' + lastRep.totals.skipped + ' 笔，错误 ' + lastRep.totals.errors + ' 条' + skippedFilesSuffix(lastRep.totals) + '。</p>';
      var repRows = lastRep.files.map(function (f) {
        return [f.name, String(f.parsed), String(f.added), String(f.dup), String(f.skipped), (f.errors || []).join('；') || '—'];
      });
      if (!repRows.length) repRows = [['（无）', '', '', '', '', '']];
      h += pdfTableHtml(null, ['文件', '解析', '新增', '重复', '跳过', '错误'], repRows);
    }
    h += '<h2>八、质检表</h2>';
    var qcRows = (qc.checks || []).map(function (c) {
      return [c.id, c.name, qcStatusLabel(c.status), c.detail];
    });
    h += pdfTableHtml(null, ['编号', '检查项', '结果', '说明'], qcRows);
    h += '<p class="note">' + escHtml(qc.summary || '') + '。</p>';
    h += buildPdfAnomalyAppendix(rec); /* R89-ZJ-PDF-APP */
    h += '<h2>九、线索清单</h2>';
    var _clueRows = (rec.clues || []).map(function (c) {
      return [((c.sources || [c.source]).join('、')), c.counterparty || '—', CLUE_STATUS_LABEL[c.status] || c.status, String(c.count), moneyStr(c.totalAmt), (c.note || '').slice(0, 40)];
    });
    if (!_clueRows.length) _clueRows = [['（无）', '', '', '', '', '']];
    h += pdfTableHtml(null, ['来源', '对手方', '状态', '笔数', '合计（元）', '备注'], _clueRows.slice(0, 100));
    h += '<h2>十、财产汇总（按文书所载金额汇总）</h2>';
    var _assetSumRows = assetSummaryRows(rec).map(function (b) { return [kindLabelOf(b.kind), String(b.count), moneyStr(b.total)]; });
    if (!_assetSumRows.length) _assetSumRows = [['（无）', '', '', '', '', '']];
    h += pdfTableHtml(null, ['类别', '件数', '合计金额（元）'], _assetSumRows);
    var _assetRows = (rec.assets || []).slice(0, 100).map(function (a) {
      return [kindLabelOf(a.kind), a.holder || '—', a.itemName || '—', a.identifier || '—', moneyStr(a.amount), a.acquiredDate || '—', (a.fileName || '') + (a.fileLine ? ' 第 ' + a.fileLine + ' 行' : '')];
    });
    if (!_assetRows.length) _assetRows = [['（无）', '', '', '', '', '', '']];
    h += pdfTableHtml(null, ['类别', '持有人', '名称', '标识', '金额（元）', '日期', '来源'], _assetRows);
    h += '<p class="note">本报告结论均为待核线索，不构成认定。数据来源于导入的账单文件' + (hasClueSource(rec) ? '及笔录线索（笔录线索经人工逐条确认后记入）' : '') + '，未上传；报告措辞中的“宜”为建议性表述。</p>';
    h += '<p class="note">本报告由“不做笔录”资金分析生成。</p>';
    return '<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8"><title>' + escHtml(title) + '</title><style>' +
      '@page{size:A4;margin:25.4mm 31.7mm}' +
      'body{font-family:SimSun,serif;font-size:14pt;line-height:1.6;color:#000;margin:0}' +
      'h1{font-family:SimHei,sans-serif;font-size:20pt;text-align:center;margin:0 0 12pt}' +
      'h2{font-size:14pt;margin:16pt 0 8pt}' +
      '.info{font-size:14pt;margin:0 0 10pt;text-align:left}' +
      '.note{font-size:12pt;margin:8pt 0 0}' +
      'table{width:100%;border-collapse:collapse;table-layout:fixed;margin-bottom:6pt}' +
      'th,td{border:1px solid #000;font-size:12pt;line-height:1.5;padding:4pt 3pt;vertical-align:middle;word-break:break-all}' +
      'th{text-align:center}td.c{text-align:center}td.l{text-align:left}' +
      '</style></head><body>' + h + '</body></html>';
  }
  /* 关系图导出 PDF：把当前 SVG 嵌进报告页。 */
  function buildGraphPdfHtml(rec, graph) {
    rec = normRec(rec) || normRec({ id: 'tmp' });
    graph = graph || buildRelationGraph(rec, {});
    var title = '资金关系图' + (rec.caseName ? '—' + rec.caseName : '');
    var info = [];
    if (rec.caseName) info.push('案件名称：' + escHtml(rec.caseName));
    info.push('节点 ' + graph.totalNodes + ' 个（显示前 ' + graph.nodes.length + ' 个）');
    info.push(escHtml(periodLabel(rec)));
    var h = '<h1>' + escHtml(title) + '</h1>';
    h += '<p class="info">' + info.join('　') + '</p>';
    h += '<div class="graph">' + graph.svg + '</div>';
    h += '<h2>节点表</h2>';
    var rows = graph.nodes.map(function (n) {
      return [n.name, moneyStr(n.inAmt) + '（' + n.inCount + ' 笔）', moneyStr(n.outAmt) + '（' + n.outCount + ' 笔）', moneyStr(n.net), String(n.count)];
    });
    if (!rows.length) rows = [['（无）', '', '', '', '']];
    h += pdfTableHtml(null, ['对手方', '流入', '流出', '净额', '笔数'], rows);
    h += '<p class="note">本图结论均为待核线索，不构成认定。数据来源于导入的账单文件，未上传。</p>';
    return '<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8"><title>' + escHtml(title) + '</title><style>' +
      '@page{size:A4 landscape;margin:15mm}' +
      'body{font-family:SimSun,serif;font-size:12pt;line-height:1.6;color:#000;margin:0}' +
      'h1{font-family:SimHei,sans-serif;font-size:18pt;text-align:center;margin:0 0 10pt}' +
      'h2{font-size:13pt;margin:14pt 0 6pt}' +
      '.info{font-size:12pt;margin:0 0 8pt}' +
      '.note{font-size:11pt;margin:8pt 0 0}' +
      '.graph svg{display:block;width:100%;height:auto;max-height:90mm}' + /* BugFix D49：R93 AU-L1 的 150mm 按“可用高 267mm”算错了——A4 横向高 210mm，减上下边距 30mm 可用高只有 180mm；150mm 的图 + 标题/节点表/声明必超一页，声明单独落到第 2 页。图限高 90mm（标题+信息+图+节点表+声明约 160mm 内），节点多时表随流到第 2 页、声明跟表走，不再单独成页 */
      'table{width:100%;border-collapse:collapse;table-layout:fixed;margin-bottom:6pt}' +
      'th,td{border:1px solid #000;font-size:11pt;line-height:1.4;padding:3pt;vertical-align:middle;word-break:break-all}' +
      'th{text-align:center}td.c{text-align:center}td.l{text-align:left}' +
      '</style></head><body>' + h + '</body></html>';
  }
  /* Excel 模型：返回 {sheets:[{name, rows:[[cell...]]}]}，导出函数用
   * window.XLSX（vendor/xlsx.full.min.js 已随包加载）写文件。 */
  function buildXlsxModel(rec, qc, opts) {
    rec = normRec(rec) || normRec({ id: 'tmp' });
    qc = qc || runQualityCheck(rec);
    opts = opts || {};
    var st = analyze(rec);
    var tops = topRankings(rec, { topN: 30 });
    var sheets = [];
    sheets.push({
      name: '汇总',
      rows: [
        ['资金分析报告' + (qc.passed ? '' : '（草稿·未通过质检）')],
        ['案件名称', rec.caseName || '未关联案件'],
        ['分析名称', displayName(rec) || '—'],
        ['异常研判', anomalySummaryText(rec)], /* R89-ZJ-XLSX */
        [periodLabel(rec)],
        ['大额阈值（元）', rec.threshold],
        ['项目', '数值'],
        ['总流入（元）', st.totalIn, '（' + st.inCount + ' 笔）'],
        ['总流出（元）', st.totalOut, '（' + st.outCount + ' 笔）'],
        ['净额（元）', st.net],
        ['交易笔数', st.count],
        ['大额交易笔数', st.bigCount],
        ['大额交易金额（元）', st.bigTotal],
        ['本报告结论均为待核线索，不构成认定。']
      ]
    });
    var cpRows = [['对手方', '收入笔数', '收入金额（元）', '支出笔数', '支出金额（元）', '净额（元）']];
    st.counterparties.forEach(function (c) {
      cpRows.push([c.name, c.inCount, c.inAmt, c.outCount, c.outAmt, c.net]);
    });
    sheets.push({ name: '对手方', rows: cpRows });
    var topRows = [['排名', '对手方', '进账金额（元）', '进账笔数', '占比'], ];
    tops.byIn.forEach(function (c, i) { topRows.push([i + 1, c.name, c.inAmt, c.inCount, (c.inShare * 100).toFixed(1) + '%']); });
    sheets.push({ name: 'TOP进账', rows: topRows });
    var topOutRows = [['排名', '对手方', '出账金额（元）', '出账笔数', '占比']];
    tops.byOut.forEach(function (c, i) { topOutRows.push([i + 1, c.name, c.outAmt, c.outCount, (c.outShare * 100).toFixed(1) + '%']); });
    sheets.push({ name: 'TOP出账', rows: topOutRows });
    var bigRows = [['日期', '时间', '交易对方', '对方账号', '收支', '金额（元）', '备注', '来源文件', '来源行号']];
    st.bigTxns.forEach(function (t) {
      var tr = traceTxn(rec, t);
      bigRows.push([t.date, t.time || '', t.counterparty, t.account || '', t.dir === 'in' ? '收入' : '支出', t.amount, t.note || '', tr.fileName, tr.fileLine || '']);
    });
    sheets.push({ name: '大额交易', rows: bigRows });
    var sorted = (rec.txns || []).slice().sort(function (a, b) {
      if (a.date !== b.date) return String(b.date) < String(a.date) ? -1 : 1;
      return b.amount - a.amount;
    });
    var detRows = [['日期', '时间', '交易对方', '对方账号', '收支', '金额（元）', '备注', '来源文件', '来源行号']];
    sorted.forEach(function (t) {
      var tr = traceTxn(rec, t);
      detRows.push([t.date, t.time || '', t.counterparty, t.account || '', t.dir === 'in' ? '收入' : '支出', t.amount, t.note || '', tr.fileName, tr.fileLine || '']);
    });
    sheets.push({ name: '交易明细', rows: detRows });
    var repRows = [['文件', '类型', '总行', '解析', '新增', '重复', '跳过', '错误']];
    (rec.importReports || []).forEach(function (rep) {
      (rep.files || []).forEach(function (f) {
        repRows.push([f.name, f.kind, f.rows, f.parsed, f.added, f.dup, f.skipped, (f.errors || []).join('；')]);
      });
    });
    sheets.push({ name: '导入报告', rows: repRows });
    var qcRows = [['编号', '检查项', '结果', '说明']];
    qc.checks.forEach(function (c) { qcRows.push([c.id, c.name, qcStatusLabel(c.status), c.detail]); });
    qcRows.push(['结论', qc.summary, '', '']);
    sheets.push({ name: '质检', rows: qcRows });
    var clueSheetRows = [['来源', '对手方', '状态', '笔数', '合计（元）', '流入（元）', '流出（元）', '首次日期', '末次日期', '备注']];
    (rec.clues || []).forEach(function (c) {
      clueSheetRows.push([(c.sources || [c.source]).join('、'), c.counterparty || '', CLUE_STATUS_LABEL[c.status] || c.status, c.count, c.totalAmt, c.inAmt, c.outAmt, c.firstDate || '', c.lastDate || '', c.note || '']);
    });
    sheets.push({ name: '线索清单', rows: clueSheetRows });
    var assetSheetRows = [['财产汇总（按文书所载金额汇总）'], ['类别', '件数', '合计金额（元）']];
    assetSummaryRows(rec).forEach(function (b) { assetSheetRows.push([kindLabelOf(b.kind), b.count, b.total]); });
    assetSheetRows.push([]);
    assetSheetRows.push(['类别', '持有人', '名称', '标识', '金额（元）', '取得/登记日期', '来源文件', '来源行号']);
    (rec.assets || []).forEach(function (a) {
      assetSheetRows.push([kindLabelOf(a.kind), a.holder || '', a.itemName || '', a.identifier || '', a.amount, a.acquiredDate || '', a.fileName || '', a.fileLine || '']);
    });
    sheets.push({ name: '财产汇总', rows: assetSheetRows });
    /* DMSeek ⑤：异常命中 sheet（'/' 在 Excel 表名里非法，故名“异常命中”，不含“/初筛”）。 */
    var anomSheetRows = [['规则', '命中对象', '标签/说明', '明细笔数', '首笔日期', '首笔金额（元）', '溯源']];
    var _anom = analyzeAnomalies(rec, {});
    _anom.rules.forEach(function (r) {
      r.hits.forEach(function (hit) {
        var f = (hit.txns || [])[0];
        var tr = f ? traceTxn(rec, f) : { fileName: '', fileLine: 0 };
        anomSheetRows.push([r.id + ' ' + r.name, hit.key || '', hit.label || '', (hit.txns || []).length, f ? (f.date || '') : '', f ? f.amount : '', (tr.fileName || '') + (tr.fileLine ? ' 第 ' + tr.fileLine + ' 行' : '')]);
      });
    });
    anomSheetRows.push(['注', '命中均为待核线索，不构成认定。']);
    sheets.push({ name: '异常命中', rows: anomSheetRows });
    var lassoRows = [['日期', '时间', '交易对方', '对方账号', '收支', '金额（元）', '备注', '来源文件', '来源行号']];
    var _lassoCps = opts.lassoCps || null;
    if (_lassoCps && _lassoCps.length) {
      scopedTxns(rec, {}).filter(function (t) { return _lassoCps.indexOf(canonicalCp(t.counterparty, rec)) >= 0; }).forEach(function (t) {
        var tr = traceTxn(rec, t);
        lassoRows.push([t.date, t.time || '', t.counterparty, t.account || '', t.dir === 'in' ? '收入' : '支出', t.amount, t.note || '', tr.fileName, tr.fileLine || '']);
      });
    } else {
      lassoRows.push(['未圈选（在资金关系图上拖框圈选后导出）。']);
    }
    sheets.push({ name: '圈选明细', rows: lassoRows });
    sheets.forEach(function (sh) {
      sh.rows = (sh.rows || []).map(function (row) {
        return (row || []).map(function (cell) { return neutralizeFormulaCell(cell); });
      });
    });
    return { sheets: sheets, qc: qc };
  }

  /* ---------- 页面 ---------- */
  var _currentId = null, _built = false, _onlyBig = false, _thTimer = null, _relQueryTimer = null, _previewGen = 0;
  var _upstreamQuery = null;
  var _anomBundleCache = { key: '', anom: null, reflux: null };
  function anomCacheKey(rec) {
    if (!rec) return '';
    return String(rec.id || '') + '|' + String(rec.updatedAt || '') + '|' +
      ((rec.txns && rec.txns.length) || 0) + '|' + String(rec.analysisStart || '') + '|' +
      String(rec.analysisEnd || '') + '|' + String(rec.acctFilter || '') + '|' +
      String(rec.threshold || '') + '|' + String(rec.closeDate || '') + '|' +
      JSON.stringify(rec.settings || {}) + '|' + JSON.stringify(rec.aliases || []);
  }
  function getAnomCached(rec) {
    var k = anomCacheKey(rec);
    if (_anomBundleCache.key !== k) _anomBundleCache = { key: k, anom: null, reflux: null };
    if (!_anomBundleCache.anom) _anomBundleCache.anom = analyzeAnomalies(rec, {});
    return _anomBundleCache.anom;
  }
  function getRefluxCached(rec) {
    var k = anomCacheKey(rec);
    if (_anomBundleCache.key !== k) _anomBundleCache = { key: k, anom: null, reflux: null };
    if (!_anomBundleCache.reflux) _anomBundleCache.reflux = detectReflux(rec, {});
    return _anomBundleCache.reflux;
  }
  var _relOpts = { dirFilter: 'all', topN: 10, query: '' };
  var _relDrill = null;            /* 关系图/TOP 钻取的对手方名（null=不过滤） */
  var _lassoSet = null, _lassoStart = null, _lassoBox = null, _lassoDragged = false; /* DMSeek ⑥ 圈选 */
  var _curGraph = null;
  var _chainDir = 'fwd';
  var _chainCandidates = [];       /* 链路追踪起笔候选（大额交易） */
  var _detailRows = [];            /* 当前明细表渲染的行（追踪按钮按下标取） */
  var _topTab = 'in';
  var _viewReport = '';            /* 查看的导入报告 batchId，''=最新一批 */
  var _importBusy = false;
  function buildZijinPage() {
    if (_built) return;
    var shell = $('appShell'), col = $('appMainCol');
    if (!shell || !col) return;
    _built = true;
    var page = el('section');
    page.id = 'bzlZijin';
    page.setAttribute('aria-label', '资金分析');
    page.hidden = true;
    var wrap = el('div', 'bzl-wrap bzl-zj-wrap');
    /* 顶栏 */
    var head = el('div', 'bzl-zj-head');
    var back = mkBtn('‹ 返回资金分析', 'bzl-case-back');
    back.id = 'bzlZjBtnBack';
    back.addEventListener('click', function () {
      if (typeof window.__bzlShowZijinListPage === 'function')
        window.__bzlShowZijinListPage();
      else if (typeof window.__bzlShowCasesPage === 'function')
        window.__bzlShowCasesPage();
    });
    head.appendChild(back);
    var titleH = el('h2', 'bzl-h2', '资金分析'); /* R89-ZJ-TITLE-ID */
    titleH.id = 'bzlZjTitle';
    head.appendChild(titleH);
    var tb = el('div', 'bzl-zj-tools');
    var btnImport = mkBtn('导入账单', 'btn primary');
    btnImport.id = 'bzlZjBtnImport';
    btnImport.addEventListener('click', function () {
      var p = $('bzlZjImportPanel');
      if (p) p.hidden = !p.hidden;
    });
    var btnWord = mkBtn('导出 Word', 'btn');
    btnWord.id = 'bzlZjBtnWord';
    btnWord.addEventListener('click', function () { exportWord(); });
    var btnPdf = mkBtn('导出 PDF', 'btn');
    btnPdf.id = 'bzlZjBtnPdf';
    btnPdf.addEventListener('click', function () { exportPdf(); });
    var btnExcel = mkBtn('导出 Excel', 'btn');
    btnExcel.id = 'bzlZjBtnExcel';
    btnExcel.addEventListener('click', function () { exportExcel(); });
    var btnDel = mkBtn('删除本分析', 'btn danger');
    btnDel.id = 'bzlZjBtnDel';
    btnDel.addEventListener('click', function () {
      if (!_currentId) return;
      var delId = _currentId;
      confirmAsync('确定删除这份资金分析吗？已导入的账单与交易数据都会删除，案件本身不受影响。', { danger: true }).then(function (ok) {
        if (!ok || _currentId !== delId) return;
        removeRec(delId).then(function () {
          if (_currentId === delId) _currentId = null;
          toast('已删除资金分析');
          if (typeof window.__bzlShowZijinListPage === 'function')
            window.__bzlShowZijinListPage();
          else if (typeof window.__bzlShowCasesPage === 'function')
            window.__bzlShowCasesPage();
        });
      });
    });
    var btnRename = mkBtn('重命名', 'btn sm');
    btnRename.id = 'bzlZjBtnRename';
    btnRename.addEventListener('click', function () { startRenameCurrent(); }); /* R89-ZJ-BTN-RENAME-FN */
    tb.appendChild(btnImport); tb.appendChild(btnWord); tb.appendChild(btnPdf); tb.appendChild(btnExcel); tb.appendChild(btnDel); tb.appendChild(btnRename); /* R89-ZJ-BTN-RENAME */
    var renameBox = document.createElement('span');
    renameBox.id = 'bzlZjRenameBox';
    tb.appendChild(renameBox); /* R89-ZJ-RENAME-BOX */
    head.appendChild(tb);
    wrap.appendChild(head);
    /* 导入面板（页内展开，不是从顶栏垂下的菜单，不进拖拽区） */
    var panel = el('div', 'bzl-zj-import');
    panel.id = 'bzlZjImportPanel';
    panel.hidden = true;
    var prow = el('div', 'bzl-zj-import-row');
    var kindSel = document.createElement('select');
    kindSel.id = 'bzlZjKindSel';
    kindSel.className = 'bzl-zj-sel';
    kindSel.setAttribute('aria-label', '账单来源');
    [['auto', '自动识别来源'], ['wechat', '微信'], ['alipay', '支付宝'], ['bank', '银行']].forEach(function (kv) {
      var o = document.createElement('option');
      o.value = kv[0]; o.textContent = kv[1];
      kindSel.appendChild(o);
    });
    prow.appendChild(kindSel);
    var fileIn = document.createElement('input');
    fileIn.type = 'file';
    fileIn.id = 'bzlZjFileIn';
    fileIn.className = 'bzl-zj-file';
    fileIn.multiple = true;
    fileIn.accept = '.csv,.xlsx,.xls,.pdf,.zip,.7z,.rar';
    fileIn.setAttribute('aria-label', '选择账单文件（可多选）');
    prow.appendChild(fileIn);
    var dirIn = document.createElement('input');
    dirIn.type = 'file';
    dirIn.id = 'bzlZjDirIn';
    dirIn.className = 'bzl-zj-file';
    dirIn.setAttribute('webkitdirectory', '');
    dirIn.setAttribute('aria-label', '选择整个账单文件夹');
    prow.appendChild(dirIn);
    var impBtn = mkBtn('开始导入', 'btn primary');
    impBtn.id = 'bzlZjBtnDoImport';
    impBtn.addEventListener('click', function () { doImport(); });
    prow.appendChild(impBtn);
    var cancelImport = mkBtn('取消导入', 'btn sm');
    cancelImport.id = 'bzlZjCancelImport';
    cancelImport.hidden = true;
    prow.appendChild(cancelImport);
    var prevBtn = mkBtn('校验与预览', 'btn');
    prevBtn.id = 'bzlZjBtnPreview';
    prevBtn.addEventListener('click', function () { previewImport(); });
    prow.appendChild(prevBtn); /* R89-ZJ-PREVIEW-BTN */
    var ocrBtn = mkBtn('识别票据照片', 'btn');
    ocrBtn.id = 'bzlZjBtnOcrBill';
    ocrBtn.addEventListener('click', function () { openBillPhoto(); });
    prow.appendChild(ocrBtn); /* R95-OCR-BILL */
    var closeBtn = mkBtn('收起');
    closeBtn.addEventListener('click', function () { panel.hidden = true; });
    prow.appendChild(closeBtn);
    panel.appendChild(prow);
    var ownerRow = el('div', 'bzl-zj-dedup-row');
    var ownerLabel = el('label', null, '本批账单归属账号');
    ownerLabel.htmlFor = 'bzlZjImportOwner';
    ownerRow.appendChild(ownerLabel);
    var ownerInput = document.createElement('input');
    ownerInput.id = 'bzlZjImportOwner';
    ownerInput.className = 'bzl-zj-q';
    ownerInput.type = 'text';
    ownerInput.autocomplete = 'off';
    ownerInput.placeholder = '同一账户的文件一起导入';
    ownerRow.appendChild(ownerInput);
    ownerRow.appendChild(el('span', 'bzl-doc-note', '填写后应用于本批所有文件和工作表。多账号账单请留空，导入后逐份补填。'));
    panel.appendChild(ownerRow);

    /* R89-ZJ-ARC-PW-INPUT：压缩包密码框（内联输入，不用 window.prompt；
     * 只支持加密 ZIP；加密 7z/rar 本机解包库不支持解密，见下方提示）。 */
    var pwRow = el('div', 'bzl-zj-dedup-row');
    pwRow.appendChild(el('span', null, '压缩包密码：'));
    var arcPwIn = document.createElement('input');
    arcPwIn.type = 'password';
    arcPwIn.id = 'bzlZjArcPw';
    arcPwIn.className = 'bzl-zj-q';
    arcPwIn.setAttribute('aria-label', '压缩包密码');
    arcPwIn.placeholder = '可选；只支持加密 ZIP，加密 7z/rar 请先解压';
    pwRow.appendChild(arcPwIn);
    panel.appendChild(pwRow);
    panel.appendChild(el('p', 'bzl-doc-note',
      '批量导入：左框选多个账单文件（CSV / Excel / 银行 PDF / zip / 7z / rar 压缩包），右框选整个文件夹（递归导入其中全部账单）。' +
      '7z / rar 在本机解包（带密码的 7z/rar 本机解包库不支持解密，请先解压；加密 ZIP 请在上方密码框输入密码；分卷包请一次选齐全部卷）。同一文件重复导入会自动跳过（整文件 SHA-256 去重）。')); /* R89-ZJ-PANEL-NOTE R89-ZJ-PANEL-NOTE2 */
    /* 去重设置行 */
    var dedupRow = el('div', 'bzl-zj-dedup-row');
    dedupRow.appendChild(el('span', null, '去重规则：'));
    var dedupSel = document.createElement('select');
    dedupSel.id = 'bzlZjDedupMode';
    dedupSel.className = 'bzl-zj-sel';
    dedupSel.setAttribute('aria-label', '去重规则');
    [['exact', '精确匹配（日期+方向+金额+对方+备注全同才算重复）'], ['window', '时间窗口（同方向同金额同对方，时间差在窗口内算重复）']].forEach(function (kv) {
      var o = document.createElement('option');
      o.value = kv[0]; o.textContent = kv[1];
      dedupSel.appendChild(o);
    });
    dedupSel.addEventListener('change', function () { onDedupSettingChange(); });
    dedupRow.appendChild(dedupSel);
    var dedupSec = document.createElement('input');
    dedupSec.type = 'number';
    dedupSec.id = 'bzlZjDedupSec';
    dedupSec.className = 'bzl-zj-th';
    dedupSec.min = '0';
    dedupSec.max = '3600';
    dedupSec.step = '1';
    dedupSec.setAttribute('aria-label', '去重时间窗口（秒）');
    dedupSec.addEventListener('input', function () { onDedupSettingChange(); });
    dedupRow.appendChild(dedupSec);
    dedupRow.appendChild(el('span', 'bzl-doc-note', '秒（窗口模式用，默认 2 秒；银行回单常在 2 秒内重复入账）。'));
    panel.appendChild(dedupRow);
    var msg = el('div', 'bzl-zj-import-msg');
    msg.id = 'bzlZjImportMsg';
    panel.appendChild(msg);
    var prevWrap = el('div', 'bzl-zj-tblwrap');
    prevWrap.id = 'bzlZjImportPreview';
    panel.appendChild(prevWrap); /* R89-ZJ-PREVIEW-BOX */
    var repWrap = el('div', 'bzl-zj-tblwrap');
    repWrap.id = 'bzlZjImportReport';
    panel.appendChild(repWrap);
    wrap.appendChild(panel);
    /* 阈值行 + 分析时段 */
    var thRow = el('div', 'bzl-zj-throw');
    thRow.appendChild(el('span', null, '大额阈值（元）：'));
    var thIn = document.createElement('input');
    thIn.type = 'number';
    thIn.id = 'bzlZjThresholdIn';
    thIn.className = 'bzl-zj-th';
    thIn.min = '0';
    thIn.step = '1000';
    thIn.setAttribute('aria-label', '大额阈值（元）');
    thIn.addEventListener('input', function () { onThresholdInput(); });
    thRow.appendChild(thIn);
    thRow.appendChild(el('span', 'bzl-doc-note', '单笔金额达到该值即标为大额交易，改动后自动保存。'));
    thRow.appendChild(el('span', null, '分析时段：'));
    /* R96-fix(#11): 统一为全应用自定义日历弹窗(.jj-date-input + data-jjdate)，替代原生 type=date。 */
    var startIn = document.createElement('input');
    startIn.type = 'text';
    startIn.id = 'bzlZjStartIn';
    startIn.className = 'bzl-zj-date jj-date-input';
    startIn.setAttribute('data-jjdate', 'date');
    startIn.readOnly = true;
    startIn.placeholder = '开始日期';
    startIn.setAttribute('aria-label', '分析开始日期');
    startIn.addEventListener('change', function () { onPeriodInput(); });
    thRow.appendChild(startIn);
    thRow.appendChild(el('span', null, '至'));
    var endIn = document.createElement('input');
    endIn.type = 'text';
    endIn.id = 'bzlZjEndIn';
    endIn.className = 'bzl-zj-date jj-date-input';
    endIn.setAttribute('data-jjdate', 'date');
    endIn.readOnly = true;
    endIn.placeholder = '结束日期';
    endIn.setAttribute('aria-label', '分析结束日期');
    endIn.addEventListener('change', function () { onPeriodInput(); });
    thRow.appendChild(endIn);
    thRow.appendChild(el('span', 'bzl-doc-note', '留空=全部；只统计该时段内的交易。'));
    var bigToggle = document.createElement('label');
    bigToggle.className = 'bzl-zj-bigonly';
    var bigCb = document.createElement('input');
    bigCb.type = 'checkbox';
    bigCb.id = 'bzlZjBigOnly';
    bigCb.addEventListener('change', function () { _onlyBig = bigCb.checked; renderAll(); }); /* R93 AU-M6：全局筛选，重渲染全部屏幕区 */
    bigToggle.appendChild(bigCb);
    bigToggle.appendChild(document.createTextNode('只看大额'));
    thRow.appendChild(bigToggle);
    wrap.appendChild(thRow);    /* R89-ZJ-ACCT-ROW：账号筛选 + 销户日期 + 别名映射 */
    var acctRow = el('div', 'bzl-zj-throw');
    acctRow.appendChild(el('span', null, '账号筛选：'));
    var acctSel = document.createElement('select');
    acctSel.id = 'bzlZjAcctSel';
    acctSel.className = 'bzl-zj-sel';
    acctSel.setAttribute('aria-label', '按账号筛选');
    acctSel.addEventListener('change', function () { onAcctFilterChange(); });
    acctRow.appendChild(acctSel);
    acctRow.appendChild(el('span', null, '销户日期：'));
    var closeIn = document.createElement('input');
    closeIn.type = 'text';
    closeIn.id = 'bzlZjCloseIn';
    closeIn.className = 'bzl-zj-date jj-date-input';
    closeIn.setAttribute('data-jjdate', 'date');
    closeIn.readOnly = true;
    closeIn.placeholder = '选择日期';
    closeIn.setAttribute('aria-label', '销户日期（R2 规则用）');
    closeIn.addEventListener('change', function () { onCloseDateChange(); });
    acctRow.appendChild(closeIn);
    acctRow.appendChild(el('span', null, '别名映射：'));
    var aliasIn = document.createElement('input');
    aliasIn.type = 'text';
    aliasIn.id = 'bzlZjAliasIn';
    aliasIn.className = 'bzl-zj-q';
    aliasIn.placeholder = '小张=张三；阿李=李四';
    aliasIn.setAttribute('aria-label', '别名映射（每行或分号分隔，格式 别名=标准名）');
    aliasIn.addEventListener('change', function () { onAliasChange(); });
    acctRow.appendChild(aliasIn);
    acctRow.appendChild(el('span', 'bzl-doc-note', '别名映射与销户日期改动后自动保存；账号筛选只影响当前显示与分析。'));
    wrap.appendChild(acctRow);
    /* DMSeek ① 案情确认（首屏分析区之前；确认门只拦首次全量执行）。 */
    wrap.appendChild(el('div', 'bzl-zj-sec-t', '案情确认'));
    var confirmWrap = el('div', 'bzl-zj-confirm');
    confirmWrap.id = 'bzlZjConfirm';
    confirmWrap.addEventListener('change', function () { syncConfirmStart(); });
    confirmWrap.addEventListener('click', function (ev) {
      if (!ev.target || ev.target.id !== 'bzlZjConfirmStart') return;
      var rec = currentRecSync();
      if (!rec) return;
      var items = { rel: false, tags: false, infer: false };
      confirmWrap.querySelectorAll('[data-zj-confirm-item]').forEach(function (c) { items[c.getAttribute('data-zj-confirm-item')] = !!c.checked; });
      var subjects = [];
      confirmWrap.querySelectorAll('[data-zj-confirm-subject]').forEach(function (c) { if (c.checked) subjects.push(c.getAttribute('data-zj-confirm-subject') || ''); });
      rec.confirm = { items: items, subjects: subjects, confirmedAt: new Date().toISOString() };
      saveRec(rec).then(function () { toast('已确认，开始分析'); renderAll(); });
    });
    wrap.appendChild(confirmWrap);

    /* 汇总卡片 */
    var cards = el('div', 'bzl-zj-cards');
    cards.id = 'bzlZjCards';
    wrap.appendChild(cards);
    /* 流向图（R63：中心账户，取前 6） */
    wrap.appendChild(el('div', 'bzl-zj-sec-t', '资金流向图'));
    var flow = el('div', 'bzl-zj-flowwrap');
    flow.id = 'bzlZjFlow';
    wrap.appendChild(flow);
    /* R78：多节点资金关系图 */
    var relTitle = el('div', 'bzl-zj-sec-t', '资金关系图（全部对手方）');
    relTitle.id = 'bzlZjRelTitle';
    wrap.appendChild(relTitle);
    var relWrap = el('div', 'bzl-zj-rel');
    relWrap.id = 'bzlZjRel';
    var relBar = el('div', 'bzl-zj-rel-bar');
    var dirSel = document.createElement('select');
    dirSel.id = 'bzlZjRelDir';
    dirSel.className = 'bzl-zj-sel';
    dirSel.setAttribute('aria-label', '关系图方向筛选');
    [['all', '全部方向'], ['in', '只看流入'], ['out', '只看流出']].forEach(function (kv) {
      var o = document.createElement('option');
      o.value = kv[0]; o.textContent = kv[1];
      dirSel.appendChild(o);
    });
    dirSel.addEventListener('change', function () { _relOpts.dirFilter = dirSel.value; renderRelGraph(); });
    relBar.appendChild(dirSel);
    var topNSel = document.createElement('select');
    topNSel.id = 'bzlZjRelTopN';
    topNSel.className = 'bzl-zj-sel';
    topNSel.setAttribute('aria-label', '关系图显示节点数');
    [[10, '前 10 名'], [20, '前 20 名'], [30, '前 30 名'], [50, '前 50 名']].forEach(function (kv) {
      var o = document.createElement('option');
      o.value = String(kv[0]); o.textContent = kv[1];
      topNSel.appendChild(o);
    });
    topNSel.addEventListener('change', function () { _relOpts.topN = parseInt(topNSel.value, 10) || 10; renderRelGraph(); });
    relBar.appendChild(topNSel);
    var qIn = document.createElement('input');
    qIn.type = 'text';
    qIn.id = 'bzlZjRelQuery';
    qIn.className = 'bzl-zj-q';
    qIn.placeholder = '查找对手方…';
    qIn.setAttribute('aria-label', '查找对手方');
    qIn.addEventListener('input', function () {
      _relOpts.query = qIn.value;
      if (_relQueryTimer) clearTimeout(_relQueryTimer);
      _relQueryTimer = setTimeout(function () { _relQueryTimer = null; renderRelGraph(); }, 200);
    });
    relBar.appendChild(qIn);
    var relSvgBtn = mkBtn('导出 SVG', 'btn sm');
    relSvgBtn.id = 'bzlZjRelSvgBtn';
    relSvgBtn.addEventListener('click', function () { exportGraphSvg(); });
    relBar.appendChild(relSvgBtn);
    var relPngBtn = mkBtn('导出 PNG', 'btn sm');
    relPngBtn.id = 'bzlZjRelPngBtn';
    relPngBtn.addEventListener('click', function () { exportGraphPng(); });
    relBar.appendChild(relPngBtn);
    var relPdfBtn = mkBtn('导出 PDF', 'btn sm');
    relPdfBtn.id = 'bzlZjRelPdfBtn';
    relPdfBtn.addEventListener('click', function () { exportGraphPdf(); });
    relBar.appendChild(relPdfBtn);
    relWrap.appendChild(relBar);
    var relSvg = el('div', 'bzl-zj-rel-svgwrap');
    relSvg.id = 'bzlZjRelSvg';
    relSvg.style.position = 'relative';
    relSvg.addEventListener('click', function (ev) {
      if (_lassoDragged) { _lassoDragged = false; return; } /* DMSeek ⑥：拖框不触发节点钻取 */
      var g = ev.target && ev.target.closest ? ev.target.closest('.bzl-zj-node') : null;
      if (!g) return;
      var name = g.getAttribute('data-name') || '';
      if (name === '__center__') { setDrill(null); return; }
      setDrill(name);
    });
    relSvg.addEventListener('mousedown', function (ev) {
      if (ev.button !== 0 || !_curGraph || !_curGraph.geom) return;
      if (!relSvg.querySelector('svg')) return;
      _lassoStart = { x: ev.clientX, y: ev.clientY };
      _lassoDragged = false;
      _lassoBox = null;
    });
    relSvg.addEventListener('mousemove', function (ev) {
      if (!_lassoStart) return;
      var dx = ev.clientX - _lassoStart.x, dy = ev.clientY - _lassoStart.y;
      if (Math.abs(dx) < 5 && Math.abs(dy) < 5) return;
      _lassoDragged = true;
      var r = relSvg.getBoundingClientRect();
      var rect = $('bzlZjLassoRect');
      if (!rect) {
        rect = document.createElement('div');
        rect.id = 'bzlZjLassoRect';
        rect.style.cssText = 'position:absolute;border:1px dashed #1677ff;background:rgba(22,119,255,.12);pointer-events:none;z-index:5;';
        relSvg.appendChild(rect);
      }
      rect.style.display = 'block';
      rect.style.left = Math.min(_lassoStart.x, ev.clientX) - r.left + 'px';
      rect.style.top = Math.min(_lassoStart.y, ev.clientY) - r.top + 'px';
      rect.style.width = Math.abs(dx) + 'px';
      rect.style.height = Math.abs(dy) + 'px';
      _lassoBox = { x0: Math.min(_lassoStart.x, ev.clientX), y0: Math.min(_lassoStart.y, ev.clientY), x1: Math.max(_lassoStart.x, ev.clientX), y1: Math.max(_lassoStart.y, ev.clientY) };
    });
    relSvg.addEventListener('mouseup', function (ev) {
      var rect = $('bzlZjLassoRect');
      if (rect) rect.style.display = 'none';
      if (!_lassoStart) return;
      var wasDrag = _lassoDragged;
      var box = _lassoBox;
      _lassoStart = null; _lassoBox = null;
      if (!wasDrag || !box) return;
      applyLassoBox(box);
    });
    relWrap.appendChild(relSvg);
    relWrap.appendChild(el('p', 'bzl-doc-note', '点一个节点，只看该对手方的交易明细（再点中心节点或“清除筛选”恢复全部）。'));
    wrap.appendChild(relWrap);
    /* R78：资金链追踪（时间递推 / 逆推） */
    wrap.appendChild(el('div', 'bzl-zj-sec-t', '资金链追踪（时间递推 / 逆推）'));
    var chainWrap = el('div', 'bzl-zj-chain');
    chainWrap.id = 'bzlZjChain';
    var chainBar = el('div', 'bzl-zj-chain-bar');
    var chainSel = document.createElement('select');
    chainSel.id = 'bzlZjChainStart';
    chainSel.className = 'bzl-zj-sel';
    chainSel.setAttribute('aria-label', '链路起始交易');
    chainBar.appendChild(chainSel);
    var fwdBtn = mkBtn('时间递推 →', 'btn');
    fwdBtn.id = 'bzlZjChainFwd';
    fwdBtn.addEventListener('click', function () { runChain('fwd'); });
    chainBar.appendChild(fwdBtn);
    var backBtn = mkBtn('← 时间逆推', 'btn');
    backBtn.id = 'bzlZjChainBack';
    backBtn.addEventListener('click', function () { runChain('back'); });
    chainBar.appendChild(backBtn);
    chainBar.appendChild(el('span', null, '窗口（小时）：'));
    var winIn = document.createElement('input');
    winIn.type = 'number';
    winIn.id = 'bzlZjChainWin';
    winIn.className = 'bzl-zj-th';
    winIn.min = '1';
    winIn.max = '720';
    winIn.step = '1';
    winIn.setAttribute('aria-label', '多跳时间窗口（小时）');
    chainBar.appendChild(winIn);
    chainBar.appendChild(el('span', null, '层数：'));
    var layerIn = document.createElement('input');
    layerIn.type = 'number';
    layerIn.id = 'bzlZjChainLayers';
    layerIn.className = 'bzl-zj-th';
    layerIn.min = '2';
    layerIn.max = '10';
    layerIn.step = '1';
    layerIn.setAttribute('aria-label', '多跳最大层数');
    chainBar.appendChild(layerIn);
    chainBar.appendChild(el('span', null, '比值：'));
    var ratioIn = document.createElement('input');
    ratioIn.type = 'number';
    ratioIn.id = 'bzlZjChainRatio';
    ratioIn.className = 'bzl-zj-th';
    ratioIn.min = '0.5';
    ratioIn.max = '1';
    ratioIn.step = '0.05';
    ratioIn.setAttribute('aria-label', '相邻金额比值下限');
    chainBar.appendChild(ratioIn);
    chainWrap.appendChild(chainBar);
    chainWrap.appendChild(el('p', 'bzl-doc-note',
      '从一笔大额交易出发，沿时间向后（递推）或向前（逆推）找资金经过本案账户中转的下一跳：方向相反、金额比值在设定范围内、间隔在窗口内。' +
      '默认窗口 72 小时、最多 4 层、比值 ≥0.8（JINGZHEN-METHODS.md §六自定口径，均可调）。'));
    var chainRes = el('div', 'bzl-zj-tblwrap');
    chainRes.id = 'bzlZjChainRes';
    chainWrap.appendChild(chainRes);
    wrap.appendChild(chainWrap);
    /* R78：TOP 排行 */
    wrap.appendChild(el('div', 'bzl-zj-sec-t', 'TOP 排行'));
    var topWrap = el('div', 'bzl-zj-top');
    topWrap.id = 'bzlZjTop';
    var topBar = el('div', 'bzl-zj-top-bar');
    [['in', '进账金额'], ['out', '出账金额'], ['count', '交易笔数'], ['net', '净额绝对值']].forEach(function (kv) {
      var b = mkBtn(kv[1], 'btn sm' + (_topTab === kv[0] ? ' primary' : ''));
      b.setAttribute('data-zj-toptab', kv[0]);
      b.addEventListener('click', function () { _topTab = kv[0]; renderTop(); });
      topBar.appendChild(b);
    });
    var topN = document.createElement('select');
    topN.id = 'bzlZjTopN';
    topN.className = 'bzl-zj-sel';
    topN.setAttribute('aria-label', '排行显示名次');
    [[10, '前 10 名'], [20, '前 20 名'], [30, '前 30 名']].forEach(function (kv) {
      var o = document.createElement('option');
      o.value = String(kv[0]); o.textContent = kv[1];
      topN.appendChild(o);
    });
    topN.addEventListener('change', function () {
      var rec = currentRecSync();
      if (!rec) return;
      rec.settings.topN = parseInt(topN.value, 10) || 10;
      saveRec(rec).then(function () { renderTop(); renderRelGraph(); });
    });
    topBar.appendChild(topN);
    topWrap.appendChild(topBar);
    var topTbl = el('div', 'bzl-zj-tblwrap');
    topTbl.id = 'bzlZjTopTbl';
    /* R86 D24：TOP [查看] 改委托监听——renderTop 每次 innerHTML 重建表格，
     * 逐钮重绑在重渲染窗口期会丢监听；委托挂在容器上一次即可，永不丢。
     * scrollIntoView 用 auto：smooth 平滑滚动中按钮会移位，mousedown 与
     * mouseup 之间移位会吞掉 click（小按钮快速连点时典型）。 */
    topTbl.addEventListener('click', function (ev) {
      var clueBtn = ev.target && ev.target.closest ? ev.target.closest('[data-zj-clue-top]') : null;
      if (clueBtn) {
        var rec = currentRecSync();
        if (rec) {
          var c = addClueFromCp(rec, clueBtn.getAttribute('data-zj-clue-top') || '', 'zijin-top');
          if (!c) { toast('线索清单已满（500 条），无法写入'); return; }
          saveRec(rec).then(function () { toast('已写入线索清单（待核线索，不构成认定）'); renderClues(rec); });
        }
        return;
      }
      var btn = ev.target && ev.target.closest ? ev.target.closest('[data-zj-topview]') : null;
      if (btn) {
        setDrill(btn.getAttribute('data-zj-topview') || '');
        /* R88：不再把明细容器顶到视口顶——那会把钻取横条顶出视口。
         * 横条可见由 setDrill 末尾的 scrollIntoView（nearest）保证。 */
        return;
      }
      var tr = ev.target && ev.target.closest ? ev.target.closest('[data-zj-prof]') : null;
      if (tr) showProfileCard(tr.getAttribute('data-zj-prof') || '');
    });
    topWrap.appendChild(topTbl);
    wrap.appendChild(topWrap); /* R93 AU-L2 前置修复：基线遗漏此行，TOP 排行容器建好后从未挂进页面，整节空白（renderTop 写 #bzlZjTopTbl 无处可写）；其余各节均有对应 append 行，仅此处缺失 */
    /* R89-ZJ-SECTIONS：异常研判 / 人员画像 / 回流闭环 / 打散归集 / 侦查建议 / 规则阈值 */
    wrap.appendChild(el('div', 'bzl-zj-sec-t', '异常研判（9 条规则）'));
    var anomWrap = el('div', 'bzl-zj-anom');
    anomWrap.id = 'bzlZjAnom';
    anomWrap.addEventListener('click', function (ev) {
      var btn = ev.target && ev.target.closest ? ev.target.closest('[data-zj-anom]') : null;
      if (!btn) return;
      var parts = (btn.getAttribute('data-zj-anom') || '').split(':');
      showAnomDetail(parseInt(parts[0], 10), parseInt(parts[1], 10));
    });
    wrap.appendChild(anomWrap);
    var anomDet = el('div', 'bzl-zj-tblwrap');
    anomDet.id = 'bzlZjAnomDetail';
    anomDet.addEventListener('click', function (ev) {
      var btn = ev.target && ev.target.closest ? ev.target.closest('[data-zj-clue-anom]') : null;
      if (!btn) return;
      var rec = currentRecSync();
      if (!rec) return;
      var parts = (btn.getAttribute('data-zj-clue-anom') || '').split(':');
      var anom = analyzeAnomalies(rec, {});
      var r = anom.rules[parseInt(parts[0], 10)];
      var hit = r && r.hits[parseInt(parts[1], 10)];
      if (!hit) return;
      var c = addClueFromAnom(rec, r.id, hit);
      if (!c) { toast('线索清单已满（500 条），无法写入'); return; }
      saveRec(rec).then(function () { toast('已写入线索清单（待核线索，不构成认定）'); renderClues(rec); });
    });
    wrap.appendChild(anomDet);
    wrap.appendChild(el('div', 'bzl-zj-sec-t', '人员画像'));
    var profWrap = el('div', 'bzl-zj-profiles');
    profWrap.id = 'bzlZjProfiles';
    profWrap.addEventListener('click', function (ev) {
      var tr = ev.target && ev.target.closest ? ev.target.closest('[data-zj-prof]') : null;
      if (!tr) return;
      showProfileCard(tr.getAttribute('data-zj-prof') || '');
    });
    wrap.appendChild(profWrap);
    var profCard = el('div', 'bzl-zj-tblwrap');
    profCard.id = 'bzlZjProfileCard';
    profCard.addEventListener('change', function (ev) {
      var sel = ev.target && ev.target.closest ? ev.target.closest('[data-zj-cptype-sel]') : null;
      if (!sel) return;
      var rec = currentRecSync();
      if (!rec) return;
      if (setCpType(rec, sel.getAttribute('data-zj-cptype-sel') || '', sel.value)) saveRec(rec).then(function () { renderAll(); });
    });
    wrap.appendChild(profCard);
    wrap.appendChild(el('div', 'bzl-zj-sec-t', '回流闭环'));
    var rfWrap = el('div', 'bzl-zj-reflux');
    rfWrap.id = 'bzlZjReflux';
    rfWrap.addEventListener('click', function (ev) {
      var btn = ev.target && ev.target.closest ? ev.target.closest('[data-zj-reflux]') : null;
      if (!btn) return;
      showRefluxDetail(parseInt(btn.getAttribute('data-zj-reflux') || '-1', 10));
    });
    wrap.appendChild(rfWrap);
    var rfDet = el('div', 'bzl-zj-tblwrap');
    rfDet.id = 'bzlZjRefluxDetail';
    rfDet.addEventListener('click', function (ev) {
      var btn = ev.target && ev.target.closest ? ev.target.closest('[data-zj-clue-reflux]') : null;
      if (!btn) return;
      var rec = currentRecSync();
      if (!rec) return;
      var rf = detectReflux(rec, {});
      var loop = rf.loops[parseInt(btn.getAttribute('data-zj-clue-reflux') || '-1', 10)];
      if (!loop) return;
      var c = addClueFromReflux(rec, loop);
      if (!c) { toast('线索清单已满（500 条），无法写入'); return; }
      saveRec(rec).then(function () { toast('已写入线索清单（待核线索，不构成认定）'); renderClues(rec); });
    });
    wrap.appendChild(rfDet);
    wrap.appendChild(el('div', 'bzl-zj-sec-t', '打散归集'));
    var gWrap = el('div', 'bzl-zj-gather');
    gWrap.id = 'bzlZjGather';
    wrap.appendChild(gWrap);
    wrap.appendChild(el('div', 'bzl-zj-sec-t', '侦查建议'));
    var advWrap = el('div', 'bzl-zj-advice');
    advWrap.id = 'bzlZjAdvice';
    wrap.appendChild(advWrap);
    wrap.appendChild(el('div', 'bzl-zj-sec-t', '异常规则阈值'));
    var rsWrap = el('div', 'bzl-zj-rules');
    rsWrap.id = 'bzlZjRuleSettings';
    R89_RULE_SETTINGS.forEach(function (spec) {
      var lab = el('label', 'bzl-zj-rs-lab', spec.label);
      var inp = document.createElement('input');
      inp.type = 'number';
      inp.id = 'bzlZjRs_' + spec.key;
      inp.className = 'bzl-zj-th';
      inp.min = String(spec.min);
      inp.max = String(spec.max);
      inp.step = String(spec.step);
      inp.setAttribute('aria-label', spec.label);
      inp.addEventListener('change', function () { onRuleSettingChange(spec.key); });
      lab.appendChild(inp);
      rsWrap.appendChild(lab);
    });
    rsWrap.appendChild(el('p', 'bzl-doc-note', '阈值为本软件自定口径（DMSeek 2026-11-25 版规则 + JINGZHEN-METHODS.md §六），改动后自动保存并重新分析。'));
    wrap.appendChild(rsWrap);

    /* 对手方表 */
    wrap.appendChild(el('div', 'bzl-zj-sec-t', '对手方'));
    var cpWrap = el('div', 'bzl-zj-tblwrap');
    cpWrap.id = 'bzlZjCp';
    cpWrap.addEventListener('change', function (ev) {
      var sel = ev.target && ev.target.closest ? ev.target.closest('[data-zj-cptype]') : null;
      if (!sel) return;
      var rec = currentRecSync();
      if (!rec) return;
      if (setCpType(rec, sel.getAttribute('data-zj-cptype') || '', sel.value)) saveRec(rec).then(function () { renderAll(); });
    });
    cpWrap.addEventListener('click', function (ev) {
      var btn = ev.target && ev.target.closest ? ev.target.closest('[data-zj-clue-cp]') : null;
      if (!btn) return;
      var rec = currentRecSync();
      if (!rec) return;
      var c = addClueFromCp(rec, btn.getAttribute('data-zj-clue-cp') || '', 'zijin-top');
      if (!c) { toast('线索清单已满（500 条），无法写入'); return; }
      saveRec(rec).then(function () { toast('已写入线索清单（待核线索，不构成认定）'); renderClues(rec); });
    });
    wrap.appendChild(cpWrap);
    /* DMSeek ④ 线索清单（对手方节之后） */
    wrap.appendChild(el('div', 'bzl-zj-sec-t', '线索清单'));
    var clueWrap = el('div', 'bzl-zj-tblwrap');
    clueWrap.id = 'bzlZjClues';
    clueWrap.addEventListener('click', function (ev) {
      var btn = ev.target && ev.target.closest ? ev.target.closest('[data-zj-clue-act]') : null;
      if (!btn) return;
      var rec = currentRecSync();
      if (!rec) return;
      var id = btn.getAttribute('data-zj-clue-act');
      var act = btn.getAttribute('data-zj-clue-op') || '';
      if (act === 'confirm') {
        var clue = null;
        (rec.clues || []).forEach(function (c) { if (c.id === id) clue = c; });
        if (clue && clue.source === 'c2-qa') {
          confirmClue(rec, id).then(function (r) { toast(r.ok ? '已确认并记入交易' : ('确认失败：' + (r.error || ''))); renderAll(); });
        } else if (setClueStatus(rec, id, 'confirmed')) {
          saveRec(rec).then(function () { toast('已标记已核实'); renderAll(); });
        }
      } else if (act === 'reject') {
        if (setClueStatus(rec, id, 'rejected')) saveRec(rec).then(function () { toast('已驳回'); renderAll(); });
      } else if (act === 'pending') {
        if (setClueStatus(rec, id, 'pending')) saveRec(rec).then(function () { renderAll(); });
      }
    });
    wrap.appendChild(clueWrap);
    /* DMSeek ③ 往来任务 */
    wrap.appendChild(el('div', 'bzl-zj-sec-t', '往来任务'));
    var taskForm = el('div', 'bzl-zj-task-form');
    taskForm.id = 'bzlZjTaskForm';
    function _taskInput(id, ph, type, cls) {
      var i = document.createElement('input');
      i.type = type || 'text'; i.id = id; i.className = cls || 'bzl-zj-q';
      i.placeholder = ph; i.setAttribute('aria-label', ph);
      return i;
    }
    taskForm.appendChild(_taskInput('bzlZjTaskName', '任务名', 'text', 'bzl-zj-q'));
    taskForm.appendChild(_taskInput('bzlZjTaskSubject', '审查对象', 'text', 'bzl-zj-q'));
    taskForm.appendChild(_taskInput('bzlZjTaskCps', '对手方（留空=全部，多个用逗号分隔）', 'text', 'bzl-zj-q'));
    taskForm.appendChild(_taskInput('bzlZjTaskStart', '开始日期', 'date', 'bzl-zj-date'));
    taskForm.appendChild(_taskInput('bzlZjTaskEnd', '结束日期', 'date', 'bzl-zj-date'));
    taskForm.appendChild(_taskInput('bzlZjTaskMin', '合计金额下限（元）', 'number', 'bzl-zj-th'));
    var taskAddBtn = mkBtn('新建任务', 'btn primary');
    taskAddBtn.id = 'bzlZjTaskAdd';
    taskAddBtn.addEventListener('click', function () {
      var rec = currentRecSync();
      if (!rec) return;
      var cpsRaw = $('bzlZjTaskCps') ? $('bzlZjTaskCps').value : '';
      var cps = cpsRaw.split(/[,，、;；\s]+/).map(function (x) { return x.trim(); }).filter(function (x) { return !!x; });
      var minAmt = $('bzlZjTaskMin') ? parseFloat($('bzlZjTaskMin').value) : 0;
      var t = createTask(rec, {
        name: $('bzlZjTaskName') ? $('bzlZjTaskName').value.trim() : '',
        subjectCp: $('bzlZjTaskSubject') ? $('bzlZjTaskSubject').value.trim() : '',
        counterparties: cps,
        startDate: $('bzlZjTaskStart') ? $('bzlZjTaskStart').value : '',
        endDate: $('bzlZjTaskEnd') ? $('bzlZjTaskEnd').value : '',
        minTotalAmt: (isFinite(minAmt) && minAmt > 0) ? minAmt : 0
      });
      if (!t) { toast('往来任务已达上限（10 个）'); return; }
      saveRec(rec).then(function () { toast('已新建往来任务'); renderTasks(rec); });
    });
    taskForm.appendChild(taskAddBtn);
    taskForm.appendChild(el('span', 'bzl-doc-note', '上限 10 个；对手方留空 = 与审查对象有往来的全部对手方。'));
    wrap.appendChild(taskForm);
    var taskWrap = el('div', 'bzl-zj-tblwrap');
    taskWrap.id = 'bzlZjTasks';
    taskWrap.addEventListener('click', function (ev) {
      var runBtn = ev.target && ev.target.closest ? ev.target.closest('[data-zj-task-run]') : null;
      var viewBtn = ev.target && ev.target.closest ? ev.target.closest('[data-zj-task-view]') : null;
      var rec = currentRecSync();
      if (!rec) return;
      if (runBtn) {
        executeTask(rec, runBtn.getAttribute('data-zj-task-run')).then(function (r) {
          if (!r.ok) { toast('执行失败：' + (r.error || '')); return; }
          toast('任务已完成：' + (r.task.resultSummary || ''));
          renderTasks(rec); renderClues(rec); renderTaskResult(rec, r.task, r.results);
        });
      } else if (viewBtn) {
        var t = null;
        (rec.tasks || []).forEach(function (x) { if (x.id === viewBtn.getAttribute('data-zj-task-view')) t = x; });
        if (!t) return;
        renderTaskResult(rec, t, runTask(rec, t).results);
      }
    });
    wrap.appendChild(taskWrap);
    var taskRes = el('div', 'bzl-zj-tblwrap');
    taskRes.id = 'bzlZjTaskResult';
    wrap.appendChild(taskRes);
    /* DMSeek ⑦ 财产汇总 */
    wrap.appendChild(el('div', 'bzl-zj-sec-t', '财产汇总'));
    var assetBar = el('div', 'bzl-zj-task-form');
    var propFileIn = document.createElement('input');
    propFileIn.type = 'file';
    propFileIn.id = 'bzlZjPropFileIn';
    propFileIn.className = 'bzl-zj-file';
    propFileIn.multiple = true;
    propFileIn.accept = '.csv,.xlsx,.xls';
    propFileIn.setAttribute('aria-label', '选择财产文书文件（可多选）');
    assetBar.appendChild(propFileIn);
    var propBtn = mkBtn('导入财产文书', 'btn primary');
    propBtn.id = 'bzlZjPropImportBtn';
    propBtn.addEventListener('click', function () {
      var rec = currentRecSync();
      if (!rec) return;
      var files = [];
      if (propFileIn.files) for (var i = 0; i < propFileIn.files.length; i++) files.push(propFileIn.files[i]);
      if (!files.length) { toast('请先选择财产文书文件（CSV/Excel）'); return; }
      importPropertyFiles(rec, files).then(function (r) {
        propFileIn.value = '';
        if (r.errors.length) toast('财产导入：新增 ' + r.added + ' 条，' + r.errors.length + ' 个文件格式不识别：' + r.errors.map(function (e) { return e.file + '：' + e.message; }).join('；'));
        else toast('财产导入完成：新增 ' + r.added + ' 条');
        renderAssets(rec);
      });
    });
    assetBar.appendChild(propBtn);
    assetBar.appendChild(el('span', 'bzl-doc-note', '支持证券持仓 / 保险保单 / 金融理财 / 税务缴纳 / 不动产登记 / 市场主体登记 / 银行存款 / 车辆登记 8 类文书；格式不符会明确报错，不静默解析。金额按文书所载金额汇总。'));
    wrap.appendChild(assetBar);
    var assetWrap = el('div', 'bzl-zj-tblwrap');
    assetWrap.id = 'bzlZjAssets';
    wrap.appendChild(assetWrap);
    /* 明细表 */
    wrap.appendChild(el('div', 'bzl-zj-sec-t', '交易明细'));
    var drillBar = el('div', 'bzl-zj-drill');
    drillBar.id = 'bzlZjDrill';
    drillBar.hidden = true;
    wrap.appendChild(drillBar);
    var lassoBar = el('div', 'bzl-zj-drill');
    lassoBar.id = 'bzlZjLassoBar';
    lassoBar.hidden = true;
    lassoBar.addEventListener('click', function (ev) {
      var btn = ev.target && ev.target.closest ? ev.target.closest('[data-zj-lasso]') : null;
      if (!btn) return;
      var act = btn.getAttribute('data-zj-lasso');
      if (act === 'clear') { clearLasso(); renderDetail(); }
      else if (act === 'export') { exportExcel(); }
    });
    wrap.appendChild(lassoBar);
    var detWrap = el('div', 'bzl-zj-tblwrap');
    detWrap.id = 'bzlZjDetail';
    detWrap.addEventListener('click', function (ev) {
      var btn = ev.target && ev.target.closest ?
        ev.target.closest('[data-zj-trace],[data-zj-upstream],[data-zj-downstream],[data-zj-start-batch]') : null;
      if (!btn) return;
      if (btn.hasAttribute('data-zj-start-batch')) {
        var selected = Array.from(detWrap.querySelectorAll('[data-zj-select-root]:checked')).map(function (box) {
          return _detailRows[Number(box.getAttribute('data-zj-select-root'))];
        }).filter(Boolean);
        startTraceBatch(currentRecSync(), selected, btn.getAttribute('data-zj-start-batch'));
        return;
      }
      var upstream = btn.hasAttribute('data-zj-upstream');
      var downstream = btn.hasAttribute('data-zj-downstream');
      var attr = upstream ? 'data-zj-upstream' : downstream ? 'data-zj-downstream' : 'data-zj-trace';
      var t = _detailRows[Number(btn.getAttribute(attr))];
      if (!t) return;
      if (upstream || downstream) startUpstreamQuery(currentRecSync(), t, downstream ? 'downstream' : 'upstream');
      else startChainFrom(t);
    });
    var upstreamPanel = el('section', 'bzl-zj-tblwrap');
    upstreamPanel.id = 'bzlZjUpstream';
    upstreamPanel.hidden = true;
    upstreamPanel.setAttribute('aria-label', '单笔资金追查');
    var savedTraces = el('div', 'bzl-zj-srclist');
    savedTraces.id = 'bzlZjSavedTraces';
    wrap.appendChild(savedTraces);
    wrap.appendChild(upstreamPanel);
    wrap.appendChild(detWrap);
    /* 已导入账单 */
    wrap.appendChild(el('div', 'bzl-zj-sec-t', '已导入账单'));
    var srcWrap = el('div', 'bzl-zj-srclist');
    srcWrap.id = 'bzlZjSources';
    wrap.appendChild(srcWrap);
    var people = el('div', 'bzl-zj-srclist');
    people.id = 'bzlZjAccountPeople';
    wrap.appendChild(people);
    /* R78：导入报告（历史） */
    wrap.appendChild(el('div', 'bzl-zj-sec-t', '导入报告'));
    var repHist = el('div', 'bzl-zj-reports');
    repHist.id = 'bzlZjReports';
    wrap.appendChild(repHist);
    var repDetail = el('div', 'bzl-zj-tblwrap');
    repDetail.id = 'bzlZjReportDetail';
    wrap.appendChild(repDetail);
    /* R78：质检 */
    wrap.appendChild(el('div', 'bzl-zj-sec-t', '质检'));
    var qcWrap = el('div', 'bzl-zj-qc');
    qcWrap.id = 'bzlZjQc';
    wrap.appendChild(qcWrap);
    var clearRow = el('div', 'bzl-case-addrow');
    var clearBtn = mkBtn('清空全部交易数据', 'btn sm danger');
    clearBtn.id = 'bzlZjBtnClear';
    clearBtn.addEventListener('click', function () {
      var rec = currentRecSync();
      if (!rec) return;
      var targetId = rec.id;
      confirmAsync('确定清空这份资金分析的全部交易数据吗？（分析本身保留）', { danger: true }).then(function (ok) {
        if (!ok || _currentId !== targetId) return;
        var cur = currentRecSync();
        if (!cur || cur.id !== targetId) return;
        clearAll(cur).then(function () { if (_currentId === targetId) renderAll(); toast('已清空'); });
      });
    });
    clearRow.appendChild(clearBtn);
    wrap.appendChild(clearRow);
    var foot = el('div', 'bzl-foot');
    foot.appendChild(el('span', null, '数据保存在本机 · 支持离线使用'));
    wrap.appendChild(foot);
    page.appendChild(wrap);
    shell.insertBefore(page, col);
    if (typeof window.__bzlBuildViewBar === 'function') window.__bzlBuildViewBar(page, 'bzlZijinBar', '资金分析');
  }
  function hideZijinPage() {
    if (_thTimer) { clearTimeout(_thTimer); _thTimer = null; }
    if (_relQueryTimer) { clearTimeout(_relQueryTimer); _relQueryTimer = null; }
    var p = $('bzlZijin');
    if (p) p.hidden = true;
  }

  /* ---------- 资金分析列表页（第 69 轮：左侧入口） ---------- */
  var _listBuilt = false;
  function buildZijinListPage() {
    if (_listBuilt) return;
    var shell = $('appShell'), col = $('appMainCol');
    if (!shell || !col) return;
    _listBuilt = true;
    var page = el('section');
    page.id = 'bzlZijinList';
    page.setAttribute('aria-label', '资金分析');
    page.hidden = true;
    var wrap = el('div', 'bzl-wrap');
    var head = el('div', 'bzl-page-head bzl-zj-head');
    head.appendChild(el('h2', 'bzl-h2', '资金分析'));
    var headActs = el('div', 'bzl-page-head-acts');
    var newBtn = mkBtn('新建资金分析', 'btn primary');
    newBtn.id = 'bzlZjBtnNew';
    newBtn.addEventListener('click', function () { window.kuanluUi.newAnalysis(); });
    headActs.appendChild(newBtn);
    head.appendChild(headActs);
    wrap.appendChild(head);
    var listEl = el('div', 'bzl-case-list');
    listEl.id = 'bzlZjList';
    wrap.appendChild(listEl);
    var foot = el('div', 'bzl-foot');
    foot.appendChild(el('span', null, '数据保存在本机 · 支持离线使用'));
    wrap.appendChild(foot);
    page.appendChild(wrap);
    shell.insertBefore(page, col);
    if (typeof window.__bzlBuildViewBar === 'function') window.__bzlBuildViewBar(page, 'bzlZijinListBar', '资金分析');
  }
  function renderZijinList() {
    var listEl = $('bzlZjList');
    if (!listEl) return;
    loadList().then(function (arr) {
      if (!listEl.isConnected) return;
      listEl.innerHTML = '';
      if (!arr.length) {
        listEl.appendChild(el('div', 'bzl-case-empty', '暂无分析记录。可新建分析，或导入从《不做笔录》导出的迁移包。'));
        return;
      }
      arr.forEach(function (rec) {
        var st = analyze(rec);
        var row = el('div', 'bzl-case-row');
        if (_zjRenameId === rec.id) { /* R89-ZJ-LIST-RENAME2：内联改名行（不用 window.prompt） */
          var rInp = document.createElement('input');
          rInp.id = 'bzlZjRenameInList'; /* R89-ZJ-RENAME-ID2：与详情页的 bzlZjRenameIn 分开，防重 id */
          rInp.className = 'bzl-zj-q';
          rInp.value = displayName(rec) || '';
          rInp.setAttribute('aria-label', '资金分析名称');
          rInp.addEventListener('keydown', function (ev) { if (ev.key === 'Enter') saveRenameRec(rec.id); });
          row.appendChild(rInp);
          var rMeta = [st.count + ' 笔交易', '流入 ' + moneyStr(st.totalIn), '流出 ' + moneyStr(st.totalOut)];
          if (rec.updatedAt) rMeta.push('更新 ' + String(rec.updatedAt).slice(0, 10));
          row.appendChild(el('div', 'bzl-case-meta', rMeta.join(' · ')));
          var rActs = el('div', 'bzl-case-acts');
          var rSv = mkBtn('保存', 'btn sm primary');
          rSv.addEventListener('click', function () { saveRenameRec(rec.id); });
          rActs.appendChild(rSv);
          var rCx = mkBtn('取消', 'btn sm');
          rCx.addEventListener('click', function () { _zjRenameId = null; renderZijinList(); });
          rActs.appendChild(rCx);
          row.appendChild(rActs);
          listEl.appendChild(row);
          return;
        }
        var main = el('button', 'bzl-case-main');
        main.type = 'button';
        main.appendChild(el('div', 'bzl-case-name', displayName(rec) || '未关联案件')); /* R89-ZJ-LIST-NAME */
        var meta = [st.count + ' 笔交易', '流入 ' + moneyStr(st.totalIn), '流出 ' + moneyStr(st.totalOut)];
        if (rec.updatedAt) meta.push('更新 ' + String(rec.updatedAt).slice(0, 10));
        main.appendChild(el('div', 'bzl-case-meta', meta.join(' · ')));
        main.addEventListener('click', function () { showZijinPage(rec.id); });
        row.appendChild(main);
        var acts = el('div', 'bzl-case-acts');
        var op = mkBtn('打开', 'btn sm');
        op.addEventListener('click', function (ev) { ev.stopPropagation(); showZijinPage(rec.id); });
        acts.appendChild(op);
        var rn = mkBtn('重命名', 'btn sm');
        rn.addEventListener('click', function (ev) { ev.stopPropagation(); startRenameRec(rec.id); }); /* R89-ZJ-LIST-RENAME-FN */
        acts.appendChild(rn); /* R89-ZJ-LIST-RENAME */
        row.appendChild(acts);
        listEl.appendChild(row);
      });
    }).catch(function (error) {
      listEl.textContent = '无法读取资金分析：' + (error.message || String(error));
    });
  }
  function showZijinListPage() {
    buildZijinListPage();
    try { if (typeof window.__bzlHideAllPages === 'function') window.__bzlHideAllPages(); } catch (e) {}
    var col = $('appMainCol'), home = $('bzlHome'), doc = $('bzlDocTpl');
    if (col) col.style.display = 'none';
    if (home) home.hidden = true;
    if (doc) doc.hidden = true;
    var page = $('bzlZijinList');
    if (page) page.hidden = false;
    try { if (typeof window.__bzlSetActive === 'function') window.__bzlSetActive('zijin'); } catch (e) {}
    /* R9 D90：从编辑器全宽模式进来时恢复侧栏（与 showCasesPage R75 D-01 同款）。 */
    try { if (typeof window.__bzlSetEditorFullWidth === 'function') window.__bzlSetEditorFullWidth(false); } catch (e) {}
    try { if (typeof window.__bzlPlaceWinCtl === 'function') window.__bzlPlaceWinCtl(); } catch (e) {}
    renderZijinList();
  }
  function showZijinPage(id) {
    buildZijinPage();
    var importOwner = $('bzlZjImportOwner');
    if (importOwner) importOwner.value = '';
    try { if (typeof window.__bzlHideAllPages === 'function') window.__bzlHideAllPages(); } catch (e) {}
    var col = $('appMainCol'), home = $('bzlHome'), doc = $('bzlDocTpl'), cs = $('bzlCases'), xk = $('bzlXiankan');
    if (col) col.style.display = 'none';
    if (home) home.hidden = true;
    if (doc) doc.hidden = true;
    if (cs) cs.hidden = true;
    if (xk) xk.hidden = true;
    var page = $('bzlZijin');
    if (page) page.hidden = false;
    try { if (typeof window.__bzlSetActive === 'function') window.__bzlSetActive('zijin'); } catch (e) {}
    /* R9 D90：从编辑器全宽模式进来时恢复侧栏（与 showCasesPage R75 D-01 同款）。 */
    try { if (typeof window.__bzlSetEditorFullWidth === 'function') window.__bzlSetEditorFullWidth(false); } catch (e) {}
    try { if (typeof window.__bzlPlaceWinCtl === 'function') window.__bzlPlaceWinCtl(); } catch (e) {}
    if (_thTimer) { clearTimeout(_thTimer); _thTimer = null; }
    if (_relQueryTimer) { clearTimeout(_relQueryTimer); _relQueryTimer = null; }
    _onlyBig = false;
    _relDrill = null;
    _lassoSet = null; renderLassoBar();
    /* R86 D25：切分析时清空旧横幅/导入消息/导入报告（单例 DOM + 共享状态，旧内容会泄漏到新分析）。 */
    var _bar = $('bzlZjDrill'); if (_bar) { _bar.hidden = true; _bar.innerHTML = ''; }
    var _msg = $('bzlZjImportMsg'); if (_msg) _msg.textContent = '';
    var _rep = $('bzlZjImportReport'); if (_rep) _rep.innerHTML = '';
    _topTab = 'in';
    _viewReport = '';
    var cb = $('bzlZjBigOnly');
    if (cb) cb.checked = false;
    var panel = $('bzlZjImportPanel');
    if (panel) panel.hidden = true;
    if (id) {
      _currentId = id;
      renderAll();
    } else {
      showZijinListPage();
    }
  }
  function currentRecSync() {
    if (!_currentId) return null;
    var arr = listSync();
    for (var i = 0; i < arr.length; i++) if (arr[i].id === _currentId) return arr[i];
    return null;
  }
  function onThresholdInput() {
    if (_thTimer) clearTimeout(_thTimer);
    var targetId = _currentId;
    _thTimer = setTimeout(function () {
      _thTimer = null;
      if (_currentId !== targetId) return;
      var inp = $('bzlZjThresholdIn');
      var rec = currentRecSync();
      if (!inp || !rec || rec.id !== targetId) return;
      var v = parseFloat(inp.value);
      if (!isFinite(v) || v < 0) { inp.value = String(rec.threshold); return; }
      rec.threshold = Math.round(v);
      saveRec(rec).then(function () { if (_currentId === targetId) renderAll(); });
    }, 600);
  }
  function onPeriodInput() {
    var rec = currentRecSync();
    if (!rec) return;
    var s = $('bzlZjStartIn'), e = $('bzlZjEndIn');
    var sv = s ? s.value : '', ev = e ? e.value : '';
    if (sv && ev && sv > ev) { toast('开始日期不能晚于结束日期'); if (s) s.value = rec.analysisStart || ''; return; }
    rec.analysisStart = sv;
    rec.analysisEnd = ev;
    saveRec(rec).then(function () { renderAll(); });
  }
  function onDedupSettingChange() {
    var rec = currentRecSync();
    if (!rec) return;
    var mode = $('bzlZjDedupMode'), sec = $('bzlZjDedupSec');
    var m = mode ? mode.value : 'exact';
    var s = sec ? parseFloat(sec.value) : 2;
    if (!isFinite(s) || s < 0) s = 2;
    if (s > 3600) s = 3600;
    rec.settings.dedupMode = (m === 'window') ? 'window' : 'exact';
    rec.settings.dedupWindowSec = s;
    saveRec(rec);
  }
  /* R88：关系图标题跟随钻取筛选——有筛选显示对手方名，清除后回全部。 */
  function syncRelTitle() {
    var t = $('bzlZjRelTitle');
    if (!t) return;
    t.textContent = _relDrill ? '资金关系图（对手方：' + _relDrill + '）' : '资金关系图（全部对手方）';
  }
  function setDrill(name) {
    _relDrill = name || null;
    _lassoSet = null; renderLassoBar(); /* DMSeek ⑥：点任一节点清除圈选 */
    renderDetail();
    var bar = $('bzlZjDrill');
    if (bar) {
      if (_relDrill) {
        bar.hidden = false;
        bar.innerHTML = '';
        bar.appendChild(document.createTextNode('当前只看对手方：' + _relDrill + '　'));
        var b = mkBtn('清除筛选', 'btn sm');
        b.addEventListener('click', function () { setDrill(null); });
        bar.appendChild(b);
      } else bar.hidden = true;
    }
    syncRelTitle();
    /* R88：明细渲染完成后把横条本身滚进视口（nearest：已可见则不动；
     * behavior 用 auto，与 R86 D24 同款口径，防平滑滚动中点击移位被吞）。 */
    if (_relDrill && bar && bar.scrollIntoView) bar.scrollIntoView({ behavior: 'auto', block: 'nearest' });
  }

  function confirmSubjects(rec) {
    var names = [], seen = {};
    function add(n) { if (n && !seen[n]) { seen[n] = true; names.push(n); } }
    var tops = topRankings(rec, { topN: 30 });
    ['byIn', 'byOut', 'byCount', 'byNet'].forEach(function (k) { (tops[k] || []).forEach(function (c) { add(c.name); }); });
    buildProfiles(rec, {}).forEach(function (p) { add(p.cp); });
    return names.slice(0, 30);
  }
  function renderConfirmSection(rec) {
    var wrap = $('bzlZjConfirm');
    if (!wrap) return;
    if (isConfirmed(rec)) {
      var items = rec.confirm.items;
      var done = [];
      if (items.rel) done.push('关系分析');
      if (items.tags) done.push('卡标签分析');
      if (items.infer) done.push('资金推断');
      wrap.innerHTML = '<p class="bzl-doc-note">已确认（' + escHtml(String(rec.confirm.confirmedAt || '').slice(0, 19).replace('T', ' ')) + '）：' +
        escHtml(done.join('、') || '—') + '；重点核查对象 ' + (rec.confirm.subjects || []).length + ' 个。确认门只拦首次全量执行，阈值改动与导出不受影响。</p>';
      return;
    }
    var subjects = confirmSubjects(rec);
    var h = '<p class="bzl-doc-note" style="color:var(--ask,#c92a2a)">分析前请先确认：未勾选不得开工。确认一次即可，下次打开直接进已确认态。</p>';
    h += '<div><label><input type="checkbox" data-zj-confirm-item="rel"> 关系分析（资金关系图）</label>　' +
      '<label><input type="checkbox" data-zj-confirm-item="tags"> 卡标签分析（异常研判 R1–R9）</label>　' +
      '<label><input type="checkbox" data-zj-confirm-item="infer"> 资金推断（回流闭环 + 侦查建议）</label></div>';
    if (subjects.length) {
      h += '<div style="margin-top:6px">重点核查对象（逐个勾选）：' + subjects.map(function (n) {
        return '<label style="margin-right:10px"><input type="checkbox" data-zj-confirm-subject="' + escHtml(n) + '"> ' + escHtml(n) + '</label>';
      }).join('') + '</div>';
    } else {
      h += '<div class="bzl-doc-note">暂无对手方（先导入账单）；无重点核查对象时只须勾选分析项。</div>';
    }
    h += '<div style="margin-top:8px"><button type="button" class="btn primary" id="bzlZjConfirmStart" disabled>开始分析</button></div>';
    wrap.innerHTML = h;
  }
  function syncConfirmStart() {
    var wrap = $('bzlZjConfirm');
    var btn = $('bzlZjConfirmStart');
    if (!wrap || !btn) return;
    var ok = true;
    wrap.querySelectorAll('[data-zj-confirm-item]').forEach(function (c) { if (!c.checked) ok = false; });
    wrap.querySelectorAll('[data-zj-confirm-subject]').forEach(function (c) { if (!c.checked) ok = false; });
    btn.disabled = !ok;
  }
  function renderClues(rec) {
    var wrap = $('bzlZjClues');
    if (!wrap) return;
    var clues = (rec && rec.clues) || [];
    if (!clues.length) { wrap.innerHTML = '<div class="bzl-zj-empty">暂无线索。可用对手方表 / TOP 排行 / 异常命中 / 回流详情 / 往来任务里的“写入线索清单”写入；笔录线索由编辑器“提取线索”确认后记入。</div>'; return; }
    var h = '<p class="bzl-doc-note">线索均为待核线索，不构成认定；资金侧行“已核实”仅为标记，不写数据。C2 行确认会记入一笔交易（note 固定“笔录线索”+ 线索 id）。</p>';
    h += '<table class="bzl-zj-tbl"><thead><tr><th>来源</th><th>对手方</th><th>状态</th><th>笔数</th><th>合计（元）</th><th>首次</th><th>末次</th><th>备注</th><th>操作</th></tr></thead><tbody>';
    clues.forEach(function (c) {
      var srcs = (c.sources || [c.source]).join('、');
      var op = '';
      if (c.status === 'pending') {
        op = '<button type="button" class="btn sm" data-zj-clue-act="' + escHtml(c.id) + '" data-zj-clue-op="confirm">' + (c.source === 'c2-qa' ? '确认并记入' : '标记已核实') + '</button> ' +
          '<button type="button" class="btn sm" data-zj-clue-act="' + escHtml(c.id) + '" data-zj-clue-op="reject">驳回</button>';
      } else {
        op = '<button type="button" class="btn sm" data-zj-clue-act="' + escHtml(c.id) + '" data-zj-clue-op="pending">改回待核</button>';
      }
      var note = c.note || '';
      if (c.q) note += (note ? '；' : '') + '问：' + String(c.q).slice(0, 30);
      h += '<tr><td class="l">' + escHtml(srcs) + '</td><td class="l">' + escHtml(c.counterparty || '—') + '</td><td>' + escHtml(CLUE_STATUS_LABEL[c.status] || c.status) + '</td><td>' + (Number(c.count) || 0) + '</td><td>' + escHtml(moneyStr(c.totalAmt)) + '</td><td>' + escHtml(c.firstDate || '—') + '</td><td>' + escHtml(c.lastDate || '—') + '</td><td class="l">' + escHtml(note) + '</td><td>' + op + '</td></tr>';
    });
    h += '</tbody></table>';
    wrap.innerHTML = h;
  }
  function renderTasks(rec) {
    var wrap = $('bzlZjTasks');
    if (!wrap) return;
    var tasks = (rec && rec.tasks) || [];
    if (!tasks.length) { wrap.innerHTML = '<div class="bzl-zj-empty">暂无往来任务。填上方表单新建（上限 10 个）；对手方留空 = 与审查对象有往来的全部对手方。</div>'; return; }
    var h = '<table class="bzl-zj-tbl"><thead><tr><th>任务名</th><th>审查对象</th><th>时间窗</th><th>金额下限（元）</th><th>状态</th><th>结果摘要</th><th>操作</th></tr></thead><tbody>';
    tasks.forEach(function (t) {
      h += '<tr><td class="l">' + escHtml(t.name) + '</td><td class="l">' + escHtml(t.subjectCp || '—') + '</td><td>' + escHtml((t.startDate || '—') + ' 至 ' + (t.endDate || '—')) + '</td><td>' + escHtml(moneyStr(t.minTotalAmt)) + '</td><td>' + escHtml(t.status) + '</td><td class="l">' + escHtml(t.resultSummary || '—') + '</td>' +
        '<td><button type="button" class="btn sm" data-zj-task-run="' + escHtml(t.id) + '">执行</button> <button type="button" class="btn sm" data-zj-task-view="' + escHtml(t.id) + '">查看结果</button></td></tr>';
    });
    h += '</tbody></table>';
    wrap.innerHTML = h;
  }
  function renderTaskResult(rec, task, results) {
    var wrap = $('bzlZjTaskResult');
    if (!wrap) return;
    if (!results || !results.length) {
      wrap.innerHTML = '<div class="bzl-zj-empty">任务“' + escHtml(task.name) + '”在时间窗与金额下限内无命中对手方。</div>';
      return;
    }
    var cps = results.map(function (r) { return r.cp; });
    var g = buildRelationGraph(rec, { counterparties: cps, topN: 50 });
    var list = scopedTxns(rec, { startDate: task.startDate, endDate: task.endDate })
      .filter(function (t) { return cps.indexOf(canonicalCp(t.counterparty, rec)) >= 0; });
    var h = '<div class="bzl-zj-sec-t" style="margin-top:8px">任务“' + escHtml(task.name) + '”结果（' + escHtml(task.resultSummary || '') + '）</div>';
    h += '<p class="bzl-doc-note">结果已写入线索清单（来源 task）。明细见下表。</p>';
    h += g.svg;
    h += '<table class="bzl-zj-tbl"><thead><tr><th>对手方</th><th>笔数</th><th>流入（元）</th><th>流出（元）</th><th>合计（元）</th><th>首次</th><th>末次</th></tr></thead><tbody>';
    results.forEach(function (r) {
      h += '<tr><td class="l">' + escHtml(r.cp) + '</td><td>' + r.count + '</td><td class="in">' + escHtml(moneyStr(r.inAmt)) + '</td><td class="out">' + escHtml(moneyStr(r.outAmt)) + '</td><td>' + escHtml(moneyStr(r.totalAmt)) + '</td><td>' + escHtml(r.firstDate || '—') + '</td><td>' + escHtml(r.lastDate || '—') + '</td></tr>';
    });
    h += '</tbody></table>';
    h += '<p class="bzl-doc-note">窗内流水明细（前 50 笔）：</p>' + txnTableHtml(list, rec);
    wrap.innerHTML = h;
    if (wrap.scrollIntoView) wrap.scrollIntoView({ behavior: 'auto', block: 'nearest' });
  }
  function kindLabelOf(kind) {
    var mod = (typeof window !== 'undefined') ? window.__bzlZijinProperty : null;
    if (mod && mod.kindLabel) return mod.kindLabel(kind);
    return String(kind || '');
  }
  function renderAssets(rec) {
    var wrap = $('bzlZjAssets');
    if (!wrap) return;
    var assets = (rec && rec.assets) || [];
    if (!assets.length) { wrap.innerHTML = '<div class="bzl-zj-empty">暂无财产记录。用上方“导入财产文书”导入 8 类文书（CSV/Excel）；格式不符会明确报错。</div>'; return; }
    var byKind = {};
    assets.forEach(function (a) {
      var k = a.kind || 'unknown';
      if (!byKind[k]) byKind[k] = { kind: k, count: 0, totalC: 0 };
      byKind[k].count++;
      byKind[k].totalC += Math.round((a.amount || 0) * 100);
    });
    var h = '<p class="bzl-doc-note">按文书所载金额汇总（登记价/持有市值以文书为准）。</p>';
    h += '<table class="bzl-zj-tbl"><thead><tr><th>类别</th><th>件数</th><th>合计金额（元）</th></tr></thead><tbody>';
    Object.keys(byKind).sort().forEach(function (k) {
      var b = byKind[k];
      h += '<tr><td class="l">' + escHtml(kindLabelOf(b.kind)) + '</td><td>' + b.count + '</td><td>' + escHtml(moneyStr(b.totalC / 100)) + '</td></tr>';
    });
    h += '</tbody></table>';
    h += '<table class="bzl-zj-tbl"><thead><tr><th>类别</th><th>持有人</th><th>名称</th><th>标识</th><th>金额（元）</th><th>日期</th><th>来源文件</th></tr></thead><tbody>';
    assets.slice(0, 100).forEach(function (a) {
      h += '<tr><td class="l">' + escHtml(kindLabelOf(a.kind)) + '</td><td class="l">' + escHtml(a.holder || '—') + '</td><td class="l">' + escHtml(a.itemName || '—') + '</td><td class="l">' + escHtml(a.identifier || '—') + '</td><td>' + escHtml(moneyStr(a.amount)) + '</td><td>' + escHtml(a.acquiredDate || '—') + '</td><td class="l">' + escHtml(a.fileName || '') + (a.fileLine ? ' 第 ' + a.fileLine + ' 行' : '') + '</td></tr>';
    });
    h += '</tbody></table>';
    if (assets.length > 100) h += '<div class="bzl-doc-note">财产共 ' + assets.length + ' 条，仅显示前 100 条。</div>';
    wrap.innerHTML = h;
  }
  function cpTypeOptionsHtml(cur) {
    return CP_TYPES.map(function (t) { return '<option value="' + t + '"' + (t === cur ? ' selected' : '') + '>' + t + '</option>'; }).join('');
  }
  function showProfileCard(cp) {
    var card = $('bzlZjProfileCard');
    var rec = currentRecSync();
    if (!card || !rec || !cp) return;
    var profs = buildProfiles(rec, {});
    var p = null;
    profs.forEach(function (x) { if (x.cp === cp) p = x; });
    if (!p) { card.innerHTML = '<div class="bzl-zj-empty">未找到“' + escHtml(cp) + '”的画像（可能被当前筛选过滤）。</div>'; return; }
    var ch = p.channelStats || { cash: { count: 0, amt: 0 }, transfer: { count: 0, amt: 0 }, unknown: { count: 0, amt: 0 } };
    var tot = p.inAmt + p.outAmt;
    function pct(v) { return tot > 0 ? (v / tot * 100).toFixed(1) + '%' : '—'; }
    var h = '<div class="bzl-zj-sec-t" style="margin-top:8px">单人画像 — ' + escHtml(p.cp) + '</div>';
    h += '<p class="bzl-doc-note">总进 ' + escHtml(moneyStr(p.inAmt)) + ' 元（' + p.inCount + ' 笔） · 总出 ' + escHtml(moneyStr(p.outAmt)) + ' 元（' + p.outCount + ' 笔） · 净额 ' + escHtml(moneyStr(p.netAmt)) + ' 元。特征：' + escHtml(p.tags.join('、') || '无') + '；深夜占比 ' + p.nightPct + '%' + (p.nightHit ? '（提示）' : '') + '；高频时段 ' + (p.peakHour >= 0 ? p.peakHour + ' 点（' + p.peakCount + ' 笔）' : '—') + '。</p>';
    h += '<p>人员类型：<select data-zj-cptype-sel="' + escHtml(p.cp) + '">' + cpTypeOptionsHtml(p.cpType || '未知') + '</select>（手动标注；辨认库无职业字段，不自动预填）</p>';
    h += '<p class="bzl-doc-note">现金/转账占比（按交易方式列原文；其余为未知）：现金 ' + ch.cash.count + ' 笔 ' + escHtml(moneyStr(ch.cash.amt)) + ' 元（' + pct(ch.cash.amt) + '） · 转账 ' + ch.transfer.count + ' 笔 ' + escHtml(moneyStr(ch.transfer.amt)) + ' 元（' + pct(ch.transfer.amt) + '） · 未知 ' + ch.unknown.count + ' 笔 ' + escHtml(moneyStr(ch.unknown.amt)) + ' 元（' + pct(ch.unknown.amt) + '）。</p>';
    if ((p.byMonth || []).length) {
      h += '<table class="bzl-zj-tbl"><thead><tr><th>月份</th><th>流入（元）</th><th>流出（元）</th><th>笔数</th></tr></thead><tbody>';
      p.byMonth.forEach(function (m) {
        h += '<tr><td>' + escHtml(m.month) + '</td><td class="in">' + escHtml(moneyStr(m.inAmt)) + '</td><td class="out">' + escHtml(moneyStr(m.outAmt)) + '</td><td>' + m.count + '</td></tr>';
      });
      h += '</tbody></table>';
    }
    card.innerHTML = h;
    if (card.scrollIntoView) card.scrollIntoView({ behavior: 'auto', block: 'nearest' });
  }
  function setLasso(names) {
    _lassoSet = (names || []).slice();
    _relDrill = null;
    renderDetail();
    renderLassoBar();
    return _lassoSet;
  }
  function clearLasso() { _lassoSet = null; renderLassoBar(); }
  function getLasso() { return _lassoSet ? _lassoSet.slice() : null; }
  function renderLassoBar() {
    var bar = $('bzlZjLassoBar');
    if (!bar) return;
    if (!_lassoSet || !_lassoSet.length) { bar.hidden = true; bar.innerHTML = ''; return; }
    bar.hidden = false;
    bar.innerHTML = '';
    bar.appendChild(document.createTextNode('圈选 ' + _lassoSet.length + ' 个对手方（已扩到全部对手方，不受 TopN 限制）：' + _lassoSet.slice(0, 10).join('、') + (_lassoSet.length > 10 ? '…' : '') + '　点任一节点清除圈选。'));
    var c = mkBtn('清除圈选', 'btn sm');
    c.setAttribute('data-zj-lasso', 'clear');
    bar.appendChild(c);
    var e = mkBtn('导出圈选明细', 'btn sm');
    e.setAttribute('data-zj-lasso', 'export');
    bar.appendChild(e);
  }
  function applyLassoBox(box) {
    var rec = currentRecSync();
    var svgEl = $('bzlZjRelSvg') && $('bzlZjRelSvg').querySelector('svg');
    if (!rec || !svgEl || !_curGraph || !_curGraph.geom) return;
    var r = svgEl.getBoundingClientRect();
    if (!r.width || !r.height) return;
    var sx = _curGraph.width / r.width, sy = _curGraph.height / r.height;
    var x0 = (box.x0 - r.left) * sx, y0 = (box.y0 - r.top) * sy;
    var x1 = (box.x1 - r.left) * sx, y1 = (box.y1 - r.top) * sy;
    var names = [];
    _curGraph.geom.forEach(function (g) {
      var overlap = g.x < x1 && (g.x + g.w) > x0 && g.y < y1 && (g.y + g.h) > y0;
      if (overlap && names.indexOf(g.name) < 0) names.push(g.name);
    });
    if (!names.length) { toast('圈选范围内没有对手方节点'); return; }
    _lassoSet = names;
    _relDrill = null;
    renderDetail();
    renderLassoBar();
  }
  function renderAll(focusUpstream) {
    var rec = currentRecSync();
    if (!rec) {
      getRec(_currentId).then(function (r) { if (r) renderAll(); });
      return;
    }
    var thIn = $('bzlZjThresholdIn');
    if (thIn && document.activeElement !== thIn) thIn.value = String(rec.threshold);
    var sIn = $('bzlZjStartIn');
    if (sIn && document.activeElement !== sIn) sIn.value = rec.analysisStart || '';
    var eIn = $('bzlZjEndIn');
    if (eIn && document.activeElement !== eIn) eIn.value = rec.analysisEnd || '';
    var dm = $('bzlZjDedupMode');
    if (dm) dm.value = rec.settings.dedupMode;
    var ds = $('bzlZjDedupSec');
    if (ds && document.activeElement !== ds) ds.value = String(rec.settings.dedupWindowSec);
    var cw = $('bzlZjChainWin');
    if (cw && document.activeElement !== cw) cw.value = String(rec.settings.chainWindowH);
    var cl = $('bzlZjChainLayers');
    if (cl && document.activeElement !== cl) cl.value = String(rec.settings.chainMaxLayers);
    var cr = $('bzlZjChainRatio');
    if (cr && document.activeElement !== cr) cr.value = String(rec.settings.chainRatio);
    var titleH = $('bzlZjTitle');
    if (titleH) titleH.textContent = '资金分析' + (displayName(rec) ? ' — ' + displayName(rec) : '');
    var acctSel = $('bzlZjAcctSel');
    if (acctSel) {
      var accts = [];
      (rec.txns || []).forEach(function (t) { var a = String(t.account || '').trim(); if (a && accts.indexOf(a) < 0) accts.push(a); });
      var curAcct = rec.acctFilter || '';
      acctSel.innerHTML = '';
      var o0 = document.createElement('option'); o0.value = ''; o0.textContent = '全部账号'; acctSel.appendChild(o0);
      accts.forEach(function (a) { var o = document.createElement('option'); o.value = a; o.textContent = a; acctSel.appendChild(o); });
      acctSel.value = curAcct;
    }
    var closeIn = $('bzlZjCloseIn');
    if (closeIn && document.activeElement !== closeIn) closeIn.value = rec.closeDate || '';
    var aliasIn = $('bzlZjAliasIn');
    if (aliasIn && document.activeElement !== aliasIn) aliasIn.value = aliasesToText(rec.aliases || []);
    renderConfirmSection(rec); /* DMSeek ① */
    renderAnomSections(rec); /* R89-ZJ-RENDERALL */
    var st = analyze(rec, { onlyBig: _onlyBig }); /* R93 AU-M6：对手方表/卡片经 analyze 的 opts 跟随“只看大额”；导出不走 renderAll，保持全量 */
    renderCards(st);
    var flow = $('bzlZjFlow');
    if (flow) flow.innerHTML = buildFlowSvg(rec, st);
    renderRelGraph();
    renderChainStart(rec, st);
    renderTop();
    renderCp(st);
    renderDetail();
    renderSources(rec);
    renderAccountPeople(rec);
    renderImportReport(rec);
    renderQc(rec);
    renderClues(rec); renderTasks(rec); renderAssets(rec); renderLassoBar();
    renderSavedTraces(rec);
    refreshUpstreamPanel(rec, focusUpstream);
  }
  function renderCards(st) {
    var cards = $('bzlZjCards');
    if (!cards) return;
    var defs = [
      ['总流入', moneyStr(st.totalIn) + ' 元', st.inCount + ' 笔'],
      ['总流出', moneyStr(st.totalOut) + ' 元', st.outCount + ' 笔'],
      ['净额', moneyStr(st.net) + ' 元', st.net > 0 ? '流入大于流出' : (st.net < 0 ? '流出大于流入' : '收支平衡')],
      ['交易笔数', String(st.count) + ' 笔', ''],
      ['大额笔数', String(st.bigCount) + ' 笔', '单笔 ≥ 阈值'],
      ['大额金额', moneyStr(st.bigTotal) + ' 元', '单笔 ≥ 阈值']
    ];
    var h = '';
    defs.forEach(function (d) {
      h += '<div class="bzl-zj-card"><div class="bzl-zj-card-k">' + escHtml(d[0]) + '</div>' +
        '<div class="bzl-zj-card-v">' + escHtml(d[1]) + '</div>' +
        '<div class="bzl-zj-card-s">' + escHtml(d[2]) + '</div></div>';
    });
    cards.innerHTML = h;
  }
  function renderCp(st) {
    var wrap = $('bzlZjCp');
    if (!wrap) return;
    var rows = st.counterparties.slice(0, 50);
    if (!rows.length) { wrap.innerHTML = '<div class="bzl-zj-empty">暂无对手方数据。</div>'; return; }
    var _cpTypes = (currentRecSync() || {}).cpTypes || {};
    var h = '<table class="bzl-zj-tbl"><thead><tr><th>对手方</th><th>收入笔数</th><th>收入金额（元）</th><th>支出笔数</th><th>支出金额（元）</th><th>净额（元）</th><th>人员类型</th><th>操作</th></tr></thead><tbody>';
    rows.forEach(function (c) {
      h += '<tr><td class="l">' + escHtml(c.name) + '</td><td>' + c.inCount + '</td><td class="in">' +
        escHtml(moneyStr(c.inAmt)) + '</td><td>' + c.outCount + '</td><td class="out">' +
        escHtml(moneyStr(c.outAmt)) + '</td><td>' + escHtml(moneyStr(c.net)) + '</td>' +
        '<td><select data-zj-cptype="' + escHtml(c.name) + '">' + cpTypeOptionsHtml(_cpTypes[c.name] || '未知') + '</select></td>' +
        '<td><button type="button" class="btn sm" data-zj-clue-cp="' + escHtml(c.name) + '">写入线索清单</button></td></tr>';
    });
    h += '</tbody></table>';
    if (st.counterparties.length > 50)
      h += '<div class="bzl-doc-note">对手方共 ' + st.counterparties.length + ' 个，仅显示前 50 个。</div>';
    wrap.innerHTML = h;
  }
  function renderDetail() {
    var wrap = $('bzlZjDetail');
    if (!wrap) return;
    var rec = currentRecSync();
    if (!rec) { wrap.innerHTML = ''; _detailRows = []; return; }
    var rows = scopedTxns(rec, { onlyBig: _onlyBig }).slice().sort(function (a, b) { /* R89-ZJ-RENDERDETAIL / R93 AU-M6：大额过滤已进 scopedTxns */
      if (a.date !== b.date) return String(b.date) < String(a.date) ? -1 : 1;
      return b.amount - a.amount;
    });
    if (_lassoSet && _lassoSet.length) rows = rows.filter(function (t) { return _lassoSet.indexOf(canonicalCp(t.counterparty, rec)) >= 0; });
    else if (_relDrill) rows = rows.filter(function (t) { return canonicalCp(t.counterparty, rec) === _relDrill; });
    if (!rows.length) {
      wrap.innerHTML = '<div class="bzl-zj-empty">' +
        ((_lassoSet && _lassoSet.length) ? '圈选的对手方没有交易。' : (_relDrill ? '该对手方没有交易。' : (_onlyBig ? '没有达到大额阈值的交易。' : '暂无交易明细，先导入账单。'))) + '</div>';
      _detailRows = [];
      return;
    }
    var shown = rows.slice(0, 500);
    _detailRows = shown;
    var h = '<div class="bzl-zj-sec-t">' +
      '<button type="button" class="btn sm" data-zj-start-batch="upstream">批量查上游</button> ' +
      '<button type="button" class="btn sm" data-zj-start-batch="downstream">批量查下游</button></div>' +
      '<table class="bzl-zj-tbl"><thead><tr><th>选中</th><th>日期</th><th>交易对方</th><th>收支</th><th>金额（元）</th><th>来源文件</th><th>备注</th><th>操作</th></tr></thead><tbody>';
    shown.forEach(function (t, i) {
      var big = t.amount >= rec.threshold;
      var tr = traceTxn(rec, t);
      var srcTxt = tr.fileName ? (tr.fileName + (tr.fileLine ? ' 第 ' + tr.fileLine + ' 行' : '')) : sourceLabel(rec, t.source);
      h += '<tr' + (big ? ' class="bzl-zj-big"' : '') + '><td><input type="checkbox" data-zj-select-root="' + i +
        '" aria-label="选择第 ' + (i + 1) + ' 笔流水"></td><td>' + escHtml(t.date || '（无日期）') + (t.time ? ' ' + escHtml(t.time) : '') + '</td>' +
        '<td class="l">' + escHtml(t.counterparty || '（未注明）') + '</td>' +
        '<td class="' + (t.dir === 'in' ? 'in' : 'out') + '">' + (t.dir === 'in' ? '收入' : '支出') + (big ? ' · 大额' : '') + '</td>' +
        '<td class="' + (t.dir === 'in' ? 'in' : 'out') + '">' + escHtml(moneyStr(t.amount)) + '</td>' +
        '<td class="l">' + escHtml(srcTxt) + '</td>' +
        '<td class="l">' + escHtml(t.note || '') + '</td>' +
        '<td><button type="button" class="btn sm" data-zj-upstream="' + i + '">查上游</button> ' +
        '<button type="button" class="btn sm" data-zj-downstream="' + i + '">查下游</button> ' +
        (big ? '<button type="button" class="btn sm" data-zj-trace="' + i + '">追踪</button>' : '') + '</td></tr>';
    });
    h += '</tbody></table>';
    if (rows.length > 500)
      h += '<div class="bzl-doc-note">共 ' + rows.length + ' 笔，仅显示前 500 笔；完整数据在导出报告中有前 200 笔明细。</div>';
    wrap.innerHTML = h;
  }
  function clearUpstreamPanel() {
    _upstreamQuery = null;
    var panel = $('bzlZjUpstream');
    if (panel) { panel.hidden = true; panel.innerHTML = ''; }
  }
  function traceQueryOptions(direction) {
    var windowInput = $('bzlZjChainWin'), layersInput = $('bzlZjChainLayers');
    var options = { direction: direction === 'downstream' ? 'downstream' : 'upstream', selections: new Map() };
    if (windowInput && windowInput.value) options.chainWindowH = windowInput.value;
    if (layersInput && layersInput.value) options.chainMaxLayers = layersInput.value;
    return options;
  }
  function startUpstreamQuery(rec, txn, direction) {
    if (!rec || !txn) return;
    _upstreamQuery = { recId: rec.id, startKey: upstreamTxnKey(txn), options: traceQueryOptions(direction) };
    refreshUpstreamPanel(rec, true);
  }
  var traceBatchRunning = false;
  async function startTraceBatch(rec, roots, direction) {
    if (!rec || traceBatchRunning || _importBusy) return;
    if (!roots.length) { toast('请先勾选需要追查的流水。'); return; }
    var panel = $('bzlZjUpstream');
    if (!panel) return;
    clearUpstreamPanel();
    var options = traceQueryOptions(direction);
    var batchId = uid('trace-batch');
    var cancelled = false;
    var status = el('p', 'bzl-doc-note');
    status.setAttribute('role', 'status');
    var cancel = mkBtn('取消批量追查', 'btn sm');
    cancel.addEventListener('click', function () { cancelled = true; });
    panel.appendChild(status);
    panel.appendChild(cancel);
    panel.hidden = false;
    panel.scrollIntoView({ block: 'nearest' });
    traceBatchRunning = true;
    try {
      var index = indexTraceAccounts(rec);
      var completed = [], stops = new Map(), common = new Map(), processed = new Set();
      for (var i = 0; i < roots.length; i++) {
        status.textContent = '正在追查 ' + (i + 1) + ' / ' + roots.length + ' 笔';
        await new Promise(function (resolve) { setTimeout(resolve, 0); });
        if (cancelled || panel.hidden || currentRecSync() !== rec) {
          cancelled = true;
          return;
        }
        var root = roots[i];
        var rootKey = upstreamTxnKey(root);
        var result = traceTransfer(rec, root, options, index);
        var rootPair = result.steps[0].pair;
        var mirror = ['reference', 'time'].includes(rootPair.status) ? rootPair.matches[0] : null;
        var mirrorKey = mirror && upstreamTxnKey(mirror);
        if (processed.has(rootKey) || (mirrorKey && processed.has(mirrorKey))) continue;
        processed.add(rootKey);
        if (mirrorKey) processed.add(mirrorKey);
        var snapshot = snapshotUpstream(rec, { startKey: rootKey, options: options }, result, upstreamStopText(result));
        snapshot.batchId = batchId;
        completed.push(snapshot);
        stops.set(result.stop, { label: upstreamStopText(Object.assign({}, result, { account: '待查账户', windowStart: null })),
          count: (stops.get(result.stop) || { count: 0 }).count + 1 });
        var accounts = new Set();
        result.steps.forEach(function (step) {
          if (step.payer) accounts.add(step.payer);
          if (step.receiver) accounts.add(step.receiver);
        });
        accounts.forEach(function (account) { common.set(account, (common.get(account) || 0) + 1); });
      }
      cancel.disabled = true;
      var current = currentRecSync();
      if (current !== rec || panel.hidden) { cancelled = true; return; }
      var saved = await saveRec(Object.assign({}, current, { upstreamTraces: completed.concat(current.upstreamTraces || []) }), true);
      var active = currentRecSync();
      if (!saved || !active || active.id !== rec.id) return;
      renderSavedTraces(saved);
      status.textContent = '已保存 ' + completed.length + ' 条追查链。' +
        (completed.length < roots.length ? ' 已合并重复选择及完成双边核对的同一转账。' : '');
      stops.forEach(function (item) { panel.appendChild(el('p', 'bzl-doc-note', item.count + ' 条 · ' + item.label)); });
      Array.from(common).filter(function (item) { return item[1] > 1; }).sort(function (a, b) { return b[1] - a[1]; })
        .slice(0, 20).forEach(function (item) {
          panel.appendChild(el('p', 'bzl-doc-note', item[0] + ' 出现在 ' + item[1] + ' 条路径中'));
        });
    } catch (error) {
      toast('批量追查失败：' + (error.message || String(error)));
    } finally {
      traceBatchRunning = false;
      cancel.remove();
      if (cancelled && status.isConnected) status.textContent = '批量追查已取消，未保存本批结果。';
    }
  }
  function upstreamStopText(result) {
    var downstream = result.direction === 'downstream';
    var description = {
      'missing-counterparty': downstream ? '这条支出缺少可核对的完整收款账号。' : '这条入账缺少可核对的完整付款账号。',
      'missing-owner': '需要填写当前流水所属账单的完整归属账号。',
      'missing-statement': '缺少账号 ' + result.account + ' 的已标注账单。',
      'revisited-account': '链路再次经过账号 ' + result.account + '，请核查是否回流。',
      'missing-time': '当前流水缺少准确日期或时间。',
      'missing-amount': '当前流水金额无效。',
      'depth-limit': '已到当前追踪层数上限。',
      'no-match': downstream ? '时间窗口内未找到后续同额支出。' : '时间窗口内未找到较早的同额入账。',
      'ambiguous': '存在多笔或组合候选，或同额流水时间不完整。'
    }[result.stop] || '';
    if (['missing-statement', 'no-match'].indexOf(result.stop) >= 0 &&
        result.windowStart !== null && result.windowEnd !== null) {
      function displayTime(ms) { return new Date(ms).toISOString().slice(0, 16).replace('T', ' '); }
      description += ' 建议核对 ' + result.account + ' 在 ' + displayTime(result.windowStart) + ' 至 ' + displayTime(result.windowEnd) + ' 的账单。';
    }
    return description;
  }
  function provenanceLine(ref) {
    if (!ref || !ref.fileName) return '未记录原始文件';
    return ref.fileName + (ref.sheet ? ' · ' + ref.sheet : '') + (ref.fileLine ? ' 第 ' + ref.fileLine + ' 行' : '');
  }
  function sourceRowHtml(location, txn) {
    if (!txn.originalFields || !txn.originalFields.length) return escHtml(location);
    return '<details><summary>' + escHtml(location) + '</summary>' +
      txn.originalFields.map(function (field) {
        return '<div>' + (field[0] ? '<strong>' + escHtml(field[0]) + '</strong> ' : '') + escHtml(field[1]) + '</div>';
      }).join('') + '</details>';
  }
  function reviewedCents(value) {
    var text = String(value == null ? '' : value).trim();
    if (!/^[0-9]{1,12}(?:[.][0-9]{1,2})?$/.test(text)) return null;
    return Math.round(Number(text) * 100);
  }

  function traceAllocation(query, result) {
    var victim = String(query.victim || '').trim();
    var payer = String(query.actualPayer || '').trim();
    var root = result.steps[0];
    var rootCents = Math.round(root.txn.amount * 100);
    var attributedCents = reviewedCents(query.attributedAmount);
    var refundCents = reviewedCents(query.refundAmount);
    if (query.attributedAmount && attributedCents === null) throw new Error('已核归属金额请输入非负金额，最多两位小数。');
    if (query.refundAmount && refundCents === null) throw new Error('已退款金额请输入非负金额，最多两位小数。');
    if (attributedCents > rootCents || refundCents > rootCents) throw new Error('已核归属和退款金额均不能超过起点流水金额。');
    if ((payer || attributedCents > 0 || refundCents > 0) && !String(query.reviewNote || '').trim()) {
      throw new Error('登记已核出资人、归属或退款金额时，请在复核意见中写明材料依据。');
    }
    var key = upstreamTxnKey(root.txn);
    var mirror = ['reference', 'time'].includes(root.pair.status) ? root.pair.matches[0] : null;
    return {
      key: mirror ? [key, upstreamTxnKey(mirror)].sort()[0] : key, victim: victim, actualPayer: payer,
      attributedCents: attributedCents || 0, refundCents: refundCents || 0, unallocatedCents: rootCents - (attributedCents || 0)
    };
  }

  function victimLedger(traces) {
    var payments = new Map(), unverified = [];
    traces.forEach(function (trace) {
      var allocation = trace.allocation;
      if (!allocation || !allocation.victim || !trace.amounts || !allocation.key) return;
      var payment = payments.get(allocation.key);
      if (!payment) payments.set(allocation.key, { trace: trace, conflicts: [] });
      else {
        var original = payment.trace.allocation;
        if (original.victim !== allocation.victim || original.refundCents !== allocation.refundCents ||
            payment.trace.amounts.rootCents !== trace.amounts.rootCents) payment.conflicts.push(trace);
      }
    });
    var victims = new Map();
    payments.forEach(function (payment) {
      if (payment.conflicts.length) { unverified.push(payment.trace); return; }
      var trace = payment.trace, allocation = trace.allocation, name = allocation.victim;
      if (!victims.has(name)) victims.set(name, { name: name, roots: [], total: 0, refunded: 0 });
      var row = victims.get(name);
      row.roots.push(trace);
      row.total += trace.amounts.rootCents;
      row.refunded += allocation.refundCents;
    });
    return { victims: Array.from(victims.values()), conflicts: unverified };
  }

  function snapshotUpstream(rec, query, result, description) {
    var rows = [];
    function append(label, txn, payer, receiver, pair) {
      rows.push([label, txn.date + ' ' + txn.time, txn.dir === 'in' ? '入账' : '支出',
        Number(txn.amount).toFixed(2), payer, receiver, txn.counterparty, txn.reference,
        provenanceLine(traceTxn(rec, txn)), txn.note,
        pair ? pair.matches.map(function (mirror) { return provenanceLine(traceTxn(rec, mirror)); }).join(' / ') : '',
        (txn.originalFields || []).map(function (field) { return field.join(' '); }).join('\n').slice(0, 32000)]);
    }
    var downstream = result.direction === 'downstream';
    result.steps.forEach(function (step, index) {
      append(index ? (step.picked ? '手动选中，待核' : (downstream ? '下游，待核' : '上游，待核')) : '起点',
        step.txn, step.payer, step.receiver, step.pair);
    });
    function appendCandidate(txn, pair, label) {
      var other = upstreamAccount(txn.account);
      append(label, txn, downstream ? result.account : other, downstream ? other : result.account, pair);
    }
    result.candidates.forEach(function (candidate, index) {
      appendCandidate(candidate, result.candidatePairs[index], '同额候选，待核');
    });
    result.incompleteCandidates.forEach(function (candidate, index) {
      appendCandidate(candidate, result.incompletePairs[index], '时间待核');
    });
    result.combinations.forEach(function (group, index) {
      group.txns.forEach(function (txn) {
        var other = upstreamAccount(txn.account);
        append(group.type + ' ' + (index + 1) + '，待核', txn, txn.dir === 'in' ? other : result.account,
          txn.dir === 'in' ? result.account : other);
      });
    });
    var root = result.steps[0].txn;
    var savedAt = new Date().toISOString();
    var prior = (rec.upstreamTraces || []).find(function (trace) { return trace.id === query.savedId; });
    var revisions = prior && Array.isArray(prior.revisions) ? prior.revisions.slice(0, 19) : [];
    if (prior) {
      revisions.unshift({ savedAt: prior.savedAt, reviewStatus: prior.reviewStatus, reviewNote: prior.reviewNote,
        caption: prior.caption, description: prior.description, allocation: prior.allocation });
    }
    var clue = (rec.clues || []).find(function (item) {
      return item.id === query.clueId && item.caseId === rec.caseId && item.source === 'c2-qa';
    });
    return {
      id: query.savedId || uid('trace'), startKey: query.startKey, savedAt: savedAt,
      resultKey: traceResultKey(result), revisions: revisions,
      name: [root.date, root.time, root.counterparty, moneyStr(root.amount)].filter(Boolean).join(' '),
      direction: result.direction, amounts: traceAmounts(result), windowH: result.windowH, maxLayers: result.maxLayers,
      caption: String(query.caption || '').trim(), reviewNote: String(query.reviewNote || '').trim(),
      allocation: traceAllocation(query, result),
      reviewStatus: ['reviewed', 'materials'].includes(query.reviewStatus) ? query.reviewStatus : 'pending',
      clueId: clue ? clue.id : '', clueText: clue ? [clue.docName, '问答 ' + (clue.qaIndex + 1), clue.a || clue.note].filter(Boolean).join(' · ') : '',
      selections: Array.from(query.options.selections), description: description, rows: rows
    };
  }
  var TRACE_REVIEW_LABELS = { pending: '待复核', reviewed: '已复核', materials: '需补材料' };
  function exportUpstreamTrace(saved) {
    var lines = [['资金追查核查表', saved.name], ['保存时间', saved.savedAt], ['停止位置及补查建议', saved.description],
      ['追查参数', (saved.direction === 'downstream' ? '后 ' : '前 ') + saved.windowH + ' 小时 / ' + saved.maxLayers + ' 层'],
      ['复核状态', TRACE_REVIEW_LABELS[saved.reviewStatus] || TRACE_REVIEW_LABELS.pending],
      ['复核意见', saved.reviewNote || ''], ['关联笔录线索', saved.clueText || ''],
      ['复核版本记录', (saved.revisions || []).map(function (item) {
        return [item.savedAt, TRACE_REVIEW_LABELS[item.reviewStatus] || TRACE_REVIEW_LABELS.pending, item.reviewNote || ''].join(' · ');
      }).join(' / ').slice(0, 32000)],
      ['被害人登记编号', saved.allocation ? saved.allocation.victim : ''],
      ['经材料核实的出资人', saved.allocation ? saved.allocation.actualPayer : ''],
      ['起点金额中已核归属（人工登记）', saved.allocation ? saved.allocation.attributedCents / 100 : ''],
      ['起点金额中待核归属', saved.allocation ? saved.allocation.unallocatedCents / 100 : ''],
      ['已退款（人工登记）', saved.allocation ? saved.allocation.refundCents / 100 : ''],
      ['起点流水金额', saved.amounts ? saved.amounts.rootCents / 100 : ''],
      ['当前路径交易合计（各跳，排除双边重复）', saved.amounts ? saved.amounts.pathCents / 100 : ''],
      ['记录', '时间', '方向', '金额', '付款账号', '收款账号', '对手方', '流水号', '原始位置', '备注', '对侧账单位置', '导入原始字段']].concat(saved.rows);
    exportTraceSheet(lines, '资金追查', '资金追查核查表-' + saved.savedAt.slice(0, 10));
  }
  function exportTraceSheet(lines, sheetName, filename) {
    exportTraceWorkbook([[sheetName, lines]], filename);
  }
  function exportTraceWorkbook(sheets, filename) {
    var xlsx = window.XLSX;
    if (!xlsx) { toast('Excel 模块未加载，无法导出。'); return; }
    try {
      var wb = xlsx.utils.book_new();
      sheets.forEach(function (sheet) {
        xlsx.utils.book_append_sheet(wb, xlsx.utils.aoa_to_sheet(sheet[1]), sheet[0]);
      });
      var data = xlsx.write(wb, { bookType: 'xlsx', type: 'array' });
      saveBlobNative(new Blob([data], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
        filename + '.xlsx', 'Excel 工作簿', 'xlsx');
    } catch (error) { toast('核查表导出失败。'); }
  }
  function exportTraceHandoff(rec) {
    var traceRows = [['编号', '追查名称', '方向', '保存时间', '窗口（小时）', '层数上限', '起点（元）', '逐跳合计（元）',
      '复核状态', '停止位置及补查建议', '复核意见', '关联笔录线索']];
    var detail = [['编号', '记录', '时间', '方向', '金额', '付款账号', '收款账号',
      '对手方', '流水号', '原始位置', '备注', '对侧账单位置', '导入原始字段']];
    var index = [['原始文件', '工作表', '账单归属账号', '导入时间', '哈希', '流水笔数']];
    (rec.sources || []).forEach(function (source) {
      index.push([source.fileName, source.sheet, source.ownerAccount, source.importedAt, source.fileHash, source.count]);
    });
    (rec.upstreamTraces || []).forEach(function (trace, i) {
      var indexNo = i + 1;
      traceRows.push([indexNo, trace.caption || trace.name, trace.direction === 'downstream' ? '下游' : '上游',
        trace.savedAt, trace.windowH, trace.maxLayers, trace.amounts ? trace.amounts.rootCents / 100 : '',
        trace.amounts ? trace.amounts.pathCents / 100 : '', TRACE_REVIEW_LABELS[trace.reviewStatus] || TRACE_REVIEW_LABELS.pending,
        trace.description, trace.reviewNote || '', trace.clueText || '']);
      trace.rows.forEach(function (row) { detail.push([indexNo].concat(row)); });
    });
    var basis = [['起点流水', '原始所选交易金额'], ['逐跳合计', '路径各跳的交易金额相加，排除双边重复'],
      ['待核承接', '转账前后资金是否为同一笔，须结合余额和其他材料复核'],
      ['工作簿内容', '包含追查记录、明细及账单索引；按索引随案移交原始账单']];
    exportTraceWorkbook([['计算口径', basis], ['追查列表', traceRows], ['追查明细', detail], ['账单索引', index]],
      '资金追查移交-' + new Date().toISOString().slice(0, 10));
  }

  function calculateRefundScenario(victims, availableCents) {
    var outstanding = victims.reduce(function (sum, item) { return sum + item.total - item.refunded; }, 0);
    var distributable = Math.min(availableCents, outstanding);
    if (!outstanding) return victims.map(function (item) { return { name: item.name, pending: 0, allocation: 0 }; });
    var denominator = BigInt(outstanding);
    var shares = victims.map(function (item, index) {
      var pending = item.total - item.refunded;
      var product = BigInt(pending) * BigInt(distributable);
      return { name: item.name, pending: pending, allocation: Number(product / denominator), remainder: product % denominator, index: index };
    });
    var leftover = distributable - shares.reduce(function (sum, share) { return sum + share.allocation; }, 0);
    shares.slice().sort(function (a, b) {
      if (a.remainder === b.remainder) return a.index - b.index;
      return a.remainder > b.remainder ? -1 : 1;
    }).slice(0, leftover).forEach(function (share) { share.allocation++; });
    return shares.map(function (share) { return { name: share.name, pending: share.pending, allocation: share.allocation }; });
  }

  function renderVictimLedger(ledger) {
    var details = el('details');
    details.appendChild(el('summary', null, '被害人汇款台账（' + ledger.victims.length + ' 人）'));
    var table = el('table', 'bzl-zj-tbl');
    table.innerHTML = '<thead><tr><th>被害人编号</th><th>汇款原始流水</th><th>登记汇款</th>' +
      '<th>已退款</th><th>汇款减已退款</th></tr></thead><tbody></tbody>';
    var body = table.querySelector('tbody');
    var rows = [['被害人编号', '原始流水位置', '起点付款账户', '起点收款账户', '原始汇款', '已退款', '汇款减已退款', '停止位置及补查建议']];
    ledger.victims.forEach(function (item) {
      var row = el('tr');
      [item.name, item.roots.length + ' 笔', moneyStr(item.total / 100), moneyStr(item.refunded / 100),
        moneyStr((item.total - item.refunded) / 100)].forEach(function (value) {
        row.appendChild(el('td', null, value));
      });
      body.appendChild(row);
      item.roots.forEach(function (root) {
        var initial = root.rows[0] || [];
        rows.push([item.name, initial[8] || '', initial[4] || '', initial[5] || '', root.amounts.rootCents / 100,
          root.allocation.refundCents / 100, (root.amounts.rootCents - root.allocation.refundCents) / 100, root.description]);
      });
    });
    details.appendChild(table);
    if (ledger.conflicts.length) {
      details.appendChild(el('p', 'bzl-doc-note', ledger.conflicts.length + ' 笔登记有冲突，复核前未汇入合计。'));
      ledger.conflicts.forEach(function (trace) {
        details.appendChild(el('p', 'bzl-doc-note', '待核对 · ' + (trace.caption || trace.name)));
        rows.push(['登记冲突 · 待核对', (trace.rows[0] || [])[8] || '']);
      });
    }
    var download = mkBtn('导出汇款台账', 'btn sm');
    download.addEventListener('click', function () {
      exportTraceSheet(rows, '被害人汇款台账', '被害人汇款台账-' + new Date().toISOString().slice(0, 10));
    });
    details.appendChild(download);
    if (ledger.victims.length) {
      var scenario = el('div', 'bzl-doc-note');
      scenario.innerHTML = '<p><label>测算可用金额 <input data-zj-refund-budget inputmode="decimal"></label> ' +
        '<button type="button" class="btn sm" data-zj-refund-preview>按未退款金额比例试算</button></p>' +
        '<div data-zj-refund-result aria-live="polite"></div>';
      var budget = scenario.querySelector('[data-zj-refund-budget]');
      var output = scenario.querySelector('[data-zj-refund-result]');
      scenario.querySelector('[data-zj-refund-preview]').addEventListener('click', function () {
        var cents = reviewedCents(budget.value);
        output.replaceChildren();
        if (cents === null) { output.textContent = '请输入非负金额，最多两位小数。'; return; }
        var results = calculateRefundScenario(ledger.victims, cents);
        output.appendChild(el('p', null, '本表为比例试算。以台账中的汇款减已退款为基数，登记冲突待复核。'));
        results.forEach(function (item) {
          output.appendChild(el('div', null, item.name + ' · 未退款 ' + moneyStr(item.pending / 100) +
            ' 元 · 本次试算 ' + moneyStr(item.allocation / 100) + ' 元'));
        });
        var downloadScenario = mkBtn('导出比例试算', 'btn sm');
        downloadScenario.addEventListener('click', function () {
          var rows = [['可用金额', cents / 100], ['测算依据', '按未退款金额比例分配，保留分位'],
            ['被害人编号', '未退款金额', '试算分配金额']].concat(results.map(function (item) {
            return [item.name, item.pending / 100, item.allocation / 100];
          }));
          exportTraceSheet(rows, '比例试算', '返还比例试算-' + new Date().toISOString().slice(0, 10));
        });
        output.appendChild(downloadScenario);
      });
      details.appendChild(scenario);
    }
    return details;
  }

  function renderSavedTraces(rec) {
    var host = $('bzlZjSavedTraces');
    if (!host) return;
    host.innerHTML = '';
    if (!rec.upstreamTraces || !rec.upstreamTraces.length) return;
    var details = el('details');
    details.appendChild(el('summary', null, '已保存的追查链（' + rec.upstreamTraces.length + '）'));
    rec.upstreamTraces.forEach(function (saved) {
      var row = el('div', 'bzl-zj-sec-t', (saved.direction === 'downstream' ? '下游 · ' : '上游 · ') + (saved.caption || saved.name || '追查链') +
        ' · ' + (TRACE_REVIEW_LABELS[saved.reviewStatus] || TRACE_REVIEW_LABELS.pending));
      var resume = mkBtn('继续追查', 'btn sm');
      resume.addEventListener('click', function () {
        var active = currentRecSync();
        if (!active || active.id !== rec.id) return;
        if (!active.txns.some(function (txn) { return upstreamTxnKey(txn) === saved.startKey; })) {
          toast('原始流水已移除，仍可导出原来保存的核查表。');
          return;
        }
        var allocation = saved.allocation || {};
        _upstreamQuery = { recId: rec.id, startKey: saved.startKey, savedId: saved.id,
          victim: allocation.victim, actualPayer: allocation.actualPayer,
          attributedAmount: allocation.attributedCents ? (allocation.attributedCents / 100).toFixed(2) : '',
          refundAmount: allocation.refundCents ? (allocation.refundCents / 100).toFixed(2) : '',
          caption: saved.caption, reviewNote: saved.reviewNote, reviewStatus: saved.reviewStatus, clueId: saved.clueId,
          lastResultKey: saved.resultKey,
          options: {
          direction: saved.direction, chainWindowH: saved.windowH, chainMaxLayers: saved.maxLayers, selections: new Map(saved.selections || [])
        } };
        refreshUpstreamPanel(active, true);
      });
      var download = mkBtn('导出核查表', 'btn sm');
      download.addEventListener('click', function () { exportUpstreamTrace(saved); });
      row.appendChild(resume);
      row.appendChild(download);
      details.appendChild(row);
      details.appendChild(el('p', 'bzl-doc-note', saved.description || ''));
    });
    var handoff = mkBtn('导出追查移交工作簿', 'btn sm');
    handoff.addEventListener('click', function () { exportTraceHandoff(rec); });
    details.appendChild(handoff);
    host.appendChild(details);
    var ledger = victimLedger(rec.upstreamTraces);
    if (ledger.victims.length || ledger.conflicts.length) host.appendChild(renderVictimLedger(ledger));
  }
  function refreshUpstreamPanel(rec, focusPanel) {
    var panel = $('bzlZjUpstream');
    if (!panel) return;
    if (!_upstreamQuery || !rec || _upstreamQuery.recId !== rec.id) {
      clearUpstreamPanel(); return;
    }
    var txn = rec.txns.find(function (item) { return upstreamTxnKey(item) === _upstreamQuery.startKey; });
    if (!txn) { clearUpstreamPanel(); return; }
    var query = _upstreamQuery;
    var result = traceTransfer(rec, txn, query.options);
    var downstream = result.direction === 'downstream';
    var amounts = traceAmounts(result);
    var resultKey = traceResultKey(result);
    var pathChanged = !!query.lastResultKey && query.lastResultKey !== resultKey;
    if (pathChanged) query.reviewStatus = 'pending';
    query.lastResultKey = resultKey;
    var reason = upstreamStopText(result);
    function accountLabel(name, account, raw) {
      var people = account ? (rec.accountPeople || []).filter(function (link) { return link.account === account; }) : [];
      var labels = people.map(function (link) { return ACCOUNT_PERSON_ROLES[link.role] + ' ' + link.person; });
      return (name ? name + ' ' : '') + (account || (raw ? raw + '（不可用于续查）' : '（账号未确认）')) +
        (labels.length ? ' · ' + labels.join('、') : '');
    }
    var sourceLine = provenanceLine;
    function pairCell(pair) {
      var labels = {
        single: '单边记载', reference: '双边匹配：同流水号', time: '双边匹配：账号、金额、时间',
        conflict: '流水号不同，待核', ambiguous: '双边存在多笔或无法唯一匹配，待核'
      };
      var html = '<strong>' + escHtml(labels[pair.status]) + '</strong>';
      pair.matches.forEach(function (mirror) {
        html += '<div>' + sourceRowHtml(sourceLine(traceTxn(rec, mirror)) +
          (mirror.reference ? ' · 流水号 ' + mirror.reference : ' · ' + mirror.date + ' ' + mirror.time), mirror) + '</div>';
      });
      if (pair.count > pair.matches.length) html += '<div>仅列出前 5 笔对侧流水。</div>';
      return html;
    }
    function row(item, label, action) {
      var t = item.txn;
      var location = sourceLine(item.evidence) + (t.reference ? ' · 流水号 ' + t.reference : '');
      return '<tr><td>' + escHtml(label) + '</td><td class="l">' +
        escHtml(accountLabel(item.payerName, item.payer, t.dir === 'in' ? t.account : '')) + '</td><td class="l">' +
        escHtml(accountLabel(item.receiverName, item.receiver, t.dir === 'out' ? t.account : '')) + '</td><td>' +
        escHtml(t.date + ' ' + t.time) + '</td><td>' + escHtml(moneyStr(t.amount)) +
        '</td><td class="l">' + sourceRowHtml(location, t) + '</td><td class="l">' + pairCell(item.pair) +
        '</td><td class="l">' + escHtml(t.note || '') +
        '</td><td>' + (action || '') + '</td></tr>';
    }
    var html = '<div class="bzl-zj-sec-t">单笔资金追查 <button type="button" class="btn sm" data-zj-close-upstream>收起</button></div>' +
      '<button type="button" class="btn sm" data-zj-direction="upstream" aria-pressed="' + !downstream + '">查上游</button> ' +
      '<button type="button" class="btn sm" data-zj-direction="downstream" aria-pressed="' + downstream + '">查下游</button> ' +
      '<button type="button" class="btn sm" data-zj-save-upstream>保存追查链</button>' +
      '<p class="bzl-doc-note">只在本次资金分析的已标注账单中，查找' + (downstream ? '后 ' : '前 ') +
      result.windowH + ' 小时的' + (downstream ? '支出' : '入账') +
      '。双边匹配核对的是单次转账，前后两笔之间的资金承接仍需复核。账户存在其他来款或余额时，金额归属需另行核实。</p>' +
      '<p class="bzl-doc-note">起点流水 ' + escHtml(moneyStr(amounts.rootCents / 100)) +
      ' 元，当前路径交易合计 ' + escHtml(moneyStr(amounts.pathCents / 100)) + ' 元（各跳合计，排除双边重复）。</p>' +
      '<p class="bzl-doc-note" role="status">' + escHtml(reason) +
      (result.candidateCount ? ' 匹配候选共 ' + result.candidateCount + ' 笔，最多显示 20 笔。' : '') +
      (result.undatedCount ? ' 另有 ' + result.undatedCount + ' 笔时间不完整或与当前交易同一时刻。' : '') +
      '</p>';
    if (pathChanged) html += '<p class="bzl-doc-note">链路或候选发生变化，复核状态已改为待复核。保存后会保留前一版的复核记录。</p>';
    if (!downstream) {
      var last = result.steps[result.steps.length - 1];
      html += '<p class="bzl-doc-note">当前路径最上层付款账户 ' + escHtml(last.payer || '待核') +
        '。实际出资人请按已核材料登记。</p>';
    }
    if (result.stop === 'missing-statement' || result.stop === 'no-match') {
      html += '<button type="button" class="btn sm" data-zj-upstream-import>补导该账号账单</button>';
    }
    var caseClues = (rec.clues || []).filter(function (clue) {
      return rec.caseId && clue.caseId === rec.caseId && clue.source === 'c2-qa';
    });
    html += '<details data-zj-review' + (query.caption || query.reviewNote || query.clueId ? ' open' : '') + '>' +
      '<summary>追查备注与笔录核对</summary>' +
      '<p><label>追查名称 <input data-zj-caption maxlength="120" value="' + escHtml(query.caption || '') + '"></label> ' +
      '<label>复核状态 <select data-zj-review-status>' +
      Object.keys(TRACE_REVIEW_LABELS).map(function (key) {
        return '<option value="' + key + '"' + (query.reviewStatus === key ? ' selected' : '') + '>' +
          TRACE_REVIEW_LABELS[key] + '</option>';
      }).join('') + '</select></label></p>' +
      '<p><label>复核意见 <textarea data-zj-review-note maxlength="2000">' + escHtml(query.reviewNote || '') +
      '</textarea></label></p>';
    if (caseClues.length) {
      html += '<p><label>同案笔录线索 <select data-zj-trace-clue><option value="">选择线索</option>' +
        caseClues.map(function (clue) {
          return '<option value="' + escHtml(clue.id) + '"' + (query.clueId === clue.id ? ' selected' : '') + '>' +
            escHtml([clue.docName, '问答 ' + (clue.qaIndex + 1), clue.a || clue.note].filter(Boolean).join(' · ').slice(0, 160)) +
            '</option>';
        }).join('') + '</select></label> </p>';
    }
    html += '<p class="bzl-doc-note">填写被害人编号可将起点流水列入汇款台账。归属、出资人及退款金额根据材料复核后人工登记。</p>' +
      '<p><label>被害人编号 <input data-zj-victim maxlength="100" value="' + escHtml(query.victim || '') + '"></label> ' +
      '<label>经材料核实的出资人 <input data-zj-actual-payer maxlength="100" value="' + escHtml(query.actualPayer || '') + '"></label></p>' +
      '<p><label>已核归属金额 <input data-zj-attributed inputmode="decimal" maxlength="15" value="' + escHtml(query.attributedAmount || '') + '"></label> ' +
      '<label>已退款金额 <input data-zj-refund inputmode="decimal" maxlength="15" value="' + escHtml(query.refundAmount || '') + '"></label></p></details>';
    if (rec.caseId && result.account) {
      html += '<button type="button" class="btn sm" data-zj-cross-case>在其他本地案件比对 ' +
        escHtml(result.account) + '</button><div data-zj-cross-case-result></div>';
    }
    if (downstream) html += mixedFlowSection();
    if (result.steps.length > 1) {
      html += '<details open><summary>资金路径</summary><ol>' +
        (downstream ? result.steps : result.steps.slice().reverse()).map(function (step, i) {
          var rowIndex = downstream ? i : result.steps.length - i - 1;
          return '<li><button type="button" class="btn sm" data-zj-path-row="' + rowIndex + '">' +
            escHtml((step.payer || '付款待核') + ' → ' + (step.receiver || '收款待核') + ' · ' + moneyStr(step.txn.amount) + ' 元') +
            '</button></li>';
        }).join('') + '</ol></details>';
    }
    html += '<table class="bzl-zj-tbl"><thead><tr><th>依据</th><th>付款账户</th><th>收款账户</th><th>时间</th>' +
      '<th>金额</th><th>原始流水</th><th>对侧账单</th><th>备注</th><th>操作</th></tr></thead><tbody>';
    result.steps.forEach(function (item, i) {
      html += row(item, i ? (item.picked ? '手动选中，待核' : (downstream ? '待核下游' : '待核上游')) : '所选流水');
    });
    function candidateRow(candidate, pair, label, action) {
      var other = upstreamAccount(candidate.account);
      return row({
        txn: candidate, payer: downstream ? result.account : other, payerName: downstream ? '' : candidate.counterparty,
        receiver: downstream ? other : result.account, receiverName: downstream ? candidate.counterparty : '',
        evidence: traceTxn(rec, candidate), pair: pair
      }, label, action);
    }
    result.candidates.forEach(function (candidate, i) {
      html += candidateRow(candidate, result.candidatePairs[i], '待核候选', '<button type="button" class="btn sm" data-zj-upstream-candidate="' +
        i + '">从这笔继续查</button>');
    });
    result.incompleteCandidates.forEach(function (candidate, i) {
      html += candidateRow(candidate, result.incompletePairs[i], '时间待核');
    });
    result.combinations.forEach(function (group, i) {
      group.txns.forEach(function (candidate, j) {
        var other = upstreamAccount(candidate.account);
        var action = candidate.dir === (downstream ? 'out' : 'in') ?
          '<button type="button" class="btn sm" data-zj-upstream-split="' + i + ':' + j +
          '">单查此' + (downstream ? '支出' : '入账') + '</button>' : '';
        html += row({ txn: candidate, payer: candidate.dir === 'in' ? other : result.account,
          receiver: candidate.dir === 'in' ? result.account : other, evidence: traceTxn(rec, candidate),
          pair: { status: 'single', matches: [] } }, group.type + ' ' + (i + 1) + '，待核', action);
      });
    });
    if (result.combinationLimited) html += '<tr><td colspan="9">组合较多，仅显示部分待核候选。</td></tr>';
    panel.innerHTML = html + '</tbody></table>';
    panel.hidden = false;
    panel.querySelector('[data-zj-close-upstream]').addEventListener('click', clearUpstreamPanel);
    bindMixedFlow(panel, rec, result);
    panel.querySelectorAll('[data-zj-path-row]').forEach(function (button) {
      button.addEventListener('click', function () {
        var row = panel.querySelectorAll('tbody tr')[Number(button.getAttribute('data-zj-path-row'))];
        if (!row) return;
        var source = row.querySelector('details');
        if (source) source.open = true;
        row.scrollIntoView({ block: 'nearest' });
      });
    });
    panel.querySelectorAll('[data-zj-direction]').forEach(function (button) {
      button.addEventListener('click', function () {
        var direction = button.getAttribute('data-zj-direction');
        if (direction !== result.direction) startUpstreamQuery(currentRecSync(), txn, direction);
      });
    });
    var fields = { caption: '[data-zj-caption]', reviewNote: '[data-zj-review-note]',
      reviewStatus: '[data-zj-review-status]', clueId: '[data-zj-trace-clue]', victim: '[data-zj-victim]',
      actualPayer: '[data-zj-actual-payer]', attributedAmount: '[data-zj-attributed]', refundAmount: '[data-zj-refund]' };
    Object.keys(fields).forEach(function (key) {
      var input = panel.querySelector(fields[key]);
      if (input) input.addEventListener('input', function () { query[key] = input.value; });
    });
    var clueOpen = panel.querySelector('[data-zj-clue-open]');
    if (clueOpen) clueOpen.addEventListener('click', function () {
      var selected = caseClues.find(function (clue) { return clue.id === query.clueId; });
      if (!selected || !selected.docId) { toast('请先选择同案笔录线索。'); return; }
      if (window.__bzlCases && typeof window.__bzlCases.openBilu === 'function') window.__bzlCases.openBilu(selected.docId);
    });
    var crossCase = panel.querySelector('[data-zj-cross-case]');
    if (crossCase) crossCase.addEventListener('click', function () {
      var host = panel.querySelector('[data-zj-cross-case-result]');
      var hits = findAccountAcrossCases(listSync(), rec.caseId, result.account);
      host.innerHTML = '<p class="bzl-doc-note">' + hits.length + ' 笔完整账号命中，仅显示前 30 笔。</p>' +
        hits.slice(0, 30).map(function (hit) {
          return '<div>' + escHtml([hit.caseName, hit.role, hit.txn.date, hit.txn.time, moneyStr(hit.txn.amount),
            provenanceLine(hit.evidence)].filter(Boolean).join(' · ')) + '</div>';
        }).join('');
    });
    var save = panel.querySelector('[data-zj-save-upstream]');
    save.addEventListener('click', async function () {
      if (_importBusy) { toast('请等待账单导入完成。'); return; }
      var query = _upstreamQuery;
      var active = currentRecSync();
      if (!query || !active || active.id !== rec.id) return;
      save.disabled = true;
      try {
        var snapshot = snapshotUpstream(rec, query, result, reason);
        var existing = (active.upstreamTraces || []).filter(function (item) { return item.id !== snapshot.id; });
        var saved = await saveRec(Object.assign({}, active, { upstreamTraces: [snapshot].concat(existing) }), true);
        if (!saved) return;
        query.savedId = snapshot.id;
        renderSavedTraces(saved);
        toast('追查链已保存。');
      } catch (error) { toast(error.message || String(error)); }
      finally { save.disabled = false; }
    });
    var importButton = panel.querySelector('[data-zj-upstream-import]');
    if (importButton) importButton.addEventListener('click', function () {
      var importPanel = $('bzlZjImportPanel'), owner = $('bzlZjImportOwner');
      if (!importPanel || !owner) return;
      if (_importBusy) { toast('请等待当前账单导入完成。'); return; }
      if (upstreamAccount(owner.value) !== result.account) {
        var files = $('bzlZjFileIn'), dir = $('bzlZjDirIn');
        if (files) files.value = '';
        if (dir) dir.value = '';
      }
      importPanel.hidden = false;
      owner.value = result.account;
      owner.focus();
    });
    panel.querySelectorAll('[data-zj-upstream-candidate]').forEach(function (button) {
      button.addEventListener('click', function () {
        var candidate = result.candidates[Number(button.getAttribute('data-zj-upstream-candidate'))];
        if (!_upstreamQuery || !candidate) return;
        _upstreamQuery.options.selections.set(result.checkpoint, upstreamTxnKey(candidate));
        refreshUpstreamPanel(currentRecSync(), true);
      });
    });
    panel.querySelectorAll('[data-zj-upstream-split]').forEach(function (button) {
      button.addEventListener('click', function () {
        var index = button.getAttribute('data-zj-upstream-split').split(':');
        startUpstreamQuery(currentRecSync(), result.combinations[index[0]].txns[index[1]], result.direction);
      });
    });
    if (focusPanel && panel.scrollIntoView) panel.scrollIntoView({ block: 'nearest' });
  }
  function sourceLabel(rec, sourceId) {
    var srcs = (rec && rec.sources) || [];
    for (var i = 0; i < srcs.length; i++) {
      if (srcs[i].id === sourceId) return (KIND_LABEL[srcs[i].kind] || srcs[i].kind) + ' · ' + srcs[i].name;
    }
    return '';
  }
  function renderAccountPeople(rec) {
    var host = $('bzlZjAccountPeople');
    if (!host) return;
    var opened = !!host.querySelector('details[open]');
    var form = el('details');
    form.open = opened;
    var links = rec.accountPeople || [];
    form.appendChild(el('summary', 'bzl-zj-sec-t', '人员与账户档案（' + links.length + ' 条）'));
    var inputs = el('div');
    inputs.innerHTML = '<p><label>人员姓名或案内编号 <input data-zj-person maxlength="100"></label> ' +
      '<label>完整账号 <input data-zj-person-account maxlength="128"></label> ' +
      '<label>关系 <select data-zj-person-role>' +
      Object.keys(ACCOUNT_PERSON_ROLES).map(function (key) {
        return '<option value="' + key + '"' + (key === 'candidate' ? ' selected' : '') + '>' + ACCOUNT_PERSON_ROLES[key] + '</option>';
      }).join('') + '</select></label></p>' +
      '<p><label>核对依据 <input data-zj-person-evidence maxlength="400"></label> ' +
      '<button class="btn sm" type="button" data-zj-person-save>保存关联</button> ' +
      '<button class="btn sm" type="button" data-zj-person-profile>查看该账号流水概况</button></p>';
    form.appendChild(inputs);
    var feedback = el('div', 'bzl-doc-note');
    feedback.setAttribute('role', 'status');
    form.appendChild(feedback);
    async function store(update) {
      var active = currentRecSync();
      if (!active || active.id !== rec.id || _importBusy || traceBatchRunning) { toast('资金资料正在变更，请刷新后重试。'); return; }
      var stored = await saveRec(Object.assign({}, active, { accountPeople: update(active.accountPeople || []) }), true);
      if (stored && _currentId === stored.id) {
        renderAccountPeople(stored);
        refreshUpstreamPanel(stored, false);
      }
    }
    var person = inputs.querySelector('[data-zj-person]');
    var account = inputs.querySelector('[data-zj-person-account]');
    var role = inputs.querySelector('[data-zj-person-role]');
    var evidence = inputs.querySelector('[data-zj-person-evidence]');
    inputs.querySelector('[data-zj-person-save]').addEventListener('click', function () {
      var link = normAccountPerson({ person: person.value, account: account.value, role: role.value, evidence: evidence.value });
      if (!link) { feedback.textContent = '请填写人员、完整账号和核对依据。'; return; }
      store(function (current) {
        return current.filter(function (item) {
          return item.account !== link.account || item.person !== link.person || item.role !== link.role;
        }).concat(link);
      });
    });
    inputs.querySelector('[data-zj-person-profile]').addEventListener('click', function () {
      var profile = accountFlowProfile(rec, account.value);
      feedback.innerHTML = '';
      if (!profile) { feedback.textContent = '该账号暂无已标注归属的账单。'; return; }
      feedback.appendChild(el('p', null, '账单内入账 ' + profile.inCount + ' 笔 / ' +
        moneyStr(profile.inCents / 100) + ' 元，来自 ' + profile.inboundAccounts + ' 个完整账号；支出 ' +
        profile.outCount + ' 笔 / ' + moneyStr(profile.outCents / 100) + ' 元，流向 ' + profile.outboundAccounts + ' 个完整账号。'));
      profile.sample.forEach(function (txn) {
        var row = el('div', null, [txn.dir === 'in' ? '入账' : '支出', txn.date, txn.time, txn.account,
          moneyStr(txn.amount), provenanceLine(traceTxn(rec, txn))].filter(Boolean).join(' · '));
        var trace = mkBtn(txn.dir === 'in' ? '查来款' : '查去向', 'btn sm');
        trace.addEventListener('click', function () { startUpstreamQuery(currentRecSync(), txn, txn.dir === 'out' ? 'downstream' : 'upstream'); });
        row.appendChild(trace);
        feedback.appendChild(row);
      });
    });
    links.forEach(function (link) {
      var row = el('div', 'bzl-zj-sec-t', [link.person, link.account, ACCOUNT_PERSON_ROLES[link.role], link.evidence].join(' · '));
      var revoke = mkBtn('撤销关联', 'btn sm');
      revoke.addEventListener('click', function () {
        store(function (current) {
          return current.filter(function (item) {
            return item.account !== link.account || item.person !== link.person || item.role !== link.role;
          });
        });
      });
      row.appendChild(revoke);
      form.appendChild(row);
    });
    host.replaceChildren(form);
  }

  function renderSources(rec) {
    var wrap = $('bzlZjSources');
    if (!wrap) return;
    var srcs = (rec && rec.sources) || [];
    if (!srcs.length) { wrap.innerHTML = '<div class="bzl-zj-empty">还没有导入账单。</div>'; return; }
    var h = '';
    srcs.forEach(function (s) {
      var meta = s.count + ' 笔（收入 ' + s.inCount + ' 笔 / 支出 ' + s.outCount + ' 笔）';
      if (s.fileHash) meta += ' · 流入 ' + moneyStr((s.inAmtC || 0) / 100) + ' / 流出 ' + moneyStr((s.outAmtC || 0) / 100);
      meta += ' · ' + escHtml(String(s.importedAt || '').slice(0, 10));
      if (s.fileHash) meta += ' · SHA-256 ' + escHtml(String(s.fileHash).slice(7, 19)) + '…';
      h += '<div class="bzl-zj-src"><div class="bzl-zj-src-main"><div class="bzl-zj-src-name">' +
        escHtml((KIND_LABEL[s.kind] || s.kind) + ' · ' + (s.fileName || s.name) + (s.sheet ? ' · ' + s.sheet : '')) + '</div>' +
        '<div class="bzl-zj-src-meta">' + meta + '</div><div class="bzl-zj-dedup-row">' +
        '<label>账单归属账号 <input type="text" class="bzl-zj-q" data-zj-owner-input autocomplete="off" value="' +
        escHtml(s.ownerAccount || '') + '" placeholder="填写完整的账号"></label> ' +
        '<button type="button" class="btn sm" data-zj-save-owner="' + escHtml(s.id) + '">保存账号</button></div></div>' +
        '<button type="button" class="btn sm" data-zj-rm-src="' + escHtml(s.id) + '">移除</button></div>';
    });
    wrap.innerHTML = h;
    wrap.querySelectorAll('[data-zj-save-owner]').forEach(function (button) {
      button.addEventListener('click', function () {
        var current = currentRecSync();
        if (!current || _importBusy) { toast('请等账单导入完成后再保存账号。'); return; }
        var sourceId = button.getAttribute('data-zj-save-owner');
        var input = button.parentElement.querySelector('[data-zj-owner-input]');
        var value = input.value.trim();
        var account = upstreamAccount(value);
        if (value && !account) { toast('请填完整账号，不能填写姓名或带遮挡的号码。'); input.focus(); return; }
        var source = current.sources.find(function (item) { return item.id === sourceId; });
        if (!source || source.ownerAccount === account) return;
        button.disabled = true;
        var sources = current.sources.map(function (item) {
          return item.id === sourceId ? Object.assign({}, item, { ownerAccount: account }) : item;
        });
        saveRec(Object.assign({}, current, { sources: sources }), true).then(function (saved) {
          if (saved && _currentId === current.id) {
            input.value = account;
            refreshUpstreamPanel(currentRecSync());
          }
        }).finally(function () { button.disabled = false; });
      });
    });
    wrap.querySelectorAll('[data-zj-rm-src]').forEach(function (btn) {
      btn.addEventListener('click', function () {
        var sid = btn.getAttribute('data-zj-rm-src');
        var r = currentRecSync();
        if (!r) return;
        var targetId = r.id;
        confirmAsync('确定移除这份账单吗？它导入的交易会一并删除。', { danger: true }).then(function (ok) {
          if (!ok || _currentId !== targetId) return;
          var cur = currentRecSync();
          if (!cur || cur.id !== targetId) return;
          removeSource(cur, sid).then(function () { if (_currentId === targetId) renderAll(); toast('已移除账单'); });
        });
      });
    });
  }
  /* ---------- 关系图渲染 ---------- */
  function renderRelGraph() {
    var wrap = $('bzlZjRelSvg');
    if (!wrap) return;
    syncRelTitle(); /* R88：标题跟随钻取筛选（重建/重渲染后也不丢）。 */
    var rec = currentRecSync();
    if (!rec) { wrap.innerHTML = ''; _curGraph = null; return; }
    if (!confirmItemOn(rec, 'rel')) {
      wrap.innerHTML = '<div class="bzl-zj-empty">关系分析未勾选，未执行。请先在上方“案情确认”区勾选并开始分析。</div>';
      _curGraph = null;
      return;
    }
    var g = buildRelationGraph(rec, {
      dirFilter: _relOpts.dirFilter, topN: _relOpts.topN, query: _relOpts.query, onlyBig: _onlyBig /* R93 AU-M6 */
    });
    _curGraph = g;
    if (!g.nodes.length) {
      wrap.innerHTML = '<div class="bzl-zj-empty">还没有可显示的对手方（先导入账单；或当前筛选无匹配）。</div>';
      return;
    }
    wrap.innerHTML = g.svg +
      '<div class="bzl-doc-note">共 ' + g.totalNodes + ' 个对手方，显示净额绝对值前 ' + g.nodes.length + ' 个。' +
      (_relOpts.query ? '已按“' + escHtml(_relOpts.query) + '”筛选。' : '') + '</div>';
  }
  /* ---------- 链路追踪渲染 ---------- */
  function renderChainStart(rec, st) {
    var sel = $('bzlZjChainStart');
    if (!sel) return;
    _chainCandidates = (st.bigTxns || []).slice(0, 30);
    var cur = sel.value;
    sel.innerHTML = '';
    if (!_chainCandidates.length) {
      var o0 = document.createElement('option');
      o0.value = '';
      o0.textContent = '暂无大额交易（先导入账单）';
      sel.appendChild(o0);
      return;
    }
    _chainCandidates.forEach(function (t, i) {
      var o = document.createElement('option');
      o.value = String(i);
      o.textContent = (t.date || '无日期') + ' ' + (t.counterparty || '未注明') + ' ' +
        (t.dir === 'in' ? '收入' : '支出') + ' ' + moneyStr(t.amount) + ' 元';
      sel.appendChild(o);
    });
    if (cur !== '' && +cur < _chainCandidates.length) sel.value = cur;
  }
  function readChainParams(rec) {
    var win = $('bzlZjChainWin'), layers = $('bzlZjChainLayers'), ratio = $('bzlZjChainRatio');
    var w = win ? parseFloat(win.value) : NaN;
    var l = layers ? parseFloat(layers.value) : NaN;
    var r = ratio ? parseFloat(ratio.value) : NaN;
    if (!isFinite(w) || w < 1) w = 72;
    if (w > 720) w = 720;
    if (!isFinite(l) || l < 2) l = 4;
    if (l > 10) l = 10;
    if (!isFinite(r) || r < 0.5 || r > 1) r = 0.8;
    rec.settings.chainWindowH = w;
    rec.settings.chainMaxLayers = Math.round(l);
    rec.settings.chainRatio = r;
    saveRec(rec);
    return { windowH: w, maxLayers: Math.round(l), ratio: r };
  }
  function renderChainResult(rec, startTxn, result, direction) {
    var wrap = $('bzlZjChainRes');
    if (!wrap) return;
    if (result.error) { wrap.innerHTML = '<div class="bzl-zj-empty">' + escHtml(result.error) + '</div>'; return; }
    var dirLabel = direction === 'back' ? '时间逆推' : '时间递推';
    var h = '<div class="bzl-doc-note">' + dirLabel + '：从 ' +
      escHtml((startTxn.date || '') + ' ' + (startTxn.counterparty || '') + ' ' + (startTxn.dir === 'in' ? '收入' : '支出') + ' ' + moneyStr(startTxn.amount)) +
      ' 出发，共追踪到 ' + result.steps.length + ' 跳（窗口 ' + result.windowH + ' 小时，层数上限 ' + result.maxLayers + '，比值 ≥' + result.ratio + '）。' +
      '结论为待核线索，不构成认定。</div>';
    h += '<table class="bzl-zj-tbl"><thead><tr><th>跳</th><th>日期</th><th>时间</th><th>交易对方</th><th>收支</th><th>金额（元）</th><th>间隔（小时）</th><th>比值</th><th>来源文件</th></tr></thead><tbody>';
    result.steps.forEach(function (s, i) {
      var t = s.txn;
      var tr = traceTxn(rec, t);
      h += '<tr><td>' + (i + 1) + '</td><td>' + escHtml(t.date || '') + '</td><td>' + escHtml(t.time || '') + '</td>' +
        '<td class="l">' + escHtml(t.counterparty || '（未注明）') + '</td>' +
        '<td class="' + (t.dir === 'in' ? 'in' : 'out') + '">' + (t.dir === 'in' ? '收入' : '支出') + '</td>' +
        '<td class="' + (t.dir === 'in' ? 'in' : 'out') + '">' + escHtml(moneyStr(t.amount)) + '</td>' +
        '<td>' + (i === 0 ? '—' : s.gapH.toFixed(1)) + '</td>' +
        '<td>' + (i === 0 ? '—' : s.ratio.toFixed(2)) + '</td>' +
        '<td class="l">' + escHtml(tr.fileName ? (tr.fileName + (tr.fileLine ? ' 第 ' + tr.fileLine + ' 行' : '')) : '') + '</td></tr>';
    });
    h += '</tbody></table>';
    if (result.steps.length < result.maxLayers)
      h += '<div class="bzl-doc-note">已到链路尽头（窗口内无下一跳）。</div>';
    wrap.innerHTML = h;
  }
  function runChain(direction) {
    var rec = currentRecSync();
    var sel = $('bzlZjChainStart');
    if (!rec) return;
    _chainDir = direction === 'back' ? 'back' : 'fwd';
    var idx = sel ? parseInt(sel.value, 10) : NaN;
    var startTxn = _chainCandidates[idx];
    if (!startTxn) { toast('请先选一笔起始交易'); return; }
    var params = readChainParams(rec);
    var result = traceChain(rec, startTxn, _chainDir, params);
    renderChainResult(rec, startTxn, result, _chainDir);
  }
  function startChainFrom(txn) {
    var rec = currentRecSync();
    if (!rec || !txn) return;
    var sel = $('bzlZjChainStart');
    var idx = -1;
    for (var i = 0; i < _chainCandidates.length; i++) {
      var c = _chainCandidates[i];
      if (c.date === txn.date && c.time === txn.time && c.dir === txn.dir &&
        c.amount === txn.amount && c.counterparty === txn.counterparty) { idx = i; break; }
    }
    if (idx < 0) {
      _chainCandidates.unshift(normTxn(txn));
      renderChainStart(rec, analyze(rec));
      idx = 0;
    }
    if (sel) sel.value = String(idx);
    var params = readChainParams(rec);
    var result = traceChain(rec, _chainCandidates[idx], 'fwd', params);
    renderChainResult(rec, _chainCandidates[idx], result, 'fwd');
    var wrap = $('bzlZjChain');
    if (wrap && wrap.scrollIntoView) wrap.scrollIntoView({ behavior: 'auto', block: 'start' }); /* R86 D24：smooth 改 auto，防滚动中点击移位被吞 */
  }
  /* ---------- TOP 排行渲染 ---------- */
  function renderTop() {
    var wrap = $('bzlZjTopTbl');
    if (!wrap) return;
    var rec = currentRecSync();
    if (!rec) { wrap.innerHTML = ''; return; }
    var tops = topRankings(rec, { topN: rec.settings.topN, onlyBig: _onlyBig }); /* R93 AU-M6 */
    var list = _topTab === 'in' ? tops.byIn : _topTab === 'out' ? tops.byOut : _topTab === 'count' ? tops.byCount : tops.byNet;
    var title = _topTab === 'in' ? '进账金额' : _topTab === 'out' ? '出账金额' : _topTab === 'count' ? '交易笔数' : '净额绝对值';
    var tabs = document.querySelectorAll('[data-zj-toptab]');
    tabs.forEach(function (b) {
      var on = b.getAttribute('data-zj-toptab') === _topTab;
      b.className = 'btn sm' + (on ? ' primary' : '');
    });
    var nSel = $('bzlZjTopN');
    if (nSel) nSel.value = String(tops.topN);
    if (!list.length) { wrap.innerHTML = '<div class="bzl-zj-empty">暂无排行数据，先导入账单。</div>'; return; }
    /* R93 AU-L2：当前榜对应的固定列隐藏（进账榜藏“进账（元）”，出账榜藏
     * “出账（元）”，笔数榜藏“笔数”；净额榜无对应固定列，不动），避免主列
     * 与固定列同值重复。 */
    var hideFixed = _topTab === 'in' ? 'in' : _topTab === 'out' ? 'out' : _topTab === 'count' ? 'count' : null;
    var h = '<table class="bzl-zj-tbl"><thead><tr><th>排名</th><th>对手方</th><th>' + title + '</th>' +
      (hideFixed === 'in' ? '' : '<th>进账（元）</th>') +
      (hideFixed === 'out' ? '' : '<th>出账（元）</th>') +
      (hideFixed === 'count' ? '' : '<th>笔数</th>') + '<th>操作</th></tr></thead><tbody>';
    list.forEach(function (c, i) {
      var main = _topTab === 'in' ? moneyStr(c.inAmt) : _topTab === 'out' ? moneyStr(c.outAmt) : _topTab === 'count' ? String(c.count) + ' 笔' : moneyStr(c.absNet);
      h += '<tr data-zj-prof="' + escHtml(c.name) + '"><td>' + (i + 1) + '</td><td class="l">' + escHtml(c.name) + '</td><td>' + escHtml(main) + '</td>' +
        (hideFixed === 'in' ? '' : '<td class="in">' + escHtml(moneyStr(c.inAmt)) + '</td>') +
        (hideFixed === 'out' ? '' : '<td class="out">' + escHtml(moneyStr(c.outAmt)) + '</td>') +
        (hideFixed === 'count' ? '' : '<td>' + c.count + '</td>') +
        '<td><button type="button" class="btn sm" data-zj-topview="' + escHtml(c.name) + '">查看</button> <button type="button" class="btn sm" data-zj-clue-top="' + escHtml(c.name) + '">写入线索</button></td></tr>';
    });
    h += '</tbody></table>';
    wrap.innerHTML = h;
    /* R86 D24：[查看] 点击已改由容器委托监听（见上），此处不再逐钮重绑。 */
  }
  /* ---------- R89-ZJ-UI：重命名 / 校验预览 / 账号·销户·别名 / 规则阈值 / 异常区段 ----------
   * 按钮一律直接调用目标函数，不模拟点击；异常 [查看明细] 与回流 [查看]
   * 用容器委托监听（仿 TOP 的 data-zj-topview 委托模式）。 */
  /* R89-ZJ-RENAME-INLINE：重命名改内联输入（window.prompt 在 Electron
   * 渲染进程里不支持，调用即抛错）。详情页在顶栏 #bzlZjRenameBox 里出
   * 输入框 + [保存]/[取消]；列表页点 [重命名] 后该行变输入框 + [保存]/
   * [取消]（_zjRenameId 记正在改名的行）。按钮一律直接调用目标函数。 */
  var _zjRenameId = null;
  function startRenameCurrent() {
    var rec = currentRecSync();
    var box = $('bzlZjRenameBox');
    if (!rec || !box) return;
    if (box.firstChild) { var i0 = $('bzlZjRenameIn'); if (i0) { i0.focus(); i0.select(); } return; }
    var inp = document.createElement('input');
    inp.id = 'bzlZjRenameIn';
    inp.className = 'bzl-zj-q';
    inp.value = displayName(rec) || '';
    inp.setAttribute('aria-label', '资金分析名称');
    inp.addEventListener('keydown', function (ev) { if (ev.key === 'Enter') saveRenameCurrent(); });
    box.appendChild(inp);
    var sv = mkBtn('保存', 'btn sm primary');
    sv.addEventListener('click', function () { saveRenameCurrent(); });
    box.appendChild(sv);
    var cx = mkBtn('取消', 'btn sm');
    cx.addEventListener('click', function () { box.innerHTML = ''; });
    box.appendChild(cx);
    inp.focus(); inp.select();
  }
  function saveRenameCurrent() {
    var rec = currentRecSync();
    var inp = $('bzlZjRenameIn');
    if (!rec || !inp) return;
    var nv = String(inp.value).trim();
    if (!nv) { toast('名称不能为空'); return; }
    renameRec(rec.id, nv).then(function (ok) {
      if (ok) { var box = $('bzlZjRenameBox'); if (box) box.innerHTML = ''; toast('已重命名'); renderAll(); } /* R89-ZJ-RENAME-CLEAR */
    });
  }
  function startRenameRec(id) {
    _zjRenameId = id;
    renderZijinList();
    setTimeout(function () { var i0 = $('bzlZjRenameInList'); if (i0) { i0.focus(); i0.select(); } }, 100);
  }
  function saveRenameRec(id) {
    var inp = $('bzlZjRenameInList'); /* R89-ZJ-RENAME-ID3 */
    if (!inp) return;
    var nv = String(inp.value).trim();
    if (!nv) { toast('名称不能为空'); return; }
    renameRec(id, nv).then(function (ok) {
      if (ok) { _zjRenameId = null; toast('已重命名'); renderZijinList(); }
    });
  }
  function onAcctFilterChange() {
    var rec = currentRecSync();
    var sel = $('bzlZjAcctSel');
    if (!rec || !sel) return;
    rec.acctFilter = sel.value || '';
    saveRec(rec).then(function () { renderAll(); });
  }
  function onCloseDateChange() {
    var rec = currentRecSync();
    var inp = $('bzlZjCloseIn');
    if (!rec || !inp) return;
    rec.closeDate = inp.value || '';
    saveRec(rec).then(function () { renderAll(); });
  }
  function onAliasChange() {
    var rec = currentRecSync();
    var inp = $('bzlZjAliasIn');
    if (!rec || !inp) return;
    rec.aliases = parseAliasText(inp.value || '');
    saveRec(rec).then(function () { renderAll(); });
  }
  function onRuleSettingChange(key) {
    var rec = currentRecSync();
    var inp = $('bzlZjRs_' + key);
    if (!rec || !inp) return;
    var spec = null;
    R89_RULE_SETTINGS.forEach(function (s) { if (s.key === key) spec = s; });
    if (!spec) return;
    var v = parseFloat(inp.value);
    if (!isFinite(v)) { inp.value = String(rec.settings[key]); return; }
    if (spec.min !== undefined && v < spec.min) v = spec.min;
    if (spec.max !== undefined && v > spec.max) v = spec.max;
    rec.settings[key] = v;
    saveRec(rec).then(function () { renderAnomSections(rec); });
  }
  function txnTableHtml(txns, rec) {
    if (!txns || !txns.length) return '<div class="bzl-zj-empty">无交易明细。</div>';
    var h = '<table class="bzl-zj-tbl"><thead><tr><th>日期</th><th>交易对方</th><th>收支</th><th>金额（元）</th><th>来源文件</th><th>备注</th></tr></thead><tbody>';
    txns.slice(0, 50).forEach(function (t) {
      var tr = traceTxn(rec, t) || { fileName: '', fileLine: 0 };
      var srcTxt = tr.fileName ? (tr.fileName + (tr.fileLine ? ' 第 ' + tr.fileLine + ' 行' : '')) : sourceLabel(rec, t.source);
      h += '<tr><td>' + escHtml(t.date || '（无日期）') + (t.time ? ' ' + escHtml(t.time) : '') + '</td>' +
        '<td class="l">' + escHtml(t.counterparty || '（未注明）') + '</td>' +
        '<td class="' + (t.dir === 'in' ? 'in' : 'out') + '">' + (t.dir === 'in' ? '收入' : '支出') + '</td>' +
        '<td class="' + (t.dir === 'in' ? 'in' : 'out') + '">' + escHtml(moneyStr(t.amount)) + '</td>' +
        '<td class="l">' + escHtml(srcTxt) + '</td>' +
        '<td class="l">' + escHtml(t.note || '') + '</td></tr>';
    });
    h += '</tbody></table>';
    if (txns.length > 50) h += '<div class="bzl-doc-note">共 ' + txns.length + ' 笔，仅显示前 50 笔。</div>';
    return h;
  }
  function showAnomDetail(ruleIdx, hitIdx) {
    var rec = currentRecSync();
    var wrap = $('bzlZjAnomDetail');
    if (!rec || !wrap) return;
    var anom = getAnomCached(rec);
    var r = anom.rules[ruleIdx];
    var hit = r && r.hits[hitIdx];
    if (!hit) return;
    wrap.innerHTML = '<div class="bzl-zj-sec-t" style="margin-top:8px">' + escHtml(r.id + ' ' + r.name + ' — ' + hit.label) + '</div>' +
      '<p class="bzl-doc-note">' + escHtml(hit.detail || '') + '命中均为待核线索，不构成认定。</p>' + txnTableHtml(hit.txns, rec) +
      '<div class="bzl-case-addrow"><button type="button" class="btn sm" data-zj-clue-anom="' + ruleIdx + ':' + hitIdx + '">写入线索清单</button></div>';
    if (wrap.scrollIntoView) wrap.scrollIntoView({ behavior: 'auto', block: 'nearest' });
  }
  function showRefluxDetail(loopIdx) {
    var rec = currentRecSync();
    var wrap = $('bzlZjRefluxDetail');
    if (!rec || !wrap) return;
    var rf = getRefluxCached(rec);
    var loop = rf.loops[loopIdx];
    if (!loop) return;
    wrap.innerHTML = '<div class="bzl-zj-sec-t" style="margin-top:8px">回流闭环 — 起点“' + escHtml(loop.startCp) + '” · ' + loop.segments + ' 段 · ' + loop.score + ' 分（' + escHtml(loop.level) + '）</div>' +
      '<p class="bzl-doc-note">命中均为待核线索，不构成认定；评分口径见 §六 D1（本软件自定口径）。</p>' + txnTableHtml(loop.txns, rec) +
      '<div class="bzl-case-addrow"><button type="button" class="btn sm" data-zj-clue-reflux="' + loopIdx + '">写入线索清单</button></div>';
    if (wrap.scrollIntoView) wrap.scrollIntoView({ behavior: 'auto', block: 'nearest' });
  }
  function renderAnomSections(rec) {
    rec = rec || currentRecSync();
    if (!rec) return;
    var anom = null;
    var anomWrap = $('bzlZjAnom');
    if (anomWrap) {
      if (!confirmItemOn(rec, 'tags')) {
        anomWrap.innerHTML = '<p class="bzl-doc-note">卡标签分析未勾选，未执行。请先在上方“案情确认”区勾选并开始分析。</p>';
      } else {
      anom = getAnomCached(rec);
      var h = '<p><label>研判场景 <select data-zj-analysis-template>' +
      Object.keys(ANALYSIS_TEMPLATES).map(function (key) {
        return '<option value="' + key + '"' + (key === rec.analysisTemplate ? ' selected' : '') + '>' +
          ANALYSIS_TEMPLATES[key].label + '</option>';
      }).join('') + '</select></label></p>' +
      '<p class="bzl-doc-note">场景选择本页重点展示的现有规则。命中原因和示例流水可逐项查看，阈值可在下方调整。</p>';
      var template = ANALYSIS_TEMPLATES[rec.analysisTemplate] || ANALYSIS_TEMPLATES.all;
      anom.rules.forEach(function (r, ri) {
        if (template.rules.length && !template.rules.includes(r.id)) return;
        h += '<div class="bzl-zj-rule"><b>' + escHtml(r.id + ' ' + r.name) + '</b>：' + escHtml(r.desc) + '<br>';
        if (r.hits.length) {
          h += '命中 ' + r.hits.length + ' 项：' + r.hits.map(function (hit, hi) {
            return '<button type="button" class="btn sm" data-zj-anom="' + ri + ':' + hi + '">' + escHtml(hit.label) + '</button>';
          }).join(' ');
        } else h += '无命中。';
        if (r.notEvaluated) h += '<br><span class="bzl-doc-note">未评估：' + escHtml(r.notEvaluated) + '</span>';
        h += '</div>';
      });
      anomWrap.innerHTML = h;
      var selector = anomWrap.querySelector('[data-zj-analysis-template]');
      selector.addEventListener('change', async function () {
        var active = currentRecSync();
        if (!active || active.id !== rec.id || _importBusy || traceBatchRunning) return;
        var saved = await saveRec(Object.assign({}, active, { analysisTemplate: selector.value }), true);
        if (saved && _currentId === saved.id) {
          var detail = $('bzlZjAnomDetail');
          if (detail) detail.innerHTML = '';
          renderAnomSections(saved);
        }
      });
      }
    }
    var profWrap = $('bzlZjProfiles');
    if (profWrap) {
      var profs = buildProfiles(rec, {});
      if (!profs.length) profWrap.innerHTML = '<div class="bzl-zj-empty">暂无人员画像，先导入账单。</div>';
      else {
        var ph = '<p class="bzl-doc-note">按对手方汇总；特征标签按 §六 D5、深夜占比按 §六 D6（0–6 点，占比 &gt;30% 提示），均为本软件自定口径。点一行展开单人画像卡。</p>';
        ph += '<table class="bzl-zj-tbl"><thead><tr><th>对手方</th><th>进账笔数</th><th>进账（元）</th><th>出账笔数</th><th>出账（元）</th><th>特征标签</th><th>深夜占比</th><th>高频时段</th><th>人员类型</th></tr></thead><tbody>';
        profs.slice(0, 20).forEach(function (p) {
          ph += '<tr data-zj-prof="' + escHtml(p.cp) + '"><td class="l">' + escHtml(p.cp) + '</td><td>' + p.inCount + '</td><td class="in">' + escHtml(moneyStr(p.inAmt)) + '</td>' +
            '<td>' + p.outCount + '</td><td class="out">' + escHtml(moneyStr(p.outAmt)) + '</td>' +
            '<td class="l">' + escHtml(p.tags.join('、') || '—') + '</td>' +
            '<td>' + p.nightPct + '%' + (p.nightHit ? ' · 提示' : '') + '</td>' +
            '<td>' + (p.peakHour >= 0 ? p.peakHour + ' 点（' + p.peakCount + ' 笔）' : '—') + '</td><td>' + escHtml(p.cpType || '未知') + '</td></tr>';
        });
        ph += '</tbody></table>';
        if (profs.length > 20) ph += '<div class="bzl-doc-note">对手方共 ' + profs.length + ' 个，仅显示前 20 个。</div>';
        profWrap.innerHTML = ph;
      }
    }
    var rfWrap = $('bzlZjReflux');
    if (rfWrap) {
      if (!confirmItemOn(rec, 'infer')) {
        rfWrap.innerHTML = '<p class="bzl-doc-note">资金推断未勾选，未执行。请先在上方“案情确认”区勾选并开始分析。</p>';
      } else {
      var rf = getRefluxCached(rec);
      if (!rf.loops.length) rfWrap.innerHTML = '<div class="bzl-zj-empty">未发现回流闭环（闭环 2–6 段、间隔≤72 小时、金额比 0.8–1.25，评分≥70 疑似、≥85 重点，本软件自定口径）。</div>';
      else {
        var rh = '<p class="bzl-doc-note">闭环 2–6 段、间隔≤72 小时、金额比 0.8–1.25；评分 = 0.5×金额 + 0.3×时间 + 0.2×段数，≥70 疑似、≥85 重点（§六 D1，本软件自定口径）。命中均为待核线索，不构成认定。</p>';
        rf.loops.forEach(function (lp, li) {
          rh += '<div class="bzl-zj-rule">起点“' + escHtml(lp.startCp) + '” · ' + lp.segments + ' 段 · ' + lp.score + ' 分（' + escHtml(lp.level) + '） ' +
            '<button type="button" class="btn sm" data-zj-reflux="' + li + '">查看</button></div>';
        });
        rfWrap.innerHTML = rh;
      }
      }
    }
    var gWrap = $('bzlZjGather');
    if (gWrap) {
      var gr = computeGatherRates(rec, {});
      var gh = '<p class="bzl-doc-note">按 §六 D4（本软件自定口径：去最大单户后的分散度；对手方≥5 个时计算）。归集率/分散率 ≥' + rec.settings.gatherRateHit + '% 提示。</p>';
      gh += '<div class="bzl-zj-rule">归集：' + gr.gather.rate + '%（对手方 ' + gr.gather.cps + ' 个，转入 ' + moneyStr(gr.gather.total) + ' 元' + (gr.gather.maxCp ? '，最大单户“' + escHtml(gr.gather.maxCp) + '” ' + moneyStr(gr.gather.maxAmt) + ' 元' : '') + '）' + (gr.gather.hit ? ' · 提示：归集特征' : '') + '</div>';
      gh += '<div class="bzl-zj-rule">分散：' + gr.disperse.rate + '%（对手方 ' + gr.disperse.cps + ' 个，转出 ' + moneyStr(gr.disperse.total) + ' 元' + (gr.disperse.maxCp ? '，最大单户“' + escHtml(gr.disperse.maxCp) + '” ' + moneyStr(gr.disperse.maxAmt) + ' 元' : '') + '）' + (gr.disperse.hit ? ' · 提示：分散特征' : '') + '</div>';
      gWrap.innerHTML = gh;
    }
    var advWrap = $('bzlZjAdvice');
    if (advWrap) {
      if (!confirmItemOn(rec, 'infer')) {
        advWrap.innerHTML = '<p class="bzl-doc-note">资金推断未勾选，未执行。请先在上方“案情确认”区勾选并开始分析。</p>';
      } else {
      var adv = buildAdvice(rec, anom || getAnomCached(rec));
      if (!adv.length) advWrap.innerHTML = '<div class="bzl-zj-empty">本次分析无规则命中，暂无侦查建议。</div>';
      else {
        var ah = '<p class="bzl-doc-note">模板化文字，按命中规则逐条给下一步建议；“宜”为建议性表述，不构成认定。</p><ol>';
        adv.forEach(function (a) { ah += '<li>' + escHtml(a.text) + '</li>'; });
        advWrap.innerHTML = ah + '</ol>';
      }
      }
    }
    R89_RULE_SETTINGS.forEach(function (spec) {
      var inp = $('bzlZjRs_' + spec.key);
      if (inp && document.activeElement !== inp) inp.value = String(rec.settings[spec.key]);
    });
  }
  /* 导入校验与预览：只对直接选的 csv/xlsx 做校验预览；压缩包提示先导入。 */
  function previewImport() {
    var fileIn = $('bzlZjFileIn');
    var dirIn = $('bzlZjDirIn');
    var wrap = $('bzlZjImportPreview');
    if (!wrap) return;
    var files = [];
    if (fileIn && fileIn.files) for (var i = 0; i < fileIn.files.length; i++) files.push(fileIn.files[i]);
    if (dirIn && dirIn.files) for (var j = 0; j < dirIn.files.length; j++) files.push(dirIn.files[j]);
    if (!files.length) { wrap.innerHTML = '<div class="bzl-zj-empty">请先选择账单文件（可多选）或整个账单文件夹。</div>'; return; }
    var gen = ++_previewGen;
    var targetId = _currentId;
    wrap.innerHTML = '<div class="bzl-zj-empty">正在校验…</div>';
    var chain = Promise.resolve();
    var out = '';
    files.forEach(function (f) {
      chain = chain.then(function () {
        if (gen !== _previewGen || _currentId !== targetId) return;
        var lower = String(f.name || '').toLowerCase();
        if (/\.zip$|\.7z$|\.rar$|\.7z\.\d{3}$|\.part\d+\.rar$|\.r\d{2}$/.test(lower)) {
          out += '<div class="bzl-zj-rule">“' + escHtml(f.name) + '”：压缩包暂不支持导入前校验，导入后请看导入报告。</div>';
          return;
        }
        return f.arrayBuffer().then(function (buf) {
          if (gen !== _previewGen || _currentId !== targetId) return;
          var v = validateImportFile(f.name, buf, 'auto');
          out += '<div class="bzl-zj-rule"><b>' + escHtml(f.name) + '</b>：' + (v.notSupported ? escHtml(v.message || '暂不支持校验') : ('预计导入 ' + v.totalTxns + ' 笔，问题 ' + v.problems.length + ' 条' + (v.skipped ? '，跳过 ' + v.skipped + ' 行' : '') + (v.ok ? '' : '（有硬问题，导入后相关行会被跳过）'))) + '</div>';
          if (v.problems && v.problems.length) {
            out += '<div class="bzl-doc-note">' + v.problems.slice(0, 10).map(function (p) { return '第 ' + p.line + ' 行：' + escHtml(p.message) + (p.kind === 'error' ? '（硬问题）' : '（提示）'); }).join('<br>') + '</div>';
          }
          if (v.preview && v.preview.length) {
            out += '<p class="bzl-doc-note">预览前 ' + v.preview.length + ' 笔：</p>' + txnTableHtml(v.preview.map(function (t) { return { date: t.date, time: t.time, dir: t.dir, amount: t.amount, counterparty: t.counterparty, account: t.account || '', note: '', source: '', fileName: f.name, fileLine: t.fileLine || 0 }; }), currentRecSync());
          }
        }).catch(function (e) {
          out += '<div class="bzl-zj-rule">“' + escHtml(f.name) + '”校验失败：' + escHtml(e && e.message ? e.message : e) + '</div>';
        });
      });
    });
    chain.then(function () {
      if (gen !== _previewGen || _currentId !== targetId) return;
      out += '<p class="bzl-doc-note">确认无误后点“开始导入”。校验通过不代表全部行都能导入（去重与行级跳过以导入报告为准）。</p>';
      wrap.innerHTML = out;
    });
  }

  /* R95 OCR 票据：选票据照片 → 识别 → parseOcrBillLines → 确认框（可改 CSV
   * 文本）→ 合成 CSV File（OCR-<图名>.csv）注入 bzlZjFileIn，走现有
   * 校验/导入链路（整文件 SHA-256 去重 + 导入报告 + 来源记录 fileName 溯源）。
   * 补 parseBillPdf:1020“扫描件无文字层”的缺口。 */
  function injectOcrCsv(csvText, imgName) {
    var fileIn = $('bzlZjFileIn');
    var dirIn = $('bzlZjDirIn');
    if (!fileIn) return false;
    var base = String(imgName || '票据').replace(/\.[^.]+$/, '').replace(/[:\\/?*"<>|]/g, '-');
    var f = new File([csvText], 'OCR-' + base + '.csv', { type: 'text/csv;charset=utf-8' });
    var dt = new DataTransfer();
    dt.items.add(f);
    fileIn.files = dt.files;
    if (dirIn) dirIn.value = '';
    return true;
  }
  function openBillPhoto() {
    if (!window.__bzlOcr) { toast('OCR 模块未就绪，请稍后再试。'); return; }
    var rec = currentRecSync();
    if (!rec) { toast('请先打开一份资金分析。'); return; }
    window.__bzlOcr.pickImage().then(function (files) {
      if (!files.length) return;
      var file = files[0];
      toast('正在识别票据照片…');
      return window.__bzlOcr.recognizeFile(file).then(function (res) {
        var rows = parseOcrBillLines(res.text, res.lines);
        /* 设计 §5.2：识别出 0 笔有效交易 → 不进预览，toast。 */
        if (!rows.length) {
          toast('未识别到有效交易行，请换一张更清晰的票据照片。');
          return;
        }
        showBillOcrDialog(file, res, rows);
      });
    }).catch(function (e) {
      toast('识别失败，请重试或手输（' + (e && e.message ? e.message : e) + '）。');
    });
  }
  function showBillOcrDialog(file, res, rows) {
    var warnLines = [];
    warnLines.push('图片：' + file.name + '　整体置信度 ' + res.confidence + '%（' + res.core + ' 核心）');
    warnLines.push('解析出 ' + rows.length + ' 笔；无日期或无金额的行已跳过 ' +
      Math.max(0, res.lines.length - rows.length) + ' 行（以导入报告为准）。');
    if (rows.some(function (r) { return r.yearGuessed; }))
      warnLines.push('只有月-日（无年）的行已按当年补年，请核对。');
    if (rows.some(function (r) { return r.dirGuessed; }))
      warnLines.push('回单无方向词，方向按付款户名判为支出，请核对（可在下方 CSV 里改）。');
    var low = res.lines.filter(function (l) { return l.confidence < 60; });
    if (low.length) {
      warnLines.push('以下行置信度偏低，请重点核对金额：' +
        low.slice(0, 5).map(function (l) { return '「' + l.text + '」'; }).join('、'));
    }
    warnLines.push('金额请逐字核对；确认无误后点 [开始导入]，或先点 [校验与预览] 看校验结果。');
    var body = document.createElement('div');
    body.setAttribute('style', 'display:flex;flex-direction:column;gap:10px;');
    if (rows.length) {
      var tbl = '<table class="bzl-zj-tbl"><thead><tr><th>日期</th><th>方向</th><th>金额</th><th>对方户名</th><th>行</th></tr></thead><tbody>';
      rows.forEach(function (r) {
        tbl += '<tr><td>' + escHtml(r.date) + '</td><td>' + (r.dir === 'in' ? '收入' : '支出') + '</td><td>' +
          Number(r.amount).toFixed(2) + '</td><td class="l">' + escHtml(r.counterparty || '—') + '</td><td>' + r.fileLine + '</td></tr>';
      });
      tbl += '</tbody></table>';
      var div = document.createElement('div');
      div.innerHTML = tbl;
      body.appendChild(div);
    } else {
      var none = document.createElement('div');
      none.className = 'bzl-zj-empty';
      none.textContent = '未解析出任何交易行：请确认照片是银行回单/流水截图（含日期与金额），或换一张更清晰的照片。';
      body.appendChild(none);
    }
    var ta = document.createElement('textarea');
    ta.value = billRowsToCsv(rows);
    ta.setAttribute('style', 'width:100%;min-height:110px;padding:8px;border:1px solid var(--border,#ccc);border-radius:6px;font-size:13px;line-height:1.6;font-family:inherit;box-sizing:border-box;background:var(--input-bg,#fff);color:var(--text,#111);');
    ta.setAttribute('aria-label', '识别结果 CSV（可编辑）');
    body.appendChild(ta);
    if (document.getElementById('appDlg')) return;
    var thumbUrl = URL.createObjectURL(file);
    var dlg = window.__bzlOcr.openConfirm({
      title: '识别票据照片——请逐字核对金额后导入',
      warn: warnLines.join('\n'),
      thumb: thumbUrl,
      body: body,
      onClose: function () { URL.revokeObjectURL(thumbUrl); },
      buttons: [
        { label: '取消', cls: 'btn', id: 'appDlgCancel', onClick: function () {
          window.__bzlOcr.closeDialog();
        } },
        { label: '校验与预览', cls: 'btn', id: 'appDlgPreview', disabled: !rows.length, onClick: function () {
          if (!injectOcrCsv(ta.value, file.name)) { toast('导入面板未就绪。'); return; }
          window.__bzlOcr.closeDialog();
          previewImport();
        } },
        { label: '开始导入', cls: 'btn primary', id: 'appDlgOk', disabled: !rows.length, onClick: function () {
          if (!injectOcrCsv(ta.value, file.name)) { toast('导入面板未就绪。'); return; }
          window.__bzlOcr.closeDialog();
          doImport();
        } }
      ]
    });
    if (!dlg) URL.revokeObjectURL(thumbUrl);
  }

  /* 整文件跳过数后缀（R78）：整文件 SHA-256 去重是“跳过”不是“错误”，
   * 只在 >0 时出现；各处摘要（报告表/历史/Word/PDF/toast）口径一致。 */
  function skippedFilesSuffix(totals) {
    return (totals && totals.skippedFiles) ? '，整文件跳过 ' + totals.skippedFiles + ' 个' : '';
  }
  /* ---------- 导入报告渲染 ---------- */
  function renderReportTable(rep) {
    if (!rep) return '<div class="bzl-zj-empty">暂无导入报告。</div>';
    var h = '<div class="bzl-doc-note">批次 ' + escHtml(rep.batchId) + ' · ' +
      escHtml(String(rep.startedAt || '').slice(0, 19).replace('T', ' ')) + ' · 耗时 ' + (rep.durationMs / 1000).toFixed(1) + ' 秒；' +
      '文件 ' + rep.totals.files + ' 个，解析 ' + rep.totals.parsed + ' 笔，新增 ' + rep.totals.added + ' 笔，' +
      '重复 ' + rep.totals.dup + ' 笔，跳过 ' + rep.totals.skipped + ' 笔，错误 ' + rep.totals.errors + ' 条' + skippedFilesSuffix(rep.totals) + '。</div>';
    h += '<table class="bzl-zj-tbl"><thead><tr><th>文件</th><th>类型</th><th>总行</th><th>解析</th><th>新增</th><th>重复</th><th>跳过</th><th>入账（解析 / 入库）</th><th>支出（解析 / 入库）</th><th>耗时</th><th>错误</th></tr></thead><tbody>';
    (rep.files || []).forEach(function (f) {
      h += '<tr><td class="l">' + escHtml(f.name) + '</td><td>' + escHtml(f.kind || '') + '</td>' +
        '<td>' + f.rows + '</td><td>' + f.parsed + '</td><td>' + f.added + '</td><td>' + f.dup + '</td>' +
        '<td>' + f.skipped + '</td><td>' + (f.amounts ? moneyStr(f.amounts.parsedIn / 100) + ' / ' + moneyStr(f.amounts.addedIn / 100) : '—') +
        '</td><td>' + (f.amounts ? moneyStr(f.amounts.parsedOut / 100) + ' / ' + moneyStr(f.amounts.addedOut / 100) : '—') +
        '</td><td>' + (f.durationMs / 1000).toFixed(1) + 's</td>' +
        '<td class="l">' + escHtml((f.errors || []).join('；') || '—') + '</td></tr>';
    });
    h += '</tbody></table>';
    return h;
  }
  function renderImportReport(rec) {
    var panelRep = $('bzlZjImportReport');
    var hist = $('bzlZjReports');
    var detail = $('bzlZjReportDetail');
    var reps = (rec && rec.importReports) || [];
    var latest = reps[0] || null;
    if (panelRep) panelRep.innerHTML = latest ? renderReportTable(latest) : '';
    if (!hist || !detail) return;
    if (!reps.length) {
      hist.innerHTML = '<div class="bzl-zj-empty">暂无导入报告。批量导入后，这里会保留最近 10 批的导入报告。</div>';
      detail.innerHTML = '';
      return;
    }
    var h = '';
    reps.forEach(function (rep, i) {
      h += '<div class="bzl-zj-src"><div class="bzl-zj-src-main"><div class="bzl-zj-src-name">' +
        escHtml(String(rep.startedAt || '').slice(0, 19).replace('T', ' ')) + ' · ' + rep.totals.files + ' 个文件</div>' +
        '<div class="bzl-zj-src-meta">新增 ' + rep.totals.added + ' 笔 · 重复 ' + rep.totals.dup + ' 笔 · 跳过 ' + rep.totals.skipped + ' 笔 · 错误 ' + rep.totals.errors + ' 条' + skippedFilesSuffix(rep.totals) + ' · ' + (rep.durationMs / 1000).toFixed(1) + ' 秒</div></div>' +
        '<button type="button" class="btn sm" data-zj-viewrep="' + escHtml(rep.batchId) + '">查看</button></div>';
    });
    hist.innerHTML = h;
    hist.querySelectorAll('[data-zj-viewrep]').forEach(function (btn) {
      btn.addEventListener('click', function () {
        _viewReport = btn.getAttribute('data-zj-viewrep') || '';
        renderImportReport(currentRecSync());
      });
    });
    var target = latest;
    if (_viewReport) {
      for (var i = 0; i < reps.length; i++) if (reps[i].batchId === _viewReport) { target = reps[i]; break; }
    }
    detail.innerHTML = renderReportTable(target);
  }
  /* ---------- 质检渲染 ---------- */
  function renderQc(rec) {
    var wrap = $('bzlZjQc');
    if (!wrap) return;
    var qc = runQualityCheck(rec);
    var h = '<div class="bzl-doc-note">' + escHtml(qc.summary) + '。质检未通过时，Word / PDF / Excel 导出均被拦截，不出文件。</div>';
    h += '<table class="bzl-zj-tbl"><thead><tr><th>编号</th><th>检查项</th><th>结果</th><th>说明</th></tr></thead><tbody>';
    qc.checks.forEach(function (c) {
      var cls = c.status === 'pass' ? 'bzl-zj-qc-pass' : c.status === 'fail' ? 'bzl-zj-qc-fail' : 'bzl-zj-qc-skip';
      h += '<tr><td>' + escHtml(c.id) + '</td><td>' + escHtml(c.name) + '</td><td class="' + cls + '">' + qcStatusLabel(c.status) + '</td><td class="l">' + escHtml(c.detail) + '</td></tr>';
    });
    h += '</tbody></table>';
    h += '<div class="bzl-case-addrow"><button type="button" class="btn sm" id="bzlZjQcBtn">重新质检</button></div>';
    wrap.innerHTML = h;
    var btn = $('bzlZjQcBtn');
    if (btn) btn.addEventListener('click', function () { renderQc(currentRecSync()); });
  }

  /* ---------- 导入 ---------- */
  function doImport() {
    var rec = currentRecSync();
    var fileIn = $('bzlZjFileIn');
    var dirIn = $('bzlZjDirIn');
    var msg = $('bzlZjImportMsg');
    if (!rec) { if (msg) msg.textContent = '请先打开一份资金分析。'; return; }
    if (_importBusy || traceBatchRunning) { toast('请等待当前资金任务完成。'); return; }
    var files = [];
    if (fileIn && fileIn.files) for (var i = 0; i < fileIn.files.length; i++) files.push(fileIn.files[i]);
    if (dirIn && dirIn.files) for (var j = 0; j < dirIn.files.length; j++) files.push(dirIn.files[j]);
    if (!files.length) {
      if (msg) msg.textContent = '请先选择账单文件（可多选）或整个账单文件夹。';
      return;
    }
    var kindSel = $('bzlZjKindSel');
    var kindHint = kindSel ? kindSel.value : 'auto';
    var ownerInput = $('bzlZjImportOwner');
    var ownerValue = ownerInput ? ownerInput.value.trim() : '';
    var ownerAccount = upstreamAccount(ownerValue);
    if (ownerValue && !ownerAccount) {
      if (msg) msg.textContent = '归属账号请输入完整号码，不能使用遮挡号码或姓名。';
      ownerInput.focus();
      return;
    }
    if (msg) msg.textContent = '正在导入 ' + files.length + ' 个文件…（压缩包会先解包）';
    _importBusy = true;
    var pw = undefined; /* R89-ZJ-DOIMPORT-PW */
    /* R89-ZJ-DOIMPORT-PW2：Electron 渲染进程不支持 window.prompt（调用
     * 即抛 "prompt() is not supported"，导入会被拦在 prompt 处），所以
     * 密码改由导入面板的内联密码框 #bzlZjArcPw 读入；留空 = 无密码。 */
    var pwEl = $('bzlZjArcPw');
    if (pwEl && pwEl.value) pw = pwEl.value;
    var targetId = rec.id;
    var controller = new AbortController();
    var cancel = $('bzlZjCancelImport');
    if (cancel) {
      cancel.hidden = false;
      cancel.disabled = false;
      cancel.onclick = function () {
        controller.abort();
        cancel.disabled = true;
        if (msg) msg.textContent = '正在取消，等待当前文件处理返回。';
      };
    }
    importFiles(rec, files, kindHint, { password: pw, ownerAccount: ownerAccount, signal: controller.signal,
      onProgress: function (position, total, name) {
        if (msg && _currentId === targetId) msg.textContent = '正在导入 ' + position + ' / ' + total + ' · ' + name;
      }
    }).then(function (rep) {
      _importBusy = false;
      if (_currentId !== targetId) return;
      if (msg) {
        msg.textContent = '导入完成：文件 ' + rep.totals.files + ' 个，解析 ' + rep.totals.parsed +
          ' 笔，新增 ' + rep.totals.added + ' 笔，重复 ' + rep.totals.dup + ' 笔，跳过 ' +
          rep.totals.skipped + ' 笔，错误 ' + rep.totals.errors + ' 条' + skippedFilesSuffix(rep.totals) + '，用时 ' + (rep.durationMs / 1000).toFixed(1) + ' 秒。' +
          ((rep.totals.errors || rep.totals.skippedFiles) ? '详见下方导入报告。' : '');
      }
      if (!rep.totals.errors) {
        if (fileIn) fileIn.value = '';
        if (dirIn) dirIn.value = '';
        if (ownerInput) ownerInput.value = '';
      } else if (msg) msg.textContent += ' 保留了本批选择，可修正后重试。';
      _viewReport = '';
      renderAll(Boolean(_upstreamQuery && rep.totals.added));
    }).catch(function (e) {
      _importBusy = false;
      if (_currentId !== targetId) return;
      if (msg) msg.textContent = e && e.name === 'AbortError' ? e.message : '导入失败：' + (e && e.message ? e.message : e);
    }).finally(function () {
      if (cancel) { cancel.hidden = true; cancel.onclick = null; }
    });
  }

  /* ---------- 导出 ---------- */
  function currentRecForExport() {
    var rec = currentRecSync();
    if (!rec) return Promise.resolve(null);
    return saveRec(rec).then(function () { return rec; });
  }
  function exportFileBase(rec) {
    return '资金分析报告' + (displayName(rec) ? '-' + displayName(rec) : ''); /* R89-ZJ-EXPORTBASE */
  }
  /* R92-⑨：报告前质检硬门控——数字对不上就不让出报告。未通过时
   * 不出文件（Word/PDF/Excel 三处同门），toast 列出未通过项，
   * 详情见页面质检表；修正数据或重新导入、质检通过后再导出。
   * R78 的“未通过只出草稿版报告”路径已关闭。 */
  function qcGate(rec) {
    var qc = runQualityCheck(rec);
    if (qc.passed) return qc;
    var items = qc.checks.filter(function (c) { return c.status === 'fail'; })
      .map(function (c) { return c.id + ' ' + c.name; }).join('、');
    toast('质检未通过，不能出报告：' + items + '（详见质检表）');
    return null;
  }
  function exportWord() {
    currentRecForExport().then(function (rec) {
      if (!rec) { toast('没有可导出的资金分析'); return; }
      var b = window.biluDesktop;
      if (!b || typeof b.exportWordDocx !== 'function') { toast('Word 导出不可用'); return; }
      var qc = qcGate(rec);
      if (!qc) return;
      var m = buildWordModel(rec, qc);
      return Promise.resolve(b.exportWordDocx(m, exportFileBase(rec))).then(function (res) {
        if (res && res.ok === false && !res.canceled) toast('Word 导出失败：' + (res.error || '未知错误'));
      });
    }).catch(function (e) { toast('Word 导出失败：' + (e && e.message ? e.message : e)); });
  }
  function exportPdf() {
    currentRecForExport().then(function (rec) {
      if (!rec) { toast('没有可导出的资金分析'); return; }
      var b = window.biluDesktop;
      if (!b || typeof b.exportPdf !== 'function') { toast('PDF 导出不可用'); return; }
      var qc = qcGate(rec);
      if (!qc) return;
      return Promise.resolve(b.exportPdf(buildPdfHtml(rec, qc), exportFileBase(rec))).then(function (res) {
        if (res && res.ok === false && !res.canceled) toast('PDF 导出失败：' + (res.error || '未知错误'));
      });
    }).catch(function (e) { toast('PDF 导出失败：' + (e && e.message ? e.message : e)); });
  }
  function exportExcel() {
    currentRecForExport().then(function (rec) {
      if (!rec) { toast('没有可导出的资金分析'); return; }
      if (typeof window.XLSX === 'undefined' || !window.XLSX.utils || !window.XLSX.write) {
        toast('Excel 导出库未加载（vendor/xlsx.full.min.js），请重装本版本');
        return;
      }
      var qc = qcGate(rec);
      if (!qc) return;
      var model = buildXlsxModel(rec, qc, { lassoCps: _lassoSet });
      var wb = window.XLSX.utils.book_new();
      model.sheets.forEach(function (sh) {
        var ws = window.XLSX.utils.aoa_to_sheet(sh.rows);
        window.XLSX.utils.book_append_sheet(wb, ws, sh.name);
      });
      var out;
      try { out = window.XLSX.write(wb, { bookType: 'xlsx', type: 'array' }); }
      catch (e) { toast('Excel 生成失败：' + (e && e.message ? e.message : e)); return; }
      saveBlobNative(new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
        exportFileBase(rec) + '.xlsx', 'Excel 工作簿', 'xlsx'); /* R93 AU-L13：原生另存为框 */
    }).catch(function (e) { toast('Excel 导出失败：' + (e && e.message ? e.message : e)); });
  }
  function exportGraphSvg() {
    var rec = currentRecSync();
    if (!rec || !_curGraph) { toast('没有可导出的关系图'); return; }
    var name = '资金关系图' + (rec.caseName ? '-' + rec.caseName : '') + '.svg';
    saveBlobNative(new Blob([_curGraph.svg], { type: 'image/svg+xml' }), name, 'SVG 图像', 'svg'); /* R93 AU-L13：原生另存为框 */
  }
  function exportGraphPng() {
    var rec = currentRecSync();
    if (!rec || !_curGraph) { toast('没有可导出的关系图'); return; }
    var svgText = _curGraph.svg;
    var blob = new Blob([svgText], { type: 'image/svg+xml;charset=utf-8' });
    var url = URL.createObjectURL(blob);
    var img = new Image();
    img.onload = function () {
      try {
        var scale = 2;
        var canvas = document.createElement('canvas');
        canvas.width = 880 * scale;
        canvas.height = Math.max(320, 120 + _curGraph.nodes.length * 46) * scale;
        var ctx = canvas.getContext('2d');
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
        canvas.toBlob(function (b) {
          URL.revokeObjectURL(url);
          if (!b) { toast('PNG 生成失败'); return; }
          saveBlobNative(b, '资金关系图' + (rec.caseName ? '-' + rec.caseName : '') + '.png', 'PNG 图像', 'png'); /* R93 AU-L13：原生另存为框 */
        }, 'image/png');
      } catch (e) {
        URL.revokeObjectURL(url);
        toast('PNG 生成失败：' + (e && e.message ? e.message : e));
      }
    };
    img.onerror = function () {
      URL.revokeObjectURL(url);
      toast('PNG 生成失败（SVG 渲染失败）');
    };
    img.src = url;
  }
  function exportGraphPdf() {
    currentRecForExport().then(function (rec) {
      if (!rec) { toast('没有可导出的关系图'); return; }
      var b = window.biluDesktop;
      if (!b || typeof b.exportPdf !== 'function') { toast('PDF 导出不可用'); return; }
      var g = buildRelationGraph(rec, {
        dirFilter: _relOpts.dirFilter, topN: _relOpts.topN, query: _relOpts.query
      });
      return Promise.resolve(b.exportPdf(buildGraphPdfHtml(rec, g), '资金关系图' + (rec.caseName ? '-' + rec.caseName : ''))).then(function (res) {
        if (res && res.ok === false && !res.canceled) toast('PDF 导出失败：' + (res.error || '未知错误'));
      });
    }).catch(function (e) { toast('PDF 导出失败：' + (e && e.message ? e.message : e)); });
  }

  /* ---------- 对外接口 ---------- */
  var _armed = false;
  function arm() {
    if (_armed) return true;
    _armed = true;
    return true;
  }
  window.__bzlZijin = {
    arm: arm,
    list: loadList, listSync: listSync, get: getRec, getByCase: getByCase,
    create: createRec, remove: removeRec, save: saveRec, setCase: setCase,
    clearCase: clearCase, createForCase: createForCase,
    importTxns: importTxns, importFiles: importFiles, removeSource: removeSource, clearAll: clearAll,
    analyze: analyze, topRankings: topRankings, buildRelationGraph: buildRelationGraph,
    traceChain: traceChain, traceUpstream: traceUpstream, traceTransfer: traceTransfer, traceAmounts: traceAmounts, findAccountAcrossCases: findAccountAcrossCases, victimLedger: victimLedger, calculateMixedFlow: calculateMixedFlow, calculateRefundScenario: calculateRefundScenario, accountFlowProfile: accountFlowProfile, snapshotUpstream: snapshotUpstream, runQualityCheck: runQualityCheck, qcGate: qcGate, traceTxn: traceTxn,
    filterByPeriod: filterByPeriod, buildXlsxModel: buildXlsxModel,
    parseBillText: parseBillText, parseBillXlsx: parseBillXlsx, parseBillPdf: parseBillPdf,
    parseOcrBillLines: parseOcrBillLines, billRowsToCsv: billRowsToCsv,
    parsePdfLines: parsePdfLines, findPdfColumns: findPdfColumns,
    readZipEntries: readZipEntries, readArchiveEntries: readArchiveEntries,
    isMultiVolumeArchive: isMultiVolumeArchive, flattenArchiveFiles: flattenArchiveFiles,
    mapArchiveError: mapArchiveError, loadLibArchive: loadLibArchive, sha256Hex: sha256Hex,
    parseAmount: parseAmount, parseDate: parseDate, extractDateTime: extractDateTime,
    buildWordModel: buildWordModel, buildPdfHtml: buildPdfHtml, buildGraphPdfHtml: buildGraphPdfHtml,
    showZijinPage: showZijinPage, hideZijinPage: hideZijinPage,
    showZijinListPage: showZijinListPage, renderZijinList: renderZijinList,
    analyzeAnomalies: analyzeAnomalies, buildAdvice: buildAdvice, detectReflux: detectReflux,
    refluxScore: refluxScore, computeGatherRates: computeGatherRates, buildProfiles: buildProfiles,
    validateImportText: validateImportText, validateImportFile: validateImportFile,
    canonicalCp: canonicalCp, normAccount: normAccount, parseAliasText: parseAliasText,
    aliasesToText: aliasesToText, parseVolumeSetName: parseVolumeSetName,
    groupVolumeFiles: groupVolumeFiles, concatVolumeParts: concatVolumeParts,
    renameRec: renameRec, displayName: displayName, R89_RULE_DEFS: R89_RULE_DEFS,
    R89_RULE_SETTINGS: R89_RULE_SETTINGS, scopedTxns: scopedTxns, /* R89-ZJ-EXPORTS */
    ZJ_HOLIDAY_WINDOWS: ZJ_HOLIDAY_WINDOWS, zjInHolidayWindow: zjInHolidayWindow,
    normClue: normClue, normTask: normTask, normAsset: normAsset, normConfirm: normConfirm,
    addClue: addClue, setClueStatus: setClueStatus, confirmClue: confirmClue,
    addClueFromCp: addClueFromCp, addClueFromAnom: addClueFromAnom,
    addClueFromReflux: addClueFromReflux, addClueFromTask: addClueFromTask,
    createTask: createTask, runTask: runTask, executeTask: executeTask,
    setCpType: setCpType, isConfirmed: isConfirmed, confirmItemOn: confirmItemOn,
    hasClueSource: hasClueSource, importPropertyFiles: importPropertyFiles,
    setLasso: setLasso, clearLasso: clearLasso, getLasso: getLasso,
    confirmSubjects: confirmSubjects, assetSummaryRows: assetSummaryRows
  };
  window.__bzlShowZijinPage = showZijinPage;
  window.__bzlShowZijinListPage = showZijinListPage;
  window.__bzlHideZijinPage = hideZijinPage;
})();

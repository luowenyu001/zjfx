/* C2 编辑器侧：笔录问答联动资金分析（2026-12-02 新功能轮，设计见 bugfix/C2C3-DMSEEK-DESIGN.md §1）。
 * 只读抽取 + 候选面板 + 逐条确认/驳回；确认动作走 window.__bzlZijin.importTxns。
 * 本文件是唯一可改文件（新建）；绝不碰既有文件。Phase B 负责“提取线索”按钮接入，
 * 本模块只暴露 window.__bzlClue（arm 幂等）。
 *
 * 铁律：
 * - 确认前绝不落库：候选只活在 rec.clues（pending）与本模块内存里，不进 txns /
 *   analyze / TOP / 关系图；确认是单条动作，无“全部确认”。
 * - 所有候选均标“待核线索，不构成认定”。
 * - 结构门：date / amount / dir 缺一不可确认；amount === 0 跳过。
 * - tmp 稿首存前不写库（docId 为 tmp- 时确认直接拒绝，待 __bzlNoteSavedDraft
 *   认领后再确认）；0 字空稿跳过（D89 守卫，qaStateOf 的 empty 同款）。
 * - 只处理问答类型（inquire / interro / panwen）；切签落定前不抽取
 *   （__bzlPrintGateState().settling）；绝不读 __paperPrint.state.body（D87 同族滞后）。
 * - note 固定写 "笔录线索" + 线索 id，不塞自由引文（否则 txnKey 去重失效）。
 * - 测试数据一律合成数据，绝不动用户真实案件数据。
 *
 * 依赖（运行时懒取，不要求加载时序）：window.__bzlCompare（parseBodyQA /
 * qaStateOf / normText / birthFromId）、window.__bzlZijin（parseAmount /
 * extractDateTime / normAccount / getByCase / create / save / importTxns /
 * get / showZijinPage / createForCase）、window.__bzlCases（caseOfBilu）、
 * window.__bzlArchive（listEntries）、window.__bzlGetCurrentDocId /
 * __bzlGetActiveTabId / __bzlGetTabPendingCase / __bzlPrintGateState /
 * __bzlShowToast。取不到时纯函数走本地同款回退，DOM 功能 toast 说明。
 */
(function () {
  'use strict';

  /* ================= 小工具 ================= */
  function $(id) { return (typeof document !== 'undefined') ? document.getElementById(id) : null; }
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
  function toast(msg) {
    try {
      if (typeof window !== 'undefined' && typeof window.__bzlShowToast === 'function') {
        window.__bzlShowToast(msg); return;
      }
    } catch (e) {}
    try {
      var t = document.createElement('div');
      t.className = 'bzl-case-toast';
      t.textContent = msg;
      document.body.appendChild(t);
      setTimeout(function () { if (t.parentNode) t.parentNode.removeChild(t); }, 2600);
    } catch (e) {}
  }
  function uid(p) {
    return p + '-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 7);
  }
  function todayStr() {
    var d = new Date();
    function p(n) { return (n < 10 ? '0' : '') + n; }
    return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate());
  }
  function normText(s) {
    return String(s == null ? '' : s).replace(/\s+/g, ' ').trim();
  }
  function escHtml(s) {
    return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;')
      .replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  function getCompare() {
    try { return (typeof window !== 'undefined' && window.__bzlCompare) || null; } catch (e) { return null; }
  }
  function getZijin() {
    try { return (typeof window !== 'undefined' && window.__bzlZijin) || null; } catch (e) { return null; }
  }

  /* 全角转半角：数字 / 小数点 / 逗号 / 冒号 / 横杠 / 空格（抽取用工作副本；
   * 金额/卡号原文片段取自转换后文本，数值本身无损）。 */
  function toHalfWidth(s) {
    return String(s == null ? '' : s)
      .replace(/[０-９]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); })
      .replace(/．/g, '.').replace(/，/g, ',').replace(/：/g, ':')
      .replace(/[－—―]/g, '-').replace(/　/g, ' ');
  }
  function normYMD(y, mo, d) {
    if (y < 1900 || y > 2100 || mo < 1 || mo > 12 || d < 1 || d > 31) return '';
    function p(n) { return (n < 10 ? '0' : '') + n; }
    return y + '-' + p(mo) + '-' + p(d);
  }

  /* ================= 纯函数：Luhn ================= */
  /* Luhn 校验（约 20 行）：只标“疑似有效”，不标“已核实”。 */
  function luhnCheck(digits) {
    var s = String(digits || '').replace(/\D/g, '');
    if (s.length < 13 || s.length > 19) return false;
    var sum = 0, dbl = false;
    for (var i = s.length - 1; i >= 0; i--) {
      var d = s.charCodeAt(i) - 48;
      if (dbl) { d *= 2; if (d > 9) d -= 9; }
      sum += d;
      dbl = !dbl;
    }
    return sum % 10 === 0;
  }

  /* ================= 纯函数：卡号 ================= */
  function normCardDigits(s) {
    return toHalfWidth(s).replace(/[\s\-]/g, '').toUpperCase();
  }
  /* 身份证结构（bzl-compare.js birthFromId 同款正则）：18 位且合结构直接排除。 */
  function isIdCardStructure(digits) {
    var m = /^(\d{6})(\d{4})(\d{2})(\d{2})\d{3}[\dXx]$/.exec(String(digits || ''));
    if (!m) return false;
    var mo = +m[3], d = +m[4];
    return mo >= 1 && mo <= 12 && d >= 1 && d <= 31;
  }
  /* 抽取卡号候选。返回 [{raw, normalized, index, end, luhn, excluded, excludeReason}]。
   * 规则：归一化后 16 或 19 位；15 位不自动入选；18 位合身份证结构排除；
   * 前后文含“身份证”二次排除；带区号拼接的长串按分隔符切分后再量长度。 */
  function extractCards(text) {
    var t = toHalfWidth(text);
    var out = [];
    var seen = {};
    function consider(digits, raw, index, end) {
      if (!/^\d+$/.test(digits)) return;
      if (digits.length === 18 && isIdCardStructure(digits)) {
        if (!seen['x:' + digits]) {
          seen['x:' + digits] = 1;
          out.push({ raw: raw, normalized: digits, index: index, end: end, luhn: false, excluded: true, excludeReason: 'idcard' });
        }
        return;
      }
      if (digits.length !== 16 && digits.length !== 19) return;
      /* 前后文含“身份证”二次排除。 */
      var ctx = t.slice(Math.max(0, index - 8), index) + t.slice(end, end + 8);
      if (ctx.indexOf('身份证') >= 0) {
        if (!seen['x:' + digits]) {
          seen['x:' + digits] = 1;
          out.push({ raw: raw, normalized: digits, index: index, end: end, luhn: false, excluded: true, excludeReason: 'idcard-ctx' });
        }
        return;
      }
      if (seen[digits]) return;
      seen[digits] = 1;
      out.push({ raw: raw, normalized: digits, index: index, end: end, luhn: luhnCheck(digits), excluded: false, excludeReason: '' });
    }
    var re = /(\d[\d \-]{13,}\d)/g, m;
    while ((m = re.exec(t))) {
      var span = m[1], start = m.index, end = start + span.length;
      var norm = span.replace(/[\s\-]/g, '');
      consider(norm, span, start, end);
      if (norm.length !== 16 && norm.length !== 19) {
        /* 按分隔符切分后再量长度（手机号 + 卡号拼串等情况）。 */
        var off = 0;
        span.split(/([\s\-]+)/).forEach(function (part) {
          if (/^\d+$/.test(part)) consider(part, part, start + off, start + off + part.length);
          off += part.length;
        });
      }
    }
    return out;
  }

  /* ================= 纯函数：中文数字 ================= */
  var CN_DIGIT = {
    '零': 0, '一': 1, '二': 2, '三': 3, '四': 4, '五': 5, '六': 6, '七': 7, '八': 8, '九': 9, '两': 2,
    '壹': 1, '贰': 2, '叁': 3, '肆': 4, '伍': 5, '陆': 6, '柒': 7, '捌': 8, '玖': 9
  };
  var CN_UNIT = {
    '十': 10, '百': 100, '千': 1000, '万': 10000, '亿': 100000000,
    '拾': 10, '佰': 100, '仟': 1000, '萬': 10000, '億': 100000000
  };
  /* 中文数字解析。返回 {value, complete}。
   * complete=false 的唯一情形：万/亿后直接跟裸数字且其后无更小单位
   * （半截写法，如“五万三”）——不自动换算，amount 留 null。
   * 十/百/千后的裸尾数按 unit/10 计（“一千二”=1200，“十五”=15）。 */
  function parseChineseNumber(s) {
    s = String(s || '').replace(/[元整块]+$/, '');
    if (!s) return { value: null, complete: false };
    var result = 0, section = 0, number = 0, hasNum = false;
    var lastUnit = 0, pendingBig = false, complete = true;
    for (var i = 0; i < s.length; i++) {
      var c = s[i];
      if (CN_DIGIT[c] != null) {
        if (pendingBig) {
          if (i + 1 >= s.length || CN_UNIT[s[i + 1]] == null) complete = false;
          pendingBig = false;
        }
        number = CN_DIGIT[c];
        hasNum = true;
      } else if (CN_UNIT[c] != null) {
        var u = CN_UNIT[c];
        if (u >= 10000) {
          section += number;
          result += section * u;
          section = 0; number = 0; hasNum = false;
          pendingBig = true;
        } else {
          section += (hasNum ? number : 1) * u;
          number = 0; hasNum = false;
        }
        lastUnit = u;
      } else {
        return { value: null, complete: false };
      }
    }
    if (hasNum) section += number * (lastUnit >= 100 ? lastUnit / 10 : 1);
    result += section;
    return { value: result, complete: complete };
  }

  /* ================= 纯函数：金额 ================= */
  /* bzl-zijin.js parseAmount 同款回退（只在 __bzlZijin 未加载时用；
   * 运行时优先调已导出的 parseAmount）。 */
  function fallbackParseAmount(s) {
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
  function parseAmountNum(s) {
    var z = getZijin();
    if (z && typeof z.parseAmount === 'function') {
      try { return z.parseAmount(s); } catch (e) {}
    }
    return fallbackParseAmount(s);
  }
  /* 金额候选必须带金额单位词（元/万/块）或金额上下文词（转/付/收/借/还/
   * 给…钱），裸数字不入选（排除“第 5 次”“5 个人”“500 米”）。
   * 返回 [{raw, value|null, unit, lowConf, index, end, kind}]。 */
  var AMT_MEASURE = /^(个|名|次|米|人|张|条|件|辆|天|月|年|回|笔|个|位|岁|号|页|分|秒|点|克|斤|公斤|升)$/;
  function extractAmounts(text) {
    var t = toHalfWidth(text);
    var out = [];
    function ctxNear(start, end) {
      var before = t.slice(Math.max(0, start - 4), start);
      var after = t.slice(end, end + 4);
      if (/^(钱|元|块)/.test(after)) return true;
      return /(转|付|收|借|还|汇|给|花|存|取|打|钱)/.test(before);
    }
    /* ---- 第一档：阿拉伯数字 ---- */
    var re = /(\d[\d,]*(\.\d+)?)\s*(万|千|百|十|元|块|人民币)?/g, m;
    while ((m = re.exec(t))) {
      var numStr = m[1].replace(/,/g, '');
      var unit = m[3] || '';
      var start = m.index, end = start + m[0].length;
      /* 日期/时间/序号守卫：紧邻 年/月/日/时/分/秒/:，或前面是“第”。 */
      var prevCh = start > 0 ? t[start - 1] : '';
      var nextCh = end < t.length ? t[end] : '';
      if (prevCh === '第') continue;
      if (nextCh === '年' || nextCh === '月' || nextCh === '日' || nextCh === '时' ||
          nextCh === '分' || nextCh === '秒' || nextCh === ':' || prevCh === '年' || prevCh === '月') continue;
      if (AMT_MEASURE.test(nextCh)) continue;
      var hasUnit = (unit === '万' || unit === '元' || unit === '块' || unit === '人民币');
      if (!hasUnit && !ctxNear(start, end)) continue;
      var v = parseAmountNum(numStr);
      if (v == null || v === 0) continue;
      if (unit === '万') v = Math.round(v * 10000 * 100) / 100;
      else if (unit === '千') v = Math.round(v * 1000 * 100) / 100;
      else if (unit === '百') v = Math.round(v * 100 * 100) / 100;
      else if (unit === '十') v = Math.round(v * 10 * 100) / 100;
      out.push({ raw: m[0].trim(), value: v, unit: unit, lowConf: false, index: start, end: end, kind: 'arab' });
    }
    /* 相邻量级合并（“5万3千”→53000；只合 万/千 + 千/百/十 的紧邻组合）。 */
    out.sort(function (a, b) { return a.index - b.index; });
    var merged = [];
    out.forEach(function (tok) {
      var prev = merged[merged.length - 1];
      if (prev && (prev.unit === '万' || prev.unit === '千') &&
          (tok.unit === '千' || tok.unit === '百' || tok.unit === '十') &&
          tok.index - prev.end <= 1) {
        prev.value = Math.round((prev.value + tok.value) * 100) / 100;
        prev.raw = (prev.raw + t.slice(prev.end, tok.index) + tok.raw).trim();
        prev.end = tok.end;
      } else merged.push(tok);
    });
    out = merged;
    /* ---- 第二档：中文数字词（只认全词） ---- */
    var reC = /([零一二三四五六七八九十百千万亿壹贰叁肆伍陆柒捌玖拾佰仟萬億两]+)(元|块)?(整)?/g;
    while ((m = reC.exec(t))) {
      var run = m[1], start2 = m.index;
      var suffix = (m[2] || '') + (m[3] || '');
      var end2 = start2 + m[0].length;
      var nextCh2 = end2 < t.length ? t[end2] : '';
      var prevCh2 = start2 > 0 ? t[start2 - 1] : '';
      if (nextCh2 === '年' || nextCh2 === '月' || nextCh2 === '日') continue;
      if (AMT_MEASURE.test(nextCh2)) continue;
      if (prevCh2 === '第') continue;
      /* 时钟小时（“下午三点”）由时间抽取处理，不当金额。 */
      if (t[end2] === '点' || (suffix === '' && t.slice(end2, end2 + 1) === '点')) continue;
      /* 单字数字嵌在人名/词里（“李四”“张三”）：前字为汉字且非助词/介词时跳过。 */
      if (run.length === 1 && prevCh2 && /[\u4e00-\u9fa5]/.test(prevCh2) &&
          '了着过给向往和与把被将已就才都也还又再从到在'.indexOf(prevCh2) < 0) continue;
      var hasUnitWord = run.indexOf('万') >= 0 || run.indexOf('萬') >= 0 || suffix.indexOf('元') >= 0 || suffix.indexOf('块') >= 0;
      /* 纯数字字串（无单位字）长度 ≥2 时多为年份/编号，直接跳过。 */
      var hasUnitChar = /[十百千万亿拾佰仟萬億]/.test(run);
      if (!hasUnitChar && !hasUnitWord && run.length >= 2) continue;
      if (!hasUnitWord && !ctxNear(start2, end2)) continue;
      var parsed = parseChineseNumber(run);
      if (parsed.value == null || parsed.value === 0) continue;
      out.push({
        raw: m[0], value: parsed.complete ? parsed.value : null,
        unit: '', lowConf: !parsed.complete, index: start2, end: end2, kind: 'cn'
      });
    }
    out.sort(function (a, b) { return a.index - b.index; });
    return out;
  }

  /* ================= 纯函数：时间 ================= */
  /* bzl-zijin.js extractDateTime 同款回退（只在 __bzlZijin 未加载时用）。 */
  function fallbackExtractDateTime(s) {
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
    return { date: '', time: time };
  }
  function extractDateTimeOf(s) {
    var z = getZijin();
    if (z && typeof z.extractDateTime === 'function') {
      try { return z.extractDateTime(s); } catch (e) {}
    }
    return fallbackExtractDateTime(s);
  }
  /* 相对时间换算建议（仅作面板默认值/提示，不自动落库；锚定日须写进线索）。
   * anchorDate 为 YYYY-MM-DD；无法换算返回 ''。 */
  function computeRelativeDate(relativeRaw, anchorDate) {
    var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(anchorDate || ''));
    if (!m) return '';
    var base = Date.UTC(+m[1], +m[2] - 1, +m[3]);
    function fmt(ms) {
      var d = new Date(ms);
      function p(n) { return (n < 10 ? '0' : '') + n; }
      return d.getUTCFullYear() + '-' + p(d.getUTCMonth() + 1) + '-' + p(d.getUTCDate());
    }
    function addDays(n) { return fmt(base + n * 86400000); }
    var r = String(relativeRaw || '');
    if (r === '昨天') return addDays(-1);
    if (r === '前天') return addDays(-2);
    if (r === '大前天') return addDays(-3);
    if (r === '今天') return addDays(0);
    if (r === '明天') return addDays(1);
    if (r === '上个月' || r === '上月') {
      var d = new Date(base);
      var y = d.getUTCFullYear(), mo = d.getUTCMonth();
      var py = mo === 0 ? y - 1 : y, pm = mo === 0 ? 11 : mo - 1;
      var day = Math.min(d.getUTCDate(), new Date(Date.UTC(py, pm + 1, 0)).getUTCDate());
      return fmt(Date.UTC(py, pm, day));
    }
    if (r === '去年') return fmt(Date.UTC(+m[1] - 1, +m[2] - 1, +m[3]));
    if (r === '今年') return fmt(base);
    if (r === '上周' || r === '上星期') return addDays(-7);
    if (r === '本周') return addDays(0);
    if (r === '上周末') {
      var w = new Date(base).getUTCDay();
      return addDays(-(((w - 6 + 7) % 7) + 7));
    }
    var wm = /^(上周|上星期)([一二三四五六日天])$/.exec(r);
    if (wm) {
      var wd = { '日': 0, '天': 0, '一': 1, '二': 2, '三': 3, '四': 4, '五': 5, '六': 6 }[wm[2]];
      var w2 = new Date(base).getUTCDay();
      return addDays(-(((w2 - wd + 7) % 7) + 7));
    }
    var dm = /^([零一二三四五六七八九十两\d]+)天前$/.exec(r);
    if (dm) {
      var n = /^\d+$/.test(dm[1]) ? +dm[1] : parseChineseNumber(dm[1]).value;
      if (n != null && isFinite(n)) return addDays(-n);
    }
    return '';
  }
  /* 抽取时间。返回 [{raw, date, time, kind:'absolute'|'relative'|'timeonly',
   * relativeRaw, index}]。绝对日期复用 extractDateTime；“M月D日”按锚定年补年；
   * 相对时间抽取但不换算；只有时间无日期时 date 留空。 */
  function extractTimes(text, anchorYear) {
    var t = toHalfWidth(text);
    var out = [];
    var relRe = /(大前天|前天|昨天|今天|明天|上周[一二三四五六日天]?|上星期[一二三四五六日天]?|上个月|上月|去年|今年|上周末|本周|[零一二三四五六七八九十两\d]+天前)/g, m;
    while ((m = relRe.exec(t))) {
      out.push({ raw: m[0], date: '', time: '', kind: 'relative', relativeRaw: m[0], index: m.index });
    }
    var dRe = /(\d{4})年(\d{1,2})月(\d{1,2})日|(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})|(\d{1,2})月(\d{1,2})日/g;
    while ((m = dRe.exec(t))) {
      var y, mo, d;
      if (m[1]) { y = +m[1]; mo = +m[2]; d = +m[3]; }
      else if (m[4]) { y = +m[4]; mo = +m[5]; d = +m[6]; }
      else { y = anchorYear || new Date().getFullYear(); mo = +m[7]; d = +m[8]; }
      var ds = normYMD(y, mo, d);
      if (ds) out.push({ raw: m[0], date: ds, time: '', kind: 'absolute', relativeRaw: '', index: m.index });
    }
    var tmRe = /(\d{1,2}):(\d{2})(?::(\d{2}))?/g;
    while ((m = tmRe.exec(t))) {
      var hh = +m[1], mm = +m[2], ss = m[3] == null ? 0 : +m[3];
      if (hh < 0 || hh > 23 || mm > 59 || ss > 59) continue;
      function p(n) { return (n < 10 ? '0' : '') + n; }
      out.push({ raw: m[0], date: '', time: p(hh) + ':' + p(mm) + ':' + p(ss), kind: 'timeonly', relativeRaw: '', index: m.index });
    }
    var cnRe = /(凌晨|上午|中午|下午|晚上)?([零一二三四五六七八九十两\d]{1,3})点(半|([零一二三四五六七八九十\d]{1,2})分)?/g;
    while ((m = cnRe.exec(t))) {
      var afterIdx = m.index + m[0].length;
      var afterCh = afterIdx < t.length ? t[afterIdx] : '';
      /* “三点水”之类非时间用法：点后紧跟“水”时跳过（部首名）。 */
      if (afterCh === '水') continue;
      var hRaw = m[2];
      var h = /^\d+$/.test(hRaw) ? +hRaw : parseChineseNumber(hRaw).value;
      if (h == null || h < 0 || h > 12) continue;
      var period = m[1] || '';
      if (period === '下午' || period === '晚上') { if (h < 12) h += 12; }
      else if (period === '中午') { if (h < 12) h += 12; }
      else if (period === '凌晨' || period === '上午') { if (h === 12) h = 0; }
      var mins = 0;
      if (m[3] === '半') mins = 30;
      else if (m[4]) {
        var mv = /^\d+$/.test(m[4]) ? +m[4] : parseChineseNumber(m[4]).value;
        if (mv != null && mv >= 0 && mv <= 59) mins = mv;
      }
      function p2(n) { return (n < 10 ? '0' : '') + n; }
      out.push({ raw: m[0], date: '', time: p2(h) + ':' + p2(mins) + ':00', kind: 'timeonly', relativeRaw: '', index: m.index });
    }
    out.sort(function (a, b) { return a.index - b.index; });
    return out;
  }

  /* ================= 纯函数：方向 / 对方人名 ================= */
  var DIR_WORDS = [
    ['转出', 'out'], ['转给', 'out'], ['转到', 'out'], ['转入', 'in'], ['转来', 'in'], ['转走', 'out'],
    ['汇出', 'out'], ['汇给', 'out'], ['汇入', 'in'],
    ['付给', 'out'], ['支付', 'out'], ['给了', 'out'], ['借出', 'out'], ['借入', 'in'],
    ['打给', 'out'], ['打入', 'in'], ['存入', 'in'], ['入账', 'in'], ['出账', 'out'],
    ['收到', 'in'], ['收到了', 'in'], ['收了', 'in'], ['给我', 'in'], ['进账', 'in'],
    ['转', 'out']
  ];
  function extractDirection(text, nearIndex) {
    var t = toHalfWidth(text);
    var best = null, bestDist = Infinity;
    DIR_WORDS.forEach(function (pair) {
      var w = pair[0], dir = pair[1];
      var idx = 0;
      for (;;) {
        var i = t.indexOf(w, idx);
        if (i < 0) break;
        var dist = (nearIndex == null) ? 0 : Math.abs(i - nearIndex);
        if (dist < bestDist) { bestDist = dist; best = dir; }
        idx = i + w.length;
      }
    });
    return best || '';
  }
  /* 只取“转给 X / 收款人 X / 转到 X”就近人名；取不到留 ''，确认时人工填，不可猜。
   * nearIndex 给出时取离该位置最近的一名人（同一答多笔转账各归其人）。 */
  var CP_STOP = ['自己', '别人', '对方', '朋友', '同事', '同学', '老板', '领导', '警察', '民警', '银行'];
  function extractCounterparty(text, nearIndex) {
    var t = toHalfWidth(text);
    var pats = [
      /转给\s*([一-鿿]{2,4})/g, /收款人[：:\s]*([一-鿿]{2,4})/g,
      /转到\s*([一-鿿]{2,4})/g, /汇给\s*([一-鿿]{2,4})/g,
      /付给\s*([一-鿿]{2,4})/g, /打给\s*([一-鿿]{2,4})/g, /借给\s*([一-鿿]{2,4})/g,
      /向\s*([一-鿿]{2,4}?)(?=(?:转|汇|付|打|借|支|交))/g,
      /从\s*([一-鿿]{2,4}?)(?=(?:处|那|手|账户|卡)?(?:收|借|转入))/g,
      /给\s*([一-鿿]{2,4})/g
    ];
    var best = null, bestDist = Infinity;
    pats.forEach(function (re) {
      var m;
      re.lastIndex = 0;
      while ((m = re.exec(t))) {
        var name = m[1].replace(/[的了呢啊吧吗]/g, '');
        var dist = (nearIndex == null) ? 0 : Math.abs(m.index - nearIndex);
        if (name.length >= 2 && name.length <= 4 &&
            !/[钱元卡行账微信支付宝]/.test(name) &&
            CP_STOP.indexOf(name) < 0 && dist < bestDist) {
          bestDist = dist;
          best = name;
        }
        if (m.index === re.lastIndex) re.lastIndex++;
      }
    });
    return best || '';
  }

  /* ================= 纯函数：问答抽取 ================= */
  /* bzl-compare.js parseBodyQA 同款回退（只在 __bzlCompare 未加载时用）。 */
  function fallbackParseBodyQA(bodyText) {
    var qa = [], other = [];
    var lines = String(bodyText || '').split(/\r?\n/);
    var cur = null;
    lines.forEach(function (raw) {
      var line = raw.trim();
      if (!line) return;
      var mQ = /^问[:：]\s*(.*)$/.exec(line);
      var mA = /^答[:：]\s*(.*)$/.exec(line);
      if (mQ) { cur = { q: mQ[1], a: '' }; qa.push(cur); }
      else if (mA) {
        if (cur) cur.a = cur.a ? (cur.a + '\n' + mA[1]) : mA[1];
        else other.push(line);
      } else other.push(line);
    });
    return { qa: qa, other: other };
  }
  function parseBodyQA(bodyText) {
    var c = getCompare();
    if (c && typeof c.parseBodyQA === 'function') {
      try { return c.parseBodyQA(bodyText); } catch (e) {}
    }
    return fallbackParseBodyQA(bodyText);
  }
  var QA_TYPES = { inquire: true, interro: true, panwen: true };

  function nearestByIndex(list, idx) {
    var best = null, bestD = Infinity;
    (list || []).forEach(function (it) {
      var d = Math.abs((it.index || 0) - idx);
      if (d < bestD) { bestD = d; best = it; }
    });
    return best;
  }
  function confidenceOf(c) {
    var level = 2; /* 0 low, 1 medium, 2 high */
    var reasons = [];
    if (c.fromQ) { level = Math.min(level, 0); reasons.push('来自问句'); }
    if (c.crossPair) { level = Math.min(level, 0); reasons.push('跨答配对'); }
    if (c.cardNo) {
      if (!c.luhnValid) { level = Math.min(level, 1); reasons.push('卡号未通过 Luhn'); }
      if ('456'.indexOf(c.cardNo[0]) < 0) { level = Math.min(level, 1); reasons.push('卡号首位非 4/5/6'); }
    }
    if (c.amount == null) { level = Math.min(level, 0); reasons.push('金额未解析出'); }
    else if (c.amountLowConf) { level = Math.min(level, 0); reasons.push('金额为半截写法'); }
    if (c.dateKind === 'relative') { level = Math.min(level, 1); reasons.push('相对时间待换算'); }
    else if (c.dateKind === 'none' || !c.date) { level = Math.min(level, 1); reasons.push('无日期'); }
    if (!c.dir) { level = Math.min(level, 1); reasons.push('方向未判定'); }
    return { level: ['low', 'medium', 'high'][level], reasons: reasons };
  }
  /* 线索签名（会话内去重/已确认/已驳回比对用）。 */
  function clueSignature(c) {
    return [c.docId || '', c.qaIndex, c.cardNo || '', (c.amount == null ? '' : c.amount), c.date || ''].join('|');
  }
  /* bzl-zijin.js txnKey 同款（精确键：日期|时间|方向|金额|对方|备注）。 */
  function buildTxnKey(t) {
    var amt = t.amount;
    if (typeof amt !== 'number' || !isFinite(amt)) amt = 0;
    amt = Math.round(Math.abs(amt) * 100) / 100;
    return [t.date || '', t.time || '', t.dir || '', amt.toFixed(2),
      String(t.counterparty || ''), String(t.note || '')].join('|');
  }
  /* 结构门（纯函数）：date / amount / dir 缺一不可确认；amount 0 跳过。 */
  function confirmGate(c) {
    if (!c) return { ok: false, reason: '无候选' };
    if (!c.date) return { ok: false, reason: '缺日期' };
    if (c.amount == null) return { ok: false, reason: '缺金额' };
    if (c.amount === 0) return { ok: false, reason: '金额为 0' };
    if (!c.dir) return { ok: false, reason: '缺方向' };
    return { ok: true, reason: '' };
  }
  /* rec.clues 容量 500：超限先删最旧 rejected，再删最旧 confirmed，永不删 pending。 */
  function pushClueCapped(clues, clue) {
    clues.push(clue);
    while (clues.length > 500) {
      var ri = -1, ci = -1;
      for (var i = 0; i < clues.length; i++) {
        if (clues[i].status === 'rejected' && ri < 0) ri = i;
        if (clues[i].status === 'confirmed' && ci < 0) ci = i;
      }
      if (ri >= 0) clues.splice(ri, 1);
      else if (ci >= 0) clues.splice(ci, 1);
      else break;
    }
    return clues;
  }

  /* 抽取：逐 QA 对，三元组 = 卡号 + 金额 + 时间。
   * opts: {anchorDate, docId, caseId, docName}。anchorDate 为 YYYY-MM-DD
   * （相对时间锚点；“M月D日”按锚定年补年）。返回 {candidates, anchorDate, qaCount}。 */
  function extractClues(bodyText, opts) {
    opts = opts || {};
    var anchorDate = opts.anchorDate || '';
    var anchorYear = anchorDate ? +anchorDate.slice(0, 4) : new Date().getFullYear();
    var parsed = parseBodyQA(bodyText);
    var candidates = [];
    var seen = {};
    function pushCand(c) {
      var key = [c.qaIndex, c.cardNo || '', (c.amount == null ? '' : c.amount), c.date || '', c.dir || ''].join('|');
      if (seen[key]) return;
      seen[key] = 1;
      var cf = confidenceOf(c);
      c.confidence = cf.level;
      c.reasons = cf.reasons;
      candidates.push(c);
    }
    function baseClue(qi, pair) {
      return {
        id: uid('clue'), source: 'c2-qa', sources: ['c2-qa'],
        counterparty: '', status: 'pending', note: '',
        createdAt: new Date().toISOString(),
        docId: opts.docId || '', caseId: opts.caseId || '',
        qaIndex: qi,
        q: String(pair.q || '').slice(0, 200), a: String(pair.a || '').slice(0, 200),
        cardNo: '', cardRaw: '', amount: null, amountRaw: '',
        date: '', time: '', dateKind: 'none', relativeRaw: '', anchorDate: anchorDate,
        dir: '', confirmedTxnKey: '',
        count: 0, totalAmt: 0, inAmt: 0, outAmt: 0, firstDate: '', lastDate: '',
        confidence: 'low', reasons: [], fromQ: false, crossPair: false,
        luhnValid: false, amountLowConf: false, docName: opts.docName || ''
      };
    }
    function fillTime(c, times, anchorIdx, orderedDate) {
      /* 日期按出现顺序与金额配对（orderedDate 由调用方按序号给；
       * 数量不足时退回最近日期）；时刻另取离金额最近的 timeonly。 */
      var tm = orderedDate || null;
      if (!tm) {
        tm = nearestByIndex(times.filter(function (x) { return x.kind !== 'timeonly'; }), anchorIdx);
      }
      if (tm) {
        if (tm.kind === 'relative') {
          c.dateKind = 'relative'; c.relativeRaw = tm.relativeRaw; c.date = '';
        } else if (tm.kind === 'absolute') {
          c.dateKind = 'absolute'; c.date = tm.date;
        }
      }
      var tt = nearestByIndex(times.filter(function (x) { return x.kind === 'timeonly'; }), anchorIdx);
      if (tt) c.time = tt.time;
    }
    function processText(text, qi, pair, fromQ) {
      if (!text) return;
      var cards = extractCards(text).filter(function (x) { return !x.excluded; });
      var amounts = extractAmounts(text);
      var times = extractTimes(text, anchorYear);
      var dateEntries = times.filter(function (x) { return x.kind === 'absolute' || x.kind === 'relative'; });
      amounts.forEach(function (am, ai) {
        var c = baseClue(qi, pair);
        c.fromQ = fromQ;
        c.amount = am.value;
        c.amountRaw = am.raw;
        c.amountLowConf = !!am.lowConf;
        var card = nearestByIndex(cards, am.index);
        if (card) {
          c.cardNo = card.normalized; c.cardRaw = card.raw; c.luhnValid = card.luhn;
        }
        fillTime(c, times, am.index, dateEntries[ai] || null);
        c.dir = extractDirection(text, am.index);
        c.counterparty = extractCounterparty(text, am.index);
        pushCand(c);
      });
      /* 无金额的文本：卡号单独成候选（amount 留 null，不可确认）。 */
      if (!amounts.length) {
        cards.forEach(function (card) {
          var c = baseClue(qi, pair);
          c.fromQ = fromQ;
          c.cardNo = card.normalized; c.cardRaw = card.raw; c.luhnValid = card.luhn;
          fillTime(c, times, card.index);
          c.dir = extractDirection(text, card.index);
          c.counterparty = extractCounterparty(text, card.index);
          pushCand(c);
        });
      }
    }
    parsed.qa.forEach(function (pair, qi) {
      processText(pair.a || '', qi, pair, false);
      processText(pair.q || '', qi, pair, true);
    });
    /* 跨答补全：缺卡号或缺日期的候选，看相邻问答对（±1）找补，标低置信度。 */
    candidates.forEach(function (c) {
      if ((c.cardNo && c.date) || c.dateKind === 'relative') return;
      [c.qaIndex - 1, c.qaIndex + 1].forEach(function (ni) {
        if (ni < 0 || ni >= parsed.qa.length) return;
        if (c.cardNo && c.date) return;
        var np = parsed.qa[ni];
        var nText = (np.a || '') + '\n' + (np.q || '');
        if (!c.cardNo) {
          var nc = extractCards(nText).filter(function (x) { return !x.excluded; });
          if (nc.length) {
            c.cardNo = nc[0].normalized; c.cardRaw = nc[0].raw; c.luhnValid = nc[0].luhn;
            c.crossPair = true;
          }
        }
        if (!c.date && c.dateKind !== 'relative') {
          var nt = extractTimes(nText, anchorYear);
          if (nt.length) {
            var tm = nt[0];
            if (tm.kind === 'relative') { c.dateKind = 'relative'; c.relativeRaw = tm.relativeRaw; }
            else if (tm.kind === 'absolute') { c.dateKind = 'absolute'; c.date = tm.date; }
            else if (tm.kind === 'timeonly' && !c.time) { c.time = tm.time; }
            c.crossPair = true;
          }
        }
      });
      var cf = confidenceOf(c);
      c.confidence = cf.level;
      c.reasons = cf.reasons;
    });
    return { candidates: candidates, anchorDate: anchorDate, qaCount: parsed.qa.length };
  }

  /* ================= 编辑器读取（DOM） ================= */
  var _armed = false;
  var _panel = null; /* {candidates, info, anchorDate, docName} */
  var _rejectedSigs = {};
  var _confirmedSigs = {};

  function getActiveTypeKey() {
    try {
      var t = $('tpCur');
      var txt = t ? (t.textContent || '').trim() : '';
      var map = {
        '询问笔录': 'inquire', '讯问笔录': 'interro',
        '盘问笔录': 'panwen', '当场盘问、检查笔录': 'panwen'
      };
      if (map[txt]) return map[txt];
    } catch (e) {}
    return '';
  }
  function getActiveBodyText() {
    var b = $('fBody');
    return b ? (b.innerText || '') : '';
  }
  function parseDateOnly(s) {
    if (!s) return '';
    var r = extractDateTimeOf(s);
    return (r && r.date) || '';
  }
  /* 相对时间锚点：笔录表单开始时间 fStartD（data 短键 start）为主；
   * 取不到时用存档行 time；再取不到用今天。运行时核实见交付报告。 */
  function resolveAnchorDate(docId) {
    var v = '';
    try {
      var f = $('fStartD');
      if (f) v = (f.value || '').trim();
    } catch (e) {}
    var d = parseDateOnly(v);
    if (d) return { anchorDate: d, from: 'fStartD' };
    return { anchorDate: '', from: '' };
  }
  /* caseId 回退链：当前稿 data.caseId → tab._pendingCaseId → #bzlCaseSel。
   * data.caseId 经 __bzlCases.caseOfBilu(docId) 取；pending 经
   * __bzlGetTabPendingCase 取；选择器值本身已反映 pending/数据库归属。 */
  function resolveCaseInfo() {
    var docId = null, tabId = null;
    try { if (typeof window.__bzlGetCurrentDocId === 'function') docId = window.__bzlGetCurrentDocId(); } catch (e) {}
    try { if (typeof window.__bzlGetActiveTabId === 'function') tabId = window.__bzlGetActiveTabId(); } catch (e) {}
    var chain = Promise.resolve({ docId: docId, tabId: tabId, caseId: '', caseName: '' });
    if (docId && typeof window !== 'undefined' && window.__bzlCases && typeof window.__bzlCases.caseOfBilu === 'function') {
      chain = chain.then(function (info) {
        return window.__bzlCases.caseOfBilu(docId).then(function (c) {
          if (c) { info.caseId = c.id; info.caseName = c.name || ''; }
          return info;
        }).catch(function () { return info; });
      });
    }
    return chain.then(function (info) {
      if (!info.caseId) {
        try {
          if (typeof window.__bzlGetTabPendingCase === 'function') {
            var p = window.__bzlGetTabPendingCase();
            if (p && p.id) { info.caseId = p.id; info.caseName = p.name || ''; }
          }
        } catch (e) {}
      }
      if (!info.caseId) {
        try {
          var sel = $('bzlCaseSel');
          if (sel && sel.value) {
            info.caseId = sel.value;
            var o = sel.options[sel.selectedIndex];
            info.caseName = o ? (o.textContent || '') : '';
          }
        } catch (e) {}
      }
      return info;
    });
  }
  function resolveDocName(docId) {
    if (!docId) {
      try { return Promise.resolve((document.title || '').trim() || '笔录'); } catch (e) { return Promise.resolve('笔录'); }
    }
    if (typeof window !== 'undefined' && window.__bzlArchive && typeof window.__bzlArchive.listEntries === 'function') {
      return window.__bzlArchive.listEntries().then(function (all) {
        for (var i = 0; i < (all || []).length; i++) {
          if (all[i] && all[i].docId === docId) return all[i].name || '笔录';
        }
        return '笔录';
      }).catch(function () { return '笔录'; });
    }
    return Promise.resolve('笔录');
  }
  function isTmpId(id) {
    return !!id && String(id).indexOf('tmp-') === 0;
  }

  /* ================= 候选面板 ================= */
  var STYLE_ID = 'bzlClueStyle';
  function ensureStyles() {
    if ($(STYLE_ID)) return;
    var st = document.createElement('style');
    st.id = STYLE_ID;
    st.textContent =
      'body.locked .bzl-clue-panel{display:none !important}' +
      '.bzl-clue-panel{position:fixed;right:18px;top:64px;width:680px;max-width:94vw;max-height:84vh;' +
      'display:flex;flex-direction:column;background:var(--surface,#fff);border:1px solid var(--border-strong,#cfcfcf);border-radius:10px;' +
      'box-shadow:var(--shadow-md,0 10px 34px rgba(0,0,0,.28));z-index:450;font-size:13px;color:var(--text,#222)}' +
      '.bzl-clue-head{display:flex;align-items:center;gap:8px;padding:10px 12px;border-bottom:1px solid var(--border,#e3e3e3);font-weight:600;color:var(--text,#222)}' +
      '.bzl-clue-badge{color:var(--bzl-warn-fg,#8a5a00);background:var(--bzl-warn-bg,#fff4d6);border:1px solid var(--bzl-warn-bd,#e8c97a);border-radius:4px;padding:1px 6px;font-size:12px;font-weight:400}' +
      '.bzl-clue-head .sp{flex:1}' +
      '.bzl-clue-sub{padding:8px 12px;color:var(--text-sub,#555);border-bottom:1px solid var(--border,#eee);font-size:12px}' +
      '.bzl-clue-list{overflow:auto;padding:10px 12px}' +
      '.bzl-clue-row{background:var(--canvas,#fafbfc);border:1px solid var(--border,#ddd);border-radius:8px;padding:8px 10px;margin-bottom:10px}' +
      '.bzl-clue-row.done{background:var(--bzl-ok-bg,#f4f8f4);border-color:var(--bzl-ok-bd,#bcd8bc)}' +
      '.bzl-clue-row.rej{background:var(--bg,#f6f6f6);opacity:.65}' +
      '.bzl-clue-line{display:flex;gap:8px;align-items:center;flex-wrap:wrap}' +
      '.bzl-clue-flag{color:var(--bzl-warn-fg,#8a5a00);font-size:12px}' +
      '.bzl-clue-qa{color:var(--text-sub,#444);white-space:pre-wrap;margin:6px 0;font-size:12px}' +
      '.bzl-clue-grid{display:grid;grid-template-columns:76px 1fr;row-gap:3px;margin:6px 0}' +
      '.bzl-clue-grid b{color:var(--muted,#666);font-weight:400}' +
      '.bzl-clue-edit{display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin:6px 0}' +
      '.bzl-clue-edit input,.bzl-clue-edit select{padding:4px 6px;background:var(--input-bg,#fff);color:var(--text,#222);border:1px solid var(--border-strong,#bbb);border-radius:4px;font-size:13px}' +
      '.bzl-clue-edit label{color:var(--text-sub,#666);font-size:12px}' +
      '.bzl-clue-acts{display:flex;gap:8px;align-items:center;flex-wrap:wrap}' +
      '.bzl-clue-why{color:var(--bzl-bad-fg,#a00);font-size:12px}' +
      '.bzl-clue-ok{color:var(--bzl-ok-fg,#2a7a2a);font-size:12px}' +
      '.bzl-clue-foot{display:flex;gap:8px;align-items:center;padding:10px 12px;border-top:1px solid var(--border,#e3e3e3)}' +
      '.bzl-clue-empty{color:var(--muted,#666);padding:18px 6px;text-align:center}' +
      'html.dark .bzl-clue-panel{box-shadow:0 12px 36px rgba(0,0,0,.55)}' +
      'html.dark .bzl-clue-panel .btn:not(.primary){background:#1E293B;border-color:#334563;color:#EEF2F8}' +
      'html.dark .bzl-clue-panel .btn:not(.primary):hover{background:#28354B}';
    document.head.appendChild(st);
  }
  function closePanel() {
    var p = $('bzlCluePanel');
    if (p && p.parentNode) p.parentNode.removeChild(p);
    _panel = null;
  }
  function fmtMoney(n) {
    if (n == null) return '—';
    return '¥' + Number(n).toLocaleString('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }
  function confLabel(c) {
    return c === 'high' ? '高' : (c === 'medium' ? '中' : '低');
  }
  function refreshRowState(row, c) {
    var dateIn = row.querySelector('[data-f="date"]');
    var cpIn = row.querySelector('[data-f="cp"]');
    var dirSel = row.querySelector('[data-f="dir"]');
    var btn = row.querySelector('[data-act="confirm"]');
    var why = row.querySelector('.bzl-clue-why');
    if (!btn) return;
    var trial = {
      date: dateIn ? dateIn.value.trim() : c.date,
      amount: c.amount, dir: dirSel ? dirSel.value : c.dir
    };
    var g = confirmGate(trial);
    btn.disabled = !g.ok;
    if (why) why.textContent = g.ok ? '' : ('不可确认：' + g.reason);
    if (dateIn) dateIn.dataset.ok = /^\d{4}-\d{2}-\d{2}$/.test(trial.date) ? '1' : '';
    void cpIn;
  }
  function renderPanel() {
    if (!_panel) return;
    closePanelKeepState();
    ensureStyles();
    var p = el('div', 'bzl-clue-panel');
    p.id = 'bzlCluePanel';
    var head = el('div', 'bzl-clue-head');
    head.appendChild(el('span', null, '笔录线索候选'));
    head.appendChild(el('span', 'bzl-clue-badge', '待核线索，不构成认定'));
    head.appendChild(el('span', 'sp'));
    var closeBtn = mkBtn('关闭', 'btn sm');
    closeBtn.addEventListener('click', function () { closePanel(); });
    head.appendChild(closeBtn);
    p.appendChild(head);
    var sub = el('div', 'bzl-clue-sub');
    sub.textContent = '笔录：' + (_panel.docName || '当前笔录') + ' · 锚定日：' + (_panel.anchorDate || '—') +
      ' · 共 ' + _panel.candidates.length + ' 条候选（确认前不落库、不进资金分析）';
    p.appendChild(sub);
    var list = el('div', 'bzl-clue-list');
    if (!_panel.candidates.length) {
      list.appendChild(el('div', 'bzl-clue-empty', '本稿未发现卡号 / 金额 / 时间线索。'));
    }
    _panel.candidates.forEach(function (c, idx) {
      list.appendChild(buildRow(c, idx));
    });
    p.appendChild(list);
    var foot = el('div', 'bzl-clue-foot');
    var goBtn = mkBtn('跳到资金分析', 'btn primary');
    goBtn.addEventListener('click', function () { gotoZijin(); });
    foot.appendChild(goBtn);
    foot.appendChild(el('span', 'bzl-clue-why', '无案件时不新建无归属分析；确认后可在此查看落库结果。'));
    p.appendChild(foot);
    document.body.appendChild(p);
  }
  function closePanelKeepState() {
    var p = $('bzlCluePanel');
    if (p && p.parentNode) p.parentNode.removeChild(p);
  }
  function buildRow(c, idx) {
    var row = el('div', 'bzl-clue-row' + (c.status === 'confirmed' ? ' done' : (c.status === 'rejected' ? ' rej' : '')));
    row.setAttribute('data-clue-id', c.id);
    var line = el('div', 'bzl-clue-line');
    line.appendChild(el('b', null, '#' + (idx + 1)));
    line.appendChild(el('span', null, '置信度：' + confLabel(c.confidence)));
    if (c.fromQ) line.appendChild(el('span', 'bzl-clue-flag', '来自问句'));
    if (c.crossPair) line.appendChild(el('span', 'bzl-clue-flag', '跨答配对'));
    if (c.dateKind === 'relative') line.appendChild(el('span', 'bzl-clue-flag', '相对时间'));
    if (c.reasons && c.reasons.length) line.appendChild(el('span', 'bzl-clue-flag', c.reasons.join('；')));
    line.appendChild(el('span', 'bzl-clue-badge', '待核线索，不构成认定'));
    row.appendChild(line);
    var qa = el('div', 'bzl-clue-qa');
    qa.textContent = '问：' + (c.q || '') + '\n答：' + (c.a || '');
    row.appendChild(qa);
    var grid = el('div', 'bzl-clue-grid');
    function gridRow(k, v) {
      grid.appendChild(el('b', null, k));
      var s = el('span', null, v);
      grid.appendChild(s);
    }
    gridRow('卡号', c.cardNo ? (c.cardRaw + ' → ' + c.cardNo + (c.luhnValid ? '（疑似有效）' : '（未通过 Luhn）')) : '—');
    gridRow('金额', (c.amountRaw ? c.amountRaw + ' → ' : '') + (c.amount == null ? '未解析出' : fmtMoney(c.amount)));
    var timeTxt = '';
    if (c.dateKind === 'relative') {
      var sug = computeRelativeDate(c.relativeRaw, c.anchorDate);
      timeTxt = c.relativeRaw + '（以 ' + (c.anchorDate || '笔录日期') + ' 为锚' +
        (sug ? '，建议换算：' + sug : '') + '），请人工核对后确认';
    } else if (c.date) {
      timeTxt = c.date + (c.time ? ' ' + c.time : '');
    } else if (c.time) {
      timeTxt = '仅时间 ' + c.time + '（无日期，不可确认）';
    } else timeTxt = '—';
    gridRow('时间', timeTxt);
    gridRow('方向', c.dir === 'in' ? '转入（流入）' : (c.dir === 'out' ? '转出（流出）' : '未判定'));
    gridRow('对方', c.counterparty || '—（确认时可填）');
    row.appendChild(grid);
    if (c.status === 'pending') {
      var edit = el('div', 'bzl-clue-edit');
      var labD = el('label', null, '日期');
      var dateIn = document.createElement('input');
      dateIn.type = 'text';
      dateIn.setAttribute('data-f', 'date');
      dateIn.placeholder = 'YYYY-MM-DD';
      dateIn.value = c.date || (c.dateKind === 'relative' ? computeRelativeDate(c.relativeRaw, c.anchorDate) : '');
      dateIn.style.width = '110px';
      edit.appendChild(labD);
      edit.appendChild(dateIn);
      var labC = el('label', null, '对方');
      var cpIn = document.createElement('input');
      cpIn.type = 'text';
      cpIn.setAttribute('data-f', 'cp');
      cpIn.placeholder = '收款人/转出方';
      cpIn.value = c.counterparty || '';
      cpIn.style.width = '100px';
      edit.appendChild(labC);
      edit.appendChild(cpIn);
      var labR = el('label', null, '方向');
      var dirSel = document.createElement('select');
      dirSel.setAttribute('data-f', 'dir');
      [['', '未判定'], ['in', '转入（流入）'], ['out', '转出（流出）']].forEach(function (o) {
        var op = document.createElement('option');
        op.value = o[0]; op.textContent = o[1];
        if (c.dir === o[0]) op.selected = true;
        dirSel.appendChild(op);
      });
      edit.appendChild(labR);
      edit.appendChild(dirSel);
      row.appendChild(edit);
      var acts = el('div', 'bzl-clue-acts');
      var okBtn = mkBtn('确认记入资金分析', 'btn primary');
      okBtn.setAttribute('data-act', 'confirm');
      okBtn.addEventListener('click', function () {
        confirmClue(c.id, {
          date: dateIn.value, counterparty: cpIn.value, dir: dirSel.value
        });
      });
      acts.appendChild(okBtn);
      var noBtn = mkBtn('驳回', 'btn');
      noBtn.setAttribute('data-act', 'reject');
      noBtn.addEventListener('click', function () { rejectClue(c.id); });
      acts.appendChild(noBtn);
      acts.appendChild(el('span', 'bzl-clue-why', ''));
      row.appendChild(acts);
      var refresh = function () { refreshRowState(row, c); };
      dateIn.addEventListener('input', refresh);
      dirSel.addEventListener('change', refresh);
      refresh();
    } else if (c.status === 'confirmed') {
      row.appendChild(el('div', 'bzl-clue-ok', '已确认 · 已记入资金分析' +
        (c.confirmedTxnKey ? '（' + c.confirmedTxnKey.slice(0, 40) + '…）' : '')));
    } else {
      row.appendChild(el('div', null, '已驳回'));
    }
    return row;
  }

  /* 打开候选面板（当前活动稿）。Phase B 的“提取线索”按钮直接调本函数。 */
  function openPanel() {
    if (!_armed) arm();
    if (typeof window !== 'undefined' && window.__jjDocTpl) {
      toast('文书模板模式下不可提取线索');
      return Promise.resolve({ ok: false, reason: 'doctpl' });
    }
    var settling = false;
    try {
      if (typeof window !== 'undefined' && typeof window.__bzlPrintGateState === 'function')
        settling = !!window.__bzlPrintGateState().settling;
    } catch (e) {}
    if (settling) {
      toast('正在切换笔录，请稍候再试');
      return Promise.resolve({ ok: false, reason: 'settling' });
    }
    var typeKey = getActiveTypeKey();
    if (!typeKey || !QA_TYPES[typeKey]) {
      toast('当前笔录类型无问答正文，无法提取线索');
      return Promise.resolve({ ok: false, reason: 'noqa' });
    }
    var body = getActiveBodyText();
    var parsed = parseBodyQA(body);
    var state = 'has';
    if (normText(body) === '') state = 'empty';
    else if (!parsed.qa.length) state = 'noqa';
    /* D89 守卫：0 字空稿跳过（qaStateOf 的 empty 同款）。 */
    if (state === 'empty') {
      toast('正文为空，无可提取的线索');
      return Promise.resolve({ ok: false, reason: 'empty' });
    }
    if (state === 'noqa') {
      toast('正文无问答行，无法提取线索');
      return Promise.resolve({ ok: false, reason: 'noqa' });
    }
    return resolveCaseInfo().then(function (info) {
      var anchor = resolveAnchorDate(info.docId);
      var chain = Promise.resolve(anchor.anchorDate);
      if (!anchor.anchorDate && info.docId &&
          typeof window !== 'undefined' && window.__bzlArchive &&
          typeof window.__bzlArchive.listEntries === 'function') {
        chain = window.__bzlArchive.listEntries().then(function (all) {
          for (var i = 0; i < (all || []).length; i++) {
            if (all[i] && all[i].docId === info.docId) return parseDateOnly(all[i].time || '');
          }
          return '';
        }).catch(function () { return ''; });
      }
      return chain.then(function (anchorDate) {
        if (!anchorDate) anchorDate = todayStr();
        return resolveDocName(info.docId).then(function (docName) {
          var res = extractClues(body, {
            anchorDate: anchorDate, docId: info.docId || '',
            caseId: info.caseId || '', docName: docName
          });
          var cands = res.candidates.filter(function (c) {
            var sig = clueSignature(c);
            return !_rejectedSigs[sig] && !_confirmedSigs[sig];
          });
          /* 已在 rec.clues 里确认过的，本次不再重复出现。 */
          var filterP = Promise.resolve(cands);
          if (info.caseId) {
            var zj = getZijin();
            if (zj && typeof zj.getByCase === 'function') {
              filterP = zj.getByCase(info.caseId).then(function (rec) {
                if (!rec || !Array.isArray(rec.clues)) return cands;
                var done = {};
                rec.clues.forEach(function (cl) {
                  if (cl && cl.status === 'confirmed' && cl.confirmedTxnKey) done[cl.confirmedTxnKey] = 1;
                });
                return cands.filter(function (c) {
                  return !c.confirmedTxnKey || !done[c.confirmedTxnKey];
                });
              }).catch(function () { return cands; });
            }
          }
          return filterP.then(function (finalCands) {
            _panel = {
              candidates: finalCands, info: info,
              anchorDate: anchorDate, docName: docName
            };
            renderPanel();
            return { ok: true, count: finalCands.length, qaCount: res.qaCount };
          });
        });
      });
    }).catch(function (e) {
      toast('提取线索失败：' + (e && e.message ? e.message : e));
      return { ok: false, reason: 'err' };
    });
  }

  /* 逐条确认：写库（importTxns）+ 线索记入 rec.clues（status confirmed）。
   * tmp 稿首存前拒绝写库；无案件拒绝（不新建无归属分析）。 */
  function confirmClue(id, edits) {
    edits = edits || {};
    if (!_panel) return Promise.resolve({ ok: false, reason: 'nopanel' });
    var c = null;
    _panel.candidates.forEach(function (x) { if (x.id === id) c = x; });
    if (!c) return Promise.resolve({ ok: false, reason: 'nocand' });
    if (c.status === 'confirmed') {
      toast('该线索已确认记入资金分析');
      return Promise.resolve({ ok: false, reason: 'already' });
    }
    if (c.status === 'rejected') {
      toast('该线索已驳回');
      return Promise.resolve({ ok: false, reason: 'rejected' });
    }
    return resolveCaseInfo().then(function (info) {
      var docId = info.docId;
      var tabId = info.tabId;
      if (!docId || isTmpId(docId) || (!docId && isTmpId(tabId))) {
        toast('请先保存笔录，首存认领后再确认线索');
        return { ok: false, reason: 'tmp' };
      }
      /* 同稿校验：候选建在 tmp 态时，凭问句仍在当前正文里认领为同一稿。 */
      if (c.docId && c.docId !== docId) {
        var body = getActiveBodyText();
        if (normText(body).indexOf(normText(c.q).slice(0, 20)) < 0) {
          toast('笔录已切换，请重新提取线索');
          return { ok: false, reason: 'switched' };
        }
      }
      c.docId = docId;
      if (!info.caseId) {
        toast('本笔录未归入案件，请先归入案件后再确认');
        return { ok: false, reason: 'nocase' };
      }
      c.caseId = info.caseId;
      var date = String(edits.date != null ? edits.date : c.date || '').trim();
      var dir = edits.dir != null ? edits.dir : c.dir;
      var cp = String(edits.counterparty != null ? edits.counterparty : c.counterparty || '').trim();
      if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) {
        toast('请填写有效的转账日期（YYYY-MM-DD）');
        return { ok: false, reason: 'nodate' };
      }
      if (c.amount == null || c.amount === 0) {
        toast('金额未解析出，无法确认');
        return { ok: false, reason: 'noamount' };
      }
      if (!dir) {
        toast('请选择资金方向');
        return { ok: false, reason: 'nodir' };
      }
      c.date = date; c.dir = dir; c.counterparty = cp;
      var zj = getZijin();
      if (!zj || typeof zj.getByCase !== 'function' || typeof zj.importTxns !== 'function') {
        toast('资金分析模块未加载');
        return { ok: false, reason: 'nozijin' };
      }
      return zj.getByCase(info.caseId).then(function (rec) {
        if (!rec) {
          if (typeof zj.create !== 'function') return { ok: false, reason: 'nocreate' };
          return zj.create({ caseId: info.caseId, caseName: info.caseName || '' });
        }
        return rec;
      }).then(function (rec) {
        if (!rec || rec.ok === false) return { ok: false, reason: 'nocreate' };
        var txn = {
          date: c.date, time: c.time || '', dir: c.dir, amount: c.amount,
          counterparty: c.counterparty || '', account: c.cardNo || '',
          note: '笔录线索' + c.id, source: '',
          fileName: c.docName || '笔录', fileLine: c.qaIndex + 1
        };
        var key = buildTxnKey(txn);
        var exists = (rec.txns || []).some(function (t) { return buildTxnKey(t) === key; });
        var impP = exists
          ? Promise.resolve({ added: 0, dup: 1 })
          : zj.importTxns(rec, 'clue', '笔录线索·' + (c.docName || '笔录'), { kind: 'clue', txns: [txn] }, {});
        return impP.then(function (res) {
          c.confirmedTxnKey = key;
          c.status = 'confirmed';
          _confirmedSigs[clueSignature(c)] = 1;
          /* 线索记入 rec.clues（设计 §0.3；normRec 登记 clues + normClue
           * 由 ZJ 路实现，本模块按契约调用 save）。 */
          return zj.getByCase(info.caseId).then(function (rec2) {
            if (rec2) {
              rec2.clues = Array.isArray(rec2.clues) ? rec2.clues : [];
              pushClueCapped(rec2.clues, c);
              if (typeof zj.save === 'function') return zj.save(rec2).catch(function () {});
            }
            return null;
          }).then(function () {
            toast((exists || (res && res.added === 0))
              ? '该笔已在资金分析中（去重），线索已标记已确认'
              : '已确认并记入资金分析');
            renderPanel();
            return { ok: true, added: res ? (res.added || 0) : 0, dup: res ? (res.dup || 0) : 0 };
          });
        });
      });
    }).catch(function (e) {
      toast('确认失败：' + (e && e.message ? e.message : e));
      return { ok: false, reason: 'err' };
    });
  }

  /* 逐条驳回：仅标记；有现成 rec 时把 rejected 行记入 rec.clues，
   * 无 rec 时只记会话内（不为一条驳回新建无归属分析）。 */
  function rejectClue(id) {
    if (!_panel) return Promise.resolve({ ok: false, reason: 'nopanel' });
    var c = null;
    _panel.candidates.forEach(function (x) { if (x.id === id) c = x; });
    if (!c) return Promise.resolve({ ok: false, reason: 'nocand' });
    if (c.status !== 'pending') return Promise.resolve({ ok: false, reason: 'notpending' });
    c.status = 'rejected';
    _rejectedSigs[clueSignature(c)] = 1;
    renderPanel();
    return resolveCaseInfo().then(function (info) {
      if (!info.caseId) return { ok: true, persisted: false };
      var zj = getZijin();
      if (!zj || typeof zj.getByCase !== 'function') return { ok: true, persisted: false };
      return zj.getByCase(info.caseId).then(function (rec) {
        if (!rec) return { ok: true, persisted: false };
        rec.clues = Array.isArray(rec.clues) ? rec.clues : [];
        pushClueCapped(rec.clues, c);
        if (typeof zj.save === 'function') return zj.save(rec).then(function () { return { ok: true, persisted: true }; }).catch(function () { return { ok: true, persisted: false }; });
        return { ok: true, persisted: false };
      });
    }).catch(function () { return { ok: true, persisted: false }; });
  }

  /* 跳资金分析页（复用案件详情页同款分支）：getByCase 有则 showZijinPage，
   * 无则 createForCase（幂等）；无案件时 toast 并停在编辑器。 */
  function gotoZijin() {
    return resolveCaseInfo().then(function (info) {
      if (!info.caseId) {
        toast('本笔录未归入案件，无法打开资金分析');
        return { ok: false, reason: 'nocase' };
      }
      var zj = getZijin();
      if (!zj || typeof zj.getByCase !== 'function') {
        toast('资金分析模块未加载');
        return { ok: false, reason: 'nozijin' };
      }
      return zj.getByCase(info.caseId).then(function (rec) {
        if (rec) {
          if (typeof zj.showZijinPage === 'function') zj.showZijinPage(rec.id);
        } else if (typeof zj.createForCase === 'function') {
          zj.createForCase(info.caseId, info.caseName || '');
        }
        return { ok: true };
      });
    }).catch(function (e) {
      toast('打开资金分析失败：' + (e && e.message ? e.message : e));
      return { ok: false, reason: 'err' };
    });
  }

  /* 非活动稿抽取（读存档行 data.body；锚点取 data.start/fStartD，否则取行 time）。 */
  function extractFromEntry(entry) {
    var d = (entry && entry.data && typeof entry.data === 'object') ? entry.data : {};
    if (typeof entry.data === 'string') {
      try { d = JSON.parse(entry.data) || {}; } catch (e) { d = {}; }
    }
    var body = d.body || '';
    var anchor = parseDateOnly(d.start || d.fStartD || '') || parseDateOnly(entry.time || '') || todayStr();
    return extractClues(body, {
      anchorDate: anchor,
      docId: (entry && (entry.docId || entry.id)) || '',
      caseId: d.caseId || '',
      docName: (entry && entry.name) || ''
    });
  }

  function arm() {
    if (_armed) return true;
    _armed = true;
    try { ensureStyles(); } catch (e) {}
    return true;
  }

  /* ================= 对外接口 ================= */
  var api = {
    arm: arm,
    openPanel: openPanel,
    closePanel: closePanel,
    confirmClue: confirmClue,
    rejectClue: rejectClue,
    gotoZijin: gotoZijin,
    extractClues: extractClues,
    extractFromEntry: extractFromEntry,
    resolveCaseInfo: resolveCaseInfo,
    /* 纯函数（node 单测入口） */
    luhnCheck: luhnCheck,
    normCardDigits: normCardDigits,
    isIdCardStructure: isIdCardStructure,
    extractCards: extractCards,
    parseChineseNumber: parseChineseNumber,
    extractAmounts: extractAmounts,
    extractTimes: extractTimes,
    computeRelativeDate: computeRelativeDate,
    extractDirection: extractDirection,
    extractCounterparty: extractCounterparty,
    buildTxnKey: buildTxnKey,
    confirmGate: confirmGate,
    clueSignature: clueSignature,
    pushClueCapped: pushClueCapped,
    parseBodyQA: parseBodyQA,
    normText: normText,
    QA_TYPES: QA_TYPES
  };
  if (typeof window !== 'undefined') {
    window.__bzlClue = api;
  }
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
})();

/* ============================================================================
 * 公共基础库（bzl-common.js）
 * 统一维护：DOM 辅助、HTML 转义、表格公式中和、规范笔录类型字典、
 * 统一非阻塞 #appDlg 确认框（替代原生阻塞 window.confirm）。
 * 支持浏览器与 Node.js 双环境加载。
 * ============================================================================ */
(function () {
  'use strict';

  var TYPE_LABEL = {
    inquire: '询问笔录',
    interro: '讯问笔录',
    identify: '辨认笔录',
    evidence: '接受证据',
    extract: '提取笔录',
    inspect: '检查笔录',
    pointout: '指认笔录',
    search: '搜查笔录',
    panwen: '当场盘问、检查笔录',
    eextract: '电子提取笔录',
    xiankan: '现场勘验'
  };

  function $(id) {
    return typeof document !== 'undefined' ? document.getElementById(id) : null;
  }

  function el(tag, cls, text) {
    var n = document.createElement(tag);
    if (cls) n.className = cls;
    if (text != null) n.textContent = String(text);
    return n;
  }

  function mkBtn(text, cls, onClick) {
    var b = document.createElement('button');
    b.type = 'button';
    b.className = cls || 'btn';
    b.textContent = String(text == null ? '' : text);
    if (typeof onClick === 'function') b.addEventListener('click', onClick);
    return b;
  }

  function escHtml(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function neutralizeFormula(s) {
    var str = String(s == null ? '' : s);
    if (/^[\t\r\n ]*[=+\-@]/.test(str) || /^[\t\r]/.test(str)) return "'" + str;
    return str;
  }

  function draftData(row) {
    if (!row || typeof row !== 'object') return null;
    var d = row.data;
    if (typeof d === 'string') {
      try { return JSON.parse(d); } catch (e) { return null; }
    }
    return (d && typeof d === 'object') ? d : null;
  }

  function toast(msg) {
    if (typeof window === 'undefined') return;
    if (typeof window.__bzlToast === 'function') {
      try { window.__bzlToast(msg); return; } catch (e) {}
    }
    if (typeof window.showToast === 'function') {
      try { window.showToast(msg); return; } catch (e) {}
    }
    if (typeof document === 'undefined') return;
    var t = document.getElementById('toast');
    if (t) {
      t.textContent = String(msg == null ? '' : msg);
      t.classList.add('show');
      clearTimeout(toast._tm);
      toast._tm = setTimeout(function () { t.classList.remove('show'); }, 2400);
    }
  }

  function closeAppDlg() {
    if (typeof document === 'undefined') return;
    var m = document.getElementById('appDlgMask');
    if (m && m.parentNode) m.parentNode.removeChild(m);
  }

  /* 通用自定义模态框（复用 #appDlg 壳，不抢占已打开的弹窗） */
  function openConfirm(opts) {
    if (typeof document === 'undefined') return null;
    opts = opts || {};
    if (document.getElementById('appDlg')) return null;
    var mask = el('div');
    mask.id = 'appDlgMask';
    mask.style.cssText = 'position:fixed;inset:48px 0 0 0;z-index:450;display:flex;align-items:center;justify-content:center;';
    var dlg = el('div');
    dlg.id = 'appDlg';
    dlg.style.cssText = 'min-width:340px;max-width:460px;max-height:80vh;overflow:auto;padding:22px 24px 18px;box-sizing:border-box;';
    if (opts.width) dlg.style.width = opts.width;
    var title = el('div', null, opts.title || '确认');
    title.id = 'appDlgTitle';
    dlg.appendChild(title);
    if (opts.warn) {
      var warnEl = el('div', null, opts.warn);
      warnEl.id = 'appDlgMsg';
      dlg.appendChild(warnEl);
    }
    if (opts.body) dlg.appendChild(opts.body);
    var btns = el('div');
    btns.id = 'appDlgBtns';
    var closed = false;
    function cleanup() {
      if (closed) return;
      closed = true;
      document.removeEventListener('keydown', onKey, true);
      if (mask.parentNode) mask.parentNode.removeChild(mask);
    }
    function onKey(ev) {
      if (ev.key === 'Escape') {
        ev.preventDefault();
        if (opts.canCancel && !opts.canCancel()) return;
        cleanup();
        if (typeof opts.onCancel === 'function') opts.onCancel();
      }
    }
    mask.addEventListener('click', function (ev) {
      if (ev.target === mask) {
        if (opts.canCancel && !opts.canCancel()) return;
        cleanup();
        if (typeof opts.onCancel === 'function') opts.onCancel();
      }
    });
    var list = Array.isArray(opts.buttons) && opts.buttons.length ? opts.buttons : [
      { label: opts.cancelText || '取消', cls: 'btn', id: 'appDlgCancel', onClick: function () { cleanup(); if (typeof opts.onCancel === 'function') opts.onCancel(); } },
      { label: opts.okText || '确定', cls: opts.danger ? 'btn danger' : 'btn primary', id: 'appDlgOk', onClick: function () { cleanup(); if (typeof opts.onOk === 'function') opts.onOk(); } }
    ];
    list.forEach(function (def) {
      var b = el('button', def.cls || 'btn', def.label || '');
      b.type = 'button';
      if (def.id) b.id = def.id;
      if (def.disabled) b.disabled = true;
      b.addEventListener('click', function () {
        if (typeof def.onClick === 'function') def.onClick(cleanup);
        else cleanup();
      });
      btns.appendChild(b);
    });
    dlg.appendChild(btns);
    mask.appendChild(dlg);
    document.body.appendChild(mask);
    document.addEventListener('keydown', onKey, true);
    var okBtn = dlg.querySelector('#appDlgOk') || btns.lastElementChild;
    if (okBtn && typeof okBtn.focus === 'function') {
      try { okBtn.focus(); } catch (e) {}
    }
    return { mask: mask, dlg: dlg, close: cleanup };
  }

  /* 统一非阻塞确认框：返回 Promise<boolean> */
  function confirmDialog(message, opts) {
    opts = opts || {};
    if (typeof document === 'undefined') return Promise.resolve(false);
    return new Promise(function (resolve) {
      var settled = false;
      function done(val) {
        if (settled) return;
        settled = true;
        resolve(!!val);
      }
      var handle = openConfirm({
        title: opts.title || '请确认',
        warn: String(message == null ? '' : message),
        okText: opts.okText || '确定',
        cancelText: opts.cancelText || '取消',
        danger: !!opts.danger,
        onOk: function () { done(true); },
        onCancel: function () { done(false); }
      });
      if (!handle) {
        /* 已有弹窗打开时不抢占，直接返回 false */
        done(false);
      }
    });
  }

  /* ==========================================================================
   * 全局自定义下拉框弹层（替代 Win7/Linux 原生丑陋 select 弹出列表）
   * 保留原生 <select> 在 DOM 中的位置、ID、值与事件机制，仅拦截原生弹出并渲染
   * 跟随主题（日间/护眼/夜间）的圆角浮层菜单；自动跳过 .csel / .jj-dd 已有组件。
   * ========================================================================== */
  var _selApi = (function () {
    var activeSel = null;
    var popEl = null;
    var optItems = [];
    var hiIdx = -1;
    var inited = false;

    var CHECK_SVG = '<svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3.2 8.4l3.1 3.1 6.5-6.6"/></svg>';

    function isEnhanceable(node) {
      if (!node || node.tagName !== 'SELECT') return false;
      if (node.disabled || node.multiple || (node.size && node.size > 1)) return false;
      if (node.classList && node.classList.contains('csel-native')) return false;
      if (node.dataset && node.dataset.nativeSelect === '1') return false;
      if (node.closest && node.closest('.csel')) return false;
      if (node.parentElement && node.parentElement.querySelector) {
        var sibling = node.parentElement.firstElementChild;
        while (sibling) {
          if (sibling.classList && sibling.classList.contains('jj-dd')) return false;
          sibling = sibling.nextElementSibling;
        }
      }
      return true;
    }

    function close() {
      if (activeSel) {
        activeSel.classList.remove('bzl-sel-open');
        activeSel.setAttribute('aria-expanded', 'false');
        activeSel = null;
      }
      if (popEl && popEl.parentNode) {
        popEl.parentNode.removeChild(popEl);
      }
      popEl = null;
      optItems = [];
      hiIdx = -1;
    }

    function setHighlight(idx, scrollIntoView) {
      if (!optItems.length) { hiIdx = -1; return; }
      if (idx < 0) idx = 0;
      if (idx >= optItems.length) idx = optItems.length - 1;
      for (var i = 0; i < optItems.length; i++) {
        optItems[i].el.classList.toggle('active', i === idx);
      }
      hiIdx = idx;
      if (scrollIntoView && optItems[idx] && optItems[idx].el.scrollIntoView) {
        try { optItems[idx].el.scrollIntoView({ block: 'nearest' }); } catch (e) {}
      }
    }

    function moveHighlight(step) {
      if (!optItems.length) return;
      var i = hiIdx;
      for (var tries = 0; tries < optItems.length; tries++) {
        i += step;
        if (i < 0) i = optItems.length - 1;
        if (i >= optItems.length) i = 0;
        if (!optItems[i].disabled) {
          setHighlight(i, true);
          return;
        }
      }
    }

    function pickItem(item) {
      if (!item || item.disabled || !activeSel) return;
      var sel = activeSel;
      var prevIdx = sel.selectedIndex;
      var prevVal = sel.value;
      sel.selectedIndex = item.optIndex;
      var changed = (sel.selectedIndex !== prevIdx || sel.value !== prevVal);
      close();
      try { sel.focus({ preventScroll: true }); } catch (e) { try { sel.focus(); } catch (e2) {} }
      if (changed) {
        sel.dispatchEvent(new Event('input', { bubbles: true }));
        sel.dispatchEvent(new Event('change', { bubbles: true }));
      }
    }

    function buildMenu(sel) {
      var pop = document.createElement('div');
      pop.className = 'bzl-sel-pop';
      pop.setAttribute('role', 'listbox');
      optItems = [];
      hiIdx = -1;

      var allOpts = sel.options;
      var optIndexMap = [];
      for (var k = 0; k < allOpts.length; k++) optIndexMap.push(allOpts[k]);

      function appendOpt(optNode, groupDisabled) {
        var idx = optIndexMap.indexOf(optNode);
        if (idx < 0) return;
        var isSel = (idx === sel.selectedIndex);
        var isDis = !!(groupDisabled || optNode.disabled);
        var row = document.createElement('div');
        row.className = 'bzl-sel-opt' + (isSel ? ' selected' : '') + (isDis ? ' disabled' : '');
        row.setAttribute('role', 'option');
        row.setAttribute('aria-selected', isSel ? 'true' : 'false');
        row.dataset.optIndex = String(idx);

        var txt = document.createElement('span');
        txt.className = 'bzl-sel-txt';
        txt.textContent = optNode.textContent || '';
        row.appendChild(txt);

        if (isSel) {
          var tick = document.createElement('span');
          tick.className = 'bzl-sel-tick';
          tick.innerHTML = CHECK_SVG;
          row.appendChild(tick);
        }

        var item = { el: row, optIndex: idx, disabled: isDis };
        var pos = optItems.length;
        optItems.push(item);
        if (isSel && !isDis) hiIdx = pos;

        row.addEventListener('mouseenter', function () {
          if (!item.disabled) setHighlight(pos, false);
        });
        row.addEventListener('mousedown', function (ev) {
          ev.preventDefault();
          ev.stopPropagation();
        });
        row.addEventListener('click', function (ev) {
          ev.preventDefault();
          ev.stopPropagation();
          pickItem(item);
        });
        pop.appendChild(row);
      }

      var children = sel.children;
      for (var i = 0; i < children.length; i++) {
        var ch = children[i];
        if (ch.tagName === 'OPTGROUP') {
          var grp = document.createElement('div');
          grp.className = 'bzl-sel-grp';
          grp.textContent = ch.label || '';
          pop.appendChild(grp);
          var gch = ch.children;
          for (var j = 0; j < gch.length; j++) {
            if (gch[j].tagName === 'OPTION') appendOpt(gch[j], ch.disabled);
          }
        } else if (ch.tagName === 'OPTION') {
          appendOpt(ch, false);
        }
      }
      if (!optItems.length) {
        var empty = document.createElement('div');
        empty.className = 'bzl-sel-empty';
        empty.textContent = '暂无可选项';
        pop.appendChild(empty);
      }
      return pop;
    }

    function open(sel) {
      if (!isEnhanceable(sel)) return false;
      if (activeSel === sel && popEl) {
        close();
        return false;
      }
      close();
      activeSel = sel;
      sel.classList.add('bzl-sel-open');
      sel.setAttribute('aria-expanded', 'true');

      popEl = buildMenu(sel);
      popEl.style.visibility = 'hidden';
      document.body.appendChild(popEl);

      var rect = sel.getBoundingClientRect();
      var vw = window.innerWidth || document.documentElement.clientWidth || 1024;
      var vh = window.innerHeight || document.documentElement.clientHeight || 768;
      var minW = Math.max(Math.round(rect.width), 124);
      var maxW = Math.min(440, vw - 16);
      popEl.style.minWidth = minW + 'px';
      popEl.style.maxWidth = maxW + 'px';

      var popRect = popEl.getBoundingClientRect();
      var popW = Math.min(Math.max(popRect.width, minW), maxW);
      var spaceBelow = vh - rect.bottom - 10;
      var spaceAbove = rect.top - 10;
      var naturalH = Math.min(popRect.height, 268);
      var openUp = (spaceBelow < naturalH && spaceAbove > spaceBelow);
      var availH = openUp ? spaceAbove : spaceBelow;
      var finalMaxH = Math.min(268, Math.max(110, Math.floor(availH)));
      popEl.style.maxHeight = finalMaxH + 'px';

      var actualH = Math.min(popEl.scrollHeight + 2, finalMaxH);
      var top = openUp ? Math.max(8, rect.top - actualH - 5) : Math.min(vh - actualH - 8, rect.bottom + 5);
      var left = rect.left;
      if (left + popW > vw - 8) left = Math.max(8, rect.right - popW);
      if (left < 8) left = 8;

      popEl.style.left = Math.round(left) + 'px';
      popEl.style.top = Math.round(top) + 'px';
      if (openUp) popEl.classList.add('up');
      popEl.style.visibility = 'visible';

      if (hiIdx >= 0) {
        setHighlight(hiIdx, true);
      } else {
        for (var i = 0; i < optItems.length; i++) {
          if (!optItems[i].disabled) { setHighlight(i, false); break; }
        }
      }
      return true;
    }

    function init() {
      if (inited || typeof document === 'undefined') return;
      inited = true;

      document.addEventListener('mousedown', function (ev) {
        if (ev.button !== 0) {
          if (popEl && (!ev.target || !popEl.contains(ev.target))) close();
          return;
        }
        var target = ev.target;
        if (popEl && target && popEl.contains(target)) return;
        if (isEnhanceable(target)) {
          ev.preventDefault();
          try { target.focus({ preventScroll: true }); } catch (e) { try { target.focus(); } catch (e2) {} }
          if (activeSel === target && popEl) close();
          else open(target);
          return;
        }
        if (popEl) close();
      }, true);

      document.addEventListener('keydown', function (ev) {
        if (popEl && activeSel) {
          var k = ev.key;
          if (k === 'ArrowDown') { ev.preventDefault(); ev.stopPropagation(); moveHighlight(1); return; }
          if (k === 'ArrowUp') { ev.preventDefault(); ev.stopPropagation(); moveHighlight(-1); return; }
          if (k === 'Home') {
            ev.preventDefault(); ev.stopPropagation();
            for (var i = 0; i < optItems.length; i++) if (!optItems[i].disabled) { setHighlight(i, true); break; }
            return;
          }
          if (k === 'End') {
            ev.preventDefault(); ev.stopPropagation();
            for (var j = optItems.length - 1; j >= 0; j--) if (!optItems[j].disabled) { setHighlight(j, true); break; }
            return;
          }
          if (k === 'Enter' || k === ' ') {
            ev.preventDefault(); ev.stopPropagation();
            if (hiIdx >= 0 && optItems[hiIdx]) pickItem(optItems[hiIdx]);
            else close();
            return;
          }
          if (k === 'Escape') {
            ev.preventDefault(); ev.stopImmediatePropagation();
            var s = activeSel;
            close();
            if (s) try { s.focus({ preventScroll: true }); } catch (e) {}
            return;
          }
          if (k === 'Tab') { close(); return; }
          return;
        }
        var t = ev.target;
        if (isEnhanceable(t)) {
          if (ev.key === ' ' || ev.key === 'Enter' || ev.key === 'ArrowDown' || ev.key === 'ArrowUp') {
            ev.preventDefault();
            open(t);
          }
        }
      }, true);

      document.addEventListener('scroll', function (ev) {
        if (!popEl) return;
        if (ev.target && (ev.target === popEl || (popEl.contains && popEl.contains(ev.target)))) return;
        close();
      }, true);

      if (typeof window !== 'undefined' && typeof window.addEventListener === 'function') {
        window.addEventListener('resize', close);
        window.addEventListener('blur', close);
      }
    }

    return {
      init: init,
      open: open,
      close: close,
      isOpen: function () { return !!popEl; },
      isEnhanceable: isEnhanceable
    };
  })();

  if (typeof document !== 'undefined' && typeof document.addEventListener === 'function') {
    if (document.readyState === 'loading') {
      document.addEventListener('DOMContentLoaded', _selApi.init);
    } else {
      _selApi.init();
    }
  }

  var api = {
    TYPE_LABEL: TYPE_LABEL,
    $: $,
    el: el,
    mkBtn: mkBtn,
    escHtml: escHtml,
    neutralizeFormula: neutralizeFormula,
    draftData: draftData,
    toast: toast,
    closeAppDlg: closeAppDlg,
    openConfirm: openConfirm,
    confirm: confirmDialog,
    select: _selApi
  };

  if (typeof window !== 'undefined') {
    window.__bzlCommon = api;
    window.__bzlSelect = _selApi;
    window.__bzlUi = {
      confirm: confirmDialog,
      openConfirm: openConfirm,
      closeAppDlg: closeAppDlg,
      toast: toast,
      escHtml: escHtml,
      TYPE_LABEL: TYPE_LABEL
    };
  }
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  }
})();

/* word.js
 * 改 HTML 期间的人机定位公共脚本。只操作浏览器内存 DOM，不写回 Word。
 *
 * OsHost.PlainHtmlIds 默认把本文件引用写进 v_plus.html 的 head；打开页面后直接调用 XH。
 * 若生成时关闭了 InjectTools，可在 Console 临时注入 script 节点或粘贴本文件全文。
 *
 * 用法：
 *   1. 浏览器打开 v_plus.html；
 *   2. DevTools Console 调用 XH.list() / XH.copyList() / XH.show('p-012') / XH.info() / XH.check()。
 *
 * 暴露：window.XH
 */
(function () {
  'use strict';

  var BLOCKS = 'h1,h2,h3,h4,h5,h6,p,ul,ol,li,table,blockquote,pre,figure';
  var HL_ATTR = 'data-xh-highlight';
  var INJECTED_ID = /^(h|p|ul|ol|li|tbl|bq|pre|fig)-\d+$/;

  function blocks() {
    return Array.prototype.slice.call(document.querySelectorAll(BLOCKS));
  }

  function text(el) {
    return (el.textContent || '').replace(/\s+/g, ' ').trim();
  }

  function list(n) {
    return blocks()
      .filter(function (el) { return el.id; })
      .slice(0, n || 200)
      .map(function (el) { return '#' + el.id + ' ' + text(el).slice(0, 24); })
      .join('\n');
  }

  function copy(str) {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      return navigator.clipboard.writeText(str);
    }
    return new Promise(function (resolve, reject) {
      var ta = document.createElement('textarea');
      ta.value = str;
      ta.style.position = 'fixed';
      ta.style.opacity = '0';
      document.body.appendChild(ta);
      ta.select();
      try {
        document.execCommand('copy');
        resolve();
      } catch (e) {
        reject(e);
      }
      document.body.removeChild(ta);
    });
  }

  function show(id) {
    clear();
    var el = document.getElementById(id);
    if (!el) { return '未找到 #' + id; }
    // 高亮样式由 word.css 的 [data-xh-highlight="1"] 提供，不写内联 style，
    // 否则 XH.check() 的 styleAttrs 会把自己刚加的高亮算成残渣。
    el.setAttribute(HL_ATTR, '1');
    el.scrollIntoView({ block: 'center' });
    return el;
  }

  function clear() {
    Array.prototype.forEach.call(
      document.querySelectorAll('[' + HL_ATTR + ']'),
      function (el) {
        el.removeAttribute(HL_ATTR);
      }
    );
  }

  function get(id) {
    var el = document.getElementById(id);
    if (!el) { return null; }
    return {
      id: el.id,
      tag: el.tagName.toLowerCase(),
      html: el.innerHTML,
      text: text(el)
    };
  }

  function info() {
    var all = blocks();
    var withId = all.filter(function (el) { return el.id; });
    return {
      blocks: all.length,
      withId: withId.length,
      injectedIds: withId.filter(function (el) { return INJECTED_ID.test(el.id); }).length,
      pandocIds: withId.filter(function (el) { return !INJECTED_ID.test(el.id); }).length,
      headings: document.querySelectorAll('h1,h2,h3,h4,h5,h6').length,
      paragraphs: document.querySelectorAll('p').length,
      tables: document.querySelectorAll('table').length,
      images: document.querySelectorAll('img').length,
      externalImages: document.querySelectorAll('img[src^="http"]').length,
      styleAttrs: document.querySelectorAll('[style]').length
    };
  }

  function duplicates() {
    var seen = {};
    var dup = [];
    Array.prototype.forEach.call(document.querySelectorAll('[id]'), function (el) {
      if (seen[el.id]) { dup.push(el.id); } else { seen[el.id] = 1; }
    });
    return dup;
  }

  function check() {
    var dup = duplicates();
    var ext = document.querySelectorAll('img[src^="http"]').length;
    return {
      duplicateIds: dup,
      emptyBlocks: blocks().filter(function (el) { return !text(el); }).length,
      externalImages: ext,
      styleAttrs: document.querySelectorAll('[style]').length,
      ok: dup.length === 0 && ext === 0
    };
  }

  var api = {
    blocks: blocks,
    text: text,
    list: list,
    copyList: function (n) { return copy(list(n)); },
    show: show,
    clear: clear,
    get: get,
    info: info,
    duplicates: duplicates,
    check: check
  };

  window.XH = api;
  console.log('XH 已加载：XH.list() / XH.copyList() / XH.show("p-012") / XH.info() / XH.check()');
})();

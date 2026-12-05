/* 公众号文章页内容提取：把 #js_content 解析成块结构，发给后台生成文件 */
(function () {
  'use strict';

  var BLOCK_TAGS = new Set([
    'p', 'div', 'section', 'blockquote', 'article', 'main', 'figure',
    'figcaption', 'address', 'dl', 'dt', 'dd', 'pre', 'header', 'footer'
  ]);
  var SKIP_TAGS = new Set([
    'script', 'style', 'noscript', 'svg', 'canvas', 'input', 'button', 'form'
  ]);
  var BASE_CTX = {
    bold: false, italic: false, underline: false, color: null,
    size: null, align: null, link: null, heading: 0
  };

  function parseColor(value) {
    if (!value) return null;
    var m = value.match(/rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
    if (m) return [Number(m[1]), Number(m[2]), Number(m[3])];
    m = value.match(/^#([0-9a-f]{6})$/i);
    if (m) {
      var h = m[1];
      return [
        parseInt(h.slice(0, 2), 16),
        parseInt(h.slice(2, 4), 16),
        parseInt(h.slice(4, 6), 16)
      ];
    }
    return null;
  }

  function parseStyle(style) {
    var out = {};
    if (!style) return out;
    style.split(';').forEach(function (item) {
      var i = item.indexOf(':');
      if (i < 0) return;
      var key = item.slice(0, i).trim().toLowerCase();
      var value = item.slice(i + 1).trim();
      if (key === 'font-size') {
        var m = value.match(/([\d.]+)\s*px/);
        if (m) out.size = Math.max(7, Math.min(24, parseFloat(m[1]) * 0.75));
      } else if (key === 'color') {
        var c = parseColor(value);
        if (c) out.color = c;
      } else if (key === 'font-weight') {
        if (value === 'bold' || value === 'bolder' ||
            (/^\d+$/.test(value) && Number(value) >= 600)) out.bold = true;
      } else if (key === 'font-style') {
        if (value === 'italic' || value === 'oblique') out.italic = true;
      } else if (key === 'text-decoration' || key === 'text-decoration-line') {
        if (value.indexOf('underline') >= 0) out.underline = true;
      } else if (key === 'text-align' && /^(left|center|right|justify)$/.test(value)) {
        out.align = value;
      }
    });
    return out;
  }

  function isHidden(el) {
    var style = (el.getAttribute('style') || '').replace(/\s/g, '').toLowerCase();
    if (style.indexOf('display:none') >= 0) return true;
    if (el.hidden) return true;
    return false;
  }

  function absUrl(url) {
    if (!url) return '';
    if (url.indexOf('data:') === 0) return url;
    if (url.indexOf('//') === 0) return 'https:' + url;
    try { return new URL(url, location.href).href; } catch (e) { return url; }
  }

  function imgUrl(el) {
    return absUrl(el.getAttribute('data-src') || el.getAttribute('src') ||
                  el.getAttribute('data-original') || '');
  }

  function imgWidth(el) {
    var raw = el.getAttribute('data-w') || el.getAttribute('width') || '';
    var n = parseFloat(String(raw).replace('px', ''));
    return isNaN(n) ? null : n;
  }

  function metaTitle() {
    var el = document.querySelector('meta[property="og:title"]');
    return el ? (el.getAttribute('content') || '').trim() : '';
  }

  function detectTitle() {
    var el = document.querySelector('#activity-name');
    if (el && el.textContent.trim()) return el.textContent.trim();
    if (metaTitle()) return metaTitle();
    var scripts = document.scripts;
    for (var i = 0; i < scripts.length; i++) {
      var t = scripts[i].textContent || '';
      var m = t.match(/var\s+msg_title\s*=\s*["']([^"']+)["']/);
      if (m) return m[1];
    }
    return (document.title || '').trim() || '未命名文章';
  }

  // 微信「图片消息」(appmsg_type=9)：正文在 cgiDataNew.desc，图片在
  // cgiDataNew.picture_page_info_list[].cdn_url，不在 #js_content 里。
  // 关键点：content script 运行在隔离世界，访问不到页面的 cgiDataNew 变量；
  // 注入 inline script 又会被微信页面的 CSP 拦截。但 DOM 里 <script> 标签的
  // 文本内容是可读且共享的，所以直接从中用正则提取（与 Python 端同样原理）。
  function jsUnescape(s) {
    return String(s || '')
      .replace(/\\x26/g, '&').replace(/\\x3a/g, ':').replace(/\\x2f/g, '/')
      .replace(/\\u003c/g, '<').replace(/\\u003e/g, '>')
      .replace(/\\'/g, "'").replace(/\\"/g, '"')
      .replace(/\\n/g, '\n').replace(/\\r/g, '').replace(/\\t/g, ' ')
      .replace(/\\\\/g, '\\');
  }

  function readPagePictureMessage() {
    try {
      // 汇总所有含 picture_page_info_list 的 script 文本
      var all = '';
      var scripts = document.scripts;
      for (var i = 0; i < scripts.length; i++) {
        var t = scripts[i].textContent || '';
        if (t.indexOf('picture_page_info_list') >= 0) all += t + '\n';
      }
      if (!all) return null;

      // 正文图：cdn_url 后紧跟 width 的才是正文图（水印图后面是 is_uploader）
      var re = /cdn_url:\s*['"](https?:\/\/mmbiz\.qpic\.cn\/[^'"]+)['"]\s*,\s*width:\s*'(\d+)'/g;
      var images = [], m, seen = {};
      while ((m = re.exec(all)) !== null) {
        var u = jsUnescape(m[1]).replace(/&amp;/g, '&');
        if (!seen[u]) { seen[u] = 1; images.push(u); }
      }
      if (!images.length) return null;

      // 正文：取最长的 desc（排除报错等噪音）
      var desc = '';
      var dm;
      var dre = /desc:\s*'((?:[^'\\]|\\.)*)'/g;
      while ((dm = dre.exec(all)) !== null) {
        var real = jsUnescape(dm[1]).trim();
        if (real.length > desc.length) desc = real;
      }
      // 关键：纯图片消息的正文在 desc 里。有些文章虽带 appmsg_type=9 和
      // picture_page_info_list，但 desc 为空、正文其实在 #js_content 里，
      // 这类必须回退到标准解析，否则正文会全部丢失。
      if (desc.length < 20) return null;

      // 标题：取 title 字段
      var title = '';
      var tm = all.match(/(?:^|,)\s*title:\s*'((?:[^'\\]|\\.)*)'/);
      if (tm) title = jsUnescape(tm[1]).trim();

      return { title: title, desc: desc, author: '', images: images };
    } catch (e) {
      return null;
    }
  }

  function extractPictureMessage() {
    var p = readPagePictureMessage();
    if (!p) return null;

    var blocks = [];
    (p.desc || '').split('\n').forEach(function (line) {
      var text = line.replace(/\s+$/, '');
      if (text) blocks.push({
        type: 'para',
        runs: [{
          text: text, bold: false, italic: false, underline: false,
          color: null, size: null, link: null
        }],
        align: null, heading: 0
      });
    });
    blocks.push({ type: 'hr' });
    p.images.forEach(function (url) {
      blocks.push({ type: 'image', url: url, align: 'center', width: null, height: null });
    });
    return {
      title: p.title || (metaTitle() || '未命名图片消息'),
      author: p.author || '',
      publishTime: '',
      url: location.href,
      blocks: blocks,
      imageCount: p.images.length,
      charCount: (p.desc || '').replace(/\n/g, '').length
    };
  }

  function extract() {
    var root = document.querySelector('#js_content');

    // 类型判断：
    // - 部分图文文章虽带 appmsg_type=9 / picture_page_info_list，但正文其实
    //   在 #js_content 里（desc 为空）。这类 #js_content 内嵌图片，必须走标准解析。
    // - 纯图片消息则相反：#js_content 无正文图，正文和图片都在 cgiDataNew 里。
    // 所以：#js_content 里已有图片 → 优先标准解析；否则才尝试图片消息分支。
    var rootHasImage = !!(root && root.querySelector('img'));
    if (!rootHasImage) {
      var pic = extractPictureMessage();
      if (pic) return pic;
    }

    if (!root) return null;

    var blocks = [];
    var runs = [];
    var paraMeta = {};

    function flush() {
      if (!runs.length) return;
      var merged = [];
      runs.forEach(function (run) {
        var last = merged[merged.length - 1];
        if (run.text !== undefined && last && last.text !== undefined &&
            ['bold', 'italic', 'underline', 'color', 'size', 'link'].every(function (k) {
              return run[k] === last[k];
            })) {
          last.text += run.text;
        } else {
          merged.push(Object.assign({}, run));
        }
      });
      blocks.push({
        type: 'para', runs: merged,
        align: paraMeta.align || null, heading: paraMeta.heading || 0
      });
      runs = [];
      paraMeta = {};
    }

    function addText(text, ctx) {
      if (!text) return;
      if (!runs.length) paraMeta = { align: ctx.align, heading: ctx.heading || 0 };
      text.split('\n').forEach(function (part, i) {
        if (i) runs.push({ break: true });
        if (part) runs.push({
          text: part, bold: !!ctx.bold, italic: !!ctx.italic,
          underline: !!ctx.underline, color: ctx.color,
          size: ctx.size, link: ctx.link
        });
      });
    }

    function inherit(ctx, tag) {
      var next = Object.assign({}, ctx);
      Object.assign(next, parseStyle(tag.getAttribute('style') || ''));
      var name = tag.tagName.toLowerCase();
      if (name === 'b' || name === 'strong') next.bold = true;
      if (name === 'i' || name === 'em' || name === 'cite') next.italic = true;
      if (name === 'u') next.underline = true;
      if (name === 'a' && tag.getAttribute('href')) {
        next.link = absUrl(tag.getAttribute('href'));
      }
      return next;
    }

    function walk(node, ctx) {
      for (var n = node.firstChild; n; n = n.nextSibling) {
        if (n.nodeType === 3) {
          addText(String(n.nodeValue).replace(/\u00a0/g, ' '), ctx);
          continue;
        }
        if (n.nodeType !== 1) continue;
        var name = n.tagName.toLowerCase();
        if (SKIP_TAGS.has(name) || isHidden(n)) continue;
        var childCtx = inherit(ctx, n);

        if (name === 'img') {
          var url = imgUrl(n);
          if (url) {
            flush();
            blocks.push({
              type: 'image', url: url,
              align: childCtx.align || 'center', width: imgWidth(n),
              height: parseFloat(n.getAttribute('data-h') || n.getAttribute('height') || '0') || null
            });
          }
          continue;
        }
        if (name === 'br') { addText('\n', childCtx); continue; }
        if (name === 'hr') { flush(); blocks.push({ type: 'hr' }); continue; }
        if (name === 'table') {
          flush();
          var rows = [];
          for (var ri = 0; ri < n.rows.length; ri++) {
            var cells = [];
            for (var ci = 0; ci < n.rows[ri].cells.length; ci++) {
              cells.push(n.rows[ri].cells[ci].textContent.replace(/\s+/g, ' ').trim());
            }
            if (cells.length) rows.push(cells);
          }
          if (rows.length) blocks.push({ type: 'table', rows: rows });
          continue;
        }
        if (name === 'iframe' || name === 'video' || name === 'audio') {
          flush();
          var src = n.getAttribute('src') || '';
          if (src) blocks.push({
            type: 'para', runs: [{ text: '[媒体内容] ' + src }],
            align: null, heading: 0
          });
          continue;
        }
        if (name === 'ul' || name === 'ol') {
          flush();
          var ordered = name === 'ol';
          var items = n.children;
          for (var i = 0; i < items.length; i++) {
            if (items[i].tagName.toLowerCase() !== 'li') continue;
            flush();
            addText(ordered ? (i + 1) + '. ' : '\u2022 ', childCtx);
            walk(items[i], childCtx);
            flush();
          }
          continue;
        }
        if (/^h[1-6]$/.test(name)) {
          flush();
          childCtx.heading = parseInt(name.charAt(1), 10);
          walk(n, childCtx);
          flush();
          continue;
        }
        if (BLOCK_TAGS.has(name)) {
          flush();
          walk(n, childCtx);
          flush();
          continue;
        }
        walk(n, childCtx);
      }
    }

    walk(root, Object.assign({}, BASE_CTX));
    flush();

    var authorEl = document.querySelector('#js_name') || document.querySelector('#js_author_name');
    var timeEl = document.querySelector('#publish_time');
    return {
      title: detectTitle(),
      author: authorEl ? authorEl.textContent.trim() : '',
      publishTime: timeEl ? timeEl.textContent.trim() : '',
      url: location.href,
      blocks: blocks,
      imageCount: blocks.filter(function (b) { return b.type === 'image'; }).length,
      charCount: blocks.reduce(function (sum, b) {
        if (b.type !== 'para') return sum;
        return sum + b.runs.reduce(function (s, r) { return s + (r.text ? r.text.length : 0); }, 0);
      }, 0)
    };
  }

  chrome.runtime.onMessage.addListener(function (msg, sender, sendResponse) {
    if (!msg || msg.action !== 'extract') return;
    try {
      var data = extract();
      if (!data) sendResponse({ ok: false, error: '未找到正文，请确认是公众号文章页面' });
      else sendResponse({ ok: true, data: data });
    } catch (e) {
      sendResponse({ ok: false, error: String(e && e.message ? e.message : e) });
    }
  });
})();

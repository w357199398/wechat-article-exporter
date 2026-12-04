/* 后台：抓取图片 + 在浏览器本地生成 docx / txt，不依赖任何本地服务 */
'use strict';

var NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
var NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
var NS_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
var NS_CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
var NS_WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
var NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
var NS_PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';

/* ---------------- 基础工具 ---------------- */

function esc(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&apos;');
}

function safeName(title, ext) {
  var name = String(title || '公众号文章').replace(/[\\/:*?"<>|\r\n\t]/g, '_').replace(/^[ .]+|[ .]+$/g, '');
  return (name || '公众号文章').slice(0, 80) + '.' + ext;
}

function hexColor(arr) {
  return arr.map(function (n) { return ('0' + Math.max(0, Math.min(255, n)).toString(16)).slice(-2); }).join('').toUpperCase();
}

var _crcTable = null;
function crc32(buf) {
  if (!_crcTable) {
    _crcTable = new Uint32Array(256);
    for (var n = 0; n < 256; n++) {
      var c = n;
      for (var k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      _crcTable[n] = c >>> 0;
    }
  }
  var crc = 0xFFFFFFFF;
  for (var i = 0; i < buf.length; i++) crc = _crcTable[(crc ^ buf[i]) & 0xFF] ^ (crc >>> 8);
  return (crc ^ 0xFFFFFFFF) >>> 0;
}

/* 极简 ZIP（store 模式，无压缩）：docx 本质是 zip 包 */
function zipStore(files) {
  var enc = new TextEncoder();
  var locals = [], centrals = [], offset = 0;
  files.forEach(function (file) {
    var name = enc.encode(file.name);
    var data = typeof file.data === 'string' ? enc.encode(file.data) : file.data;
    var crc = crc32(data);

    var local = new Uint8Array(30 + name.length + data.length);
    var lv = new DataView(local.buffer);
    lv.setUint32(0, 0x04034b50, true);
    lv.setUint16(4, 20, true);
    lv.setUint16(6, 0x0800, true); // UTF-8 文件名
    lv.setUint16(8, 0, true);      // store
    lv.setUint16(10, 0, true);
    lv.setUint16(12, 0, true);
    lv.setUint32(14, crc, true);
    lv.setUint32(18, data.length, true);
    lv.setUint32(22, data.length, true);
    lv.setUint16(26, name.length, true);
    lv.setUint16(28, 0, true);
    local.set(name, 30);
    local.set(data, 30 + name.length);
    locals.push(local);

    var cd = new Uint8Array(46 + name.length);
    var cv = new DataView(cd.buffer);
    cv.setUint32(0, 0x02014b50, true);
    cv.setUint16(4, 20, true);
    cv.setUint16(6, 20, true);
    cv.setUint16(8, 0x0800, true);
    cv.setUint16(10, 0, true);
    cv.setUint16(12, 0, true);
    cv.setUint16(14, 0, true);
    cv.setUint32(16, crc, true);
    cv.setUint32(20, data.length, true);
    cv.setUint32(24, data.length, true);
    cv.setUint16(28, name.length, true);
    cv.setUint16(30, 0, true);
    cv.setUint16(32, 0, true);
    cv.setUint16(34, 0, true);
    cv.setUint16(36, 0, true);
    cv.setUint32(38, 0, true);
    cv.setUint32(42, offset, true);
    cd.set(name, 46);
    centrals.push(cd);
    offset += local.length;
  });

  var cdSize = centrals.reduce(function (s, c) { return s + c.length; }, 0);
  var eocd = new Uint8Array(22);
  var ev = new DataView(eocd.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(4, 0, true);
  ev.setUint16(6, 0, true);
  ev.setUint16(8, files.length, true);
  ev.setUint16(10, files.length, true);
  ev.setUint32(12, cdSize, true);
  ev.setUint32(16, offset, true);
  ev.setUint16(20, 0, true);

  var all = locals.concat(centrals, [eocd]);
  var total = all.reduce(function (s, p) { return s + p.length; }, 0);
  var out = new Uint8Array(total), pos = 0;
  all.forEach(function (p) { out.set(p, pos); pos += p.length; });
  return out;
}

/* ---------------- 图片 ---------------- */

function imageSize(bytes) {
  if (bytes.length > 24 && bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4E && bytes[3] === 0x47) {
    var dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    return { w: dv.getUint32(16), h: dv.getUint32(20) };
  }
  if (bytes.length > 10 && bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46) {
    return { w: bytes[6] | (bytes[7] << 8), h: bytes[8] | (bytes[9] << 8) };
  }
  if (bytes.length > 4 && bytes[0] === 0xFF && bytes[1] === 0xD8 && bytes[2] === 0xFF) {
    var i = 2;
    while (i < bytes.length - 9) {
      if (bytes[i] !== 0xFF) { i++; continue; }
      var marker = bytes[i + 1];
      if (marker === 0xD8 || marker === 0x01) { i += 2; continue; }
      if (marker === 0xD9 || marker === 0xDA) break;
      var len = (bytes[i + 2] << 8) | bytes[i + 3];
      if ((marker >= 0xC0 && marker <= 0xC3) || (marker >= 0xC5 && marker <= 0xC7) ||
          (marker >= 0xC9 && marker <= 0xCB) || (marker >= 0xCD && marker <= 0xCF)) {
        return { w: (bytes[i + 7] << 8) | bytes[i + 8], h: (bytes[i + 5] << 8) | bytes[i + 6] };
      }
      i += 2 + len;
    }
  }
  return null;
}

async function convertToPng(bytes, fallbackW, fallbackH) {
  try {
    if (typeof createImageBitmap !== 'function') return null;
    var blob = new Blob([bytes], { type: 'image/png' });
    var bmp = await createImageBitmap(blob);
    var w = bmp.width || fallbackW || 600, h = bmp.height || fallbackH || 400;
    var canvas, ctx;
    if (typeof OffscreenCanvas !== 'undefined') {
      canvas = new OffscreenCanvas(w, h);
      ctx = canvas.getContext('2d');
    } else if (typeof document !== 'undefined') {
      canvas = document.createElement('canvas');
      canvas.width = w; canvas.height = h;
      ctx = canvas.getContext('2d');
    } else return null;
    if (!ctx) return null;
    ctx.drawImage(bmp, 0, 0, w, h);
    var result = null;
    if (canvas.convertToBlob) result = await canvas.convertToBlob({ type: 'image/png' });
    else if (canvas.toBlob) result = await new Promise(function (res) { canvas.toBlob(res, 'image/png'); });
    if (!result) return null;
    return { bytes: new Uint8Array(await result.arrayBuffer()), ext: 'png', w: w, h: h };
  } catch (e) {
    return null;
  }
}

async function fetchImage(url, hintW, hintH) {
  try {
    var resp = await fetch(url, { credentials: 'omit' });
    if (!resp.ok) return null;
    var bytes = new Uint8Array(await resp.arrayBuffer());
    if (!bytes.length) return null;
    var ext = 'png', size = imageSize(bytes);
    if (bytes[0] === 0xFF && bytes[1] === 0xD8) ext = 'jpeg';
    else if (bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46) ext = 'gif';
    else if (bytes[0] === 0x42 && bytes[1] === 0x4D) ext = 'bmp';
    else if (!(bytes[0] === 0x89 && bytes[1] === 0x50)) ext = 'webp';
    if (ext === 'webp' || ext === 'bmp') {
      var converted = await convertToPng(bytes, hintW, hintH);
      if (converted) return converted;
    }
    return {
      bytes: bytes, ext: ext,
      w: (size && size.w) || hintW || 600,
      h: (size && size.h) || hintH || 400
    };
  } catch (e) {
    return null;
  }
}

/* ---------------- docx XML ---------------- */

var linkRels = [];

function linkRid(url) {
  for (var i = 0; i < linkRels.length; i++) if (linkRels[i].url === url) return linkRels[i].id;
  var id = 'rIdL' + (linkRels.length + 1);
  linkRels.push({ id: id, url: url });
  return id;
}

function paraXml(runs, align, heading) {
  var ppr = align ? '<w:jc w:val="' + esc(align) + '"/>' : '';
  var out = '<w:p>' + (ppr ? '<w:pPr>' + ppr + '</w:pPr>' : '');
  runs.forEach(function (run) {
    if (run.break) { out += '<w:r><w:br/></w:r>'; return; }
    var text = run.text || '';
    if (!text) return;
    var rpr = '<w:rFonts w:ascii="微软雅黑" w:hAnsi="微软雅黑" w:eastAsia="微软雅黑"/>';
    if (run.bold || heading) rpr += '<w:b/>';
    if (run.italic) rpr += '<w:i/>';
    if (run.underline) rpr += '<w:u w:val="single"/>';
    if (run.color) rpr += '<w:color w:val="' + hexColor(run.color) + '"/>';
    var size = run.size || (heading === 1 ? 16 : heading === 2 ? 14 : heading ? 12 : null);
    if (size) rpr += '<w:sz w:val="' + Math.round(size * 2) + '"/>';
    var r = '<w:r><w:rPr>' + rpr + '</w:rPr><w:t xml:space="preserve">' + esc(text) + '</w:t></w:r>';
    if (run.link) {
      var rid = linkRid(run.link);
      out += '<w:hyperlink r:id="' + rid + '">' + r + '</w:hyperlink>';
    } else out += r;
  });
  return out + '</w:p>';
}

function tableXml(rows) {
  var cols = rows.reduce(function (m, r) { return Math.max(m, r.length); }, 0);
  if (!cols) return '';
  var out = '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr>';
  rows.forEach(function (row) {
    out += '<w:tr>';
    for (var i = 0; i < cols; i++) {
      out += '<w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr>' +
             paraXml([{ text: row[i] || '' }], null, 0) + '</w:tc>';
    }
    out += '</w:tr>';
  });
  return out + '</w:tbl><w:p/>';
}

function imageXml(rid, im, block, index) {
  var ratio = im.w && im.h ? im.h / im.w : 0.6;
  var widthIn = Math.min(6, Math.max(1.5, ((block.width && block.width > 0) ? block.width : im.w) / 96));
  var cx = Math.round(widthIn * 914400);
  var cy = Math.round(widthIn * ratio * 914400);
  var align = block.align || 'center';
  return '<w:p><w:pPr><w:jc w:val="' + esc(align) + '"/></w:pPr><w:r><w:drawing>' +
    '<wp:inline distT="0" distB="0" distL="0" distR="0">' +
    '<wp:extent cx="' + cx + '" cy="' + cy + '"/>' +
    '<wp:effectExtent l="0" t="0" r="0" b="0"/>' +
    '<wp:docPr id="' + index + '" name="Picture ' + index + '" descr=""/>' +
    '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>' +
    '<a:graphic><a:graphicData uri="' + NS_PIC + '">' +
    '<pic:pic><pic:nvPicPr><pic:cNvPr id="' + index + '" name="Picture ' + index + '"/><pic:cNvPicPr/></pic:nvPicPr>' +
    '<pic:blipFill><a:blip r:embed="' + rid + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
    '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
    '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
}

function buildDocumentXml(article, images) {
  linkRels = [];
  var body = '';
  body += paraXml([{ text: article.title, bold: true, size: 20, color: [30, 30, 30] }], 'center', 0);
  var meta = [article.author, article.publishTime].filter(Boolean).join('  ·  ');
  if (meta) body += paraXml([{ text: meta, size: 9, color: [120, 120, 120] }], 'center', 0);
  body += paraXml([{ text: '原文：' + article.url, size: 8, color: [150, 150, 150] }], 'center', 0);
  body += '<w:p/>';

  var n = 0;
  article.blocks.forEach(function (block) {
    if (block.type === 'para') body += paraXml(block.runs, block.align, block.heading);
    else if (block.type === 'hr') {
      body += '<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="CCCCCC"/></w:pBdr></w:pPr></w:p>';
    } else if (block.type === 'table') body += tableXml(block.rows);
    else if (block.type === 'image') {
      var im = images[n];
      n++;
      if (im) body += imageXml('rId' + n, im, block, n);
    }
  });

  body += '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
          '<w:pgMar w:top="1152" w:right="1296" w:bottom="1152" w:left="1296"/></w:sectPr>';
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:document xmlns:w="' + NS_W + '" xmlns:r="' + NS_R + '" xmlns:wp="' + NS_WP +
    '" xmlns:a="' + NS_A + '" xmlns:pic="' + NS_PIC + '">' +
    '<w:body>' + body + '</w:body></w:document>';
}

function buildDocxBytes(article, images) {
  var rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="' + NS_REL + '">';
  var files = [];
  images.forEach(function (im, i) {
    if (!im) return;
    rels += '<Relationship Id="rId' + (i + 1) + '" Type="' + NS_R + '/image" Target="media/image' + (i + 1) + '.' + im.ext + '"/>';
    files.push({ name: 'word/media/image' + (i + 1) + '.' + im.ext, data: im.bytes });
  });
  linkRels.forEach(function (l) {
    rels += '<Relationship Id="' + l.id + '" Type="' + NS_R + '/hyperlink" Target="' + esc(l.url) + '" TargetMode="External"/>';
  });
  rels += '</Relationships>';

  var types = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="' + NS_CT + '">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Default Extension="png" ContentType="image/png"/>' +
    '<Default Extension="jpeg" ContentType="image/jpeg"/>' +
    '<Default Extension="jpg" ContentType="image/jpeg"/>' +
    '<Default Extension="gif" ContentType="image/gif"/>' +
    '<Default Extension="bmp" ContentType="image/bmp"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
    '</Types>';

  var rootRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="' + NS_REL + '">' +
    '<Relationship Id="rId1" Type="' + NS_R + '/officeDocument" Target="word/document.xml"/></Relationships>';

  var styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:styles xmlns:w="' + NS_W + '"><w:docDefaults><w:rPrDefault><w:rPr>' +
    '<w:rFonts w:ascii="微软雅黑" w:hAnsi="微软雅黑" w:eastAsia="微软雅黑"/><w:sz w:val="22"/>' +
    '</w:rPr></w:rPrDefault></w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>';

  var docXml = buildDocumentXml(article, images);
  return zipStore([
    { name: '[Content_Types].xml', data: types },
    { name: '_rels/.rels', data: rootRels },
    { name: 'word/document.xml', data: docXml },
    { name: 'word/_rels/document.xml.rels', data: rels },
    { name: 'word/styles.xml', data: styles }
  ].concat(files));
}

/* ---------------- TXT ---------------- */

function buildTxt(article) {
  var lines = [article.title];
  var meta = [article.author, article.publishTime].filter(Boolean).join('  ·  ');
  if (meta) lines.push(meta);
  lines.push('原文：' + article.url, '');
  article.blocks.forEach(function (block) {
    if (block.type === 'para') {
      var text = '';
      block.runs.forEach(function (r) {
        if (r.break) text += '\n';
        else text += r.text || '';
      });
      text.split('\n').forEach(function (piece) {
        if (piece.trim()) lines.push(piece.trim());
      });
    } else if (block.type === 'image') {
      lines.push('[图片] ' + block.url);
    } else if (block.type === 'hr') {
      lines.push('————————');
    } else if (block.type === 'table') {
      block.rows.forEach(function (row) { lines.push(row.join(' | ')); });
      lines.push('');
    }
  });
  return lines.join('\n').replace(/\n+$/, '') + '\n';
}

/* ---------------- 导出流程 ---------------- */

var creatingOffscreen = null;
async function ensureOffscreen() {
  if (!chrome.offscreen) throw new Error('当前浏览器不支持后台下载，请更新浏览器后重试');
  try {
    var offscreenUrl = chrome.runtime.getURL('offscreen.html');
    var contexts = await chrome.runtime.getContexts({
      contextTypes: ['OFFSCREEN_DOCUMENT'], documentUrls: [offscreenUrl]
    });
    if (contexts.length) return;
  } catch (e) {}
  if (!creatingOffscreen) {
    creatingOffscreen = chrome.offscreen.createDocument({
      url: 'offscreen.html', reasons: ['BLOBS'], justification: '生成文件下载链接'
    }).finally(function () { creatingOffscreen = null; });
  }
  await creatingOffscreen;
}

async function saveBlob(blob, filename) {
  if (typeof URL !== 'undefined' && typeof URL.createObjectURL === 'function') {
    // MV2 后台页 / 普通扩展页：可直接创建 blob URL
    var url = URL.createObjectURL(blob);
    try {
      return await chrome.downloads.download({
        url: url, filename: filename, saveAs: false, conflictAction: 'uniquify'
      });
    } finally {
      setTimeout(function () { try { URL.revokeObjectURL(url); } catch (e) {} }, 60000);
    }
  }
  // MV3 服务进程没有 DOM：交给隐藏页面创建 blob URL，再由后台触发下载
  await ensureOffscreen();
  var made = await chrome.runtime.sendMessage({
    action: 'make-blob-url',
    // 扩展消息走 JSON 序列化，Uint8Array 会丢失，必须转成普通数组
    bytes: Array.from(new Uint8Array(await blob.arrayBuffer())),
    mime: blob.type
  });
  if (!made || !made.ok) throw new Error((made && made.error) || '创建下载链接失败');
  try {
    return await chrome.downloads.download({
      url: made.url, filename: filename, saveAs: false, conflictAction: 'uniquify'
    });
  } finally {
    setTimeout(function () {
      try { chrome.runtime.sendMessage({ action: 'revoke-blob-url', url: made.url }); } catch (e) {}
    }, 60000);
  }
}

async function handleExport(format, article) {
  if (!article) throw new Error('没有拿到文章内容');
  if (format === 'txt') {
    var txt = buildTxt(article);
    var name = safeName(article.title, 'txt');
    await saveBlob(new Blob([txt], { type: 'text/plain;charset=utf-8' }), name);
    return { ok: true, filename: name, charCount: article.charCount, images: 0 };
  }
  var imageBlocks = article.blocks.filter(function (b) { return b.type === 'image'; });
  var images = await Promise.all(imageBlocks.map(function (b) {
    return fetchImage(b.url, b.width, null);
  }));
  var okImages = images.filter(Boolean).length;
  var bytes = buildDocxBytes(article, images);
  var docName = safeName(article.title, 'docx');
  await saveBlob(new Blob([bytes], {
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
  }), docName);
  return { ok: true, filename: docName, charCount: article.charCount, images: okImages, totalImages: imageBlocks.length };
}

chrome.runtime.onMessage.addListener(function (msg, sender, sendResponse) {
  if (!msg || msg.action !== 'export') return;
  handleExport(msg.format, msg.data).then(function (r) {
    sendResponse(r);
  }).catch(function (e) {
    sendResponse({ ok: false, error: String(e && e.message ? e.message : e) });
  });
  return true;
});

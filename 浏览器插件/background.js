/* 后台：MV3 把文章内容交给 offscreen 隐藏页生成文件；MV2 在本页直接生成 */
'use strict';

// MV3 service worker 用 importScripts 加载；MV2 由 manifest 的 background.scripts 加载
if (typeof importScripts === 'function') {
  try { importScripts('export-core.js'); } catch (e) {}
}

/* ---------------- 下载（MV2 路径，后台页有 URL.createObjectURL） ---------------- */

async function saveBlobLocal(blob, filename) {
  var url = URL.createObjectURL(blob);
  try {
    return await chrome.downloads.download({
      url: url, filename: filename, saveAs: false, conflictAction: 'uniquify'
    });
  } finally {
    setTimeout(function () { try { URL.revokeObjectURL(url); } catch (e) {} }, 60000);
  }
}

async function handleExportLocal(format, article) {
  if (format === 'txt') {
    var txt = buildTxt(article);
    var name = safeName(article.title, 'txt');
    await saveBlobLocal(new Blob([txt], { type: 'text/plain;charset=utf-8' }), name);
    return { ok: true, filename: name, charCount: article.charCount, images: 0 };
  }
  var imageBlocks = article.blocks.filter(function (b) { return b.type === 'image'; });
  var images = await Promise.all(imageBlocks.map(function (b) {
    return fetchImage(b.url, b.width, null);
  }));
  var okImages = images.filter(Boolean).length;
  var bytes = buildDocxBytes(article, images);
  var docName = safeName(article.title, 'docx');
  await saveBlobLocal(new Blob([bytes], {
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
  }), docName);
  return { ok: true, filename: docName, charCount: article.charCount, images: okImages, totalImages: imageBlocks.length };
}

/* ---------------- MV3 offscreen 生命周期 ---------------- */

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
      url: 'offscreen.html', reasons: ['BLOBS'], justification: '生成并下载导出文件'
    }).finally(function () { creatingOffscreen = null; });
  }
  await creatingOffscreen;
}

/* ---------------- 导出流程 ---------------- */

async function handleExport(format, article) {
  if (!article) throw new Error('没有拿到文章内容');
  // MV3 服务进程没有 URL.createObjectURL；关键：大 docx 的字节绝不穿过扩展消息。
  // 隐藏页抓图、生成文件并返回一个很短的 blob URL，下载由这里（后台）发起。
  if (typeof chrome !== 'undefined' && chrome.offscreen && chrome.offscreen.createDocument) {
    await ensureOffscreen();
    var result = await chrome.runtime.sendMessage({
      action: 'export-in-offscreen', format: format, data: article
    });
    if (!result || !result.ok) throw new Error((result && result.error) || '生成文件失败');
    var blobUrl = result.blobUrl;
    delete result.blobUrl;
    if (!blobUrl || !chrome.downloads || !chrome.downloads.download) {
      throw new Error('当前浏览器不支持后台下载，请更新浏览器后重试');
    }
    await chrome.downloads.download({
      url: blobUrl, filename: result.filename, saveAs: false, conflictAction: 'uniquify'
    });
    setTimeout(function () {
      try { chrome.runtime.sendMessage({ action: 'revoke-blob-url', url: blobUrl }); } catch (e) {}
    }, 60000);
    return result;
  }
  return handleExportLocal(format, article);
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

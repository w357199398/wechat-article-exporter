/* MV3 隐藏页：抓图 + 生成 docx/txt + 直接下载。
   关键点：后台只传文章文本和图片 URL（几 KB），大文件字节不经过扩展消息，
   彻底避开 chrome.runtime.sendMessage 的 "Message length exceeded" 限制。 */
'use strict';

async function saveBlob(blob, filename) {
  var url = URL.createObjectURL(blob);
  try {
    await chrome.downloads.download({
      url: url, filename: filename, saveAs: false, conflictAction: 'uniquify'
    });
  } finally {
    setTimeout(function () { try { URL.revokeObjectURL(url); } catch (e) {} }, 60000);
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
  return {
    ok: true, filename: docName, charCount: article.charCount,
    images: okImages, totalImages: imageBlocks.length
  };
}

chrome.runtime.onMessage.addListener(function (msg, sender, sendResponse) {
  if (!msg) return;
  if (msg.action === 'export-in-offscreen') {
    handleExport(msg.format, msg.data).then(function (r) {
      sendResponse(r);
    }).catch(function (e) {
      sendResponse({ ok: false, error: String(e && e.message ? e.message : e) });
    });
    return true;
  }
  if (msg.action === 'revoke-blob-url') {
    try { URL.revokeObjectURL(msg.url); } catch (e) {}
    sendResponse({ ok: true });
  }
});

/* MV3 专用：服务进程没有 URL.createObjectURL，由这个隐藏页面创建下载链接 */
'use strict';

chrome.runtime.onMessage.addListener(function (msg, sender, sendResponse) {
  if (!msg) return;
  if (msg.action === 'make-blob-url') {
    try {
      var bytes = new Uint8Array(msg.bytes);
      var blob = new Blob([bytes], { type: msg.mime || 'application/octet-stream' });
      sendResponse({ ok: true, url: URL.createObjectURL(blob) });
    } catch (e) {
      sendResponse({ ok: false, error: String(e && e.message ? e.message : e) });
    }
    return true;
  }
  if (msg.action === 'revoke-blob-url') {
    try { URL.revokeObjectURL(msg.url); } catch (e) {}
    sendResponse({ ok: true });
  }
});

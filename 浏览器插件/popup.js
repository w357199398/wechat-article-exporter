/* 弹窗：从当前标签页取内容，交给后台生成并下载 */
(function () {
  'use strict';

  var btnDocx = document.getElementById('btnDocx');
  var btnTxt = document.getElementById('btnTxt');
  var status = document.getElementById('status');

  function show(msg, cls) {
    status.textContent = msg;
    status.className = cls || '';
  }

  function setBusy(busy) {
    btnDocx.disabled = busy;
    btnTxt.disabled = busy;
  }

  function run(format) {
    setBusy(true);
    show(format === 'txt' ? '正在生成 TXT…' : '正在抓取正文和图片，请稍候…');

    chrome.tabs.query({ active: true, currentWindow: true }, function (tabs) {
      var tab = tabs && tabs[0];
      if (!tab || !tab.id) {
        setBusy(false);
        show('无法读取当前标签页', 'err');
        return;
      }
      chrome.tabs.sendMessage(tab.id, { action: 'extract' }, function (resp) {
        if (chrome.runtime.lastError || !resp || !resp.ok) {
          setBusy(false);
          var err = (resp && resp.error) || (chrome.runtime.lastError && chrome.runtime.lastError.message) || '';
          show('未能读取文章：' + err + '。请确认已打开公众号文章页面并刷新一次。', 'err');
          return;
        }
        chrome.runtime.sendMessage({ action: 'export', format: format, data: resp.data }, function (result) {
          setBusy(false);
          if (chrome.runtime.lastError || !result || !result.ok) {
            show('导出失败：' + ((result && result.error) || '请查看扩展后台日志'), 'err');
            return;
          }
          if (format === 'txt') {
            show('已保存：' + result.filename + '（正文 ' + result.charCount + ' 字）', 'ok');
          } else {
            show('已保存：' + result.filename + '（图片 ' + result.images + '/' + result.totalImages + ' 张）', 'ok');
          }
        });
      });
    });
  }

  btnDocx.addEventListener('click', function () { run('docx'); });
  btnTxt.addEventListener('click', function () { run('txt'); });
})();

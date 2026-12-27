/* DST 独立窗口外壳：顶部 40px 工具条 + 右上角脚本扩展图标；脚本下拉面板由页面内脚本绘制 */
(function () {
  var btnExt = document.getElementById("btnExt");
  var noticeEl = document.getElementById("notice");
  var noticeTimer = null;

  function toast(text) {
    if (!text || !noticeEl) return;
    noticeEl.textContent = text;
    noticeEl.classList.add("show");
    clearTimeout(noticeTimer);
    noticeTimer = setTimeout(function () {
      noticeEl.classList.remove("show");
    }, 3200);
  }

  if (btnExt && window.dstShell) {
    btnExt.addEventListener("click", function () {
      try {
        window.dstShell.cmd("ext-toggle").catch(function () {});
      } catch (e) {}
    });
    window.dstShell.onNotice(function (t) {
      toast(t);
    });
  }
})();

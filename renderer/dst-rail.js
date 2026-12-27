/* DST 左侧扩展图标栏（主窗口标签页 与 独立窗口 共用渲染逻辑） */
(function () {
  var ITEMS = [
    {
      key: "autofill",
      name: "自动填写工作方法说明书",
      desc: "读取 Excel，用本地规则或 AI 生成草稿并填入 DST 高风险作业表单",
      bg: "linear-gradient(135deg, #3b82f6, #1d4ed8)",
      svg: '<svg viewBox="0 0 24 24" width="19" height="19" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M4 20l4.2-.9L19 8.3a2 2 0 0 0 0-2.8l-.5-.5a2 2 0 0 0-2.8 0L4.9 15.8z"/><path d="M13.8 6.6l3.6 3.6"/></svg>'
    },
    {
      key: "factorySwitch",
      name: "EHS 安全码 · 工厂切换",
      desc: "安全码公示 / 安全码记录表 / 不安全状态 / 高风险作业列表：右下角工厂切换器",
      bg: "linear-gradient(135deg, #14b8a6, #0f766e)",
      svg: '<svg viewBox="0 0 24 24" width="19" height="19" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M3 20.5V9.5l5.5 3.2V9.5l5.5 3.2V6l6.5 3.4v11.1z"/><path d="M7 17h1.5M11.5 17H13M16 17h1"/></svg>'
    },
    {
      key: "templates",
      name: "表单模板",
      desc: "把当前表单存为模板、手动编写模板，下次一键套用到新表单",
      bg: "linear-gradient(135deg, #8b5cf6, #6d28d9)",
      svg: '<svg viewBox="0 0 24 24" width="19" height="19" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><rect x="4" y="3.5" width="16" height="17" rx="2.6"/><path d="M8 8.5h8M8 12.2h8M8 15.9h5"/></svg>'
    }
  ];

  window.DstRail = {
    ITEMS: ITEMS,
    render: function (container, opts) {
      if (!container) return;
      opts = opts || {};
      var scripts = opts.scripts || {};
      container.innerHTML = "";
      ITEMS.forEach(function (it) {
        var on = scripts[it.key] !== false;
        var item = document.createElement("div");
        item.className = "dst-rail-item" + (on ? "" : " off");
        var btn = document.createElement("button");
        btn.type = "button";
        btn.className = "dst-rail-btn";
        btn.style.background = it.bg;
        btn.title = it.name + " — " + it.desc + (on ? "" : "（已关闭，点右上角小开关开启）");
        btn.innerHTML = it.svg;
        btn.addEventListener("click", function () {
          if (opts.onClick) opts.onClick(it.key, on);
        });
        var sw = document.createElement("button");
        sw.type = "button";
        sw.className = "dst-rail-switch";
        sw.title = on ? it.name + "：已开启（点击关闭）" : it.name + "：已关闭（点击开启）";
        sw.setAttribute("aria-pressed", on ? "true" : "false");
        sw.addEventListener("click", function (ev) {
          ev.stopPropagation();
          if (opts.onToggle) opts.onToggle(it.key, !on);
        });
        item.appendChild(btn);
        item.appendChild(sw);
        container.appendChild(item);
      });
    }
  };
})();

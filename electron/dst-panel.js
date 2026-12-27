"use strict";

// 注入到 DST 页面主世界的自包含脚本（由主进程通过 webContents.executeJavaScript 执行）
// 页面 -> 主进程：console.log("__AIRV_DST__" + JSON.stringify(evt))
// 主进程 -> 页面：window.__airevDst.onMain(payload)
function dstPanelMain() {
  if (window.__airevDst) return;
  var PREFIX = "__AIRV_DST__";
  var WORKS = [
    ["0", "用电申请"],
    ["1", "上锁挂牌"],
    ["2", "高空作业"],
    ["3", "动火作业"],
    ["4", "起重作业"],
    ["5", "封闭空间作业"],
    ["6", "脚手架作业"],
    ["7", "一般工作作业"],
    ["8", "管线&设备接入泵系统许可证"]
  ];
  var S = {
    open: false,
    mode: "idle",
    busy: "",
    fileName: "",
    parsed: null,
    plan: null,
    status: [],
    msg: "",
    draftAt: "",
    scripts: { autofill: true, factorySwitch: true, templates: true, batchInspect: true, batchTalk: true },
    scriptsLoaded: false
  };
  var T = { open: false, loaded: false, templates: [], status: [], msg: "", editing: null, busy: "" };
  var E = { open: false };
  var extPanelEl = null;
  var drawerEl = null;
  var tplDrawerEl = null;
  var saveTimer = null;

  function send(evt) {
    try {
      console.log(PREFIX + JSON.stringify(evt));
    } catch (e) {}
  }
  function pad2(n) {
    return String(n).padStart(2, "0");
  }
  function todayStr() {
    var d = new Date();
    return d.getFullYear() + "-" + pad2(d.getMonth() + 1) + "-" + pad2(d.getDate());
  }
  function nowStr() {
    var d = new Date();
    return todayStr() + " " + pad2(d.getHours()) + ":" + pad2(d.getMinutes());
  }
  function norm(s) {
    return String(s == null ? "" : s)
      .trim()
      .toLowerCase()
      .replace(/[\s\u3000]+/g, "")
      .replace(/[（(）)【】\[\]「」]/g, "")
      .replace(/[—–－‐\-_/／]/g, "");
  }
  function score(want, name) {
    var a = norm(want);
    var b = norm(name);
    if (!a || !b) return 0;
    if (a === b) return 100;
    if (b.indexOf(a) >= 0 || a.indexOf(b) >= 0) {
      return 55 + (Math.min(a.length, b.length) / Math.max(a.length, b.length)) * 30;
    }
    return 0;
  }
  function bestMatch(list, want, getName) {
    var best = null;
    var bs = 0;
    for (var i = 0; i < (list || []).length; i++) {
      var s = score(want, getName(list[i]));
      if (s > bs) {
        bs = s;
        best = list[i];
      }
    }
    return bs >= 55 ? best : null;
  }
  function makeEl(tag, style, text) {
    var e = document.createElement(tag);
    if (style) e.style.cssText = style;
    if (text != null) e.textContent = text;
    return e;
  }
  function makeSvg(markup, style) {
    var e = makeEl("span", style || "display:inline-flex;align-items:center;justify-content:center;line-height:0;");
    e.innerHTML = markup;
    return e;
  }
  function sleep(ms) {
    return new Promise(function (r) {
      setTimeout(r, ms);
    });
  }
  function withTimeout(p, ms) {
    return Promise.race([
      Promise.resolve(p).catch(function () {}),
      new Promise(function (r) {
        setTimeout(r, ms);
      })
    ]);
  }

  // ---------- Vue 实例定位 ----------
  function looksLikeVm(vm) {
    return !!(vm && vm.$data && typeof vm.$data.form === "object" && vm.$data.options && Array.isArray(vm.$data.options.types));
  }
  function findVm() {
    var root = document.querySelector(".addRisk");
    if (!root) return null;
    var cur = root;
    for (var i = 0; i < 12 && cur; i++) {
      if (looksLikeVm(cur.__vue__)) return cur.__vue__;
      cur = cur.parentElement;
    }
    var formEl = root.querySelector(".el-form");
    var v = formEl && formEl.__vue__;
    for (var k = 0; k < 12 && v; k++) {
      if (looksLikeVm(v)) return v;
      v = v.$parent;
    }
    return null;
  }

  // ---------- 读取页面实时选项，交给主进程做 AI 建议 ----------
  function collectCtx(vm) {
    var opts = (vm && vm.options) || {};
    var seen = {};
    var types = [];
    (opts.types || []).forEach(function (t) {
      if (!t || t.disabled) return;
      var kids = (t.list || [])
        .filter(function (x) {
          return x && !x.disabled;
        })
        .map(function (x) {
          return x.typeName;
        });
      var key = String(t.typeName) + "|" + kids.join(",");
      if (seen[key]) return;
      seen[key] = true;
      types.push({ name: t.typeName, children: kids });
    });
    var contractors = (vm.violationUnit || [])
      .map(function (x) {
        return x && x.companyName;
      })
      .filter(Boolean);
    var depts = [];
    function walk(nodes, pathArr) {
      if (!nodes || depts.length >= 400) return;
      for (var i = 0; i < nodes.length; i++) {
        var n = nodes[i];
        if (!n) continue;
        var p = pathArr.concat(String(n.name));
        var ch = n.children || [];
        if (ch.length) walk(ch, p);
        else if (p.length >= 1) depts.push(p);
      }
    }
    walk(opts.trees || [], []);
    return { highRiskTypes: types, contractors: contractors, departments: depts, today: todayStr(), now: nowStr() };
  }

  // ---------- 主进程消息 ----------
  function onMain(payload) {
    if (!payload || !payload.t) return;
    var t = payload.t;
    if (t === "script-state") {
      if (payload.scripts && typeof payload.scripts === "object") {
        S.scripts.autofill = payload.scripts.autofill !== false;
        S.scripts.factorySwitch = payload.scripts.factorySwitch !== false;
        S.scripts.templates = payload.scripts.templates !== false;
        S.scripts.batchInspect = payload.scripts.batchInspect !== false;
        S.scripts.batchTalk = payload.scripts.batchTalk !== false;
        S.scriptsLoaded = true;
      }
      applyScriptState();
      return;
    }
    if (t === "cmd") {
      if (payload.cmd === "ext-toggle") {
        if (E.open) closeExtPanel();
        else {
          E.open = true;
          renderExtPanel();
        }
      } else if (payload.cmd === "autofill-toggle") cmdAutofill();
      else if (payload.cmd === "templates-toggle") cmdTemplates();
      else if (payload.cmd === "factory-focus") cmdFactory();
      return;
    }
    if (t === "tpl-list") {
      T.templates = Array.isArray(payload.templates) ? payload.templates : [];
      T.loaded = true;
      renderTemplates();
      return;
    }
    if (t === "tpl-saved") {
      T.busy = "";
      if (!payload.ok) {
        T.msg = "保存模板失败：" + (payload.error || "未知错误");
        renderTemplates();
        return;
      }
      T.templates = Array.isArray(payload.templates) ? payload.templates : T.templates;
      T.editing = null;
      T.msg = "模板已保存";
      renderTemplates();
      return;
    }
    if (t === "draft") {
      if (payload.data && payload.data.plan && !S.plan) {
        S.plan = payload.data.plan;
        S.mode = "ready";
        S.draftAt = payload.data.updatedAt || "";
        S.fileName = (S.plan.source && S.plan.source.fileName) || S.fileName || "";
        S.msg = "已载入上次保存的草稿，可继续修改或直接填入";
      }
      render();
      return;
    }
    if (t === "picked") {
      S.busy = "";
      if (!payload.ok) {
        S.msg = "读取 Excel 失败：" + (payload.error || "未知错误");
        render();
        return;
      }
      S.parsed = payload.parsed || null;
      S.fileName = payload.fileName || "";
      S.mode = "ready";
      S.status = [];
      S.plan = payload.plan || null;
      if (S.plan) {
        S.msg =
          "已用本地规则生成草稿（未调用 AI）；核对/修改后点「一键填入表单」，需要 AI 补全时可点「AI 优化草稿」" +
          (payload.localError ? "（本地匹配异常：" + payload.localError + "）" : "");
      } else {
        S.mode = "parsed";
        S.msg = "已读取《" + S.fileName + "》，本地匹配未生成草稿，可点「AI 优化草稿」";
      }
      S.busy = "";
      render();
      return;
    }
    if (t === "analyzed") {
      S.busy = "";
      if (!payload.ok) {
        S.msg = "生成失败：" + (payload.error || "未知错误");
        render();
        return;
      }
      S.plan = payload.plan || null;
      S.mode = "ready";
      S.status = [];
      S.msg = payload.aiError ? "AI 分析未生效：" + payload.aiError + "（已按 Excel 原文生成基础草稿，其余请手动/在面板补齐）" : "草稿已生成，请核对并修改，再点「一键填入表单」";
      render();
      return;
    }
    if (t === "draft-saved") {
      S.draftAt = payload.updatedAt || new Date().toISOString();
      return;
    }
    if (t === "draft-cleared") {
      S.draftAt = "";
      S.msg = "草稿已清除";
      render();
      return;
    }
  }
  window.__airevDst = { onMain: onMain };

  function saveDraftSoon() {
    if (!S.plan) return;
    if (saveTimer) clearTimeout(saveTimer);
    saveTimer = setTimeout(function () {
      saveTimer = null;
      if (S.plan) send({ t: "draft-save", plan: S.plan });
    }, 700);
  }

  // ---------- 面板显隐（入口在宿主左侧扩展栏，页面内不再放悬浮按钮/脚本按钮） ----------
  function routeActive() {
    return /\/highRisk\/addRisk/i.test(String(location.hash || "")) && !!document.querySelector(".addRisk");
  }
  function notice(text) {
    send({ t: "notice", text: String(text || "") });
  }
  function closeAutofill() {
    if (drawerEl && drawerEl.parentNode) drawerEl.parentNode.removeChild(drawerEl);
    drawerEl = null;
    S.open = false;
    ensureFab();
  }
  // ---------- 页面右上角简单悬浮按钮（仅 addRisk 页 + 自动填写脚本开启时显示；扩展下拉打开时让位） ----------
  var fabEl = null;
  function ensureFab() {
    var show = routeActive() && S.scripts.autofill !== false && !E.open;
    if (!show) {
      if (fabEl && fabEl.parentNode) fabEl.parentNode.removeChild(fabEl);
      fabEl = null;
      return;
    }
    if (fabEl && fabEl.parentNode) {
      fabEl.textContent = "一键填写";
      return;
    }
    var b = makeEl(
      "button",
      "position:fixed;top:12px;right:12px;z-index:2147483000;border:none;border-radius:8px;padding:8px 14px;background:#2563eb;color:#fff;font:600 13px/1 'Microsoft YaHei',system-ui,sans-serif;cursor:pointer;box-shadow:0 4px 14px rgba(37,99,235,.35);"
    );
    b.type = "button";
    b.textContent = "一键填写";
    b.addEventListener("click", function (ev) {
      ev.stopPropagation();
      closeExtPanel();
      cmdAutofill();
    });
    document.body.appendChild(b);
    fabEl = b;
  }
  function closeTemplates() {
    if (tplDrawerEl && tplDrawerEl.parentNode) tplDrawerEl.parentNode.removeChild(tplDrawerEl);
    tplDrawerEl = null;
    T.open = false;
  }
  function cmdAutofill() {
    if (!routeActive() || !findVm()) {
      notice("请先在 DST 打开『高风险作业新增』页面（#/highRisk/addRisk），等表单加载完成后再点自动填写");
      return;
    }
    if (S.open) {
      closeAutofill();
      return;
    }
    closeTemplates();
    S.open = true;
    render();
    ensureFab();
  }
  function cmdTemplates() {
    if (T.open) {
      closeTemplates();
      return;
    }
    closeAutofill();
    T.open = true;
    T.msg = "";
    renderTemplates();
    if (!T.loaded) send({ t: "tpl-list" });
  }
  function cmdFactory() {
    if (S.scripts.factorySwitch === false) {
      notice("工厂切换脚本已关闭；请点左侧图标右上角的小开关开启");
      return;
    }
    try {
      factory.focusPanel();
    } catch (e) {}
  }
  function applyScriptState() {
    if (S.scripts.autofill === false) closeAutofill();
    if (S.scripts.templates === false) closeTemplates();
    try {
      if (factory) {
        if (S.scripts.factorySwitch === false) factory.stop();
        else factory.start();
      }
    } catch (e) {}
    if (E.open) renderExtPanel();
  }

  // ---------- 扩展下拉面板（类似油猴图标弹层：每行开关 + 图标 + 名称 + › 进入面板） ----------
  var EXT_ITEMS = [
    {
      key: "autofill",
      name: "自动填写工作方法说明书",
      bg: "linear-gradient(135deg, #60a5fa, #2563eb)",
      icon: '<svg viewBox="0 0 24 24" width="17" height="17" fill="currentColor"><path d="M13.3 2.1 4.5 13.4c-.3.4 0 1 .5 1h5.3l-1.4 7.1c-.1.6.6.9.9.4l8.8-11.3c.3-.4 0-1-.5-1h-5.3l1.4-7c.1-.6-.5-1-.9-.5z"/></svg>'
    },
    {
      key: "factorySwitch",
      name: "EHS 安全码 - 工厂切换",
      bg: "linear-gradient(135deg, #34d399, #059669)",
      icon: '<svg viewBox="0 0 24 24" width="17" height="17" fill="currentColor"><path d="M3 20.4V9.7c0-.5.6-.8 1-.6l4.7 2.7V9.7c0-.5.6-.8 1-.6l4.7 2.7V5c0-.3.2-.6.5-.7l4.6-1.8c.5-.2 1 .2 1 .7v17.2z"/><g fill="#065f46" opacity=".55"><rect x="6.4" y="15.2" width="2.2" height="2.2" rx=".3"/><rect x="10.8" y="15.2" width="2.2" height="2.2" rx=".3"/><rect x="15.2" y="15.2" width="2.2" height="2.2" rx=".3"/><rect x="6.4" y="18.3" width="2.2" height="1.7" rx=".3"/><rect x="10.8" y="18.3" width="2.2" height="1.7" rx=".3"/><rect x="15.2" y="18.3" width="2.2" height="1.7" rx=".3"/></g></svg>'
    },
    {
      key: "templates",
      name: "表单模板",
      bg: "linear-gradient(135deg, #a78bfa, #7c3aed)",
      icon: '<svg viewBox="0 0 24 24" width="17" height="17" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linejoin="round"><rect x="3.4" y="3.4" width="7.4" height="7.4" rx="2" fill="currentColor" stroke="none"/><rect x="13.2" y="3.4" width="7.4" height="7.4" rx="2"/><rect x="3.4" y="13.2" width="7.4" height="7.4" rx="2"/><rect x="13.2" y="13.2" width="7.4" height="7.4" rx="2" fill="currentColor" stroke="none"/></svg>'
    },
    {
      key: "batchInspect",
      name: "批量点检关键设备",
      bg: "linear-gradient(135deg, #fbbf24, #d97706)",
      icon: '<svg viewBox="0 0 24 24" width="17" height="17" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"><path d="M5 4.2h14a1.6 1.6 0 0 1 1.6 1.6v12.4a1.6 1.6 0 0 1-1.6 1.6H5a1.6 1.6 0 0 1-1.6-1.6V5.8A1.6 1.6 0 0 1 5 4.2z"/><path d="m7.6 10.2 1.8 1.8 3.2-3.6"/><path d="M14.6 10.4h2.6"/><path d="m7.6 15.4 1.8 1.8 3.2-3.6"/><path d="M14.6 15.6h2.6"/></svg>'
    },
    {
      key: "batchTalk",
      name: "批量安全面谈",
      bg: "linear-gradient(135deg, #fb7185, #e11d48)",
      icon: '<svg viewBox="0 0 24 24" width="17" height="17" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"><path d="M4.2 5.6h15.6a1.5 1.5 0 0 1 1.5 1.5v8.2a1.5 1.5 0 0 1-1.5 1.5h-7.6l-4.4 3.2v-3.2H4.2a1.5 1.5 0 0 1-1.5-1.5V7.1a1.5 1.5 0 0 1 1.5-1.5z"/><path d="M7.4 9.6h9"/><path d="M7.4 12.8h5.8"/></svg>'
    }
  ];
  // 占位脚本：只上架入口和开关，暂未实现实际界面
  var PLACEHOLDER_SCRIPTS = { batchInspect: "批量点检关键设备", batchTalk: "批量安全面谈" };
  function closeExtPanel() {
    if (extPanelEl && extPanelEl.parentNode) extPanelEl.parentNode.removeChild(extPanelEl);
    extPanelEl = null;
    E.open = false;
    ensureFab();
  }
  function toggleScriptFromPanel(key, enabled) {
    S.scripts[key] = enabled !== false;
    send({ t: "script-toggle", key: key, enabled: enabled !== false });
    applyScriptState();
    renderExtPanel();
  }
  function renderExtPanel() {
    if (!E.open) {
      closeExtPanel();
      return;
    }
    if (extPanelEl && extPanelEl.parentNode) extPanelEl.parentNode.removeChild(extPanelEl);
    var pop = makeEl(
      "div",
      "position:fixed;top:10px;right:10px;width:300px;max-width:92vw;z-index:2147483004;background:#fff;border:1px solid #e2e7f0;border-radius:12px;box-shadow:0 12px 34px rgba(15,23,42,.22);padding:6px 6px 8px;font:13px/1.5 'Microsoft YaHei',system-ui,sans-serif;color:#1f2329;"
    );
    var onCount = EXT_ITEMS.filter(function (it) {
      return S.scripts[it.key] !== false;
    }).length;
    var head = makeEl("div", "display:flex;align-items:center;gap:6px;padding:5px 8px 8px;font-size:12px;color:#64748b;");
    head.appendChild(makeEl("span", "color:#10b981;font-weight:700;font-size:13px;", onCount ? "✓" : "—"));
    head.appendChild(makeEl("span", "", "已启用 " + onCount + " / " + EXT_ITEMS.length + " 个脚本"));
    pop.appendChild(head);
    EXT_ITEMS.forEach(function (it) {
      var on = S.scripts[it.key] !== false;
      var row = makeEl("div", "display:flex;align-items:center;gap:8px;padding:7px 8px;border-radius:8px;");
      var sw = makeEl(
        "span",
        "flex:none;width:30px;height:17px;border-radius:9px;position:relative;transition:background .15s;background:" + (on ? "#10b981" : "#cbd5e1") + ";"
      );
      var knob = makeEl(
        "span",
        "position:absolute;top:2px;left:" + (on ? "15px" : "2px") + ";width:13px;height:13px;border-radius:50%;background:#fff;box-shadow:0 1px 2px rgba(0,0,0,.25);transition:left .15s;"
      );
      sw.appendChild(knob);
      sw.title = on ? "点击关闭" : "点击开启";
      sw.addEventListener("click", function (ev) {
        ev.stopPropagation();
        toggleScriptFromPanel(it.key, !on);
      });
      row.appendChild(sw);
      row.appendChild(
        makeSvg(
          it.icon,
          "flex:none;width:28px;height:28px;border-radius:8px;display:flex;align-items:center;justify-content:center;color:#fff;background:" +
            it.bg +
            ";box-shadow:0 2px 6px rgba(15,23,42,.18);"
        )
      );
      row.appendChild(
        makeEl(
          "span",
          "flex:1;min-width:0;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;font-size:13px;" + (on ? "color:#0f172a;" : "color:#94a3b8;"),
          it.name
        )
      );
      var openBtn = makeEl(
        "button",
        "flex:none;border:1px solid #cbd5e1;border-radius:6px;padding:3px 10px;font:500 12px/1.45 'Microsoft YaHei',system-ui,sans-serif;background:#fff;color:#334155;cursor:pointer;" +
          (on ? "" : "opacity:.45;"),
        "打开"
      );
      openBtn.type = "button";
      openBtn.title = on ? "打开「" + it.name + "」界面" : "脚本已关闭，请先开启";
      openBtn.addEventListener("click", function (ev) {
        ev.stopPropagation();
        if (!on) {
          notice("该脚本已关闭，请先点左侧开关开启");
          return;
        }
        if (PLACEHOLDER_SCRIPTS[it.key]) {
          notice("「" + PLACEHOLDER_SCRIPTS[it.key] + "」功能开发中，敬请期待");
          return;
        }
        closeExtPanel();
        if (it.key === "autofill") cmdAutofill();
        else if (it.key === "templates") cmdTemplates();
        else cmdFactory();
      });
      row.appendChild(openBtn);
      row.addEventListener("mouseenter", function () {
        row.style.background = "#f1f5f9";
      });
      row.addEventListener("mouseleave", function () {
        row.style.background = "";
      });
      pop.appendChild(row);
    });
    document.body.appendChild(pop);
    extPanelEl = pop;
    ensureFab();
  }

  var INPUT_STYLE =
    "width:100%;box-sizing:border-box;border:1px solid #d7dce5;border-radius:6px;padding:6px 8px;font:13px/1.45 'Microsoft YaHei',system-ui,sans-serif;color:#1f2329;background:#fff;outline:none;";
  var BTN_PRIMARY =
    "border:none;border-radius:7px;padding:9px 14px;font:600 13px/1 'Microsoft YaHei',system-ui,sans-serif;background:#2563eb;color:#fff;cursor:pointer;";
  var BTN_SECOND =
    "border:1px solid #cbd5e1;border-radius:7px;padding:8px 12px;font:13px/1 'Microsoft YaHei',system-ui,sans-serif;background:#fff;color:#334155;cursor:pointer;";

  function sectionBox(title) {
    var box = makeEl("div", "margin-bottom:12px;border:1px solid #e8ecf2;border-radius:8px;padding:10px 12px;background:#fff;");
    if (title) box.appendChild(makeEl("div", "font-weight:700;color:#0f172a;margin-bottom:6px;", title));
    return box;
  }

  function render() {
    if (!S.open) {
      if (drawerEl && drawerEl.parentNode) drawerEl.parentNode.removeChild(drawerEl);
      drawerEl = null;
      return;
    }
    if (!drawerEl) {
      drawerEl = makeEl(
        "div",
        "position:fixed;top:0;right:0;width:440px;max-width:94vw;height:100%;z-index:2147483001;background:#fff;box-shadow:-10px 0 30px rgba(15,23,42,.22);display:flex;flex-direction:column;font:13px/1.55 'Microsoft YaHei',system-ui,sans-serif;color:#1f2329;"
      );
      document.body.appendChild(drawerEl);
    }
    var d = drawerEl;
    while (d.firstChild) d.removeChild(d.firstChild);

    var head = makeEl("div", "flex:none;padding:14px 16px 10px;border-bottom:1px solid #eef0f4;background:#f8fafc;");
    var hrow = makeEl("div", "display:flex;align-items:center;justify-content:space-between;gap:8px;");
    hrow.appendChild(makeEl("div", "font-size:15px;font-weight:700;color:#0f172a;", "工作方法说明书 · 一键填写 DST"));
    var closeBtn = makeEl("button", "border:none;background:transparent;font-size:20px;line-height:1;cursor:pointer;color:#64748b;padding:0 4px;", "×");
    closeBtn.type = "button";
    closeBtn.addEventListener("click", function () {
      S.open = false;
      render();
    });
    hrow.appendChild(closeBtn);
    head.appendChild(hrow);
    head.appendChild(
      makeEl("div", "margin-top:4px;font-size:12px;color:#64748b;", "仅按 Excel 原文与页面选项辅助填写；附件上传、保存、提交请使用页面原生按钮。")
    );
    d.appendChild(head);

    var body = makeEl("div", "flex:1;overflow:auto;padding:12px 16px 16px;");
    d.appendChild(body);

    if (S.msg) {
      var msgBox = makeEl("div", "margin-bottom:10px;padding:8px 10px;border-radius:7px;background:#eff6ff;border:1px solid #bfdbfe;color:#1e40af;font-size:12px;", S.msg);
      body.appendChild(msgBox);
    }

    // 1) Excel 文件
    var fbox = sectionBox("1. 《工作方法说明书》Excel");
    if (S.parsed) {
      fbox.appendChild(
        makeEl("div", "font-size:12px;color:#334155;", S.fileName + " · 工作表「" + S.parsed.sheetName + "」· " + S.parsed.rowCount + " 行活动")
      );
      if (S.parsed.meta && S.parsed.meta.description) {
        fbox.appendChild(makeEl("div", "margin-top:4px;font-size:12px;color:#64748b;word-break:break-all;", "工作描述：" + S.parsed.meta.description));
      }
      (S.parsed.warnings || []).forEach(function (w) {
        fbox.appendChild(makeEl("div", "margin-top:4px;font-size:12px;color:#b45309;", "⚠ " + w));
      });
    } else {
      fbox.appendChild(makeEl("div", "font-size:12px;color:#64748b;", "选择后自动提取工作描述、高风险勾选、活动行（A–E 列原文）与人员。"));
    }
    var frow = makeEl("div", "margin-top:8px;display:flex;gap:8px;flex-wrap:wrap;");
    var pickBtn = makeEl("button", BTN_SECOND, S.busy === "pick" ? "请在弹出的窗口选择…" : S.parsed ? "重新选择 Excel" : "选择 Excel 文件");
    pickBtn.type = "button";
    pickBtn.disabled = !!S.busy;
    pickBtn.addEventListener("click", function () {
      S.busy = "pick";
      S.msg = "";
      render();
      send({ t: "pick", ctx: collectCtx(findVm()) });
    });
    frow.appendChild(pickBtn);
    if (S.parsed) {
      var reBtn = makeEl("button", BTN_SECOND, S.busy === "analyze" ? "AI 优化中…" : "AI 优化草稿");
      reBtn.type = "button";
      reBtn.disabled = !!S.busy;
      reBtn.title = "可选：用审核工作台当前配置的模型优化草稿中的建议字段（控制措施仍只用 Excel 原文）";
      reBtn.addEventListener("click", function () {
        S.busy = "analyze";
        S.msg = "正在用 AI 优化草稿（建议字段会被更新，控制措施仍用 Excel 原文）…";
        render();
        send({ t: "analyze", ctx: collectCtx(findVm()) });
      });
      frow.appendChild(reBtn);
    }
    fbox.appendChild(frow);
    if (S.busy === "analyze") fbox.appendChild(makeEl("div", "margin-top:6px;font-size:12px;color:#2563eb;", "AI 正在分析并生成草稿，通常需要几秒到几十秒，请稍候…"));
    body.appendChild(fbox);

    // 2) 草稿字段
    if (S.plan) {
      var pbox = sectionBox("2. 草稿（可修改，改动自动保存为本地草稿）");
      renderPlanFields(pbox);
      body.appendChild(pbox);

      // 3) 控制措施原文预览
      var wbox = sectionBox("3. 工作方法说明书活动行（直接取自 Excel E 列原文，不编造）");
      var rows = Array.isArray(S.plan.wms) ? S.plan.wms : [];
      var det = makeEl("details", "");
      var sum = makeEl("summary", "cursor:pointer;font-size:12px;color:#334155;", "共 " + rows.length + " 行，点击展开预览");
      det.appendChild(sum);
      rows.forEach(function (r, i) {
        var item = makeEl("div", "margin-top:6px;padding:6px 8px;background:#f8fafc;border-radius:6px;font-size:12px;");
        item.appendChild(makeEl("div", "font-weight:600;color:#0f172a;", i + 1 + ". " + (r.activitySequence || "（空）")));
        item.appendChild(makeEl("div", "color:#b45309;word-break:break-all;", "安全方式：" + (r.controlMeasure || "（空，请补齐）")));
        det.appendChild(item);
      });
      wbox.appendChild(det);
      body.appendChild(wbox);

      // 4) 待确认事项
      if (Array.isArray(S.plan.notes) && S.plan.notes.length) {
        var nbox = sectionBox("4. 待确认 / 提示");
        S.plan.notes.forEach(function (n) {
          nbox.appendChild(makeEl("div", "font-size:12px;color:#b45309;margin-top:3px;word-break:break-all;", "• " + n));
        });
        body.appendChild(nbox);
      }
    }

    // 5) 填入结果
    if (S.status && S.status.length) {
      var sbox = sectionBox("填入结果");
      S.status.forEach(function (it) {
        var color = it.level === "ok" ? "#15803d" : it.level === "warn" ? "#b45309" : it.level === "error" ? "#b91c1c" : "#64748b";
        sbox.appendChild(makeEl("div", "font-size:12px;color:" + color + ";margin-top:3px;word-break:break-all;", (it.level === "ok" ? "✓ " : it.level === "warn" ? "⚠ " : it.level === "error" ? "✗ " : "• ") + it.text));
      });
      body.appendChild(sbox);
    }

    // 底部操作栏
    var foot = makeEl("div", "flex:none;padding:10px 16px 12px;border-top:1px solid #eef0f4;background:#f8fafc;");
    var fbtns = makeEl("div", "display:flex;gap:8px;align-items:center;");
    var fillBtn = makeEl("button", BTN_PRIMARY, S.busy === "fill" ? "正在填入…" : "一键填入表单");
    fillBtn.type = "button";
    fillBtn.disabled = !S.plan || !!S.busy;
    fillBtn.style.opacity = fillBtn.disabled ? "0.5" : "1";
    fillBtn.addEventListener("click", function () {
      doFill();
    });
    fbtns.appendChild(fillBtn);
    var saveBtn = makeEl("button", BTN_SECOND, S.draftAt ? "已保存草稿" : "保存草稿");
    saveBtn.type = "button";
    saveBtn.disabled = !S.plan;
    saveBtn.addEventListener("click", function () {
      if (!S.plan) return;
      send({ t: "draft-save", plan: S.plan });
      S.draftAt = new Date().toISOString();
      S.msg = "草稿已保存";
      render();
    });
    fbtns.appendChild(saveBtn);
    var clearBtn = makeEl("button", "border:none;background:transparent;color:#b91c1c;font:12px/1 'Microsoft YaHei',system-ui,sans-serif;cursor:pointer;padding:4px;margin-left:auto;", "清除草稿");
    clearBtn.type = "button";
    clearBtn.addEventListener("click", function () {
      S.plan = null;
      S.parsed = null;
      S.status = [];
      S.mode = "idle";
      S.msg = "";
      S.draftAt = "";
      send({ t: "draft-clear" });
      render();
    });
    fbtns.appendChild(clearBtn);
    foot.appendChild(fbtns);
    foot.appendChild(makeEl("div", "margin-top:6px;font-size:12px;color:#64748b;", "填入后请在页面逐项核对（黄色提示项需手动补齐）；附件、保存、提交由你本人在页面点击。"));
    d.appendChild(foot);
  }

  function fieldSpecs() {
    return [
      { key: "description", label: "作业描述", type: "textarea" },
      { key: "startTime", label: "作业开始时间（YYYY-MM-DD HH:mm，留空=页面手动选）", type: "text", ph: "2026-12-26 08:00" },
      { key: "endTime", label: "作业结束时间（YYYY-MM-DD HH:mm，留空=页面手动选）", type: "text", ph: "2026-12-26 17:00" },
      { key: "operatingTimeType", label: "作业时间类型", type: "select", options: [["0", "工作日"], ["1", "法定节假日"]] },
      { key: "operationType", label: "作业类别", type: "select", options: [["临时作业", "临时作业"], ["计划作业", "计划作业"]] },
      { key: "highRisk", label: "涉及的高风险作业（每行一个：一级/二级）", type: "pairs", ph: "例如：非常规作业/有限空间作业" },
      { key: "workUserType", label: "作业人员类别", type: "select", options: [["", "（未确定）"], ["0", "ABI"], ["1", "承包商"], ["2", "ABI+承包商"]] },
      { key: "contractorName", label: "承包商公司", type: "text" },
      { key: "departmentPath", label: "作业区域（部门/区域/产线/岗位）", type: "path", ph: "例如：温州工厂/包装部/包装线/包装机" },
      { key: "projectSupervisorName", label: "项目主管", type: "text" },
      { key: "checkUserNames", label: "高风险作业检查人员（逗号分隔）", type: "list" },
      { key: "superviserNames", label: "ABI 持续监管人员（逗号分隔）", type: "list" },
      { key: "contractorSuperviserNames", label: "承包商持续监管人员（逗号分隔）", type: "list" },
      { key: "builders", label: "参与高风险作业人员（逗号分隔）", type: "list" },
      { key: "otherPersonnel", label: "其他作业人员（逗号分隔）", type: "list" }
    ];
  }
  var LIST_KEYS = ["checkUserNames", "superviserNames", "contractorSuperviserNames", "builders", "otherPersonnel"];

  function getFieldValue(plan, key) {
    var v = plan ? plan[key] : "";
    if (key === "highRisk") {
      return (v || [])
        .map(function (x) {
          return (x.nameOne || "") + "/" + (x.nameTwo || "");
        })
        .map(function (s) {
          return s.replace(/^\/+/, "");
        })
        .join("\n");
    }
    if (key === "departmentPath") return Array.isArray(v) ? v.join("/") : String(v || "");
    if (LIST_KEYS.indexOf(key) >= 0) return Array.isArray(v) ? v.join("，") : String(v || "");
    return v == null ? "" : String(v);
  }
  function setFieldValue(plan, key, raw) {
    var v = String(raw == null ? "" : raw).trim();
    if (key === "highRisk") {
      var out = [];
      v.split(/\r?\n|;|；/).forEach(function (line) {
        line = line.trim();
        if (!line) return;
        var parts = line.split(/\s*[\/＞>]\s*/);
        if (parts.length >= 2) out.push({ nameOne: parts[0] || "", nameTwo: parts[1] || "" });
        else out.push({ nameOne: "", nameTwo: parts[0] || "" });
      });
      plan.highRisk = out;
      return;
    }
    if (key === "departmentPath") {
      plan.departmentPath = v.split(/[\/／>＞]/).length
        ? v
            .split(/[\/／>＞]/)
            .map(function (s) {
              return s.trim();
            })
            .filter(Boolean)
        : [];
      return;
    }
    if (LIST_KEYS.indexOf(key) >= 0) {
      plan[key] = v
        .split(/[,，、;；\n]+/)
        .map(function (s) {
          return s.trim();
        })
        .filter(Boolean);
      return;
    }
    if (key === "startTime" || key === "endTime") {
      plan[key] = v || null;
      return;
    }
    plan[key] = v;
  }

  function renderPlanFields(pbox, planOverride, onChange) {
    var plan = planOverride || S.plan;
    var changed = typeof onChange === "function" ? onChange : saveDraftSoon;
    fieldSpecs().forEach(function (sp) {
      var wrap = makeEl("div", "margin-bottom:9px;");
      wrap.appendChild(makeEl("div", "font-size:12px;color:#475569;margin-bottom:3px;", sp.label));
      var ctl;
      var cur = getFieldValue(plan, sp.key);
      if (sp.type === "textarea" || sp.type === "pairs") {
        ctl = makeEl("textarea", INPUT_STYLE);
        ctl.rows = sp.type === "pairs" ? 3 : 2;
        ctl.style.resize = "vertical";
        ctl.value = cur;
        if (sp.ph) ctl.placeholder = sp.ph;
      } else if (sp.type === "select") {
        ctl = makeEl("select", INPUT_STYLE);
        (sp.options || []).forEach(function (op) {
          var o = document.createElement("option");
          o.value = op[0];
          o.textContent = op[1];
          ctl.appendChild(o);
        });
        ctl.value = cur;
      } else {
        ctl = makeEl("input", INPUT_STYLE);
        ctl.type = "text";
        ctl.value = cur;
        if (sp.ph) ctl.placeholder = sp.ph;
      }
      ctl.addEventListener("change", function () {
        setFieldValue(plan, sp.key, ctl.value);
        changed();
      });
      wrap.appendChild(ctl);
      pbox.appendChild(wrap);
    });

    // 需要的工作许可证
    var wbox = makeEl("div", "margin-bottom:4px;");
    wbox.appendChild(makeEl("div", "font-size:12px;color:#475569;margin-bottom:3px;", "需要的工作许可证"));
    var wgrid = makeEl("div", "display:flex;flex-wrap:wrap;gap:4px 12px;");
    WORKS.forEach(function (w) {
      var lab = makeEl("label", "display:flex;align-items:center;gap:4px;font-size:12px;cursor:pointer;");
      var cb = document.createElement("input");
      cb.type = "checkbox";
      cb.checked = (plan.works || []).indexOf(w[0]) >= 0;
      cb.addEventListener("change", function () {
        var arr = (plan.works || []).slice();
        if (cb.checked) {
          if (arr.indexOf(w[0]) < 0) arr.push(w[0]);
        } else {
          arr = arr.filter(function (x) {
            return x !== w[0];
          });
        }
        arr.sort(function (a, b) {
          return Number(a) - Number(b);
        });
        plan.works = arr;
        changed();
      });
      lab.appendChild(cb);
      lab.appendChild(makeEl("span", "", w[1]));
      wgrid.appendChild(lab);
    });
    wbox.appendChild(wgrid);
    pbox.appendChild(wbox);
  }

  // 在 4 级组织树里按“部门/区域/产线/岗位”名称逐级匹配
  function matchTreePath(trees, names) {
    var level = trees || [];
    var chosen = [];
    for (var i = 0; i < names.length; i++) {
      var hit = bestMatch(level, names[i], function (n) {
        return n && n.name;
      });
      if (!hit) {
        if (i === 0) return null;
        return { path: chosen, complete: false };
      }
      chosen.push(hit);
      level = hit.children || [];
      if (!level.length) return { path: chosen, complete: i >= names.length - 1 };
    }
    return { path: chosen, complete: true };
  }

  function doFill() {
    if (!S.plan || S.busy) return;
    var vm = findVm();
    if (!vm) {
      S.msg = "未找到 DST 表单，请等待页面加载完成再试";
      render();
      return;
    }
    S.busy = "fill";
    S.msg = "";
    render();
    fillForm(vm, S.plan)
      .then(function (status) {
        S.status = status;
        S.busy = "";
        var warns = status.filter(function (x) {
          return x.level === "warn" || x.level === "error";
        });
        S.msg = warns.length ? "已填入表单；有 " + warns.length + " 项需你在页面确认或补齐" : "已填入全部可匹配项，请在页面检查后由你本人提交";
        send({ t: "draft-save", plan: S.plan });
        render();
      })
      .catch(function (e) {
        S.busy = "";
        S.msg = "填入失败：" + ((e && e.message) || String(e));
        render();
      });
  }

  async function fillForm(vm, plan) {
    var out = [];
    function add(level, text) {
      out.push({ level: level, text: text });
    }
    function msgOf(e) {
      return (e && e.message) || String(e);
    }
    var form = vm.form;

    // 1. 作业描述
    if (plan.description) {
      vm.$set(form, "description", String(plan.description).slice(0, 500));
      try {
        if (typeof vm.desChange === "function") vm.desChange();
      } catch (e) {}
      add("ok", "作业描述已填入");
    } else {
      add("warn", "作业描述为空，请在页面填写");
    }

    // 2. 作业时间（镜像页面 selectStartDate 的逻辑）
    if (plan.startTime) {
      var start = String(plan.startTime);
      var end = plan.endTime ? String(plan.endTime) : "";
      try {
        form.startTime = start;
        if (typeof vm.selectStartDate === "function") vm.selectStartDate(start);
        if (end) {
          form.endTime = end;
          if (typeof vm.changeEndTime === "function") vm.changeEndTime(end);
        } else {
          form.endTime = "";
        }
        if (!vm.timeStatus) {
          form.operationType = plan.operationType === "计划作业" ? "计划作业" : "临时作业";
        }
        if (plan.operatingTimeType === "0" || plan.operatingTimeType === "1") form.operatingTimeType = plan.operatingTimeType;
        await withTimeout(vm.$nextTick ? vm.$nextTick() : null, 1000);
        add(
          "ok",
          "作业时间 " +
            start +
            (end ? " ~ " + end : "（结束时间留空，请手动选择）") +
            "；作业类别：" +
            (form.operationType || "（未设置）") +
            "；作业时间类型：" +
            (form.operatingTimeType === "1" ? "法定节假日" : "工作日")
        );
      } catch (e) {
        add("warn", "作业时间填入异常：" + msgOf(e));
      }
    } else {
      add("warn", "作业时间未提供（Excel 日期缺失或已过期），请在页面手动选择开始/结束时间与作业时间类型");
    }

    // 3. 涉及的高风险作业（按页面实时选项匹配名称）
    var highRiskMiss = [];
    var matchedForPersons = [];
    if (Array.isArray(plan.highRisk) && plan.highRisk.length) {
      try {
        var types = (vm.options.types || []).filter(function (t) {
          return t && !t.disabled;
        });
        var matched = [];
        plan.highRisk.forEach(function (hr) {
          var one = null;
          var two = null;
          var wantOne = hr.nameOne || "";
          var wantTwo = hr.nameTwo || "";
          if (wantOne) {
            var hitOne = bestMatch(types, wantOne, function (t) {
              return t.typeName;
            });
            if (hitOne) {
              var kids = (hitOne.list || []).filter(function (x) {
                return x && !x.disabled;
              });
              var hitTwo = bestMatch(kids, wantTwo || wantOne, function (x) {
                return x.typeName;
              });
              if (hitTwo) {
                one = hitOne;
                two = hitTwo;
              }
            }
          }
          if (!two) {
            var cands = [];
            types.forEach(function (t) {
              (t.list || []).forEach(function (x) {
                if (x && !x.disabled) cands.push({ one: t, two: x });
              });
            });
            var hit = null;
            var bs = 0;
            cands.forEach(function (c) {
              var sk = score(wantTwo || wantOne, c.two.typeName);
              if (sk > bs) {
                bs = sk;
                hit = c;
              }
            });
            if (hit && bs >= 55) {
              one = hit.one;
              two = hit.two;
            }
          }
          if (one && two) {
            var dup = matched.some(function (m) {
              return m.one.id === one.id && m.two.id === two.id;
            });
            if (!dup) matched.push({ one: one, two: two });
          } else {
            highRiskMiss.push((hr.nameOne ? hr.nameOne + "/" : "") + (hr.nameTwo || hr.nameOne || "（空）"));
          }
        });
        if (matched.length) {
          matchedForPersons = matched.slice();
          vm.$set(
            form,
            "highRiskArr",
            matched.map(function (m) {
              return [m.one.id, m.two.id];
            })
          );
          form.highRiskOperationIdOne = matched.map(function (m) {
            return m.one.id;
          });
          form.highRiskOperationIdTwo = matched.map(function (m) {
            return m.two.id;
          });
          form.highRiskOperationNameOne = matched.map(function (m) {
            return m.one.typeName;
          });
          form.highRiskOperationNameTwo = matched.map(function (m) {
            return m.two.typeName;
          });
          var post = [];
          var post1 = [];
          matched.forEach(function (m) {
            if (m.two.isSupervise === "1" && post.indexOf(m.one.id) < 0) post.push(m.one.id);
            if (m.two.isContractorSupervise === "1" && post1.indexOf(m.one.id) < 0) post1.push(m.one.id);
          });
          vm.postData = post;
          vm.postData1 = post1;
          try {
            var personIds = post1.length ? post1 : post;
            if (typeof vm.getPersonByLevelOne === "function") await withTimeout(vm.getPersonByLevelOne(personIds), 15000);
            if (!post.length && !post1.length && typeof vm.getPersonByShiGong === "function") {
              var ll = [];
              matched.forEach(function (m) {
                ll = ll.concat(m.one.longList || []);
                if (m.two.longList) ll = ll.concat(m.two.longList);
              });
              await withTimeout(vm.getPersonByShiGong(ll), 15000);
            }
          } catch (e) {
            add("warn", "持续监管/作业人员下拉加载失败：" + msgOf(e));
          }
          form.superviserId = [];
          form.superviserName = [];
          form.contractorSuperviserId = [];
          form.contractorSuperviserName = [];
          form.builders = [];
          add(
            "ok",
            "涉及的高风险作业已选：" +
              matched
                .map(function (m) {
                  return m.one.typeName + " / " + m.two.typeName;
                })
                .join("；")
          );
          if (highRiskMiss.length) add("warn", "以下高风险作业未在页面选项中找到，请手动选择：" + highRiskMiss.join("、"));
        } else {
          add("warn", "涉及的高风险作业未匹配到页面选项，请手动选择：" + highRiskMiss.join("、"));
        }
      } catch (e) {
        add("warn", "高风险作业填入异常：" + msgOf(e));
      }
    } else {
      add("warn", "未提供涉及的高风险作业，请在页面手动选择");
    }

    // 4. 作业区域（4 级组织树）+ 安全协调员 / 区域主管
    if (Array.isArray(plan.departmentPath) && plan.departmentPath.length) {
      try {
        var res = matchTreePath(vm.options.trees || [], plan.departmentPath);
        if (res && res.path && res.path.length) {
          var path = res.path;
          var idList = path.map(function (n) {
            return n.id;
          });
          var labelList = path.map(function (n) {
            return n.name;
          });
          var row = form.abiHighRiskOperationDepartments && form.abiHighRiskOperationDepartments[0];
          if (!row) {
            row = {};
            form.abiHighRiskOperationDepartments = form.abiHighRiskOperationDepartments || [];
            form.abiHighRiskOperationDepartments.push(row);
          }
          vm.$set(row, "value", idList);
          row.depName = labelList[0] || null;
          row.areaName = labelList[1] || null;
          row.lineName = labelList[2] || null;
          row.jobName = labelList[3] || null;
          row.depId = idList[0] != null ? idList[0] : null;
          row.areaId = idList[1] != null ? idList[1] : null;
          row.lineId = idList[2] != null ? idList[2] : null;
          row.jobId = idList[3] != null ? idList[3] : null;
          row.safetyOfficerName = null;
          row.safetyOfficerId = null;
          row.depManagerName = null;
          row.depManagerId = null;
          await withTimeout(vm.$nextTick ? vm.$nextTick() : null, 1000);
          add("ok", "作业区域已选：" + labelList.join(" / "));
          if (!res.complete || path.length < 4) add("warn", "作业区域仅匹配到「" + labelList.join(" / ") + "」，请确认是否已到最末级并手动核对");
          // 安全协调员 & 区域主管（与页面 changeAdress 一致：区域主管会被加入检查人员）
          try {
            await withTimeout(
              new Promise(function (resolve) {
                var pending = 2;
                var done = function () {
                  if (--pending <= 0) resolve();
                };
                try {
                  vm.getPerson(row.depId, "安全协调员", function (list) {
                    try {
                      list = list || [];
                      row.safetyOfficerName =
                        list
                          .map(function (x) {
                            return x.realName;
                          })
                          .join(",") || null;
                      row.safetyOfficerId =
                        list
                          .map(function (x) {
                            return x.id;
                          })
                          .join(",") || null;
                    } catch (e) {}
                    done();
                  });
                } catch (e) {
                  done();
                }
                try {
                  vm.getPerson(row.areaId, "区域主管", function (list) {
                    try {
                      list = list || [];
                      row.depManagerName =
                        list
                          .map(function (x) {
                            return x.realName;
                          })
                          .join(",") || null;
                      row.depManagerId =
                        list
                          .map(function (x) {
                            return x.id;
                          })
                          .join(",") || null;
                      vm.$set(vm.options, "users1", []);
                      form.checkUsersItem = [];
                      form.checkUserIds = [];
                      form.checkUserNames = [];
                      list.forEach(function (p) {
                        var pid = Number(p.id);
                        form.checkUsersItem.push({ realName: p.realName, id: pid });
                        vm.options.users1.push({ realName: p.realName, id: pid });
                        form.checkUserIds.push(pid);
                        form.checkUserNames.push(p.realName);
                      });
                    } catch (e) {}
                    done();
                  });
                } catch (e) {
                  done();
                }
                setTimeout(resolve, 8000);
              }),
              9000
            );
          } catch (e) {}
          if (row.depManagerName) {
            add("ok", "区域主管（已按页面规则加入检查人员）：" + row.depManagerName);
          } else {
            add("warn", "未获取到该区域的主管/安全协调员，请在页面核对");
          }
        } else {
          add("warn", "作业区域「" + plan.departmentPath.join("/") + "」未在组织树中匹配到，请手动选择");
        }
      } catch (e) {
        add("warn", "作业区域填入异常：" + msgOf(e));
      }
    } else {
      add("warn", "未提供作业区域，请在页面手动选择");
    }

    // 5. 作业人员类别 + 承包商公司
    if (plan.workUserType === "0" || plan.workUserType === "1" || plan.workUserType === "2") {
      form.workUserType = plan.workUserType;
      add("ok", "作业人员类别已选：" + (plan.workUserType === "0" ? "ABI" : plan.workUserType === "1" ? "承包商" : "ABI+承包商"));
      if (plan.workUserType !== "0") {
        if (plan.contractorName) {
          var unit = bestMatch(vm.violationUnit || [], plan.contractorName, function (u) {
            return u && u.companyName;
          });
          if (unit) {
            if (typeof vm.selectUnsafeCompany === "function") vm.selectUnsafeCompany(unit.id);
            else {
              form.contractorId = unit.id;
              form.contractorName = unit.companyName;
            }
            add("ok", "承包商公司已选：" + unit.companyName);
          } else {
            add("warn", "承包商公司「" + plan.contractorName + "」未在页面可选列表中找到，请手动选择");
          }
        } else {
          add("warn", "未提供承包商公司，请在页面手动选择");
        }
      }
    } else {
      add("warn", "作业人员类别未确定，请在页面选择 ABI / 承包商 / ABI+承包商");
    }

    // 6. 项目主管
    if (plan.projectSupervisorName) {
      try {
        var uname = plan.projectSupervisorName;
        var uHit = null;
        if (typeof vm.getUserByLike === "function") {
          await withTimeout(vm.getUserByLike(uname), 10000);
          uHit = bestMatch(vm.options.users || [], uname, function (u) {
            return u && u.realName;
          });
          if (!uHit && uname.length > 2) {
            await withTimeout(vm.getUserByLike(uname.slice(0, 2)), 10000);
            uHit = bestMatch(vm.options.users || [], uname, function (u) {
              return u && u.realName;
            });
          }
        }
        if (uHit) {
          form.projectSupervisorId = uHit.id;
          if (typeof vm.changeProject === "function") vm.changeProject(uHit.id);
          else form.projectSupervisorName = uHit.realName;
          add("ok", "项目主管已选：" + uHit.realName);
        } else {
          add("warn", "项目主管「" + uname + "」未在人员搜索结果中找到，请在页面手动搜索选择");
        }
      } catch (e) {
        add("warn", "项目主管填入异常：" + msgOf(e));
      }
    } else {
      add("warn", "未提供项目主管，请在页面手动选择");
    }

    // 7. 高风险作业检查人员（追加，不覆盖已有）
    var extraCheck = Array.isArray(plan.checkUserNames) ? plan.checkUserNames : [];
    if (extraCheck.length && typeof vm.getUserByLike1 === "function") {
      var addedCheck = [];
      var missCheck = [];
      for (var ci = 0; ci < extraCheck.length; ci++) {
        var cn = extraCheck[ci];
        var u1 = null;
        try {
          await withTimeout(vm.getUserByLike1(cn, 1), 10000);
          u1 = bestMatch(vm.options.users1 || [], cn, function (u) {
            return u && u.realName;
          });
          if (!u1 && cn.length > 2) {
            await withTimeout(vm.getUserByLike1(cn.slice(0, 2), 1), 10000);
            u1 = bestMatch(vm.options.users1 || [], cn, function (u) {
              return u && u.realName;
            });
          }
        } catch (e) {}
        if (u1) {
          var chkId = isNaN(Number(u1.id)) ? u1.id : Number(u1.id);
          if (form.checkUserIds.indexOf(chkId) < 0) form.checkUserIds.push(chkId);
          addedCheck.push(u1.realName);
        } else {
          missCheck.push(cn);
        }
      }
      try {
        if (typeof vm.checkUserIds === "function") vm.checkUserIds(form.checkUserIds.slice());
      } catch (e) {}
      if (addedCheck.length) add("ok", "高风险作业检查人员已加入：" + addedCheck.join("、"));
      if (missCheck.length) add("warn", "以下检查人员未搜索到，请手动选择：" + missCheck.join("、"));
    }

    // 8. 持续监管人员（ABI / 承包商）
    function pickSupervisors(list, names) {
      var ids = [];
      var labels = [];
      var misses = [];
      (names || []).forEach(function (nm) {
        var p = bestMatch(list || [], nm, function (x) {
          return x && x.personName;
        });
        if (p) {
          if (ids.indexOf(p.personId) < 0) {
            ids.push(p.personId);
            labels.push(p.personName);
          }
        } else misses.push(nm);
      });
      return { ids: ids, labels: labels, misses: misses };
    }
    if (Array.isArray(plan.superviserNames) && plan.superviserNames.length) {
      var sp = pickSupervisors(vm.options.supervisors, plan.superviserNames);
      if (sp.ids.length) {
        form.superviserId = sp.ids;
        if (typeof vm.changeSuperviser === "function") vm.changeSuperviser(sp.ids);
        add("ok", "ABI 持续监管人员已选：" + sp.labels.join("、"));
      }
      if (sp.misses.length) add("warn", "ABI 持续监管人员未在列表中找到：" + sp.misses.join("、") + "（请在高风险作业选好后手动选择）");
    }
    if (Array.isArray(plan.contractorSuperviserNames) && plan.contractorSuperviserNames.length) {
      if (vm.postData1 && vm.postData1.length) {
        var csp = pickSupervisors(vm.options.supervisors1, plan.contractorSuperviserNames);
        if (csp.ids.length) {
          form.contractorSuperviserId = csp.ids;
          if (typeof vm.changeContractorSuperviser === "function") vm.changeContractorSuperviser(csp.ids);
          add("ok", "承包商持续监管人员已选：" + csp.labels.join("、"));
        }
        if (csp.misses.length) add("warn", "承包商持续监管人员未在列表中找到：" + csp.misses.join("、"));
      } else {
        add("info", "当前高风险作业不需要承包商持续监管人员，已忽略：" + plan.contractorSuperviserNames.join("、"));
      }
    }

    // 9. 参与高风险作业人员（先确保下拉数据 shiGongList 加载完成，再按 personName 匹配并校验）
    var skipBuilders = false;
    try {
      if (typeof vm.isOnlyUnconventionality === "function" && vm.isOnlyUnconventionality()) skipBuilders = true;
    } catch (e) {}
    if (skipBuilders) {
      add(
        "info",
        "当前仅涉及非常规作业，页面隐藏了“参与高风险作业人员”，已跳过" +
          (Array.isArray(plan.builders) && plan.builders.length ? "（Excel 人员：" + plan.builders.join("、") + "）" : "")
      );
    } else if (Array.isArray(plan.builders) && plan.builders.length) {
      try {
        if (typeof vm.getPersonByShiGong === "function") {
          var ll3 = [];
          (matchedForPersons || []).forEach(function (m) {
            ll3 = ll3.concat(m.one.longList || []);
            if (m.two.longList) ll3 = ll3.concat(m.two.longList);
          });
          if (ll3.length) await withTimeout(vm.getPersonByShiGong(ll3), 15000);
        }
      } catch (e) {}
      var bList = vm.options.shiGongList || [];
      var bNames = [];
      var bMiss = [];
      plan.builders.forEach(function (nm) {
        var p = bestMatch(bList, nm, function (x) {
          return x && x.personName;
        });
        if (p) {
          if (bNames.indexOf(p.personName) < 0) bNames.push(p.personName);
        } else bMiss.push(nm);
      });
      if (bNames.length) {
        vm.$set(form, "builders", bNames.slice());
        try {
          if (typeof vm.changeBuilders === "function") vm.changeBuilders();
        } catch (e) {}
        await withTimeout(vm.$nextTick ? vm.$nextTick() : null, 1000);
        var stillHidden = false;
        try {
          if (typeof vm.isOnlyUnconventionality === "function" && vm.isOnlyUnconventionality()) stillHidden = true;
        } catch (e) {}
        if (stillHidden) {
          vm.$set(form, "builders", []);
          add("warn", "页面按“仅非常规作业”隐藏了『参与高风险作业人员』，已取消填入：" + bNames.join("、") + "（可改填到其他作业人员）");
        } else {
          add("ok", "参与高风险作业人员已选：" + bNames.join("、") + "（若页面显示仍为空，请点开该下拉手动确认一次）");
        }
      }
      if (bMiss.length) add("warn", "以下人员未在页面『参与高风险作业人员』下拉（shiGongList）中找到，请确认是否在 DST 人员名册或改填到其他作业人员：" + bMiss.join("、"));
    } else {
      add("warn", "未提供参与高风险作业人员，请在页面手动选择");
    }

    // 10. 其他作业人员（按页面 changeOtherBuilders 规则逐个加入，非 DST 在册会自动加“(非DST)”）
    if (Array.isArray(plan.otherPersonnel) && plan.otherPersonnel.length) {
      var oNames = [];
      for (var oi = 0; oi < plan.otherPersonnel.length; oi++) {
        var on = plan.otherPersonnel[oi];
        try {
          if (typeof vm.getUsers === "function") await withTimeout(vm.getUsers(on), 8000);
        } catch (e) {}
        var cur = Array.isArray(form.otherConstructionPersonnel) ? form.otherConstructionPersonnel.slice() : [];
        if (cur.indexOf(on) < 0) cur.push(on);
        form.otherConstructionPersonnel = cur;
        try {
          if (typeof vm.changeOtherBuilders === "function") vm.changeOtherBuilders();
        } catch (e) {}
        oNames.push(on);
      }
      add("ok", "其他作业人员已填：" + oNames.join("、"));
    }

    // 11. 需要的工作许可证
    if (Array.isArray(plan.works) && plan.works.length) {
      var ws = plan.works.map(String).filter(function (w) {
        return /^[0-8]$/.test(w);
      });
      if (ws.length) {
        vm.$set(form, "works", ws);
        add(
          "ok",
          "需要的工作许可证已勾选：" +
            ws
              .map(function (w) {
                var f = WORKS.filter(function (x) {
                  return x[0] === w;
                })[0];
                return f ? f[1] : w;
              })
              .join("、")
        );
      }
    }

    // 12. 工作方法说明书活动行（wms 原文，不触碰 operationImage/附件）
    var wmsRows = Array.isArray(plan.wms) ? plan.wms : [];
    if (wmsRows.length) {
      var mapped = wmsRows.map(function (r) {
        return {
          activitySequence: String(r.activitySequence || ""),
          device: String(r.device || ""),
          onSiteInspection: String(r.onSiteInspection || ""),
          riskAssessment: String(r.riskAssessment || ""),
          controlMeasure: String(r.controlMeasure || ""),
          isEditing: true
        };
      });
      vm.$set(form, "wms", mapped);
      var emptyCnt = mapped.filter(function (r) {
        return !r.controlMeasure.trim() || !r.activitySequence.trim();
      }).length;
      add(
        emptyCnt ? "warn" : "ok",
        "工作方法说明书 " +
          mapped.length +
          " 行已填入页面“AI数据分析结果”区域（E 列控制措施为 Excel 原文）" +
          (emptyCnt ? "，其中 " + emptyCnt + " 行存在空字段需补齐" : "")
      );
    } else {
      add("warn", "没有可填入的活动行（wms 为空），请返回重新选择《工作方法说明书》Excel");
    }

    add("info", "未触碰附件上传、保存、提交。请在页面逐项核对后，由你本人上传签批附件并点击提交。");
    return out;
  }

  // ---------- 内置脚本：EHS 安全码 - 工厂切换（源自油猴脚本 v6.4，可按开关启停） ----------
  function makeFactoryModule() {
    var FACTORIES = [
      ["宿迁", 3330], ["莆田", 9220], ["台山", 5959], ["金士百", 8000], ["佛山", 6776],
      ["牡丹江", 1681], ["新乡", 8109], ["南宁", 1687], ["资阳", 5092], ["昆明", 3095],
      ["锦州", 6877], ["哈尔滨", 3556], ["南通", 4810], ["营口", 4960], ["武冈", 9155],
      ["XIY", 8655], ["延吉", 8400], ["温州", 8502], ["南昌", 5100], ["台州（石梁）", 1394],
      ["吉水", 1186], ["漳州", 1], ["佳木斯", 3222], ["武汉", 7092], ["保定", 1690],
      ["宁波", 9244],
      ["MP（越南）", 16478], ["VSIP（越南）", 17963],
      ["Celebrity（印度）", 17930], ["CBL（印度）", 17682], ["CDBL（印度）", 17793],
      ["SBPL（印度）", 17946], ["SPR（印度）", 16352], ["PALS（印度）", 17559],
      ["Crown（印度）", 17938], ["HBL（印度）", 17954], ["RBL（印度）", 83747],
      ["GWJ（韩国）", 15196], ["CHJ（韩国）", 16837], ["ICH（韩国）", 16836],
      ["济州烧酒（韩国）", 83379]
    ];
    var PAGES = {
      "/safeCode/publicizeList": "PublicizeList",
      "/safetyCode/safetyCodeRecordTable": "safetyCodeRecordTable",
      "/ehsJiankong/abiHidden/notSafeStatusList": "NotSafeStatusList",
      "/highRisk/highRiskList": "highRiskList"
    };
    var started = false;
    var watchTimer = null;
    var panel = null;
    var boundVm = null;
    var boundName = null;
    var lastRoute = null;

    function currentRoute() {
      var h = location.hash || "";
      if (h.charAt(0) === "#") h = h.slice(1);
      var q = h.indexOf("?");
      if (q >= 0) h = h.slice(0, q);
      return h;
    }
    function pageInfo() {
      var r = currentRoute();
      var name = PAGES[r];
      return name ? { vmName: name } : null;
    }
    function getFidFromUrl() {
      var m = location.hash.match(/[?&]factoryid=(\d+)/i);
      return m ? m[1] : null;
    }
    function findOriginVm(root, name) {
      if (!root) return null;
      if (root.$options && root.$options.name === name) return root;
      var kids = root.$children || [];
      for (var i = 0; i < kids.length; i++) {
        var r = findOriginVm(kids[i], name);
        if (r) return r;
      }
      return null;
    }
    function syncUrl(fid) {
      var hash = location.hash;
      var base = hash.split("?")[0];
      var qs = hash.split("?")[1] || "";
      var params = new URLSearchParams(qs);
      params.delete("factoryid");
      if (fid) params.set("factoryId", fid);
      else params.delete("factoryId");
      var q = params.toString();
      var newHash = base + (q ? "?" + q : "");
      if (newHash !== hash) {
        history.replaceState(null, "", location.pathname + location.search + newHash);
      }
    }
    function switchFactory(vm, vmName, fid) {
      if (vmName === "PublicizeList") {
        vm.searchForm.factoryIds = [["China", "1", String(fid)]];
        vm.pageNo = 1;
        vm.changeFactory(vm.searchForm.factoryIds);
        vm.handleSearch();
        syncUrl(fid);
      } else if (vmName === "safetyCodeRecordTable") {
        vm.lastOrgId = String(fid);
        vm.searchForm.factoryIdList = [[String(fid)]];
        if (typeof vm.changeFactory === "function") vm.changeFactory(vm.searchForm.factoryIdList);
        if (typeof vm.getList === "function") vm.getList();
        syncUrl(fid);
      } else if (vmName === "highRiskList") {
        vm.lastOrgId = String(fid);
        vm.searchForm.factoryIdList = [[String(fid)]];
        if (typeof vm.changeFactory === "function") vm.changeFactory(vm.searchForm.factoryIdList);
        if (typeof vm.handleSearch === "function") vm.handleSearch();
        syncUrl(fid);
      } else {
        syncUrl(fid);
        location.reload();
      }
    }
    function resetFactory(vm, vmName) {
      syncUrl("");
      if ((vmName === "PublicizeList" || vmName === "highRiskList") && typeof vm.handleReset === "function") {
        vm.handleReset();
      } else {
        location.reload();
      }
    }
    function removePanel() {
      if (panel && panel.parentNode) panel.parentNode.removeChild(panel);
      panel = null;
      boundVm = null;
      boundName = null;
    }
    function buildPanel(vm, vmName) {
      if (panel && panel.parentNode) panel.parentNode.removeChild(panel);
      panel = document.createElement("div");
      panel.style.cssText =
        "position:fixed;right:16px;bottom:16px;z-index:99999;background:#fff;border:1px solid #dcdfe6;border-radius:6px;box-shadow:0 2px 12px rgba(0,0,0,.12);padding:8px 10px;font:12px/1.5 'Microsoft YaHei',sans-serif;display:flex;align-items:center;gap:6px;";
      var label = document.createElement("span");
      label.textContent = "工厂：";
      label.style.color = "#606266";
      var sel = document.createElement("select");
      sel.style.cssText = "height:26px;border:1px solid #dcdfe6;border-radius:4px;padding:0 6px;font-size:12px;color:#303133;background:#fff;max-width:220px;";
      var opt0 = document.createElement("option");
      opt0.value = "";
      opt0.textContent = "默认（我的工厂）";
      sel.appendChild(opt0);
      FACTORIES.forEach(function (f) {
        var opt = document.createElement("option");
        opt.value = String(f[1]);
        opt.textContent = f[0] + "（" + f[1] + "）";
        sel.appendChild(opt);
      });
      var current = getFidFromUrl();
      if (current && sel.querySelector('option[value="' + current + '"]')) sel.value = current;
      sel.addEventListener("change", function () {
        try {
          if (!sel.value) resetFactory(vm, vmName);
          else switchFactory(vm, vmName, sel.value);
        } catch (e) {}
      });
      panel.appendChild(label);
      panel.appendChild(sel);
      document.body.appendChild(panel);
    }
    function applyFactory() {
      if (!started) return;
      var info = pageInfo();
      if (!info) {
        removePanel();
        return;
      }
      if (panel) panel.style.display = "flex";
      var tries = 0;
      var timer = setInterval(function () {
        if (!started) {
          clearInterval(timer);
          removePanel();
          return;
        }
        var now = pageInfo();
        if (!now || now.vmName !== info.vmName) {
          clearInterval(timer);
          removePanel();
          return;
        }
        var app = document.querySelector("#app");
        var root = app && app.__vue__;
        if (!root) {
          if (++tries > 60) clearInterval(timer);
          return;
        }
        var vm = findOriginVm(root, info.vmName);
        if (!vm) return;
        clearInterval(timer);
        if (vm === boundVm && boundName === info.vmName && panel && document.body.contains(panel)) {
          var f0 = getFidFromUrl();
          var selEl = panel.querySelector("select");
          if (f0 && selEl && f0 !== selEl.value) {
            selEl.value = f0;
            if (info.vmName !== "NotSafeStatusList") switchFactory(vm, info.vmName, f0);
          }
          return;
        }
        boundVm = vm;
        boundName = info.vmName;
        setTimeout(function () {
          if (!started) return;
          var check = pageInfo();
          if (!check || check.vmName !== info.vmName) {
            removePanel();
            return;
          }
          try {
            buildPanel(vm, info.vmName);
            var fid = getFidFromUrl();
            if (fid && info.vmName !== "NotSafeStatusList") switchFactory(vm, info.vmName, fid);
          } catch (e) {}
        }, 800);
      }, 300);
    }
    function watchRoute() {
      if (!started) return;
      var r = currentRoute();
      if (r !== lastRoute) {
        lastRoute = r;
        applyFactory();
      }
    }
    function flashPanel() {
      if (!panel || !panel.parentNode) return;
      panel.style.display = "flex";
      panel.style.boxShadow = "0 0 0 3px rgba(37,99,235,.55), 0 2px 12px rgba(0,0,0,.12)";
      setTimeout(function () {
        if (panel) panel.style.boxShadow = "0 2px 12px rgba(0,0,0,.12)";
      }, 900);
    }
    function focusPanel() {
      if (!started) {
        if (S.scripts.factorySwitch !== false) {
          started = true;
          lastRoute = null;
          watchTimer = setInterval(watchRoute, 400);
          window.addEventListener("hashchange", watchRoute);
        }
      }
      var info = pageInfo();
      if (!info) {
        notice("当前页面不支持切换工厂（仅安全码公示 / 安全码记录表 / 不安全状态 / 高风险作业列表）");
        return;
      }
      if (panel && panel.parentNode) {
        flashPanel();
        return;
      }
      lastRoute = null;
      applyFactory();
      setTimeout(flashPanel, 1300);
    }
    return {
      focusPanel: focusPanel,
      start: function () {
        if (started) return;
        started = true;
        lastRoute = null;
        watchTimer = setInterval(watchRoute, 400);
        window.addEventListener("hashchange", watchRoute);
        watchRoute();
      },
      stop: function () {
        if (!started) return;
        started = false;
        if (watchTimer) clearInterval(watchTimer);
        watchTimer = null;
        window.removeEventListener("hashchange", watchRoute);
        try {
          removePanel();
        } catch (e) {}
        lastRoute = null;
      }
    };
  }
  var factory = makeFactoryModule();

  // ---------- 表单模板：把当前表单存为模板 / 手动编写模板 / 下次一键套用 ----------
  function clonePlan(plan) {
    try {
      return JSON.parse(JSON.stringify(plan || {}));
    } catch (e) {
      return {};
    }
  }
  function listifyNames(v) {
    if (Array.isArray(v)) {
      return v
        .map(function (x) {
          return String(x == null ? "" : x).trim();
        })
        .filter(Boolean);
    }
    if (typeof v === "string") {
      return v
        .split(/[,，、;；\n]+/)
        .map(function (s) {
          return s.trim();
        })
        .filter(Boolean);
    }
    return [];
  }
  function snapshotPlan(vm) {
    var f = (vm && vm.form) || {};
    var plan = {
      description: f.description || "",
      startTime: f.startTime || null,
      endTime: f.endTime || null,
      operatingTimeType: f.operatingTimeType || "0",
      operationType: f.operationType || "",
      highRisk: [],
      workUserType: f.workUserType || "",
      contractorName: f.contractorName || "",
      departmentPath: [],
      projectSupervisorName: f.projectSupervisorName || "",
      checkUserNames: listifyNames(f.checkUserNames),
      superviserNames: listifyNames(f.superviserName),
      contractorSuperviserNames: listifyNames(f.contractorSuperviserName),
      builders: listifyNames(f.builders),
      otherPersonnel: listifyNames(f.otherConstructionPersonnel),
      works: [],
      wms: [],
      notes: []
    };
    try {
      var types = (vm.options.types || []).filter(function (t) {
        return t && !t.disabled;
      });
      var arr = Array.isArray(f.highRiskArr) ? f.highRiskArr : [];
      var nameOne = Array.isArray(f.highRiskOperationNameOne) ? f.highRiskOperationNameOne : [];
      var nameTwo = Array.isArray(f.highRiskOperationNameTwo) ? f.highRiskOperationNameTwo : [];
      arr.forEach(function (pair, i) {
        var one = null;
        var two = null;
        if (Array.isArray(pair) && pair.length >= 2) {
          one =
            types.filter(function (t) {
              return String(t.id) === String(pair[0]);
            })[0] || null;
          if (one) {
            two =
              (one.list || []).filter(function (x) {
                return String(x.id) === String(pair[1]);
              })[0] || null;
          }
        }
        if (one && two) plan.highRisk.push({ nameOne: one.typeName, nameTwo: two.typeName });
        else if (nameOne[i] || nameTwo[i]) plan.highRisk.push({ nameOne: nameOne[i] || "", nameTwo: nameTwo[i] || "" });
      });
    } catch (e) {}
    try {
      var dep = f.abiHighRiskOperationDepartments && f.abiHighRiskOperationDepartments[0];
      if (dep) {
        [dep.depName, dep.areaName, dep.lineName, dep.jobName].forEach(function (x) {
          if (x) plan.departmentPath.push(String(x));
        });
      }
    } catch (e) {}
    try {
      if (Array.isArray(f.works)) {
        plan.works = f.works
          .map(function (x) {
            return String(x);
          })
          .filter(function (x) {
            return /^[0-8]$/.test(x);
          });
      } else if (f.works && typeof f.works === "object") {
        plan.works = Object.keys(f.works).filter(function (k) {
          return f.works[k] && /^[0-8]$/.test(k);
        });
      }
    } catch (e) {}
    try {
      plan.wms = (Array.isArray(f.wms) ? f.wms : [])
        .map(function (r) {
          r = r || {};
          return {
            activitySequence: r.activitySequence || "",
            device: r.device || "",
            onSiteInspection: r.onSiteInspection || "",
            riskAssessment: r.riskAssessment || "",
            controlMeasure: r.controlMeasure || ""
          };
        })
        .filter(function (r) {
          return r.activitySequence || r.controlMeasure || r.device || r.onSiteInspection || r.riskAssessment;
        });
    } catch (e) {}
    return plan;
  }
  function blankPlan() {
    return {
      description: "",
      startTime: null,
      endTime: null,
      operatingTimeType: "0",
      operationType: "临时作业",
      highRisk: [],
      workUserType: "1",
      contractorName: "",
      departmentPath: [],
      projectSupervisorName: "",
      checkUserNames: [],
      superviserNames: [],
      contractorSuperviserNames: [],
      builders: [],
      otherPersonnel: [],
      works: [],
      wms: [],
      notes: []
    };
  }
  function defaultTplName() {
    var d = new Date();
    return (
      "模板 " +
      d.getFullYear() +
      "-" +
      pad2(d.getMonth() + 1) +
      "-" +
      pad2(d.getDate()) +
      " " +
      pad2(d.getHours()) +
      ":" +
      pad2(d.getMinutes())
    );
  }
  function tplSummary(plan) {
    plan = plan || {};
    var bits = [];
    if (plan.description) bits.push(String(plan.description).replace(/\s+/g, " ").slice(0, 26));
    if (Array.isArray(plan.highRisk) && plan.highRisk.length) {
      bits.push(
        "高风险：" +
          plan.highRisk
            .map(function (h) {
              return (h.nameOne ? h.nameOne + "/" : "") + (h.nameTwo || "");
            })
            .join("、")
      );
    }
    if (Array.isArray(plan.departmentPath) && plan.departmentPath.length) bits.push("区域：" + plan.departmentPath.join("/"));
    if (Array.isArray(plan.builders) && plan.builders.length) bits.push("作业人员 " + plan.builders.length + " 人");
    if (Array.isArray(plan.wms) && plan.wms.length) bits.push("活动行 " + plan.wms.length + " 条");
    return bits.join(" · ") || "（空模板）";
  }
  function newTemplateFromForm() {
    var vm = findVm();
    if (!vm) {
      notice("请先在 DST『高风险作业新增』页面填好表单，再把当前表单存为模板");
      return;
    }
    T.editing = { id: "", name: defaultTplName(), plan: snapshotPlan(vm), isNew: true };
    T.msg = "已复制当前表单内容，可删减/修改字段后保存为模板";
    renderTemplates();
  }
  function newBlankTemplate() {
    T.editing = { id: "", name: "", plan: blankPlan(), isNew: true };
    T.msg = "手动编写模板：至少填名称和需要的字段";
    renderTemplates();
  }
  function editTemplate(tpl) {
    T.editing = { id: tpl.id, name: tpl.name || "", plan: clonePlan(tpl.plan), isNew: false };
    T.msg = "";
    renderTemplates();
  }
  function duplicateTemplate(tpl) {
    T.editing = { id: "", name: (tpl.name || "模板") + " 副本", plan: clonePlan(tpl.plan), isNew: true };
    T.msg = "已复制为副本，修改后点「保存模板」";
    renderTemplates();
  }
  function saveEditing() {
    if (!T.editing || T.busy) return;
    var name = String(T.editing.name || "").trim();
    if (!name) {
      T.msg = "请先填写模板名称";
      renderTemplates();
      return;
    }
    T.busy = "save";
    T.msg = "正在保存模板…";
    send({ t: "tpl-save", template: { id: T.editing.id || undefined, name: name, plan: T.editing.plan } });
    renderTemplates();
  }
  function deleteTemplate(tpl) {
    try {
      if (!window.confirm("确定删除模板「" + (tpl.name || "") + "」吗？")) return;
    } catch (e) {}
    T.msg = "正在删除…";
    send({ t: "tpl-delete", id: tpl.id });
    renderTemplates();
  }
  function applyTemplate(tpl) {
    if (T.busy) return;
    var vm = findVm();
    if (!vm || !routeActive()) {
      notice("请先打开 DST『高风险作业新增』页面，再套用模板");
      return;
    }
    T.busy = "apply";
    T.status = [];
    T.msg = "正在把模板「" + (tpl.name || "") + "」填入当前表单…";
    renderTemplates();
    fillForm(vm, clonePlan(tpl.plan))
      .then(function (status) {
        T.status = status;
        T.busy = "";
        var warns = status.filter(function (x) {
          return x.level === "warn" || x.level === "error";
        });
        T.msg = warns.length
          ? "模板已填入表单；有 " + warns.length + " 项需你在页面确认或补齐（可不保存提交）"
          : "模板已填入全部可匹配项，请在页面检查后由你本人保存/提交";
        renderTemplates();
      })
      .catch(function (e) {
        T.busy = "";
        T.msg = "套用模板失败：" + ((e && e.message) || String(e));
        renderTemplates();
      });
  }
  function renderWmsEditor(box, plan) {
    if (!Array.isArray(plan.wms)) plan.wms = [];
    box.appendChild(makeEl("div", "font-size:12px;color:#475569;margin:4px 0;", "工作方法说明书活动行（活动次序 + 控制措施原文）"));
    plan.wms.forEach(function (row, idx) {
      var card = makeEl("div", "border:1px solid #e5e9f0;border-radius:7px;padding:7px 8px;margin-bottom:7px;background:#fafbfd;");
      var top = makeEl("div", "display:flex;gap:6px;align-items:center;margin-bottom:5px;");
      var seq = makeEl("input", INPUT_STYLE, "");
      seq.type = "text";
      seq.placeholder = "活动次序";
      seq.value = row.activitySequence || "";
      seq.style.flex = "1";
      seq.addEventListener("change", function () {
        row.activitySequence = seq.value;
      });
      var del = makeEl("button", "border:none;background:transparent;color:#b91c1c;font:12px 'Microsoft YaHei',sans-serif;cursor:pointer;flex:none;padding:2px 4px;", "删除");
      del.type = "button";
      del.addEventListener("click", function () {
        plan.wms.splice(idx, 1);
        renderTemplates();
      });
      top.appendChild(seq);
      top.appendChild(del);
      card.appendChild(top);
      var m = makeEl("textarea", INPUT_STYLE);
      m.rows = 2;
      m.style.resize = "vertical";
      m.placeholder = "控制措施（寻找安全方式）原文";
      m.value = row.controlMeasure || "";
      m.addEventListener("change", function () {
        row.controlMeasure = m.value;
      });
      card.appendChild(m);
      box.appendChild(card);
    });
    var addBtn = makeEl("button", BTN_SECOND, "＋ 添加活动行");
    addBtn.type = "button";
    addBtn.addEventListener("click", function () {
      plan.wms.push({
        activitySequence: String(plan.wms.length + 1) + ". ",
        device: "",
        onSiteInspection: "",
        riskAssessment: "",
        controlMeasure: ""
      });
      renderTemplates();
    });
    box.appendChild(addBtn);
  }
  function renderTemplates() {
    if (!T.open) {
      if (tplDrawerEl && tplDrawerEl.parentNode) tplDrawerEl.parentNode.removeChild(tplDrawerEl);
      tplDrawerEl = null;
      return;
    }
    if (!tplDrawerEl) {
      tplDrawerEl = makeEl(
        "div",
        "position:fixed;top:0;right:0;width:440px;max-width:94vw;height:100%;z-index:2147483001;background:#fff;box-shadow:-10px 0 30px rgba(15,23,42,.22);display:flex;flex-direction:column;font:13px/1.55 'Microsoft YaHei',system-ui,sans-serif;color:#1f2329;"
      );
      document.body.appendChild(tplDrawerEl);
    }
    var d = tplDrawerEl;
    while (d.firstChild) d.removeChild(d.firstChild);

    var head = makeEl("div", "flex:none;padding:14px 16px 10px;border-bottom:1px solid #eef0f4;background:#f8fafc;");
    var hrow = makeEl("div", "display:flex;align-items:center;justify-content:space-between;gap:8px;");
    hrow.appendChild(makeEl("div", "font-size:15px;font-weight:700;color:#0f172a;", T.editing ? "编辑模板" : "DST 表单模板"));
    var closeBtn = makeEl("button", "border:none;background:transparent;font-size:20px;line-height:1;cursor:pointer;color:#64748b;padding:0 4px;", "×");
    closeBtn.type = "button";
    closeBtn.addEventListener("click", function () {
      closeTemplates();
    });
    hrow.appendChild(closeBtn);
    head.appendChild(hrow);
    head.appendChild(
      makeEl(
        "div",
        "margin-top:4px;font-size:12px;color:#64748b;",
        T.editing ? "删掉不需要的字段即可让模板不带该项；保存后下次可一键套用。" : "把填好的表单存成模板，下次新建高风险作业时一键套用；也可以手动编写模板。"
      )
    );
    d.appendChild(head);

    var body = makeEl("div", "flex:1;overflow:auto;padding:12px 16px 16px;");
    d.appendChild(body);
    if (T.msg) {
      body.appendChild(
        makeEl("div", "margin-bottom:10px;padding:8px 10px;border-radius:7px;background:#eff6ff;border:1px solid #bfdbfe;color:#1e40af;font-size:12px;", T.msg)
      );
    }

    if (T.editing) {
      var ed = T.editing;
      var nbox = makeEl("div", "margin-bottom:9px;");
      nbox.appendChild(makeEl("div", "font-size:12px;color:#475569;margin-bottom:3px;", "模板名称"));
      var nameIn = makeEl("input", INPUT_STYLE);
      nameIn.type = "text";
      nameIn.placeholder = "例如：调节池清淤（有限空间）- 承包商";
      nameIn.value = ed.name || "";
      nameIn.addEventListener("change", function () {
        ed.name = nameIn.value;
      });
      nbox.appendChild(nameIn);
      body.appendChild(nbox);
      var fbox = makeEl("div", "margin-bottom:4px;");
      renderPlanFields(fbox, ed.plan, function () {});
      body.appendChild(fbox);
      var wbox = makeEl("div", "margin-bottom:4px;");
      renderWmsEditor(wbox, ed.plan);
      body.appendChild(wbox);
      var foot = makeEl("div", "flex:none;padding:10px 16px 12px;border-top:1px solid #eef0f4;background:#f8fafc;display:flex;gap:8px;align-items:center;");
      var saveBtn = makeEl("button", BTN_PRIMARY, T.busy === "save" ? "保存中…" : "保存模板");
      saveBtn.type = "button";
      saveBtn.disabled = !!T.busy;
      saveBtn.addEventListener("click", saveEditing);
      foot.appendChild(saveBtn);
      var cancelBtn = makeEl("button", BTN_SECOND, "取消");
      cancelBtn.type = "button";
      cancelBtn.addEventListener("click", function () {
        T.editing = null;
        T.msg = "";
        renderTemplates();
      });
      foot.appendChild(cancelBtn);
      d.appendChild(foot);
      return;
    }

    var actions = makeEl("div", "display:flex;gap:8px;flex-wrap:wrap;margin-bottom:12px;");
    var fromForm = makeEl("button", BTN_PRIMARY, "＋ 把当前表单存为模板");
    fromForm.type = "button";
    fromForm.title = "读取当前高风险作业表单已填的内容，复制为模板后可以删改字段再保存";
    fromForm.addEventListener("click", newTemplateFromForm);
    actions.appendChild(fromForm);
    var blank = makeEl("button", BTN_SECOND, "＋ 手动新建模板");
    blank.type = "button";
    blank.addEventListener("click", newBlankTemplate);
    actions.appendChild(blank);
    body.appendChild(actions);

    if (!T.loaded) {
      body.appendChild(makeEl("div", "font-size:12px;color:#64748b;", "正在加载模板…"));
    } else if (!T.templates.length) {
      body.appendChild(makeEl("div", "font-size:12px;color:#64748b;padding:12px 0;", "还没有模板。先在『高风险作业新增』页面填好表单，再点「＋ 把当前表单存为模板」。"));
    } else {
      T.templates.forEach(function (tpl) {
        var card = makeEl("div", "border:1px solid #e5e9f0;border-radius:9px;padding:10px 12px;margin-bottom:10px;background:#fff;");
        card.appendChild(makeEl("div", "font-weight:700;color:#0f172a;word-break:break-all;", tpl.name || "未命名模板"));
        card.appendChild(makeEl("div", "margin-top:2px;font-size:11px;color:#94a3b8;", "最近保存：" + String(tpl.updatedAt || "").replace("T", " ").slice(0, 16)));
        card.appendChild(makeEl("div", "margin-top:4px;font-size:12px;color:#475569;word-break:break-all;", tplSummary(tpl.plan)));
        var row = makeEl("div", "margin-top:8px;display:flex;gap:6px;flex-wrap:wrap;align-items:center;");
        var useBtn = makeEl("button", "border:none;border-radius:6px;padding:6px 10px;font:600 12px/1 'Microsoft YaHei',sans-serif;background:#2563eb;color:#fff;cursor:pointer;", T.busy === "apply" ? "填入中…" : "填入当前表单");
        useBtn.type = "button";
        useBtn.disabled = !!T.busy;
        useBtn.addEventListener("click", function () {
          applyTemplate(tpl);
        });
        row.appendChild(useBtn);
        var editBtn = makeEl("button", BTN_SECOND, "编辑");
        editBtn.type = "button";
        editBtn.style.padding = "5px 9px";
        editBtn.addEventListener("click", function () {
          editTemplate(tpl);
        });
        row.appendChild(editBtn);
        var copyBtn = makeEl("button", BTN_SECOND, "复制");
        copyBtn.type = "button";
        copyBtn.style.padding = "5px 9px";
        copyBtn.addEventListener("click", function () {
          duplicateTemplate(tpl);
        });
        row.appendChild(copyBtn);
        var delBtn = makeEl("button", "border:none;background:transparent;color:#b91c1c;font:12px 'Microsoft YaHei',sans-serif;cursor:pointer;padding:4px;margin-left:auto;", "删除");
        delBtn.type = "button";
        delBtn.addEventListener("click", function () {
          deleteTemplate(tpl);
        });
        row.appendChild(delBtn);
        card.appendChild(row);
        body.appendChild(card);
      });
    }

    if (T.status && T.status.length) {
      var sbox = sectionBox("填入结果");
      T.status.forEach(function (it) {
        var color = it.level === "ok" ? "#15803d" : it.level === "warn" ? "#b45309" : it.level === "error" ? "#b91c1c" : "#64748b";
        sbox.appendChild(
          makeEl(
            "div",
            "font-size:12px;color:" + color + ";margin-top:3px;word-break:break-all;",
            (it.level === "ok" ? "✓ " : it.level === "warn" ? "⚠ " : it.level === "error" ? "✗ " : "• ") + it.text
          )
        );
      });
      body.appendChild(sbox);
    }
  }

  // ---------- 路由轮询：离开高风险作业新增页时收起抽屉；首次进入时请求草稿 ----------
  var lastOn = false;
  function tick() {
    var on = routeActive();
    if (!on && lastOn) {
      if (S.open || drawerEl) closeAutofill();
    }
    if (on && !lastOn) {
      send({ t: "mounted" });
    }
    lastOn = on;
    ensureFab();
  }
  send({ t: "script-state" });
  setInterval(tick, 500);
  tick();

  // 点击扩展面板外部（页面内任意处）收起下拉面板
  document.addEventListener(
    "click",
    function (e) {
      if (!E.open || !extPanelEl) return;
      if (extPanelEl.contains(e.target)) return;
      closeExtPanel();
    },
    true
  );

  // 提交成功 → 通知主进程清除本地草稿（不主动点击任何按钮）
  try {
    var obs = new MutationObserver(function () {
      var msgs = document.querySelectorAll(".el-message");
      for (var i = 0; i < msgs.length; i++) {
        var txt = msgs[i].textContent || "";
        if (txt.indexOf("提交成功") >= 0) {
          if (msgs[i].__airvNotified) continue;
          msgs[i].__airvNotified = true;
          S.plan = null;
          S.parsed = null;
          S.status = [];
          S.msg = "";
          S.mode = "idle";
          S.draftAt = "";
          send({ t: "submitted" });
          try {
            if (S.open) render();
          } catch (e) {}
          break;
        }
      }
    });
    obs.observe(document.body, { childList: true, subtree: true });
  } catch (e) {}
}

module.exports = {
  source: "(" + dstPanelMain.toString() + ")();"
};

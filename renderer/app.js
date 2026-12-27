(function () {
"use strict";

const $ = (id) => document.getElementById(id);
const api = window.api;

function esc(s) {
  return String(s == null ? "" : s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}
function errMsg(e) {
  return (e && e.message ? e.message : String(e || "")).replace(/^Error invoking remote method '[^']+':\s*(Error:\s*)?/, "");
}
function h(tag, cls, text) {
  const el = document.createElement(tag);
  if (cls) el.className = cls;
  if (text != null) el.textContent = text;
  return el;
}
let toastTimer = null;
function toast(msg) {
  const el = $("toast");
  el.textContent = String(msg || "");
  el.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => {
    el.hidden = true;
  }, 2400);
}

const STEPS = [
  { key: "read", label: "读取工作簿" },
  { key: "model", label: "模型审核" },
  { key: "verify", label: "校验与修正" },
  { key: "pack", label: "生成问题清单" }
];

const MAX_CONCURRENT = 2;
const shared = { settings: null, history: [], tabs: [], activeId: "", orphanEvents: [] };

function createTabState() {
  const tab = {
    id: "tab-" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6),
    createdAt: Date.now(),
    kind: "review",
    web: null,
    settingsSection: "model",
    convert: { cat: "temperature" },
    view: "home",
    tabState: "new",
    filePath: "",
    fileName: "",
    sheets: [],
    selectedSheet: "",
    preparing: false,
    fileMissing: false,
    homeError: "",
    sheetData: null,
    runId: null,
    pendingGrid: null,
    session: null,
    issues: [],
    issueMap: new Map(),
    grid: null,
    filter: { severity: "all", dimension: "" },
    activeIssueId: "",
    activeFieldAddr: "",
    activeCell: "",
    timer: null,
    startTs: 0,
    step: 0,
    progressStatus: "",
    queuedAt: 0,
    failed: false,
    stopped: false,
    errorMsg: "",
    starting: false,
    pendingEvents: [],
    cancelRequested: false,
    closed: false,
    modelAttempt: 0,
    modelAttemptEl: null,
    modelAttempts: [],
    modelCounts: { reasoning: 0, content: 0 },
    modelFirstMs: -1,
    modelAutoScroll: true,
    modelPending: { reasoning: "", content: "" },
    modelRaf: 0,
    rawText: "",
    reasoningText: "",
    overrides: {},
    reviewedOverrides: {},
    editorActive: false,
    editorBuiltKey: "",
    editorModel: null,
    editSaveTimer: null,
    editSavedAt: 0,
    editSaveState: "",
    footOpen: false,
    lastReauditError: "",
    retryMode: ""
  };
  Object.defineProperties(tab, {
    settings: { get: () => shared.settings, set: (v) => { shared.settings = v; }, enumerable: false },
    history: { get: () => shared.history, set: (v) => { shared.history = v; }, enumerable: false },
    tabs: { get: () => shared.tabs, enumerable: false },
    activeTabId: { get: () => shared.activeId, enumerable: false }
  });
  return tab;
}

let state = createTabState();
shared.tabs.push(state);
shared.activeId = state.id;

/* ---------------- view switching ---------------- */
function showView(view) {
  state.view = view;
  $("homeView").hidden = view !== "home";
  $("workView").hidden = view !== "work";
  const wv = $("webView");
  if (wv) wv.hidden = view !== "web";
  const sv = $("settingsView");
  if (sv) sv.hidden = view !== "settings";
  const stdv = $("standardsView");
  if (stdv) stdv.hidden = view !== "standards";
  const cv = $("convertView");
  if (cv) cv.hidden = view !== "convert";
  hideSelectionBar();
  syncProviderView();
}
function showHomeError(msg) {
  const el = $("homeError");
  if (!msg) {
    el.hidden = true;
    el.textContent = "";
    return;
  }
  el.hidden = false;
  el.textContent = msg;
}

/* ---------------- home: pick file / sheet ---------------- */
async function chooseFile() {
  try {
    const p = await api.pickFile();
    if (p) await loadFile(p);
  } catch (e) {
    toast("选择文件失败：" + errMsg(e));
  }
}

function renderHomeUIFromState() {
  showHomeError(state.homeError || "");
  const missingEl = $("missingPanel");
  const isMissing = state.tabState === "missing" || state.fileMissing === true;
  if (missingEl) missingEl.hidden = !isMissing;
  if (isMissing) {
    $("dropZone").hidden = true;
    $("filePanel").hidden = true;
    $("sheetLoading").hidden = true;
    $("sheetList").innerHTML = "";
    $("sheetWarn").hidden = true;
    $("btnStart").disabled = true;
    $("startHint").textContent = "";
    const mf = $("missingFileName");
    if (mf) mf.textContent = state.fileName || "未命名文件";
    const mp = $("missingFilePath");
    if (mp) mp.textContent = state.filePath || "";
    return;
  }
  const showFile = (state.filePath || state.preparing) && !(state.homeError && !state.sheets.length && !state.preparing);
  if (showFile) {
    $("dropZone").hidden = true;
    $("filePanel").hidden = false;
    $("fileName").textContent = state.fileName || "";
    $("filePath").textContent = state.filePath || "";
    if (state.preparing) {
      $("sheetLoading").hidden = false;
      $("sheetList").innerHTML = "";
      $("sheetWarn").hidden = true;
      $("btnStart").disabled = true;
      $("startHint").textContent = "";
    } else if (state.sheets.length) {
      renderSheetList();
    } else {
      $("sheetLoading").hidden = true;
      $("sheetList").innerHTML = `<div class="wb-placeholder">工作簿里没有工作表。</div>`;
      $("sheetWarn").hidden = true;
      updateStartState();
    }
  } else {
    $("dropZone").hidden = false;
    $("filePanel").hidden = true;
    $("sheetLoading").hidden = true;
    $("sheetList").innerHTML = "";
    $("sheetWarn").hidden = true;
    $("btnStart").disabled = true;
    $("startHint").textContent = "";
  }
}

/* ---------------- tabs ---------------- */
function webTitleText(w) {
  const t = String((w && w.title) || "").trim();
  if (t && !/^https?:\/\//i.test(t) && !/^[a-z0-9.-]+\.[a-z]{2,}(\/|$)/i.test(t)) return t;
  return (w && w.name) || "模型平台";
}
function tabTitle(tab) {
  if (tab.kind === "settings") return "设置";
  if (tab.kind === "standards") return "知识库";
  if (tab.kind === "convert") return "实用工具";
  if (tab.kind === "web" && tab.web) return webTitleText(tab.web);
  if (tab.fileName) return tab.fileName;
  if (tab.session && tab.session.fileName) return tab.session.fileName;
  return "新审核";
}
function tabVisualState(tab) {
  if (tab.kind === "settings") return { cls: "", label: "首选项" };
  if (tab.kind === "standards") return { cls: "", label: "" };
  if (tab.kind === "convert") return { cls: "", label: "工具" };
  if (tab.kind === "web" && tab.web) {
    return tab.web.loading ? { cls: "running", label: "加载中" } : { cls: "done", label: "" };
  }
  switch (tab.tabState) {
    case "preparing":
      return { cls: "running", label: "读取中" };
    case "ready":
      return { cls: "ready", label: "待审核" };
    case "queued":
      return { cls: "queued", label: "排队中" };
    case "running":
      return { cls: "running", label: "审核中" };
    case "done":
      return { cls: "done", label: "已完成" };
    case "error":
      return { cls: "error", label: tab.stopped ? "已停止" : "未完成" };
    case "missing":
      return { cls: "error", label: "文件丢失" };
    default:
      return { cls: "", label: "新审核" };
  }
}
function renderTabs() {
  const box = $("wbTabs");
  if (!box) return;
  box.innerHTML = shared.tabs
    .map((tab) => {
      const vis = tabVisualState(tab);
      const active = tab.id === shared.activeId;
      const webIcon = tab.kind === "web" && tab.web ? WEB_ICON_DATA[tab.web.key] : "";
      const ico =
        tab.kind === "web"
          ? webIcon
            ? `<span class="wb-tab-ico web img"><img src="${esc(webIcon)}" alt="" draggable="false" /></span>`
            : `<span class="wb-tab-ico web"><svg viewBox="0 0 24 24" width="13" height="13" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="8.5"/><path d="M3.5 12h17M12 3.5c2.4 2.3 3.6 5.2 3.6 8.5S14.4 18.2 12 20.5C9.6 18.2 8.4 15.3 8.4 12S9.6 5.8 12 3.5Z"/></svg></span>`
          : tab.kind === "settings"
            ? `<span class="wb-tab-ico settings"><svg viewBox="0 0 24 24" width="13" height="13" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="3.2"/><path d="M12 3v2.4M12 18.6V21M3 12h2.4M18.6 12H21M5.6 5.6l1.7 1.7M16.7 16.7l1.7 1.7M18.4 5.6l-1.7 1.7M7.3 16.7l-1.7 1.7"/></svg></span>`
            : tab.kind === "standards"
              ? `<span class="wb-tab-ico standards"><svg viewBox="0 0 24 24" width="13" height="13" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M4.5 5.5A2.5 2.5 0 0 1 7 3h12v15H7a2.5 2.5 0 0 0-2.5 2.5Z"/><path d="M4.5 18.5A2.5 2.5 0 0 1 7 16h12v3H7a2.5 2.5 0 0 1-2.5-2.5Z"/><path d="M9 7.5h6M9 11h4"/></svg></span>`
              : tab.kind === "convert"
                ? `<span class="wb-tab-ico convert"><svg viewBox="0 0 24 24" width="13" height="13" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="5" y="3" width="14" height="18" rx="2.5"/><path d="M8 7h8M8 11h2M12 11h2M16 11h.01M8 14h2M12 14h2M16 14h.01M8 17h2M12 17h2M16 17h.01"/></svg></span>`
                : `<span class="wb-tab-ico ${vis.cls}"></span>`;
      return `<div class="wb-tab${active ? " active" : ""}${tab.kind === "web" ? " web" : ""}${tab.kind === "settings" ? " settings" : ""}${tab.kind === "standards" ? " standards" : ""}${tab.kind === "convert" ? " convert" : ""}" data-tab-id="${esc(tab.id)}" title="${esc(tabTitle(tab))}" draggable="true">
        ${ico}
        <span class="wb-tab-main"><span class="wb-tab-title">${esc(tabTitle(tab))}</span>${vis.label ? `<span class="wb-tab-sub">${vis.label}</span>` : ""}</span>
        <button type="button" class="wb-tab-close" data-close-tab="${esc(tab.id)}" title="关闭页面">×</button>
      </div>`;
    })
    .join("");
  const running = shared.tabs.filter((t) => t.tabState === "running").length;
  const queued = shared.tabs.filter((t) => t.tabState === "queued").length;
  const qi = $("wbQueueInfo");
  if (qi) {
    qi.hidden = !(running || queued);
    qi.textContent = running || queued ? `运行中 ${running}/${MAX_CONCURRENT}` + (queued ? ` · 排队 ${queued}` : "") : "";
  }
  scheduleSaveTabs();
}
function openNewTab() {
  const tab = createTabState();
  shared.tabs.push(tab);
  switchTab(tab.id);
  refreshHistory();
}
/* ---------------- 标签页拖动排序 ---------------- */
function applyStaticIcons() {
  document.querySelectorAll("img[data-icon]").forEach((img) => {
    const key = img.dataset.icon;
    const data = key === "author" ? AUTHOR_AVATAR_DATA : key === "payqr" ? AUTHOR_PAY_QR_DATA : WEB_ICON_DATA[key];
    if (data && img.getAttribute("src") !== data) img.src = data;
  });
}
let tabDragId = "";
let tabDropIndex = -1;
function bindTabDrag() {
  const box = $("wbTabs");
  if (!box) return;
  const markTabs = (overEl, after) => {
    box.querySelectorAll(".wb-tab").forEach((el) => {
      el.classList.toggle("dragging", !!tabDragId && el.dataset.tabId === tabDragId);
      el.classList.toggle("drag-before", !!overEl && el === overEl && !after);
      el.classList.toggle("drag-after", !!overEl && el === overEl && after);
    });
  };
  box.addEventListener("dragstart", (e) => {
    const el = e.target && e.target.closest && e.target.closest(".wb-tab");
    if (!el) return;
    tabDragId = el.dataset.tabId || "";
    tabDropIndex = -1;
    markTabs(null, false);
    try {
      e.dataTransfer.effectAllowed = "move";
      e.dataTransfer.setData("text/plain", tabDragId);
    } catch {}
  });
  box.addEventListener("dragover", (e) => {
    if (!tabDragId) return;
    e.preventDefault();
    e.stopPropagation();
    try {
      e.dataTransfer.dropEffect = "move";
    } catch {}
    const els = Array.from(box.querySelectorAll(".wb-tab"));
    const dragIdx = els.findIndex((el) => el.dataset.tabId === tabDragId);
    if (dragIdx < 0) return;
    const overEl = e.target && e.target.closest && e.target.closest(".wb-tab");
    let insertIdx;
    if (overEl) {
      if (overEl.dataset.tabId === tabDragId) {
        tabDropIndex = -1;
        markTabs(null, false);
        return;
      }
      const overIdx = els.indexOf(overEl);
      const rect = overEl.getBoundingClientRect();
      const after = e.clientX > rect.left + rect.width / 2;
      insertIdx = after ? overIdx + 1 : overIdx;
      markTabs(overEl, after);
    } else {
      const boxRect = box.getBoundingClientRect();
      if (e.clientX < boxRect.right - 2 && e.clientX > boxRect.left) return;
      insertIdx = els.length;
      markTabs(null, false);
    }
    let finalIdx = insertIdx;
    if (insertIdx > dragIdx) finalIdx -= 1;
    finalIdx = Math.max(0, Math.min(shared.tabs.length - 1, finalIdx));
    tabDropIndex = finalIdx;
  });
  box.addEventListener("drop", (e) => {
    if (!tabDragId) return;
    e.preventDefault();
    e.stopPropagation();
    const from = shared.tabs.findIndex((t) => t.id === tabDragId);
    const to = tabDropIndex;
    tabDragId = "";
    tabDropIndex = -1;
    markTabs(null, false);
    if (from < 0 || to < 0 || from === to) return;
    const moved = shared.tabs.splice(from, 1)[0];
    shared.tabs.splice(to, 0, moved);
    renderTabs();
  });
  box.addEventListener("dragend", () => {
    tabDragId = "";
    tabDropIndex = -1;
    markTabs(null, false);
  });
}
function switchTab(id) {
  const target = shared.tabs.find((t) => t.id === id);
  if (!target) return;
  if (id !== shared.activeId) {
    if (state.timer) {
      clearInterval(state.timer);
      state.timer = null;
    }
    if (state.modelRaf) {
      cancelAnimationFrame(state.modelRaf);
      state.modelRaf = 0;
    }
    state.modelAttemptEl = null;
    shared.activeId = id;
    state = target;
    if (window.__wb) window.__wb.state = state;
  }
  renderTabs();
  restoreTabView();
  updateModelChip();
}
async function closeTab(id) {
  const tab = shared.tabs.find((t) => t.id === id);
  if (!tab) return;
  const wasRunning = tab.tabState === "running";
  if (wasRunning) {
    const ok = await openConfirm({
      title: "停止并关闭这个审核页面？",
      desc: "该页面正在审核中，关闭后会立即停止本次审核，已生成的内容不会保存。",
      confirmText: "停止并关闭"
    });
    if (!ok) return;
    if (!shared.tabs.includes(tab)) return;
  }
  tab.closed = true;
  if (tab.kind === "web" && api.webTabClose) api.webTabClose(tab.id).catch(() => {});
  if (tab.kind === "settings") closeModelModal();
  if (wasRunning) {
    if (tab.runId) api.stopReview(tab.runId).catch(() => {});
    else tab.cancelRequested = true;
    if (tab.timer) {
      clearInterval(tab.timer);
      tab.timer = null;
    }
  }
  const idx = shared.tabs.indexOf(tab);
  const wasActive = tab === state;
  shared.tabs.splice(idx, 1);
  if (!shared.tabs.length) {
    const fresh = createTabState();
    shared.tabs.push(fresh);
    shared.activeId = fresh.id;
    state = fresh;
    if (window.__wb) window.__wb.state = state;
    renderTabs();
    restoreTabView();
    updateModelChip();
    return;
  }
  if (wasActive) {
    if (tab.timer) {
      clearInterval(tab.timer);
      tab.timer = null;
    }
    if (tab.modelRaf) {
      cancelAnimationFrame(tab.modelRaf);
      tab.modelRaf = 0;
    }
    const next = shared.tabs[Math.min(idx, shared.tabs.length - 1)];
    shared.activeId = next.id;
    state = next;
    if (window.__wb) window.__wb.state = state;
    renderTabs();
    restoreTabView();
    updateModelChip();
  } else {
    renderTabs();
  }
  if (wasRunning || tab.tabState === "queued") pumpQueue();
}
function restoreTabView() {
  if (state.kind === "settings") {
    loadModelDraft(cachedSettings || state.settings || {});
    renderModelRows();
    showView("settings");
    fillSettingsFields();
    setSettingsSection(state.settingsSection || "model");
    return;
  }
  if (state.kind === "standards") {
    showView("standards");
    renderStandardsView();
    return;
  }
  if (state.kind === "convert") {
    showView("convert");
    renderTools();
    return;
  }
  if (state.kind === "web") {
    ensureWebTabLoaded(state);
    showView("web");
    renderWebChrome();
    return;
  }
  if (state.view !== "work") {
    showView("home");
    renderHomeUIFromState();
    return;
  }
  if (state.tabState === "done" && state.session) {
    stopTimer();
    state.rawText = state.session.rawOutput || "";
    state.reasoningText = state.session.reasoningOutput || "";
    if (state.rawText || state.reasoningText) loadModelFeedFromSession(state.session);
    else resetModelPanel();
    showView("work");
    renderResult();
    return;
  }
  if (state.tabState === "queued") {
    showQueuedUI();
    return;
  }
  if (state.tabState === "running") {
    restoreRunningUI();
    return;
  }
  if (state.tabState === "error") {
    restoreErrorUI();
    return;
  }
  showView("home");
  renderHomeUIFromState();
}

/* ---------------- 模型平台内嵌标签页 ---------------- */
let webSyncRaf = 0;
let lastWebSyncSig = "hidden";
const WEB_RELOAD_SVG = `<svg viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M20 12a8 8 0 1 1-2.34-5.66"/><path d="M20 4v4.5h-4.5"/></svg>`;
const WEB_STOP_SVG = `<svg viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M6 6l12 12M18 6 6 18"/></svg>`;

function activeWebTab() {
  return state && state.kind === "web" ? state : null;
}

function isWebHudBlocking() {
  if ($("settingsView") && !$("settingsView").hidden) return true;
  if ($("customLinkModal") && !$("customLinkModal").hidden) return true;
  if ($("historyDrawer") && !$("historyDrawer").hidden) return true;
  if ($("confirmModal") && !$("confirmModal").hidden) return true;
  if ($("modelModal") && !$("modelModal").hidden) return true;
  if ($("modelMenu") && !$("modelMenu").hidden) return true;
  if ($("dropMask") && !$("dropMask").hidden) return true;
  return false;
}

function computeAndSyncProviderView() {
  if (!api.webTabSync) return;
  const tab = activeWebTab();
  let payload = null;
  let sig = "hidden";
  const host = $("webHost");
  const visible = !!(tab && tab.web && tab.web.ready && state.view === "web" && !isWebHudBlocking());
  if (visible && host) {
    const r = host.getBoundingClientRect();
    if (r.width >= 2 && r.height >= 2) {
      const rect = { x: Math.round(r.left), y: Math.round(r.top), width: Math.round(r.width), height: Math.round(r.height) };
      sig = `${tab.id}|${rect.x},${rect.y},${rect.width},${rect.height}`;
      payload = { tabId: tab.id, visible: true, rect };
    }
  }
  if (sig === lastWebSyncSig) return;
  lastWebSyncSig = sig;
  if (payload) api.webTabSync(payload).catch(() => {});
  else api.webTabSync({ tabId: tab ? tab.id : "", visible: false }).catch(() => {});
}

function syncProviderView(immediate) {
  if (immediate) {
    if (webSyncRaf) {
      cancelAnimationFrame(webSyncRaf);
      webSyncRaf = 0;
    }
    computeAndSyncProviderView();
    return;
  }
  if (webSyncRaf) return;
  webSyncRaf = requestAnimationFrame(() => {
    webSyncRaf = 0;
    computeAndSyncProviderView();
  });
}

function requestWebTabLoad(tab, urlOverride) {
  if (!tab || tab.kind !== "web" || !tab.web) return;
  const w = tab.web;
  if (!api.webTabOpen) {
    w.pendingLoad = false;
    w.loading = false;
    w.error = "当前版本不支持内嵌网页";
    if (state === tab) renderWebChrome();
    else renderTabs();
    return;
  }
  const targetUrl = String(urlOverride || w.url || "");
  if (targetUrl) w.url = targetUrl;
  w.pendingLoad = false;
  w.loaded = true;
  w.loading = true;
  w.ready = false;
  w.error = "";
  const opts = { title: w.name || w.title || "" };
  if (targetUrl) opts.url = targetUrl;
  if (state === tab) renderWebChrome();
  api.webTabOpen(tab.id, w.key, opts).catch((err) => {
    if (tab.closed) return;
    w.loaded = false;
    w.pendingLoad = true;
    w.loading = false;
    w.error = "页面打开失败：" + errMsg(err);
    if (state === tab) renderWebChrome();
    else renderTabs();
  });
}
function ensureWebTabLoaded(tab) {
  if (!tab || tab.kind !== "web" || !tab.web) return;
  if (tab.web.pendingLoad) requestWebTabLoad(tab);
}
const DST_URL_RE = /^https:\/\/([a-z0-9-]+\.)*ehs\.ab-inbev\.cn(\/|$)/i;
function isDstWeb(w) {
  return !!(w && (w.key === "dst" || DST_URL_RE.test(String(w.url || ""))));
}
function renderDstExtBtn() {
  const btn = $("btnDstExt");
  if (!btn) return;
  const tab = activeWebTab();
  const show = !!(tab && tab.web && isDstWeb(tab.web));
  btn.hidden = !show;
  if (!show) return;
  if (!btn.__dstBound) {
    btn.__dstBound = true;
    btn.addEventListener("click", () => {
      const t = activeWebTab();
      if (!t || !t.web || !api.dstCmd) return;
      api.dstCmd(t.id, "ext-toggle").catch(() => {});
    });
  }
  const s = shared.dstScripts || { autofill: true, factorySwitch: true, templates: true, batchInspect: true, batchTalk: true };
  const keys = ["autofill", "factorySwitch", "templates", "batchInspect", "batchTalk"];
  const anyOn = keys.some((k) => s[k] !== false);
  btn.title = "DST 脚本扩展" + (anyOn ? "：管理自动填写 / 工厂切换 / 表单模板等脚本" : "（全部脚本已关闭）");
}
function renderWebChrome() {
  const tab = activeWebTab();
  if (!tab || !tab.web) return;
  const w = tab.web;
  const titleEl = $("webTitle");
  if (titleEl) titleEl.textContent = webTitleText(w);
  const urlEl = $("webUrl");
  if (urlEl) {
    const rawUrl = String(w.error || w.url || "");
    urlEl.textContent = w.loading
      ? "正在加载…"
      : /^aireviewer:\/\//i.test(rawUrl)
        ? ""
        : rawUrl.replace(/^https?:\/\//i, "");
    urlEl.classList.toggle("err", !!w.error && !w.loading);
  }
  const back = $("btnWebBack");
  if (back) back.disabled = !w.canBack;
  const fwd = $("btnWebForward");
  if (fwd) fwd.disabled = !w.canForward;
  const reload = $("btnWebReload");
  if (reload) {
    reload.title = w.loading ? "停止加载" : "刷新";
    reload.innerHTML = w.loading ? WEB_STOP_SVG : WEB_RELOAD_SVG;
  }
  const tip = $("webPlaceholderText");
  const host = $("webHost");
  const ph = host ? host.querySelector(".wb-web-placeholder") : null;
  if (ph) {
    // 页面已加载完成时，占位层只是被菜单/抽屉等临时遮挡，不能再显示“正在加载”转圈
    ph.hidden = !!(w.ready && !w.loading && !w.error);
    const sp = ph.querySelector(".wb-spinner");
    if (sp) sp.style.display = w.loading && !w.error ? "" : "none";
  }
  if (tip) {
    tip.textContent = w.error
      ? "页面未能打开，可点一下刷新重试"
      : w.loading
        ? "正在加载页面…"
        : w.pendingLoad
          ? "点一下刷新按钮加载页面"
          : "页面准备中…";
  }
  const feed = $("btnWebFeed");
  if (feed) feed.hidden = !w.feedRules;
  const pop = $("btnWebPopout");
  if (pop) pop.hidden = !!w.feedRules;
  renderDstExtBtn();
  renderTabs();
}

function openQuickLinkByMode(key) {
  if (quickOpenMode() === "window") {
    if (!api.openProviderLink) {
      toast("当前版本不支持打开独立窗口");
      return;
    }
    api.openProviderLink(key).catch((err) => toast("打开快捷入口失败：" + errMsg(err)));
    return;
  }
  openProviderTab(key);
}

function openProviderTab(key, opts) {
  opts = opts || {};
  const meta =
    HOME_QUICK_LINKS.find((x) => x.key === key) ||
    PROVIDER_QUICK_LINKS.find((x) => x.key === key) ||
    (key === "forum"
      ? { key: "forum", name: "安全论坛" }
      : key === "promo"
        ? { key: "promo", name: "百威温州宣传页" }
        : { key, name: "模型平台" });
  if (!api.webTabOpen) {
    api.openProviderLink(key).catch((e) => toast("打开页面失败：" + errMsg(e)));
    return;
  }
  const exists = opts.newTab ? null : shared.tabs.find((t) => t.kind === "web" && t.web && t.web.key === meta.key);
  if (exists) {
    if (exists.web && exists.web.pendingLoad) {
      if (opts.url && exists.web.url !== opts.url) exists.web.url = opts.url;
      switchTab(exists.id);
      return;
    }
    switchTab(exists.id);
    if (opts.url && exists.web && exists.web.url !== opts.url) {
      exists.web.url = opts.url;
      exists.web.loading = true;
      exists.web.error = "";
      api.webTabNavigate(exists.id, "goto", opts.url).catch(() => {});
      if (state === exists) {
        renderWebChrome();
        syncProviderView();
      } else {
        renderTabs();
      }
    }
    return;
  }
  const tabName = opts.name || meta.name || meta.key;
  const tab = createTabState();
  tab.kind = "web";
  tab.view = "web";
  tab.tabState = "web";
  tab.web = {
    key: meta.key,
    name: tabName,
    title: tabName,
    url: opts.url || "",
    loading: true,
    loaded: true,
    pendingLoad: false,
    canBack: false,
    canForward: false,
    ready: false,
    error: "",
    feedRules: !!meta.feedRules
  };
  shared.tabs.push(tab);
  switchTab(tab.id);
  api.webTabOpen(tab.id, meta.key, opts.url ? { url: opts.url, title: tabName } : undefined).catch((err) => {
    toast("打开页面失败：" + errMsg(err));
    closeTab(tab.id);
  });
  if (meta.feedRules) {
    toast("已打开" + tabName + "；点右上角「投喂规则」可把审计手册填入输入框");
  }
}

async function popoutWebTab() {
  const tab = activeWebTab();
  if (!tab || !api.webTabPopout) return;
  try {
    const r = await api.webTabPopout(tab.id);
    if (!r || !r.ok) throw new Error("弹出失败");
    toast("已弹出为独立窗口");
    await closeTab(tab.id);
  } catch (e) {
    toast("弹出独立窗口失败：" + errMsg(e));
  }
}

function initWebTabBridge() {
  if (!api.webTabOpen) return;
  if (api.dstGetState) {
    api
      .dstGetState()
      .then((r) => {
        if (r && r.scripts) shared.dstScripts = r.scripts;
        renderDstExtBtn();
      })
      .catch(() => {});
  }
  if (api.onDstScripts) {
    api.onDstScripts((scripts) => {
      if (scripts) shared.dstScripts = scripts;
      renderDstExtBtn();
    });
  }
  if (api.onDstNotice) {
    api.onDstNotice((p) => {
      if (p && p.text) toast(p.text);
    });
  }
  api.onWebTabEvent((evt) => {
    if (evt.type === "feed") {
      if (evt.message) toast(evt.message);
      return;
    }
    const tab = shared.tabs.find((t) => t.id === evt.tabId);
    if (!tab || tab.kind !== "web" || !tab.web) return;
    if (evt.url) tab.web.url = evt.url;
    if (evt.title) tab.web.title = evt.title;
    tab.web.loading = !!evt.loading;
    tab.web.canBack = !!evt.canBack;
    tab.web.canForward = !!evt.canForward;
    tab.web.error = evt.error || "";
    if (evt.ready) tab.web.ready = true;
    if (state === tab) {
      renderWebChrome();
      syncProviderView();
    } else {
      renderTabs();
    }
  });
  window.addEventListener("resize", () => syncProviderView());
  const back = $("btnWebBack");
  if (back) back.onclick = () => {
    const t = activeWebTab();
    if (t) api.webTabNavigate(t.id, "back").catch(() => {});
  };
  const fwd = $("btnWebForward");
  if (fwd) fwd.onclick = () => {
    const t = activeWebTab();
    if (t) api.webTabNavigate(t.id, "forward").catch(() => {});
  };
  const reload = $("btnWebReload");
  if (reload) reload.onclick = () => {
    const t = activeWebTab();
    if (!t) return;
    if (t.web && (t.web.pendingLoad || !t.web.loaded)) {
      requestWebTabLoad(t);
      return;
    }
    api.webTabNavigate(t.id, t.web && t.web.loading ? "stop" : "reload").catch(() => {});
  };
  const pop = $("btnWebPopout");
  if (pop) pop.onclick = () => popoutWebTab();
  const feed = $("btnWebFeed");
  if (feed) feed.onclick = () => {
    const t = activeWebTab();
    if (!t || !api.webTabFeedMenu) return;
    api.webTabFeedMenu(t.id).catch((e) => toast("打开投喂菜单失败：" + errMsg(e)));
  };
  if (window.MutationObserver) {
    const obs = new MutationObserver(() => {
      if (activeWebTab() || lastWebSyncSig !== "hidden") syncProviderView();
    });
    obs.observe(document.body, { attributes: true, subtree: true, attributeFilter: ["hidden", "class", "style"] });
  }
}

/* ---------------- home: pick file / sheet ---------------- */
async function chooseFile() {
  try {
    const p = await api.pickFile();
    if (p) await loadFile(p);
  } catch (e) {
    toast("选择文件失败：" + errMsg(e));
  }
}

async function loadFile(filePath) {
  return prepareTabFile(state, filePath);
}

async function prepareTabFile(tab, filePath, opts) {
  opts = opts || {};
  const ui = () => state === tab && !restoringTabs;
  tab.filePath = filePath;
  tab.fileName = String(filePath).split(/[\\/]/).pop() || filePath;
  tab.fileMissing = false;
  tab.sheets = [];
  tab.selectedSheet = "";
  tab.preparing = true;
  tab.homeError = "";
  tab.tabState = "preparing";
  if (ui()) {
    showView("home");
    showHomeError("");
    const missingEl = $("missingPanel");
    if (missingEl) missingEl.hidden = true;
    $("dropZone").hidden = true;
    $("filePanel").hidden = false;
    $("fileName").textContent = tab.fileName;
    $("filePath").textContent = filePath;
    $("sheetLoading").hidden = false;
    $("sheetList").innerHTML = "";
    $("sheetWarn").hidden = true;
    $("btnStart").disabled = true;
    $("startHint").textContent = "";
  }
  renderTabs();
  try {
    const res = await api.prepareReview(filePath);
    if (tab.closed) return;
    tab.fileName = res.fileName || tab.fileName;
    tab.sheets = res.sheets || [];
    tab.selectedSheet = res.recommended || "";
    if (opts.preferSheet && tab.sheets.some((s) => s.name === opts.preferSheet)) tab.selectedSheet = opts.preferSheet;
    if (!tab.selectedSheet) {
      const first = tab.sheets.find((s) => !s.skipped && s.activityRows > 0);
      if (first) tab.selectedSheet = first.name;
    }
    tab.tabState = "ready";
    tab.view = "home";
    tab.homeError = "";
    if (ui()) renderSheetList();
    renderTabs();
  } catch (e) {
    if (tab.closed) return;
    tab.tabState = "new";
    tab.sheets = [];
    tab.selectedSheet = "";
    tab.homeError = "读取文件失败：" + errMsg(e);
    if (ui()) {
      $("sheetLoading").hidden = true;
      showHomeError(tab.homeError);
      $("filePanel").hidden = true;
      $("dropZone").hidden = false;
    }
    renderTabs();
  } finally {
    tab.preparing = false;
    if (ui()) updateStartState();
  }
}

function resetHome() {
  stopTimer();
  resetModelPanel();
  state.starting = false;
  state.pendingEvents = [];
  state.cancelRequested = false;
  state.rawText = "";
  state.reasoningText = "";
  state.filePath = "";
  state.fileName = "";
  state.fileMissing = false;
  state.sheets = [];
  state.selectedSheet = "";
  state.homeError = "";
  state.sheetData = null;
  state.session = null;
  state.issues = [];
  state.issueMap = new Map();
  state.grid = null;
  state.runId = null;
  state.failed = false;
  state.stopped = false;
  state.errorMsg = "";
  state.progressStatus = "";
  state.step = 0;
  state.modelAttempts = [];
  state.tabState = "new";
  state.queuedAt = 0;
  if (state.editSaveTimer) {
    clearTimeout(state.editSaveTimer);
    state.editSaveTimer = null;
  }
  state.overrides = {};
  state.reviewedOverrides = {};
  state.editorActive = false;
  state.editorBuiltKey = "";
  state.editorModel = null;
  state.editSaveState = "";
  state.editSavedAt = 0;
  state.footOpen = false;
  state.lastReauditError = "";
  state.retryMode = "";
  $("editWrap").hidden = true;
  $("gridWrap").hidden = false;
  $("leftModeSwitch").hidden = true;
  $("leftPaneTitle").textContent = "原文";
  const _rd = $("roundDiff");
  if (_rd) {
    _rd.hidden = true;
    _rd.innerHTML = "";
  }
  showHomeError("");
  $("filePanel").hidden = true;
  $("dropZone").hidden = false;
  $("sheetList").innerHTML = "";
  $("sheetWarn").hidden = true;
  $("btnStart").disabled = true;
  $("startHint").textContent = "";
  showView("home");
  renderHomeUIFromState();
  renderTabs();
  refreshHistory();
}

function renderSheetList() {
  $("sheetLoading").hidden = true;
  const box = $("sheetList");
  if (!state.sheets.length) {
    box.innerHTML = `<div class="wb-placeholder">工作簿里没有工作表。</div>`;
    return;
  }
  box.innerHTML = state.sheets
    .map((s) => {
      const selected = s.name === state.selectedSheet;
      const badges = [];
      if (s.recommended) badges.push(`<span class="wb-tag rec">推荐</span>`);
      if (s.activityRows > 0) badges.push(`<span class="wb-tag">${s.activityRows} 个活动步骤</span>`);
      if (s.skipped) badges.push(`<span class="wb-tag muted">非正文</span>`);
      if (s.sample) badges.push(`<span class="wb-tag muted">模板/示例</span>`);
      return `<button type="button" class="wb-sheet-item${selected ? " selected" : ""}" data-sheet="${esc(s.name)}">
        <span class="wb-radio"></span>
        <span class="wb-sheet-main">
          <span class="wb-sheet-name">${esc(s.name)}</span>
          <span class="wb-sheet-note">${esc(s.note || "")}</span>
        </span>
        <span class="wb-sheet-badges">${badges.join("")}</span>
      </button>`;
    })
    .join("");
  updateSheetWarn();
  updateStartState();
}

function selectedSheetMeta() {
  return state.sheets.find((s) => s.name === state.selectedSheet) || null;
}

function updateSheetWarn() {
  const s = selectedSheetMeta();
  const warn = $("sheetWarn");
  if (!s) {
    warn.hidden = true;
    return;
  }
  if (s.skipped || !s.activityRows) {
    warn.hidden = false;
    warn.textContent = s.skipped
      ? `「${s.name}」看起来是措施库 / 变更记录，不是活动正文页；仍可继续，但审核结果可能没有意义。`
      : `「${s.name}」未检测到“活动次序 / 活动描述”表头，可能不是活动正文页；仍可继续审核，请确认选择正确。`;
  } else {
    warn.hidden = true;
  }
}

function updateStartState() {
  const btn = $("btnStart");
  const s = selectedSheetMeta();
  btn.disabled = state.preparing || !state.selectedSheet;
  if (state.preparing) {
    $("startHint").textContent = "正在读取工作簿结构…";
  } else if (!state.selectedSheet) {
    $("startHint").textContent = "请先选择一个工作表";
  } else if (s) {
    $("startHint").textContent = s.activityRows ? `将审核「${s.name}」（${s.activityRows} 个活动步骤）` : `将审核「${s.name}」`;
  }
}

/* ---------------- progress ---------------- */
function renderProgressSteps() {
  $("progressSteps").innerHTML = STEPS.map((s, i) => {
    const cls = i < state.step ? "done" : i === state.step ? "active" : "";
    return `<span class="wb-step ${cls}" data-step="${i}"><i></i>${esc(s.label)}</span>`;
  }).join("");
}
function setStep(n) {
  state.step = Math.max(0, Math.min(STEPS.length, n));
  renderProgressSteps();
}
function setProgressStatus(text) {
  state.progressStatus = text || "";
  $("progressStatus").textContent = text || "";
}
function startTimer(fresh) {
  stopTimer();
  if (fresh !== false || !state.startTs) state.startTs = Date.now();
  const tick = () => {
    const sec = Math.max(0, Math.floor((Date.now() - state.startTs) / 1000));
    const m = String(Math.floor(sec / 60)).padStart(2, "0");
    const s = String(sec % 60).padStart(2, "0");
    $("progressTime").textContent = `${m}:${s}`;
  };
  tick();
  state.timer = setInterval(tick, 500);
}
function stopTimer() {
  if (state.timer) clearInterval(state.timer);
  state.timer = null;
}
function resetProgressUI() {
  state.failed = false;
  state.stopped = false;
  state.errorMsg = "";
  $("overviewProgress").hidden = false;
  $("overviewContent").hidden = true;
  const _rd = $("roundDiff");
  if (_rd) _rd.hidden = true;
  $("progressSpinner").hidden = false;
  $("progressSpinner").classList.remove("stopped");
  $("progressTitle").textContent = "正在审核…";
  $("progressTitle").classList.remove("error");
  $("progressStatus").textContent = "准备中…";
  $("progressStatus").classList.remove("error");
  $("btnStopReview").hidden = false;
  $("btnStopReview").disabled = false;
  $("btnStopReview").textContent = "停止审核";
  $("btnProgressBack").hidden = true;
  $("btnProgressRetry").hidden = true;
  state.step = 0;
  renderProgressSteps();
  setProgressStatus("准备中…");
  setStep(0);
}
function stepIndexByStatus(text) {
  const t = String(text || "");
  if (t.includes("正在读取") || t.includes("开始审核")) return 0;
  if (t.includes("已读取")) return 1;
  if (t.includes("调用模型") || t.includes("重试（第")) return 1;
  if (t.includes("校验未通过") || t.includes("仍未完全通过")) return 2;
  if (t.includes("整理") || t.includes("生成")) return 3;
  return null;
}
function setStepByStatus(text) {
  const i = stepIndexByStatus(text);
  if (i != null) setStep(i);
}

function failAudit(message, opts) {
  stopTimer();
  const stopped = opts && opts.stopped;
  state.runId = null;
  state.starting = false;
  state.pendingEvents = [];
  state.cancelRequested = false;
  state.failed = true;
  state.stopped = !!stopped;
  state.errorMsg = message || "未知错误";
  state.progressStatus = state.errorMsg;
  state.tabState = "error";
  markModelFinished(stopped ? "已停止" : "已中断", "stopped");
  $("progressSpinner").hidden = true;
  $("progressTitle").textContent = stopped ? "已停止审核" : "审核未完成";
  $("progressTitle").classList.add("error");
  $("progressStatus").textContent = message || "未知错误";
  $("progressStatus").classList.add("error");
  $("btnStopReview").hidden = true;
  $("btnProgressBack").hidden = false;
  $("btnProgressRetry").hidden = false;
  const list = $("issueList");
  list.innerHTML = `<div class="wb-placeholder error">${esc(message || "审核未完成")}</div>`;
  renderTabs();
  pumpQueue();
}

/* ---------------- model output panel ---------------- */
function fmtChars(n) {
  return Number(n || 0).toLocaleString("zh-CN");
}
function fmtDur(ms) {
  const sec = Math.max(0, Math.floor(ms / 1000));
  const m = String(Math.floor(sec / 60)).padStart(2, "0");
  const s = String(sec % 60).padStart(2, "0");
  return `${m}:${s}`;
}
function ensureModelAttempt(n) {
  const body = $("modelOutputBody");
  let el = body.querySelector(`.wb-model-attempt[data-attempt="${n}"]`);
  if (el) return el;
  el = document.createElement("div");
  el.className = "wb-model-attempt";
  el.dataset.attempt = String(n);
  el.innerHTML =
    `<div class="wb-model-sep">第 ${n} 次模型生成</div>` +
    '<div class="wb-model-block reasoning" hidden><div class="wb-model-label">思考过程</div><pre></pre></div>' +
    '<div class="wb-model-block content" hidden><div class="wb-model-label">模型输出</div><pre></pre></div>';
  body.appendChild(el);
  return el;
}
function updateModelMeta() {
  const el = $("modelPanelMeta");
  if (!el) return;
  const parts = [];
  if (state.modelFirstMs >= 0) parts.push("首字 " + fmtDur(state.modelFirstMs));
  else parts.push("等待首个返回");
  parts.push("思考 " + fmtChars(state.modelCounts.reasoning) + " 字");
  parts.push("输出 " + fmtChars(state.modelCounts.content) + " 字");
  el.textContent = parts.join(" · ");
}
function updateModelScrollBtn() {
  const body = $("modelOutputBody");
  const btn = $("btnModelScrollBottom");
  if (!body || !btn) return;
  const overflow = body.scrollHeight - body.clientHeight > 4;
  btn.hidden = !overflow || state.modelAutoScroll;
}
function scrollModelToBottom() {
  const body = $("modelOutputBody");
  if (!body) return;
  body.scrollTop = body.scrollHeight;
  updateModelScrollBtn();
}
function flushModelPending() {
  if (state.modelRaf) {
    cancelAnimationFrame(state.modelRaf);
    state.modelRaf = 0;
  }
  const el = state.modelAttemptEl;
  if (!el) return;
  for (const kind of ["reasoning", "content"]) {
    const text = state.modelPending[kind];
    if (!text) continue;
    state.modelPending[kind] = "";
    const block = el.querySelector(".wb-model-block." + kind);
    const pre = block ? block.querySelector("pre") : null;
    if (!pre) continue;
    if (block.hidden) block.hidden = false;
    pre.appendChild(document.createTextNode(text));
  }
  updateModelMeta();
  if (state.modelAutoScroll) scrollModelToBottom();
  else updateModelScrollBtn();
}
function resetModelPanel() {
  if (state.modelRaf) {
    cancelAnimationFrame(state.modelRaf);
    state.modelRaf = 0;
  }
  state.modelAttempt = 0;
  state.modelAttemptEl = null;
  state.modelAttempts = [];
  state.modelCounts = { reasoning: 0, content: 0 };
  state.modelFirstMs = -1;
  state.modelAutoScroll = true;
  state.modelPending = { reasoning: "", content: "" };
  state.rawText = "";
  state.reasoningText = "";
  const body = $("modelOutputBody");
  if (body) body.innerHTML = "";
  const panel = $("modelPanel");
  if (panel) {
    panel.hidden = true;
    panel.classList.remove("done", "stopped");
  }
  if ($("modelPanelState")) $("modelPanelState").textContent = "";
  if ($("modelPanelMeta")) $("modelPanelMeta").textContent = "等待模型响应…";
  if ($("btnModelScrollBottom")) $("btnModelScrollBottom").hidden = true;
  const btn = $("btnShowRaw");
  if (btn) {
    btn.hidden = true;
    btn.textContent = "模型输出";
  }
}
function startModelPanel() {
  resetModelPanel();
  state.rawText = "";
  state.reasoningText = "";
  $("modelPanel").hidden = false;
  $("modelPanelState").textContent = "等待响应";
  updateModelMeta();
}
function ensureAttemptData(tab, n) {
  if (!Array.isArray(tab.modelAttempts)) tab.modelAttempts = [];
  let at = tab.modelAttempts.find((a) => a.n === n);
  if (!at) {
    at = { n, reasoning: "", content: "" };
    tab.modelAttempts.push(at);
  }
  tab.modelAttempt = n;
  return at;
}
function beginModelAttempt(n) {
  flushModelPending();
  ensureAttemptData(state, n);
  state.modelAttempt = n;
  state.modelAttemptEl = ensureModelAttempt(n);
  $("modelPanelState").textContent = "第 " + n + " 次生成";
  updateModelMeta();
  scrollModelToBottom();
}
function appendModelChunk(kind, text) {
  if (!text) return;
  if (!state.modelAttemptEl) beginModelAttempt(state.modelAttempt || 1);
  if (state.modelFirstMs < 0) state.modelFirstMs = Math.max(0, Date.now() - state.startTs);
  const at = ensureAttemptData(state, state.modelAttempt || 1);
  if (kind === "reasoning") {
    at.reasoning += text;
    state.modelCounts.reasoning += text.length;
    state.modelPending.reasoning += text;
  } else {
    at.content += text;
    state.modelCounts.content += text.length;
    state.modelPending.content += text;
  }
  $("modelPanelState").textContent = "接收中…";
  if (!state.modelRaf) state.modelRaf = requestAnimationFrame(flushModelPending);
}
function renderModelFeedFromData() {
  if (state.modelRaf) {
    cancelAnimationFrame(state.modelRaf);
    state.modelRaf = 0;
  }
  state.modelAttemptEl = null;
  state.modelPending = { reasoning: "", content: "" };
  state.modelAutoScroll = true;
  const body = $("modelOutputBody");
  body.innerHTML = "";
  const attempts = Array.isArray(state.modelAttempts) ? state.modelAttempts : [];
  for (const at of attempts) {
    const n = at.n || 1;
    const el = ensureModelAttempt(n);
    for (const kind of ["reasoning", "content"]) {
      const text = kind === "reasoning" ? at.reasoning : at.content;
      if (!text) continue;
      const block = el.querySelector(".wb-model-block." + kind);
      block.hidden = false;
      block.querySelector("pre").textContent = text;
    }
    state.modelAttempt = n;
    state.modelAttemptEl = el;
  }
  updateModelMeta();
  if (attempts.length) scrollModelToBottom();
}
function markModelFinished(stateText, cls) {
  flushModelPending();
  if ($("modelPanelState")) $("modelPanelState").textContent = stateText;
  const panel = $("modelPanel");
  if (panel) {
    panel.classList.remove("done", "stopped");
    if (cls) panel.classList.add(cls);
  }
  updateModelMeta();
}
function hasModelOutput() {
  return state.modelCounts.reasoning + state.modelCounts.content > 0 || !!state.rawText || !!state.reasoningText;
}
function setModelPanelVisible(show) {
  $("modelPanel").hidden = !show;
  const btn = $("btnShowRaw");
  if (btn) {
    btn.hidden = !hasModelOutput();
    btn.textContent = show ? "收起模型输出" : "模型输出";
  }
  if (show) {
    const body = $("modelOutputBody");
    if (state.session) {
      state.modelAutoScroll = false;
      body.scrollTop = 0;
      updateModelScrollBtn();
    } else {
      state.modelAutoScroll = true;
      scrollModelToBottom();
    }
  }
}
function loadModelFeedFromSession(session) {
  resetModelPanel();
  state.rawText = (session && session.rawOutput) || "";
  state.reasoningText = (session && session.reasoningOutput) || "";
  if (!state.rawText && !state.reasoningText) {
    $("modelOutputBody").innerHTML = '<div class="wb-model-empty">这条审核记录没有保存模型输出。</div>';
    return;
  }
  state.startTs = Date.now();
  beginModelAttempt(1);
  if (state.reasoningText) appendModelChunk("reasoning", state.reasoningText);
  if (state.rawText) appendModelChunk("content", state.rawText);
  flushModelPending();
  state.modelFirstMs = 0;
  state.modelAutoScroll = true;
  scrollModelToBottom();
  $("modelPanelState").textContent = "已保存的输出";
  updateModelMeta();
  $("btnShowRaw").hidden = false;
  $("btnShowRaw").textContent = "模型输出";
}

/* ---------------- running / queued / error views ---------------- */
function setupRunningHeader() {
  $("overviewContent").hidden = true;
  $("overviewProgress").hidden = false;
  const _rd = $("roundDiff");
  if (_rd) _rd.hidden = true;
  $("progressSpinner").hidden = false;
  $("progressSpinner").classList.remove("stopped");
  $("progressTitle").textContent = "正在审核…";
  $("progressTitle").classList.remove("error");
  $("progressStatus").classList.remove("error");
  $("btnStopReview").hidden = false;
  $("btnStopReview").disabled = false;
  $("btnStopReview").textContent = "停止审核";
  $("btnProgressBack").hidden = true;
  $("btnProgressRetry").hidden = true;
  state.step = Math.max(0, Number(state.step) || 0);
  renderProgressSteps();
  $("progressStatus").textContent = state.progressStatus || "准备中…";
  const sec = Math.max(0, Math.floor((Date.now() - (state.startTs || Date.now())) / 1000));
  const m = String(Math.floor(sec / 60)).padStart(2, "0");
  const s = String(sec % 60).padStart(2, "0");
  $("progressTime").textContent = `${m}:${s}`;
  $("leftSheetName").textContent = "· " + (state.selectedSheet || "");
  $("leftFileLabel").textContent = state.fileName || "";
  $("issueCount").textContent = "";
  $("issueFilters").innerHTML = "";
  $("issueList").innerHTML = `<div class="wb-placeholder">审核进行中，完成后这里会列出每条问题的原文、问题点与修改建议。</div>`;
}
function showQueuedUI() {
  showView("work");
  resetModelPanel();
  $("overviewContent").hidden = true;
  $("overviewProgress").hidden = false;
  $("progressSpinner").hidden = false;
  $("progressSpinner").classList.remove("stopped");
  $("progressTitle").textContent = "排队中…";
  $("progressTitle").classList.remove("error");
  $("progressStatus").textContent = "前面还有审核在运行，轮到这个页面后会自动开始";
  $("progressStatus").classList.remove("error");
  $("btnStopReview").hidden = false;
  $("btnStopReview").disabled = false;
  $("btnStopReview").textContent = "取消排队";
  $("btnProgressBack").hidden = true;
  $("btnProgressRetry").hidden = true;
  $("progressTime").textContent = "00:00";
  state.step = 0;
  renderProgressSteps();
  $("leftSheetName").textContent = "· " + (state.selectedSheet || "");
  $("leftFileLabel").textContent = state.fileName || "";
  $("issueCount").textContent = "";
  $("issueFilters").innerHTML = "";
  $("issueList").innerHTML = `<div class="wb-placeholder">排队中，轮到后会开始审核并在这里显示问题清单。</div>`;
  $("gridWrap").innerHTML = `<div class="wb-placeholder">排队中，开始后加载原文…</div>`;
  $("modelPanel").hidden = true;
}
function restoreRunningUI() {
  showView("work");
  setupRunningHeader();
  if (state.sheetData) renderGrid(state.sheetData, []);
  else $("gridWrap").innerHTML = `<div class="wb-placeholder">正在加载原文…</div>`;
  $("modelPanel").hidden = false;
  $("modelPanel").classList.remove("done", "stopped");
  $("modelPanelState").textContent = "接收中…";
  renderModelFeedFromData();
  startTimer(false);
}
function restoreErrorUI() {
  showView("work");
  stopTimer();
  $("overviewContent").hidden = true;
  $("overviewProgress").hidden = false;
  $("progressSpinner").hidden = true;
  $("progressTitle").textContent = state.stopped ? "已停止审核" : "审核未完成";
  $("progressTitle").classList.add("error");
  $("progressStatus").textContent = state.errorMsg || "未知错误";
  $("progressStatus").classList.add("error");
  $("btnStopReview").hidden = true;
  $("btnProgressBack").hidden = false;
  $("btnProgressRetry").hidden = false;
  const sec = Math.max(0, Math.floor((Date.now() - (state.startTs || Date.now())) / 1000));
  $("progressTime").textContent = `${String(Math.floor(sec / 60)).padStart(2, "0")}:${String(sec % 60).padStart(2, "0")}`;
  state.step = Math.max(0, Number(state.step) || 0);
  renderProgressSteps();
  $("leftSheetName").textContent = "· " + (state.selectedSheet || "");
  $("leftFileLabel").textContent = state.fileName || "";
  $("issueCount").textContent = "";
  $("issueFilters").innerHTML = "";
  $("issueList").innerHTML = `<div class="wb-placeholder error">${esc(state.errorMsg || "审核未完成")}</div>`;
  if (state.sheetData) renderGrid(state.sheetData, []);
  else $("gridWrap").innerHTML = `<div class="wb-placeholder">未加载原文</div>`;
  const hasFeed = (state.modelAttempts && state.modelAttempts.length) || state.modelCounts.reasoning + state.modelCounts.content > 0;
  if (hasFeed) {
    $("modelPanel").hidden = false;
    $("modelPanel").classList.remove("done");
    $("modelPanel").classList.add("stopped");
    $("modelPanelState").textContent = state.stopped ? "已停止" : "已中断";
    renderModelFeedFromData();
  } else {
    resetModelPanel();
    $("modelPanel").hidden = false;
    $("modelPanel").classList.add("stopped");
    $("modelPanelState").textContent = state.stopped ? "已停止" : "已中断";
    updateModelMeta();
  }
}

/* ---------------- start / stop / queue ---------------- */
function countRunningTabs() {
  return shared.tabs.filter((t) => t.tabState === "running").length;
}
function finishTabDone(tab, session) {
  if (tab.timer) {
    clearInterval(tab.timer);
    tab.timer = null;
  }
  tab.runId = null;
  tab.starting = false;
  tab.pendingEvents = [];
  tab.cancelRequested = false;
  if (!session || !session.result) {
    finishTabError(tab, "审核结果为空");
    return;
  }
  tab.session = session;
  tab.sheetData = tab.sheetData || session.sheetData || null;
  if (tab.editSaveTimer) {
    clearTimeout(tab.editSaveTimer);
    tab.editSaveTimer = null;
  }
  tab.overrides = Object.assign({}, session.textOverrides || {});
  tab.reviewedOverrides = Object.assign({}, session.reviewedOverrides || session.textOverrides || {});
  tab.editorBuiltKey = "";
  tab.lastReauditError = "";
  tab.retryMode = "";
  tab.editSaveState = "";
  tab.issues = normalizeIssues(session);
  tab.filter = { severity: "all", dimension: "" };
  tab.activeIssueId = "";
  tab.activeFieldAddr = "";
  tab.activeCell = "";
  tab.failed = false;
  tab.stopped = false;
  tab.errorMsg = "";
  tab.step = STEPS.length;
  tab.tabState = "done";
  tab.progressStatus = "审核完成";
  tab.rawText = session.rawOutput || "";
  tab.reasoningText = session.reasoningOutput || "";
  if (tab === state) {
    $("progressStatus").classList.remove("error");
    if ((tab.modelCounts.reasoning + tab.modelCounts.content) === 0 && (tab.rawText || tab.reasoningText)) {
      loadModelFeedFromSession(session);
    } else {
      markModelFinished("已完成", "done");
    }
    renderResult();
  }
  renderTabs();
  refreshHistory();
  pumpQueue();
}
function finishTabError(tab, message, opts) {
  // 重新审核失败/停止：保留上一轮结果与编辑草稿，回到结果页展示错误，避免丢失
  if (tab.retryMode === "reaudit" && tab.session && tab.session.result) {
    if (tab.timer) {
      clearInterval(tab.timer);
      tab.timer = null;
    }
    const wasStopped = !!(opts && opts.stopped);
    tab.runId = null;
    tab.starting = false;
    tab.pendingEvents = [];
    tab.cancelRequested = false;
    tab.retryMode = "";
    tab.failed = false;
    tab.stopped = false;
    tab.errorMsg = "";
    tab.tabState = "done";
    tab.progressStatus = "审核完成";
    tab.lastReauditError = message || "重新审核失败";
    renderTabs();
    if (tab === state) {
      showView("work");
      markModelFinished(wasStopped ? "已停止" : "已中断", "stopped");
      renderResult();
      toast("重新审核未完成：" + tab.lastReauditError);
    }
    pumpQueue();
    return;
  }
  if (tab === state) {
    failAudit(message, opts);
    return;
  }
  const wasRunning = tab.tabState === "running";
  if (tab.timer) {
    clearInterval(tab.timer);
    tab.timer = null;
  }
  tab.runId = null;
  tab.starting = false;
  tab.pendingEvents = [];
  tab.cancelRequested = false;
  tab.failed = true;
  tab.stopped = !!(opts && opts.stopped);
  tab.errorMsg = message || "未知错误";
  tab.progressStatus = tab.errorMsg;
  tab.tabState = "error";
  renderTabs();
  if (wasRunning) pumpQueue();
}
function applyEventToTabData(tab, evt) {
  if (evt.type === "status") {
    tab.progressStatus = evt.text || "";
    const idx = stepIndexByStatus(evt.text);
    if (idx != null) tab.step = idx;
  } else if (evt.type === "model-attempt") {
    ensureAttemptData(tab, Number(evt.attempt) || 1);
  } else if (evt.type === "model") {
    const kind = evt.kind === "reasoning" ? "reasoning" : "content";
    const text = evt.text || "";
    if (!text) return;
    const at = ensureAttemptData(tab, tab.modelAttempt || 1);
    if (tab.modelFirstMs < 0) tab.modelFirstMs = Math.max(0, Date.now() - (tab.startTs || Date.now()));
    if (kind === "reasoning") {
      at.reasoning += text;
      tab.modelCounts.reasoning += text.length;
    } else {
      at.content += text;
      tab.modelCounts.content += text.length;
    }
  } else if (evt.type === "done") {
    finishTabDone(tab, evt.session);
  } else if (evt.type === "error") {
    const msg = evt.message || "审核失败";
    const stopped = /停止审核/.test(msg);
    finishTabError(tab, msg, { stopped });
  }
}
function flushOrphanEvents(tab) {
  if (!tab.runId) return;
  const matched = shared.orphanEvents.filter((e) => e && e.runId === tab.runId);
  if (!matched.length) return;
  shared.orphanEvents = shared.orphanEvents.filter((e) => !(e && e.runId === tab.runId));
  for (const evt of matched) {
    if (tab === state) processReviewEvent(evt);
    else applyEventToTabData(tab, evt);
  }
}
function pumpQueue() {
  let guard = 0;
  while (countRunningTabs() < MAX_CONCURRENT && guard < shared.tabs.length + 2) {
    guard++;
    const next = shared.tabs.filter((t) => t.tabState === "queued").sort((a, b) => (a.queuedAt || 0) - (b.queuedAt || 0))[0];
    if (!next) break;
    launchTabAudit(next);
  }
  renderTabs();
}
function launchTabAudit(tab) {
  tab.tabState = "running";
  tab.queuedAt = 0;
  tab.starting = true;
  tab.runId = null;
  tab.pendingEvents = [];
  tab.cancelRequested = false;
  tab.failed = false;
  tab.stopped = false;
  tab.errorMsg = "";
  tab.startTs = Date.now();
  tab.step = 0;
  tab.progressStatus = "准备中…";
  if (tab === state) {
    showView("work");
    resetProgressUI();
    startModelPanel();
    $("gridWrap").innerHTML = `<div class="wb-placeholder">正在加载原文…</div>`;
    setupRunningHeader();
    startTimer(true);
  }
  renderTabs();
  api
    .getSheetData(tab.filePath, tab.selectedSheet)
    .then((res) => {
      if (tab.closed) return;
      tab.sheetData = res.sheet;
      if (tab === state && tab.tabState === "running" && !tab.session) {
        renderGrid(res.sheet, []);
      }
    })
    .catch((e) => {
      if (tab.closed) return;
      if (tab === state && !tab.grid) {
        const wrap = $("gridWrap");
        if (wrap) wrap.innerHTML = `<div class="wb-placeholder error">原文加载失败：${esc(errMsg(e))}</div>`;
      }
    });
  api
    .startReview(tab.filePath, tab.selectedSheet)
    .then((r) => {
      if (tab.closed) {
        if (r && r.runId) api.stopReview(r.runId).catch(() => {});
        return;
      }
      if (tab.tabState !== "running") return;
      tab.starting = false;
      tab.runId = r.runId;
      if (tab.cancelRequested) {
        api.stopReview(r.runId).catch(() => {});
        return;
      }
      flushOrphanEvents(tab);
    })
    .catch((e) => {
      if (tab.closed) return;
      tab.starting = false;
      finishTabError(tab, errMsg(e));
    });
}
async function startAudit() {
  const tab = state;
  if (!tab.selectedSheet || !tab.filePath) return;
  if (tab.editSaveTimer) {
    clearTimeout(tab.editSaveTimer);
    tab.editSaveTimer = null;
  }
  tab.overrides = {};
  tab.reviewedOverrides = {};
  tab.editorActive = false;
  tab.editorBuiltKey = "";
  tab.editorModel = null;
  tab.editSaveState = "";
  tab.editSavedAt = 0;
  tab.footOpen = false;
  tab.lastReauditError = "";
  tab.retryMode = "";
  tab.session = null;
  tab.issues = [];
  tab.issueMap = new Map();
  tab.grid = null;
  tab.sheetData = null;
  tab.filter = { severity: "all", dimension: "" };
  tab.activeIssueId = "";
  tab.activeFieldAddr = "";
  tab.activeCell = "";
  tab.failed = false;
  tab.stopped = false;
  tab.errorMsg = "";
  tab.starting = false;
  tab.runId = null;
  tab.pendingEvents = [];
  tab.cancelRequested = false;
  tab.modelAttempts = [];
  tab.modelAttempt = 0;
  tab.modelAttemptEl = null;
  tab.modelCounts = { reasoning: 0, content: 0 };
  tab.modelFirstMs = -1;
  tab.modelAutoScroll = true;
  tab.modelPending = { reasoning: "", content: "" };
  tab.rawText = "";
  tab.reasoningText = "";
  tab.step = 0;
  tab.progressStatus = "准备中…";
  tab.startTs = 0;
  if (countRunningTabs() >= MAX_CONCURRENT) {
    tab.tabState = "queued";
    tab.queuedAt = Date.now();
    showQueuedUI();
    renderTabs();
    return;
  }
  launchTabAudit(tab);
}
async function stopAudit() {
  const tab = state;
  if (tab.tabState === "queued") {
    finishTabError(tab, "已取消排队", { stopped: true });
    return;
  }
  if (tab.tabState !== "running") return;
  if (!tab.runId) {
    tab.cancelRequested = true;
    setProgressStatus("正在停止…");
    $("btnStopReview").disabled = true;
    return;
  }
  setProgressStatus("正在停止…");
  $("btnStopReview").disabled = true;
  try {
    await api.stopReview(tab.runId);
  } catch (e) {
    toast("停止失败：" + errMsg(e));
  }
}

function handleReviewEvent(evt) {
  if (!evt) return;
  const tab = shared.tabs.find((t) => t.runId && t.runId === evt.runId);
  if (!tab) {
    const waiting = shared.tabs.some((t) => t.starting && !t.runId && !t.closed);
    if (waiting) shared.orphanEvents.push(evt);
    return;
  }
  routeEventToTab(tab, evt);
}
function routeEventToTab(tab, evt) {
  if (tab === state) processReviewEvent(evt);
  else applyEventToTabData(tab, evt);
}
function processReviewEvent(evt) {
  if (evt.type === "status") {
    setProgressStatus(evt.text || "");
    setStepByStatus(evt.text);
  } else if (evt.type === "model-attempt") {
    beginModelAttempt(Number(evt.attempt) || 1);
  } else if (evt.type === "model") {
    appendModelChunk(evt.kind === "reasoning" ? "reasoning" : "content", evt.text || "");
  } else if (evt.type === "done") {
    finishTabDone(state, evt.session);
  } else if (evt.type === "error") {
    const msg = evt.message || "审核失败";
    const stopped = /停止审核/.test(msg);
    finishTabError(state, msg, { stopped });
  }
}

/* ---------------- issues normalization / stats ---------------- */
function normalizeIssues(session) {
  if (session && Array.isArray(session.issues) && session.issues.length) return session.issues;
  const gaps = (session && session.result && session.result.gaps) || [];
  return gaps.map((g, i) => ({
    id: g.id || "G-" + String(i + 1).padStart(2, "0"),
    gapId: g.id || "",
    severity: g.severity === "提示" ? "提示" : "一般问题",
    type: g.type || "其他",
    dimensionId: "",
    dimensionName: "",
    ruleId: "",
    ruleDesc: "",
    points: 0,
    loc: g.loc || "",
    quote: g.quote || "",
    requirement: g.requirement || "",
    current: g.current || "",
    suggestion: g.suggestion || "",
    source: "gap"
  }));
}

function getStats() {
  if (state.session && state.session.stats && state.session.stats.total === state.issues.length) {
    return state.session.stats;
  }
  const issues = state.issues;
  const byDim = {};
  const cells = new Set();
  const rows = new Set();
  for (const i of issues) {
    if (i.dimensionId) {
      if (!byDim[i.dimensionId]) byDim[i.dimensionId] = { id: i.dimensionId, count: 0, general: 0, tips: 0 };
      byDim[i.dimensionId].count++;
      if (i.severity === "提示") byDim[i.dimensionId].tips++;
      else byDim[i.dimensionId].general++;
    }
    const a = parseAddrFromLoc(i.loc);
    if (a) {
      cells.add(String(i.loc).trim());
      rows.add(a.row);
    }
  }
  return {
    total: issues.length,
    general: issues.filter((i) => i.severity !== "提示").length,
    tips: issues.filter((i) => i.severity === "提示").length,
    cells: cells.size,
    rows: rows.size,
    byDim
  };
}

/* ---------------- result overview ---------------- */
function gradeClassOf(grade) {
  const g = String(grade || "");
  if (/^A/.test(g)) return "a";
  if (/^B/.test(g)) return "b";
  if (/^C/.test(g)) return "c";
  if (/^D/.test(g)) return "d";
  if (/^E/.test(g)) return "e";
  return "d";
}
function fmtTime(iso) {
  if (!iso) return "";
  try {
    const d = new Date(iso);
    if (isNaN(d.getTime())) return String(iso);
    return d.toLocaleString("zh-CN", { month: "2-digit", day: "2-digit", hour: "2-digit", minute: "2-digit" });
  } catch {
    return String(iso);
  }
}

function fmtTokenCount(n) {
  const v = Number(n) || 0;
  return v >= 1000 ? (v / 1000).toFixed(1).replace(/\.0$/, "") + "k" : String(v);
}

function fmtUsageText(u) {
  if (!u || (!u.prompt_tokens && !u.completion_tokens)) return "";
  let s = `本次用量：输入 ${fmtTokenCount(u.prompt_tokens)}`;
  if (Number(u.prompt_cache_hit_tokens) > 0) s += `（缓存命中 ${fmtTokenCount(u.prompt_cache_hit_tokens)}）`;
  s += ` / 输出 ${fmtTokenCount(u.completion_tokens)}`;
  if (u.costRMB != null && isFinite(Number(u.costRMB))) {
    const c = Number(u.costRMB);
    s += ` · 约 ¥${c < 0.1 ? c.toFixed(3) : c.toFixed(2)}`;
  }
  return s;
}

function renderResult() {
  const s = state.session;
  if (!s || !s.result) return;
  const r = s.result;
  $("overviewProgress").hidden = true;
  $("overviewContent").hidden = false;
  $("modelPanel").hidden = true;
  const rawBtn = $("btnShowRaw");
  if (rawBtn) {
    rawBtn.hidden = !hasModelOutput();
    rawBtn.textContent = "模型输出";
  }

  const total = r.total == null ? "--" : String(r.total);
  const pct = Math.max(0, Math.min(100, Number(r.total) || 0));
  const gc = gradeClassOf(r.grade);
  const ring = $("scoreRing");
  ring.className = "wb-score-ring grade-" + gc;
  ring.style.setProperty("--pct", String(pct));
  $("ovTotal").textContent = total;
  const gEl = $("ovGrade");
  gEl.className = "wb-grade g-" + gc;
  gEl.textContent = r.grade || "未评级";
  $("ovAudit").textContent = r.audit_result || "";
  $("ovSummary").textContent = r.summary || "";
  const rounds = Array.isArray(s.rounds) ? s.rounds : [];
  const latestRound = rounds.length ? rounds[rounds.length - 1] : null;
  const roundNo = rounds.length || 1;
  const reviewedAt = latestRound && latestRound.reviewedAt ? latestRound.reviewedAt : s.createdAt;
  $("ovFile").textContent = "文件：" + (s.fileName || "");
  $("ovSheet").textContent = "工作表：" + (s.sheet || "");
  $("ovTime").textContent = (roundNo > 1 ? `第 ${roundNo} 轮审核：` : "审核时间：") + fmtTime(reviewedAt);
  $("ovModel").textContent = s.model ? "模型：" + s.model : "";
  const usageEl = $("ovUsage");
  if (usageEl) usageEl.textContent = fmtUsageText((latestRound && latestRound.usage) || s.usage);

  renderOverviewDims();
  renderOverviewStats();
  renderRoundDiff(s);

  $("leftSheetName").textContent = "· " + (s.sheet || (s.sheetData && s.sheetData.name) || "");
  $("leftFileLabel").textContent = s.fileName || "";
  const sheetData = s.sheetData || state.sheetData;
  if (sheetData) state.sheetData = sheetData;
  if (!state.overrides) state.overrides = {};
  if (!state.reviewedOverrides) state.reviewedOverrides = Object.assign({}, s.reviewedOverrides || {});
  if (!sheetData) {
    $("gridWrap").innerHTML = `<div class="wb-placeholder">本次记录没有保存原文网格。</div>`;
    $("editWrap").hidden = true;
    $("gridWrap").hidden = false;
    state.editorActive = false;
  }
  applyLeftMode();
  renderIssues();
  syncExportModifiedUI(state);
}

function syncExportModifiedUI(tab) {
  if (!tab) return;
  const n = Object.keys(tab.overrides || {}).length;
  const busy = tab.tabState === "running" || tab.tabState === "queued" || tab.tabState === "preparing";
  const top = $("btnExportModifiedTop");
  if (top) {
    top.hidden = !n;
    top.disabled = !n || busy;
  }
  const edit = $("btnExportModified");
  if (edit) edit.disabled = !n || busy;
  const hasIssues = (tab.issues || []).length > 0;
  const commentedTop = $("btnExportCommentedTop");
  if (commentedTop) {
    commentedTop.hidden = !hasIssues;
    commentedTop.disabled = !hasIssues || busy;
  }
  const commentedEdit = $("btnExportCommented");
  if (commentedEdit) commentedEdit.disabled = !hasIssues || busy;
}

function renderRoundDiff(s) {
  const box = $("roundDiff");
  if (!box) return;
  const rounds = s && Array.isArray(s.rounds) ? s.rounds : [];
  if (rounds.length < 2) {
    box.hidden = true;
    box.innerHTML = "";
    return;
  }
  const prev = rounds[rounds.length - 2];
  const last = rounds[rounds.length - 1];
  const d = last.diff || null;
  if (!d) {
    box.hidden = true;
    box.innerHTML = "";
    return;
  }
  const fixed = d.fixed || [];
  const added = d.added || [];
  const itemHtml = (it, kind) => {
    const tag = kind === "fixed" ? "已修复" : "新增";
    return `<div class="wb-rd-item"><span class="wb-loc">${esc(it.loc || "未定位")}</span><b>${tag}</b>：${esc(it.id || "")} ${esc(it.severity || "")}${it.ruleId ? " · " + esc(it.ruleId) : ""} · ${esc(it.current || "")}</div>`;
  };
  box.hidden = false;
  box.innerHTML = `
    <div class="wb-rd-head">
      <span class="wb-rd-title">复审对比</span>
      <span class="wb-rd-chip">第 ${esc(prev.n || 1)} 轮 → 第 ${esc(last.n || rounds.length)} 轮</span>
      <span class="wb-rd-chip fixed">已修复 ${fixed.length}</span>
      <span class="wb-rd-chip remain">仍存在 ${Number(d.remainingCount) || 0}</span>
      <span class="wb-rd-chip added">新增 ${added.length}</span>
      <button type="button" class="wb-rd-toggle" data-rd-toggle="1">查看明细</button>
    </div>
    <div class="wb-rd-summary">
      <span class="wb-rd-score">${esc(d.scorePrev == null ? "-" : d.scorePrev)} → ${esc(d.scoreNow == null ? "-" : d.scoreNow)} 分</span>
      　等级 ${esc(d.gradePrev || "-")} → ${esc(d.gradeNow || "-")}
      　结论 ${esc(d.auditPrev || "-")} → ${esc(d.auditNow || "-")}
    </div>
    <div class="wb-rd-detail" data-rd-detail="1" hidden>
      ${
        fixed.length
          ? `<div class="wb-rd-group-title ok">已修复（${fixed.length}）</div>${fixed.map((it) => itemHtml(it, "fixed")).join("")}`
          : `<div class="wb-rd-empty">本轮没有已修复的问题。</div>`
      }
      ${added.length ? `<div class="wb-rd-group-title bad">本轮新增（${added.length}）</div>${added.map((it) => itemHtml(it, "added")).join("")}` : ""}
    </div>`;
}

function renderOverviewDims() {
  const r = (state.session && state.session.result) || {};
  const stats = getStats();
  const byDim = stats.byDim || {};
  const activeDim = state.filter.dimension;
  const scores = r.scores || [];
  $("ovDims").innerHTML = scores
    .map((sc) => {
      const id = sc.dimension_id || "";
      const max = Number(sc.max) || 0;
      const val = Number(sc.score) || 0;
      const p = max ? Math.max(0, Math.min(100, (val / max) * 100)) : 0;
      const cnt = byDim[id] ? byDim[id].count : 0;
      return `<button type="button" class="wb-dim${activeDim === id ? " active" : ""}" data-dim="${esc(id)}" title="点击按该维度筛选右侧问题">
        <div class="wb-dim-top">
          <span class="wb-dim-name"><b>${esc(id)}</b> ${esc(sc.dimension || "")}</span>
          <span class="wb-dim-score">${esc(val)}<span class="max"> / ${esc(max)}</span></span>
        </div>
        <div class="wb-dim-bar"><i style="width:${p.toFixed(1)}%"></i></div>
        <div class="wb-dim-sub">${cnt ? cnt + " 条问题" : "无问题"}</div>
      </button>`;
    })
    .join("");
}

function renderOverviewStats() {
  const stats = getStats();
  const val = (state.session && state.session.validationErrors) || [];
  const chips = [
    { cls: "", n: stats.total, label: "问题总数" },
    { cls: "g", n: stats.general, label: "一般问题" },
    { cls: "t", n: stats.tips, label: "提示" },
    { cls: "", n: stats.cells, label: "涉及单元格" },
    { cls: "", n: stats.rows, label: "涉及行" }
  ];
  let html = chips.map((c) => `<span class="wb-stat ${c.cls}"><b>${c.n}</b>${esc(c.label)}</span>`).join("");
  if (val.length) {
    html += `<span class="wb-stat warn" title="${esc(val.join("\n"))}"><b>${val.length}</b>输出校验提示</span>`;
  }
  $("ovStats").innerHTML = html;
}

/* ---------------- grid (left pane) ---------------- */
function colName(i) {
  let s = "";
  let n = i + 1;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}
function parseAddr(addr) {
  const m = /^([A-Z]+)(\d+)$/.exec(String(addr || "").toUpperCase());
  if (!m) return null;
  let c = 0;
  for (const ch of m[1]) c = c * 26 + (ch.charCodeAt(0) - 64);
  return { col: c - 1, row: Number(m[2]) - 1, colName: m[1], rowNum: Number(m[2]) };
}
function parseLocAddr(loc) {
  const s = String(loc || "").replace(/！/g, "!");
  const i = s.lastIndexOf("!");
  const raw = i > 0 ? s.slice(i + 1) : s;
  return raw.trim().toUpperCase();
}
function parseAddrFromLoc(loc) {
  return parseAddr(parseLocAddr(loc));
}
function roleOfHeader(text) {
  const t = String(text || "").replace(/\s+/g, "");
  if (/寻找安全方式|安全的方案|控制措施/.test(t)) return "safety";
  if (/评估风险|有哪些风险/.test(t)) return "risk";
  if (/检查现场/.test(t)) return "check";
  if (/活动次序|活动描述|工种类别/.test(t)) return "activity";
  if (/工具|设备/.test(t)) return "tool";
  if (/对应作业人员|作业人员/.test(t)) return "people";
  if (/承诺/.test(t)) return "promise";
  return "";
}
const ROLE_LABEL = { safety: "安全方式", risk: "风险", check: "检查现场", activity: "活动", tool: "工具", people: "人员", promise: "承诺" };
const ROLE_WIDTH = { activity: 190, tool: 170, check: 190, risk: 220, safety: 320, people: 150, promise: 150 };

function renderGrid(sheetData, issues) {
  if (!sheetData) return;
  const wrap = $("gridWrap");
  const prevLeft = wrap.scrollLeft;
  const prevTop = wrap.scrollTop;

  const cellMap = new Map();
  for (const c of sheetData.cells || []) cellMap.set(String(c.addr).toUpperCase(), c.text == null ? "" : String(c.text));

  // 叠加应用内修改（仅展示与本次审核一致的内容，不改原文件）
  const editedSet = new Set();
  for (const [k, v] of Object.entries(state.overrides || {})) {
    const addr = String(k || "").toUpperCase();
    if (!parseAddr(addr)) continue;
    const val = String(v == null ? "" : v).trim();
    if (val) cellMap.set(addr, val);
    else cellMap.delete(addr);
    editedSet.add(addr);
  }

  const mergeAnchor = new Map();
  const covered = new Set();
  for (const range of sheetData.merges || []) {
    const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(range);
    if (!m) continue;
    const a = parseAddr(m[1] + m[2]);
    const b = parseAddr(m[3] + m[4]);
    if (!a || !b) continue;
    const r1 = Math.min(a.row, b.row);
    const c1 = Math.min(a.col, b.col);
    const r2 = Math.max(a.row, b.row);
    const c2 = Math.max(a.col, b.col);
    mergeAnchor.set(colName(c1) + (r1 + 1), { rowspan: r2 - r1 + 1, colspan: c2 - c1 + 1 });
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        if (r === r1 && c === c1) continue;
        covered.add(colName(c) + (r + 1));
      }
    }
  }

  const issueMap = new Map();
  for (const it of issues || []) {
    const addr = parseLocAddr(it.loc);
    if (!parseAddr(addr)) continue;
    if (!issueMap.has(addr)) issueMap.set(addr, []);
    issueMap.get(addr).push(it);
  }

  let rows = Math.max(1, Number(sheetData.rows) || 0);
  let cols = Math.max(1, Number(sheetData.cols) || 0);
  for (const addr of issueMap.keys()) {
    const a = parseAddr(addr);
    if (!a) continue;
    rows = Math.max(rows, a.row + 1);
    cols = Math.max(cols, a.col + 1);
  }
  for (const addr of editedSet) {
    const a = parseAddr(addr);
    if (!a) continue;
    rows = Math.max(rows, a.row + 1);
    cols = Math.max(cols, a.col + 1);
  }
  rows = Math.min(rows, 600);
  cols = Math.min(cols, 36);

  const headerRow = Number(sheetData.headerRow) || 0;
  const headerTextByCol = new Map();
  if (headerRow) {
    for (const [addr, text] of cellMap) {
      const a = parseAddr(addr);
      if (!a || a.row + 1 !== headerRow) continue;
      const ma = mergeAnchor.get(addr);
      const span = ma ? ma.colspan : 1;
      for (let k = 0; k < span; k++) headerTextByCol.set(a.col + k, text);
    }
  }

  const colRoles = [];
  for (let c = 0; c < cols; c++) colRoles[c] = roleOfHeader(headerTextByCol.get(c));

  let html = `<table class="wb-grid"><colgroup><col style="width:44px">`;
  for (let c = 0; c < cols; c++) {
    const w = ROLE_WIDTH[colRoles[c]] || 170;
    html += `<col style="width:${w}px">`;
  }
  html += `</colgroup><thead><tr><th class="wb-rowhead wb-corner">#</th>`;
  for (let c = 0; c < cols; c++) {
    const role = colRoles[c];
    const title = headerTextByCol.get(c) || "";
    html += `<th class="wb-colhead${role ? " role-" + role : ""}" data-col="${colName(c)}" title="${esc(title)}"><span class="wb-colletter">${colName(c)}</span>${role ? `<span class="wb-colrole">${ROLE_LABEL[role]}</span>` : ""}</th>`;
  }
  html += `</tr></thead><tbody>`;

  for (let r = 0; r < rows; r++) {
    const isHeaderRow = headerRow && r + 1 === headerRow;
    html += `<tr data-row="${r + 1}"${isHeaderRow ? ' class="wb-header-row"' : ""}><th class="wb-rowhead">${r + 1}</th>`;
    for (let c = 0; c < cols; c++) {
      const addr = colName(c) + (r + 1);
      if (covered.has(addr)) continue;
      const ma = mergeAnchor.get(addr);
      const text = cellMap.get(addr) || "";
      const list = issueMap.get(addr) || [];
      let cls = "wb-cell";
      if (list.length) {
        cls += " has-issue";
        cls += list.some((i) => i.severity !== "提示") ? " sev-general-cell" : " sev-tip-cell";
      }
      if (editedSet.has(addr)) cls += " edited-cell";
      let attrs = `class="${cls}" data-addr="${addr}"`;
      if (ma) {
        if (ma.rowspan > 1) attrs += ` rowspan="${ma.rowspan}"`;
        if (ma.colspan > 1) attrs += ` colspan="${ma.colspan}"`;
      }
      if (list.length) {
        attrs += ` title="${esc(list.map((i) => `${i.id} ${i.severity}：${i.current || ""}`).join("\n"))}"`;
      }
      const dot = list.length ? `<span class="wb-cell-dot">${list.length > 1 ? list.length : ""}</span>` : "";
      const editTag = editedSet.has(addr) ? `<span class="wb-cell-edited">已改</span>` : "";
      html += `<td ${attrs}>${dot}${editTag}<div class="wb-cell-text">${esc(text)}</div></td>`;
    }
    html += `</tr>`;
  }
  html += `</tbody></table>`;

  state.grid = { sheetData, issueMap };
  state.issueMap = issueMap;
  wrap.innerHTML = html;
  wrap.scrollLeft = prevLeft;
  wrap.scrollTop = prevTop;
  applyActiveCell(false);
}

/* ---------------- in-app editor (left pane) ---------------- */
const EDIT_ROLE_LABEL = { activity: "活动次序", tool: "工具/设备", check: "检查现场", risk: "评估风险", safety: "安全方式", people: "作业人员", promise: "承诺" };
const EDIT_WIDE_ROLES = { activity: true, tool: true, risk: true, safety: true };

function sameOverrides(a, b) {
  const ka = Object.keys(a || {});
  const kb = Object.keys(b || {});
  if (ka.length !== kb.length) return false;
  for (const k of ka) {
    if (String(a[k] == null ? "" : a[k]) !== String(b[k] == null ? "" : b[k])) return false;
  }
  return true;
}
function fmtClock(ts) {
  if (!ts) return "";
  try {
    return new Date(ts).toLocaleTimeString("zh-CN", { hour12: false });
  } catch {
    return "";
  }
}
function guessLabel(text) {
  const t = String(text || "").trim();
  const m = /^([^：:\n]{1,10})[：:]/.exec(t);
  return m ? m[1].trim() : "";
}
function autoSizeTextarea(ta) {
  if (!ta) return;
  ta.style.height = "auto";
  const h = Math.max(34, Math.min(420, (ta.scrollHeight || 34) + 2));
  ta.style.height = h + "px";
  ta.style.overflowY = ta.scrollHeight > 422 ? "auto" : "hidden";
}
function updateEditorTextareas() {
  const wrap = $("editWrap");
  if (!wrap) return;
  wrap.querySelectorAll("textarea.wb-ef-input").forEach((ta) => autoSizeTextarea(ta));
}

function buildEditorModel(sheetData, overrides) {
  const orig = new Map();
  for (const c of (sheetData && sheetData.cells) || []) orig.set(String(c.addr).toUpperCase(), c.text == null ? "" : String(c.text));
  const ov = overrides || {};
  const hasOv = (addr) => Object.prototype.hasOwnProperty.call(ov, String(addr).toUpperCase());
  const valOf = (addr) => {
    const a = String(addr).toUpperCase();
    if (Object.prototype.hasOwnProperty.call(ov, a)) return String(ov[a] == null ? "" : ov[a]);
    return orig.get(a) || "";
  };

  const mergeAnchor = new Map();
  const covered = new Set();
  for (const range of (sheetData && sheetData.merges) || []) {
    const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(range);
    if (!m) continue;
    const a = parseAddr(m[1] + m[2]);
    const b = parseAddr(m[3] + m[4]);
    if (!a || !b) continue;
    const r1 = Math.min(a.row, b.row);
    const c1 = Math.min(a.col, b.col);
    const r2 = Math.max(a.row, b.row);
    const c2 = Math.max(a.col, b.col);
    const anchorAddr = colName(c1) + (r1 + 1);
    mergeAnchor.set(anchorAddr, { r1: r1 + 1, c1, r2: r2 + 1, c2, rowspan: r2 - r1 + 1, colspan: c2 - c1 + 1 });
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        if (r === r1 && c === c1) continue;
        covered.add(colName(c) + (r + 1));
      }
    }
  }

  const rows = Math.max(1, Number(sheetData && sheetData.fullRows) || Number(sheetData && sheetData.rows) || 1);
  const cols = Math.max(1, Number(sheetData && sheetData.fullCols) || Number(sheetData && sheetData.cols) || 1);
  const headerRow = Number(sheetData && sheetData.headerRow) || 0;

  const headerTextByCol = new Map();
  const colRole = [];
  if (headerRow) {
    for (const [addr, text] of orig) {
      const a = parseAddr(addr);
      if (!a || a.row + 1 !== headerRow) continue;
      const ma = mergeAnchor.get(addr);
      const span = ma ? ma.colspan : 1;
      for (let k = 0; k < span; k++) headerTextByCol.set(a.col + k, text);
    }
    for (let c = 0; c < cols; c++) colRole[c] = roleOfHeader(headerTextByCol.get(c));
  }

  const issueAddrSet = new Set();
  for (const it of state.issues || []) {
    const a = parseLocAddr(it.loc);
    if (parseAddr(a)) issueAddrSet.add(a);
  }

  // 表头区域（表头以上所有有内容的单元格）
  const infoFields = [];
  for (let r = 1; r < (headerRow || 1) && r <= rows; r++) {
    for (let c = 0; c < cols; c++) {
      const addr = colName(c) + r;
      if (covered.has(addr)) continue;
      const text = valOf(addr);
      const hasIssue = issueAddrSet.has(addr);
      if (!String(text).trim() && !hasIssue && !hasOv(addr)) continue;
      const ma = mergeAnchor.get(addr);
      const label = guessLabel(text) || "文本";
      infoFields.push({
        addr,
        label,
        value: text,
        orig: orig.get(addr) || "",
        wide: !!(ma && ma.colspan > 1) || String(text).length > 26 || String(text).includes("\n") || hasIssue
      });
    }
  }

  // 活动区范围：表头之后首个有“活动次序”内容的行，到表尾终止行之前
  let actStart = 0;
  if (headerRow) {
    for (let r = headerRow + 1; r <= rows; r++) {
      const a = "A" + r;
      if (covered.has(a)) continue;
      if (String(orig.get(a) || "").trim() || hasOv(a)) {
        actStart = r;
        break;
      }
    }
  }
  let termRow = rows + 1;
  if (actStart) {
    for (let r = actStart; r <= rows; r++) {
      const raw = valOf("A" + r).replace(/\s+/g, "");
      if (raw.includes("时刻遵守") || raw.includes("是否涉及高风险作业")) {
        termRow = r;
        break;
      }
    }
  }
  const actEnd = actStart ? Math.min(rows, termRow - 1) : 0;

  // 按“活动次序”列合并区把活动行分组
  const groups = [];
  const groupByStart = new Map();
  for (let r = actStart; actStart && r <= actEnd; r++) {
    let startRow = r;
    if (covered.has("A" + r)) {
      for (const [anchorAddr, ma] of mergeAnchor) {
        const a = parseAddr(anchorAddr);
        if (a && a.col === 0 && r >= ma.r1 && r <= ma.r2) {
          startRow = ma.r1;
          break;
        }
      }
    }
    if (!groupByStart.has(startRow)) {
      const grp = { startRow, lastRow: r, rows: [], fields: [] };
      groupByStart.set(startRow, grp);
      groups.push(grp);
    }
    const grp = groupByStart.get(startRow);
    grp.rows.push(r);
    grp.lastRow = r;
  }
  for (const grp of groups) {
    for (const r of grp.rows) {
      for (let c = 0; c < cols; c++) {
        const addr = colName(c) + r;
        if (covered.has(addr)) continue;
        const role = colRole[c] || "";
        const ma = mergeAnchor.get(addr);
        const text = valOf(addr);
        const hasText = !!String(text).trim();
        const hasIssue = issueAddrSet.has(addr);
        const overridden = hasOv(addr);
        // 纵向跨出本组的空白合并单元格不重复展示
        if (ma && ma.rowspan > 1 && ma.r2 > grp.lastRow && !hasText && !hasIssue && !overridden) continue;
        const include = role ? r === grp.startRow || hasText || hasIssue || overridden : hasText || hasIssue || overridden;
        if (!include) continue;
        const wide =
          !!EDIT_WIDE_ROLES[role] ||
          !!(ma && (ma.colspan > 1 || ma.rowspan > 1)) ||
          String(text).length > 26 ||
          String(text).includes("\n");
        grp.fields.push({
          addr,
          label: role ? EDIT_ROLE_LABEL[role] || role : guessLabel(text) || "其他",
          role,
          value: text,
          orig: orig.get(addr) || "",
          wide
        });
      }
    }
    const startAddr = "A" + grp.startRow;
    const startText = valOf(startAddr);
    if (!grp.fields.some((f) => f.addr === startAddr)) {
      grp.fields.unshift({ addr: startAddr, label: EDIT_ROLE_LABEL.activity, role: "activity", value: startText, orig: orig.get(startAddr) || "", wide: true });
    }
    grp.fields.sort((a, b) => {
      const x = parseAddr(a.addr);
      const y = parseAddr(b.addr);
      return x.row - y.row || x.col - y.col;
    });
    grp.startAddr = startAddr;
    grp.title = String(startText || "").trim().replace(/\s+/g, " ") || `活动 ${grp.startRow}`;
  }

  // 表尾区域（终止行及其后，折叠展示）
  const footCells = [];
  for (let r = actStart ? Math.max(actStart, termRow) : rows + 1; r <= rows; r++) {
    for (let c = 0; c < cols; c++) {
      const addr = colName(c) + r;
      if (covered.has(addr)) continue;
      const text = valOf(addr);
      const hasIssue = issueAddrSet.has(addr);
      if (!String(text).trim() && !hasIssue && !hasOv(addr)) continue;
      const ma = mergeAnchor.get(addr);
      const label = guessLabel(text) || (String(text).replace(/\s+/g, " ").slice(0, 10) || "文本");
      footCells.push({
        addr,
        label,
        value: text,
        orig: orig.get(addr) || "",
        wide: !!(ma && ma.colspan > 1) || String(text).length > 26 || String(text).includes("\n") || hasIssue
      });
    }
  }

  return { infoFields, groups, footCells };
}

function editorKeyOf(tab) {
  const s = tab.session || {};
  return [s.id || "", s.updatedAt || s.createdAt || "", (s.rounds && s.rounds.length) || 1].join("|");
}

function setLeftMode(mode) {
  if (!state.session) return;
  state.editorActive = mode === "edit";
  applyLeftMode();
}

function applyLeftMode() {
  const tab = state;
  const hasSession = !!tab.session;
  const edit = !!tab.editorActive && hasSession && !!tab.sheetData;
  const g = $("gridWrap");
  const e = $("editWrap");
  const sw = $("leftModeSwitch");
  const btnDoc = $("btnEditDoc");
  const busy = tab.tabState === "running" || tab.tabState === "queued" || tab.tabState === "preparing";
  if (sw) sw.hidden = !hasSession || busy;
  if (btnDoc) btnDoc.textContent = edit ? "退出修改" : "修改说明书";
  $("leftPaneTitle").textContent = edit ? "修改说明书" : "原文";
  $("btnModeGrid").classList.toggle("active", !edit);
  $("btnModeEdit").classList.toggle("active", edit);
  if (edit) {
    g.hidden = true;
    e.hidden = false;
    const key = editorKeyOf(tab);
    if (tab.editorBuiltKey !== key || !e.querySelector(".wb-et-bar")) {
      tab.editorBuiltKey = key;
      renderEditor();
    } else {
      updateEditorTextareas();
      updateEditorBar();
    }
  } else {
    g.hidden = false;
    e.hidden = true;
    if (hasSession && tab.sheetData) renderGrid(tab.sheetData, tab.issues);
  }
}

function editorFieldHtml(f, issueByAddr) {
  const ov = state.overrides || {};
  const has = Object.prototype.hasOwnProperty.call(ov, f.addr);
  const info = issueByAddr.get(f.addr);
  const cls = ["wb-ef"];
  if (f.wide) cls.push("wide");
  if (info) {
    cls.push("has-issue");
    if (!info.general) cls.push("tip-only");
  }
  if (has) cls.push("edited");
  const flags = [];
  if (info) flags.push(`<span class="wb-ef-flag issue">${info.general ? info.general + " 条问题" : info.tip + " 条提示"}</span>`);
  if (has) flags.push(`<span class="wb-ef-flag edited">已修改</span>`);
  const val = f.value == null ? "" : String(f.value);
  const rows = Math.min(6, Math.max(1, Math.ceil(val.length / 26) + Math.max(0, val.split("\n").length - 1)));
  return `<div class="${cls.join(" ")}" data-addr="${esc(f.addr)}">
    <div class="wb-ef-head">
      <span class="wb-ef-label">${esc(f.label || "文本")}</span>
      <span class="wb-ef-addr">${esc(f.addr)}</span>
      ${flags.join("")}
    </div>
    <textarea class="wb-ef-input" data-addr="${esc(f.addr)}" data-orig="${esc(f.orig == null ? "" : f.orig)}" rows="${rows}" spellcheck="false">${esc(val)}</textarea>
  </div>`;
}

function renderEditor() {
  const tab = state;
  const s = tab.session;
  const wrap = $("editWrap");
  if (!s || !tab.sheetData) {
    wrap.innerHTML = `<div class="wb-placeholder">没有可编辑的原文数据。</div>`;
    return;
  }
  const model = buildEditorModel(tab.sheetData, tab.overrides || {});
  tab.editorModel = model;
  const issueByAddr = new Map();
  for (const it of tab.issues || []) {
    const a = parseLocAddr(it.loc);
    if (!parseAddr(a)) continue;
    const cur = issueByAddr.get(a) || { general: 0, tip: 0 };
    if (it.severity === "提示") cur.tip++;
    else cur.general++;
    issueByAddr.set(a, cur);
  }
  const n = Object.keys(tab.overrides || {}).length;
  const busy = tab.tabState === "running" || tab.tabState === "queued" || tab.tabState === "preparing";
  let html = `<div class="wb-et-bar">
    <div class="wb-et-note">只用文字框展示原文，内容只能由你手动修改；模型建议只读展示，不会自动写入。原 Excel 文件不会被改动，修改仅保存在本次审核记录里。</div>
    <div class="wb-et-actions">
      <span id="etStatus" class="wb-et-status"></span>
      <button id="btnEditReset" class="wb-btn" type="button"${n ? "" : " disabled"}>放弃全部修改</button>
      <button id="btnExportModified" class="wb-btn primary" type="button"${n && !busy ? "" : " disabled"}>导出修改后的 Excel</button>
      <button id="btnExportCommented" class="wb-btn" type="button"${(tab.issues || []).length && !busy ? "" : " disabled"}>导出批注版 Excel</button>
      <button id="btnReauditRun" class="wb-btn primary" type="button"${busy ? " disabled" : ""}>重新审核${!sameOverrides(tab.overrides || {}, tab.reviewedOverrides || {}) && n ? `（${n} 处修改）` : ""}</button>
    </div>
  </div>`;
  if (tab.lastReauditError) html += `<div class="wb-et-error">上次重新审核未完成：${esc(tab.lastReauditError)}</div>`;
  if (model.infoFields.length) {
    html += `<div class="wb-et-section-title">基本信息</div><div class="wb-et-card"><div class="wb-et-grid">${model.infoFields.map((f) => editorFieldHtml(f, issueByAddr)).join("")}</div></div>`;
  }
  html += `<div class="wb-et-section-title">活动步骤（${model.groups.length} 项）</div>`;
  model.groups.forEach((grp, gi) => {
    html += `<div class="wb-et-card" data-group-start="${grp.startRow}">
      <div class="wb-et-card-head">
        <span class="wb-et-card-idx">活动 ${gi + 1}</span>
        <span class="wb-et-card-title" title="${esc(grp.title)}">${esc(grp.title)}</span>
        <span class="wb-et-card-meta">${esc(grp.startAddr)}</span>
      </div>
      <div class="wb-et-grid">${grp.fields.map((f) => editorFieldHtml(f, issueByAddr)).join("")}</div>
    </div>`;
  });
  if (model.footCells.length) {
    html += `<details class="wb-et-foot"${tab.footOpen ? " open" : ""}><summary>表尾 / 勾选与签字区（${model.footCells.length} 项，可展开修改）</summary><div class="wb-et-foot-body"><div class="wb-et-card"><div class="wb-et-grid">${model.footCells.map((f) => editorFieldHtml(f, issueByAddr)).join("")}</div></div></div></details>`;
  }
  wrap.innerHTML = html;
  updateEditorTextareas();
  updateEditorBar();
}

function updateEditorBar() {
  const status = $("etStatus");
  const btn = $("btnReauditRun");
  const reset = $("btnEditReset");
  if (!status || !btn) return;
  const tab = state;
  const n = Object.keys(tab.overrides || {}).length;
  const changed = !sameOverrides(tab.overrides || {}, tab.reviewedOverrides || {});
  const busy = tab.tabState === "running" || tab.tabState === "queued" || tab.tabState === "preparing";
  const rounds = (tab.session && tab.session.rounds) || [];
  btn.disabled = busy;
  btn.textContent = changed ? `重新审核${n ? `（${n} 处修改）` : ""}` : "重新审核";
  if (reset) reset.disabled = !n;
  syncExportModifiedUI(tab);
  let txt = "";
  let cls = "wb-et-status";
  if (tab.editSaveState === "saving") {
    cls += " pending";
    txt = "正在保存草稿…";
  } else if (tab.editSaveState === "error") {
    cls += " err";
    txt = "草稿保存失败，请检查磁盘";
  } else if (changed) {
    cls += " pending";
    txt = n ? `${n} 处修改尚未重新审核` : "当前内容与上轮审核时不同";
    if (tab.editSavedAt) txt += ` · 草稿已保存 ${fmtClock(tab.editSavedAt)}`;
  } else if (rounds.length > 1) {
    txt = `第 ${rounds.length} 轮审核已应用当前修改`;
    if (tab.editSavedAt) txt += ` · 草稿已保存 ${fmtClock(tab.editSavedAt)}`;
  } else if (tab.editSavedAt) {
    txt = `草稿已保存 ${fmtClock(tab.editSavedAt)}`;
  }
  status.className = cls;
  status.textContent = txt;
}

function syncEditedFlag(ef, addr) {
  if (!ef) return;
  const head = ef.querySelector(".wb-ef-head");
  if (!head) return;
  const has = Object.prototype.hasOwnProperty.call(state.overrides || {}, addr);
  ef.classList.toggle("edited", has);
  let flag = head.querySelector(".wb-ef-flag.edited");
  if (has && !flag) {
    flag = document.createElement("span");
    flag.className = "wb-ef-flag edited";
    flag.textContent = "已修改";
    head.appendChild(flag);
  } else if (!has && flag) {
    flag.remove();
  }
}

function onEditorInput(e) {
  const ta = e.target && e.target.closest ? e.target.closest("textarea.wb-ef-input") : null;
  if (!ta) return;
  const tab = state;
  const addr = String(ta.dataset.addr || "").toUpperCase();
  if (!addr) return;
  const orig = ta.dataset.orig == null ? "" : ta.dataset.orig;
  if (!tab.overrides) tab.overrides = {};
  if (ta.value === orig) delete tab.overrides[addr];
  else tab.overrides[addr] = ta.value;
  syncEditedFlag(ta.closest(".wb-ef"), addr);
  autoSizeTextarea(ta);
  updateEditorBar();
  scheduleDraftSave(tab);
}

function onEditorFocusIn(e) {
  const ta = e.target && e.target.closest ? e.target.closest("textarea.wb-ef-input") : null;
  if (!ta || !state.editorActive) return;
  const addr = String(ta.dataset.addr || "").toUpperCase();
  if (!addr) return;
  syncIssueCardForField(addr);
}

function scheduleDraftSave(tab) {
  if (!tab || !tab.session || !tab.session.id) return;
  tab.editSaveState = "saving";
  if (tab === state) updateEditorBar();
  if (tab.editSaveTimer) clearTimeout(tab.editSaveTimer);
  tab.editSaveTimer = setTimeout(() => {
    saveDraftNow(tab);
  }, 700);
}
async function saveDraftNow(tab) {
  if (!tab || !tab.session || !tab.session.id) return;
  tab.editSaveTimer = null;
  const overrides = Object.assign({}, tab.overrides || {});
  try {
    await api.saveReviewDraft(tab.session.id, overrides);
    if (tab.session) tab.session.textOverrides = overrides;
    tab.editSavedAt = Date.now();
    tab.editSaveState = "saved";
  } catch (e) {
    tab.editSaveState = "error";
  }
  if (tab === state) updateEditorBar();
}

async function resetEditorDraft() {
  const tab = state;
  if (!tab.session) return;
  const n = Object.keys(tab.overrides || {}).length;
  if (!n) return;
  const ok = await openConfirm({
    title: "放弃全部修改？",
    desc: `将把 ${n} 处修改恢复为原文内容。原 Excel 文件一直没有改动。`,
    confirmText: "放弃修改"
  });
  if (!ok) return;
  if (tab.editSaveTimer) {
    clearTimeout(tab.editSaveTimer);
    tab.editSaveTimer = null;
  }
  tab.overrides = {};
  tab.lastReauditError = "";
  tab.editorBuiltKey = "";
  tab.editSaveState = "";
  tab.editSavedAt = 0;
  applyLeftMode();
  scheduleDraftSave(tab);
  toast("已恢复为原文内容");
}

function locateIssueInEditor(it, opts) {
  if (!it || !state.session) return;
  const addr = parseLocAddr(it.loc);
  if (!parseAddr(addr)) {
    toast("这条问题没有可定位的单元格位置");
    return;
  }
  if (!state.editorActive) {
    state.editorActive = true;
    applyLeftMode();
  } else if ($("editWrap").hidden) {
    applyLeftMode();
  }
  const wrap = $("editWrap");
  let ef = null;
  try {
    ef = wrap.querySelector(`.wb-ef[data-addr="${addr}"]`);
  } catch {}
  if (!ef) {
    const det = wrap.querySelector("details.wb-et-foot");
    if (det) {
      det.open = true;
      state.footOpen = true;
      try {
        ef = wrap.querySelector(`.wb-ef[data-addr="${addr}"]`);
      } catch {}
    }
  }
  state.activeCell = addr;
  if (!ef) {
    applyActiveCard(false);
    toast(`位置 ${it.loc || addr} 不在可编辑的文字框范围内（可能是表头、合并区或空白行）`);
    return;
  }
  wrap.querySelectorAll(".wb-ef.active-field").forEach((el) => el.classList.remove("active-field"));
  wrap.querySelectorAll(".wb-et-card.active-card").forEach((el) => el.classList.remove("active-card"));
  ef.classList.add("active-field");
  const card = ef.closest(".wb-et-card");
  if (card) card.classList.add("active-card");
  const detail = ef.closest("details");
  if (detail) detail.open = true;
  const ta = ef.querySelector("textarea");
  autoSizeTextarea(ta);
  const r = ef.getBoundingClientRect();
  const wr = wrap.getBoundingClientRect();
  if (r.top < wr.top + 56 || r.bottom > wr.bottom - 12) {
    wrap.scrollTo({ top: Math.max(0, wrap.scrollTop + (r.top - wr.top) - 96), behavior: "smooth" });
  }
  if (ta && !(opts && opts.noFocus)) {
    try {
      ta.focus({ preventScroll: true });
    } catch {
      ta.focus();
    }
  }
}

function enterReauditRunningUI(tab) {
  tab.retryMode = "reaudit";
  tab.tabState = "running";
  tab.queuedAt = 0;
  tab.starting = true;
  tab.runId = null;
  tab.pendingEvents = [];
  tab.cancelRequested = false;
  tab.failed = false;
  tab.stopped = false;
  tab.errorMsg = "";
  tab.lastReauditError = "";
  tab.startTs = Date.now();
  tab.step = 0;
  tab.progressStatus = "准备中…";
  tab.modelAttempts = [];
  tab.modelAttempt = 0;
  tab.modelAttemptEl = null;
  tab.modelCounts = { reasoning: 0, content: 0 };
  tab.modelFirstMs = -1;
  tab.modelAutoScroll = true;
  tab.modelPending = { reasoning: "", content: "" };
  tab.rawText = "";
  tab.reasoningText = "";
  if (tab === state) {
    showView("work");
    resetProgressUI();
    startModelPanel();
    $("modelPanel").hidden = false;
    $("editWrap").hidden = true;
    $("gridWrap").hidden = false;
    $("leftModeSwitch").hidden = true;
    $("leftPaneTitle").textContent = "原文";
    if (tab.sheetData) renderGrid(tab.sheetData, []);
    else $("gridWrap").innerHTML = `<div class="wb-placeholder">正在重新审核…</div>`;
    setupRunningHeader();
    $("progressTitle").textContent = "正在重新审核…";
    startTimer(true);
  }
  renderTabs();
}

async function startReaudit() {
  const tab = state;
  if (!tab || !tab.session || !tab.session.id) return;
  if (tab.tabState === "running" || tab.tabState === "queued" || tab.tabState === "preparing") return;
  if (tab.editSaveTimer) {
    clearTimeout(tab.editSaveTimer);
    tab.editSaveTimer = null;
  }
  const overrides = Object.assign({}, tab.overrides || {});
  const changed = !sameOverrides(overrides, tab.reviewedOverrides || {});
  if (!changed) {
    const ok = await openConfirm({
      title: "没有新的修改，仍要重新审核？",
      desc: "当前内容与上一次审核时完全一致，重新审核会再次调用模型并消耗接口额度。",
      confirmText: "继续重新审核"
    });
    if (!ok) return;
  }
  if (tab.tabState === "running" || tab.tabState === "queued") return;
  enterReauditRunningUI(tab);
  try {
    const r = await api.startReaudit(tab.session.id, overrides);
    if (tab.closed) {
      if (r && r.runId) api.stopReview(r.runId).catch(() => {});
      return;
    }
    if (tab.tabState !== "running") return;
    tab.starting = false;
    tab.runId = r.runId;
    if (tab.cancelRequested) {
      api.stopReview(r.runId).catch(() => {});
      return;
    }
    flushOrphanEvents(tab);
  } catch (e) {
    tab.starting = false;
    finishTabError(tab, errMsg(e));
  }
}

/* ---------------- issues (right pane) ---------------- */
function visibleIssues() {
  const f = state.filter;
  return state.issues.filter((i) => {
    const sevOk =
      f.severity === "all" ? true : f.severity === "tip" ? i.severity === "提示" : i.severity !== "提示";
    const dimOk = !f.dimension || i.dimensionId === f.dimension;
    return sevOk && dimOk;
  });
}

function issueCardHtml(it) {
  const tip = it.severity === "提示";
  const chips = [];
  if (it.dimensionId) {
    chips.push(`<span class="wb-chip dim">${esc(it.dimensionId)}${it.dimensionName ? " " + esc(it.dimensionName) : ""}</span>`);
  }
  if (it.ruleId) chips.push(`<span class="wb-chip rule">${esc(it.ruleId)}</span>`);
  if (it.points) chips.push(`<span class="wb-chip pts">${esc(it.points)} 分</span>`);
  if (it.type) chips.push(`<span class="wb-chip type">${esc(it.type)}</span>`);
  const quote = it.quote
    ? `“${esc(it.quote)}”`
    : `<span class="wb-missing">未找到（该单元格为空或未写）</span>`;
  const suggestion = it.suggestion
    ? esc(it.suggestion)
    : `<span class="wb-missing">（未给出可直接写入的建议，请对照标准要求人工补充）</span>`;
  return `<article class="wb-card ${tip ? "tip" : "general"}" data-issue-id="${esc(it.id)}" data-addr="${esc(parseLocAddr(it.loc))}">
    <div class="wb-card-head">
      <span class="wb-card-id">${esc(it.id)}</span>
      <span class="wb-sev ${tip ? "tip" : "general"}">${esc(it.severity)}</span>
      ${chips.join("")}
      ${state.session ? `<button class="wb-locate-btn" type="button" data-locate-issue="${esc(it.id)}" title="定位到修改说明书的对应文字框">定位到输入框</button>` : ""}
      <button class="wb-copy-btn" type="button" data-copy-issue="${esc(it.id)}" title="复制修改建议">复制建议</button>
    </div>
    <div class="wb-card-loc">位置：<span class="wb-loc">${esc(it.loc || "未定位")}</span></div>
    ${it.ruleDesc && it.ruleDesc !== it.requirement ? `<div class="wb-rule-desc" title="${esc(it.ruleDesc)}">${esc(it.ruleDesc)}</div>` : ""}
    <div class="wb-field"><div class="k">原文</div><div class="v quote">${quote}</div></div>
    <div class="wb-field"><div class="k">问题点</div><div class="v">${esc(it.current || "—")}</div></div>
    ${it.requirement ? `<div class="wb-field"><div class="k">标准要求</div><div class="v">${esc(it.requirement)}</div></div>` : ""}
    <div class="wb-field suggest"><div class="k">修改建议</div><div class="v">${suggestion}</div></div>
  </article>`;
}

function renderFilters() {
  const stats = getStats();
  const f = state.filter;
  const chips = [
    { k: "all", label: `全部 ${state.issues.length}`, active: f.severity === "all" },
    { k: "general", label: `一般问题 ${stats.general}`, active: f.severity === "general" },
    { k: "tip", label: `提示 ${stats.tips}`, active: f.severity === "tip" }
  ];
  let html = chips
    .map((c) => `<button type="button" class="wb-filter-chip${c.active ? " active" : ""}" data-filter-sev="${c.k}">${esc(c.label)}</button>`)
    .join("");
  if (f.dimension) {
    html += `<button type="button" class="wb-filter-chip active dim" data-clear-dim="1" title="清除维度筛选">${esc(f.dimension)} ×</button>`;
  }
  $("issueFilters").innerHTML = html;
}

function renderIssues() {
  const total = state.issues.length;
  const list = visibleIssues();
  $("issueCount").textContent = list.length === total ? `共 ${total} 条` : `显示 ${list.length} / 共 ${total} 条`;
  renderFilters();
  if (!total) {
    $("issueList").innerHTML = `<div class="wb-placeholder ok">未发现问题，或模型没有返回问题清单。</div>`;
  } else if (!list.length) {
    $("issueList").innerHTML = `<div class="wb-placeholder">当前筛选条件下没有问题。<button class="wb-link" type="button" data-clear-filter="1">清除筛选</button></div>`;
  } else {
    $("issueList").innerHTML = list.map(issueCardHtml).join("");
  }
  applyActiveCard(false);
  updateDimActive();
}

function updateDimActive() {
  const box = $("ovDims");
  if (!box) return;
  box.querySelectorAll(".wb-dim").forEach((el) => {
    el.classList.toggle("active", el.dataset.dim === state.filter.dimension);
  });
}

function applyActiveCard(scroll) {
  const box = $("issueList");
  let target = null;
  box.querySelectorAll(".wb-card").forEach((c) => {
    const on = c.dataset.issueId === state.activeIssueId;
    const rel = !on && !!state.activeFieldAddr && c.dataset.addr === state.activeFieldAddr;
    c.classList.toggle("active", on);
    c.classList.toggle("field-related", rel);
    if (on) target = c;
  });
  if (scroll && target) scrollCardIntoView(target);
}
function flashIssueCard(id) {
  const box = $("issueList");
  let card = null;
  try {
    card = box.querySelector(`.wb-card[data-issue-id="${id}"]`);
  } catch {}
  if (!card) return;
  card.classList.remove("flash");
  void card.offsetWidth;
  card.classList.add("flash");
  setTimeout(() => card.classList.remove("flash"), 1800);
}
function syncIssueCardForField(addr) {
  const list = (state.issues || []).filter((it) => parseLocAddr(it.loc) === addr);
  const box = $("issueList");
  if (!list.length) {
    state.activeFieldAddr = "";
    if (state.activeIssueId) {
      state.activeIssueId = "";
      applyActiveCard(false);
    }
    return;
  }
  let target = list.find((i) => i.id === state.activeIssueId) || list[0];
  let hasCard = false;
  try {
    hasCard = !!box.querySelector(`.wb-card[data-issue-id="${target.id}"]`);
  } catch {}
  if (!hasCard) {
    if (state.filter.severity !== "all" || state.filter.dimension) {
      state.filter = { severity: "all", dimension: "" };
      renderIssues();
    }
  }
  state.activeFieldAddr = addr;
  state.activeIssueId = target.id;
  state.activeCell = addr;
  applyActiveCard(true);
  flashIssueCard(target.id);
  applyActiveCell(false);
}

function applyActiveCell(scroll) {
  const wrap = $("gridWrap");
  wrap.querySelectorAll(".wb-cell.active-cell").forEach((td) => td.classList.remove("active-cell"));
  wrap.querySelectorAll("tr.active-row").forEach((tr) => tr.classList.remove("active-row"));
  if (!state.activeCell) return;
  let td = null;
  try {
    td = wrap.querySelector(`td[data-addr="${state.activeCell}"]`);
  } catch {}
  if (!td) return;
  td.classList.add("active-cell");
  const tr = td.closest("tr");
  if (tr) tr.classList.add("active-row");
  if (scroll) scrollCellIntoView(td);
}

function scrollCardIntoView(card) {
  const box = $("issueList");
  if (!box || !card) return;
  const br = box.getBoundingClientRect();
  const cr = card.getBoundingClientRect();
  if (cr.top >= br.top + 6 && cr.bottom <= br.bottom - 6) return;
  box.scrollTo({ top: box.scrollTop + (cr.top - br.top) - 10, behavior: "smooth" });
}

function scrollCellIntoView(td) {
  const wrap = $("gridWrap");
  if (!wrap || !td) return;
  const wr = wrap.getBoundingClientRect();
  const tr = td.getBoundingClientRect();
  const headH = 66;
  const rowW = 44;
  const insideX = tr.left >= wr.left + rowW + 4 && tr.right <= wr.right - 8;
  const insideY = tr.top >= wr.top + headH + 4 && tr.bottom <= wr.bottom - 8;
  if (insideX && insideY) return;
  const nextLeft = insideX
    ? wrap.scrollLeft
    : wrap.scrollLeft + (tr.left - wr.left) - Math.max(60, (wr.width - rowW - Math.min(tr.width, 320)) / 2);
  const nextTop = insideY
    ? wrap.scrollTop
    : wrap.scrollTop + (tr.top - wr.top) - Math.max(60, (wr.height - headH - Math.min(tr.height, 240)) / 2);
  wrap.scrollTo({ left: Math.max(0, nextLeft), top: Math.max(0, nextTop), behavior: "smooth" });
}

function isIssueVisible(it) {
  const f = state.filter;
  const sevOk = f.severity === "all" ? true : f.severity === "tip" ? it.severity === "提示" : it.severity !== "提示";
  return sevOk && (!f.dimension || it.dimensionId === f.dimension);
}

function selectIssue(issue, opts) {
  if (!issue) return;
  state.activeIssueId = issue.id;
  state.activeFieldAddr = "";
  state.activeCell = parseLocAddr(issue.loc);
  applyActiveCard(!(opts && opts.noRightScroll));
  if (state.editorActive) {
    locateIssueInEditor(issue, { noFocus: true });
  } else {
    applyActiveCell(!(opts && opts.noLeftScroll));
  }
}

/* ---------------- copy / export ---------------- */
async function copyText(text, okMsg) {
  try {
    await api.copyText(String(text == null ? "" : text));
    toast(okMsg || "已复制");
  } catch (e) {
    toast("复制失败：" + errMsg(e));
  }
}
function copyIssueSuggestion(id) {
  const it = state.issues.find((x) => x.id === id);
  if (!it) return;
  copyText(it.suggestion || it.current || "", "已复制修改建议");
}
function buildAllIssuesText() {
  const s = state.session;
  const r = (s && s.result) || {};
  const lines = [];
  lines.push("【工作方法说明书审核 · 问题与修改建议清单】");
  if (s) {
    lines.push(`文件：${s.fileName || ""}　工作表：${s.sheet || ""}`);
    lines.push(`总分：${r.total == null ? "-" : r.total} / 100　等级：${r.grade || "-"}　审核结果：${r.audit_result || "-"}`);
    if (r.summary) lines.push(`结论：${r.summary}`);
  }
  lines.push("");
  state.issues.forEach((it, i) => {
    const meta = [];
    if (it.severity) meta.push(it.severity);
    if (it.dimensionId) meta.push(`${it.dimensionId}${it.dimensionName ? " " + it.dimensionName : ""}`);
    if (it.ruleId) meta.push(it.ruleId);
    if (it.points) meta.push(`${it.points}分`);
    lines.push(`${i + 1}. ${it.id || "G-" + String(i + 1).padStart(2, "0")}　[${meta.join(" · ")}]　位置：${it.loc || "未定位"}`);
    lines.push(`   原文：${it.quote ? "“" + it.quote + "”" : "未找到（该单元格为空或未写）"}`);
    lines.push(`   问题点：${it.current || "—"}`);
    if (it.requirement) lines.push(`   标准要求：${it.requirement}`);
    lines.push(`   修改建议：${it.suggestion || "（未给出，请对照标准要求人工补充）"}`);
    lines.push("");
  });
  return lines.join("\n");
}

async function doExport(format) {
  if (!state.session || !state.session.id) return;
  try {
    const out = await api.exportReview(state.session.id, format);
    if (out) toast("已导出：" + out);
  } catch (e) {
    toast("导出失败：" + errMsg(e));
  }
}

async function exportModifiedExcel() {
  const tab = state;
  if (!tab.session || !tab.session.id) return;
  const n = Object.keys(tab.overrides || {}).length;
  if (!n) {
    toast("当前没有修改可导出");
    return;
  }
  if (tab.editSaveTimer) {
    clearTimeout(tab.editSaveTimer);
    tab.editSaveTimer = null;
  }
  try {
    const out = await api.exportModifiedWorkbook(tab.session.id, Object.assign({}, tab.overrides || {}));
    if (out) toast("已导出修改后的 Excel：" + out);
  } catch (e) {
    toast("导出失败：" + errMsg(e));
  }
}

async function exportCommentedExcel() {
  const tab = state;
  if (!tab.session || !tab.session.id) return;
  if (!(tab.issues || []).length) {
    toast("当前没有审核问题可写入批注");
    return;
  }
  try {
    const out = await api.exportCommentedWorkbook(tab.session.id);
    if (out) toast("已导出批注版 Excel：" + out);
  } catch (e) {
    toast("导出失败：" + errMsg(e));
  }
}

/* ---------------- history ---------------- */
function gradePillClass(grade) {
  return "wb-grade-pill g-" + gradeClassOf(grade);
}
async function refreshHistory() {
  try {
    const list = await api.listSessions();
    state.history = Array.isArray(list) ? list : [];
  } catch {
    state.history = [];
  }
  renderHomeRecent();
  if (!$("historyDrawer").hidden) renderHistoryList();
}

function renderHomeRecent() {
  const box = $("homeHistory");
  const list = state.history;
  if (!list.length) {
    box.hidden = true;
    $("homeHistoryList").innerHTML = "";
    $("homeHistoryCount").textContent = "";
    return;
  }
  box.hidden = false;
  $("homeHistoryCount").textContent = "共 " + list.length + " 条";
  $("homeHistoryList").innerHTML = list
    .map((s) => {
      const cls = gradePillClass(s.grade);
      return `<div class="wb-hist-item">
        <button type="button" class="wb-hist-main" data-open-session="${esc(s.id)}">
          <div class="wb-recent-top">
            <span class="wb-recent-file">${esc(s.fileName || s.title || "未命名")}</span>
            <span class="wb-grade-pill ${cls}">${esc(s.grade || "-")}</span>
          </div>
          <div class="wb-recent-meta">${esc(s.sheet ? "工作表：" + s.sheet + "　" : "")}${esc(fmtTime(s.createdAt))}${s.total != null ? "　总分 " + esc(s.total) : ""}${s.issueCount != null ? "　问题 " + esc(s.issueCount) : ""}</div>
          <div class="wb-recent-sum">${esc(s.summary || "")}</div>
        </button>
        <button type="button" class="wb-hist-del" data-del-session="${esc(s.id)}" title="删除这条记录" aria-label="删除这条记录">${TRASH_SVG}</button>
      </div>`;
    })
    .join("");
}

function renderHistoryList() {
  const box = $("historyList");
  if (!state.history.length) {
    box.innerHTML = `<div class="wb-placeholder">还没有审核记录。上传一份工作方法说明书开始第一次审核。</div>`;
    return;
  }
  box.innerHTML = state.history
    .map((s) => {
      const cls = gradePillClass(s.grade);
      return `<div class="wb-hist-item">
        <button type="button" class="wb-hist-main" data-open-session="${esc(s.id)}">
          <div class="wb-recent-top">
            <span class="wb-recent-file">${esc(s.fileName || s.title || "未命名")}</span>
            <span class="wb-grade-pill ${cls}">${esc(s.grade || "-")}</span>
          </div>
          <div class="wb-recent-meta">${esc(s.sheet ? "工作表：" + s.sheet + "　" : "")}${esc(fmtTime(s.createdAt))}${s.total != null ? "　总分 " + esc(s.total) : ""}${s.issueCount != null ? "　问题 " + esc(s.issueCount) : ""}</div>
          <div class="wb-recent-sum">${esc(s.summary || "")}</div>
        </button>
        <button type="button" class="wb-hist-del" data-del-session="${esc(s.id)}" title="删除这条记录" aria-label="删除这条记录">${TRASH_SVG}</button>
      </div>`;
    })
    .join("");
}

async function openHistory() {
  await refreshHistory();
  renderHistoryList();
  $("historyDrawer").hidden = false;
}
function closeHistory() {
  $("historyDrawer").hidden = true;
}

function applySessionToTab(tab, s) {
  if (tab.timer) {
    clearInterval(tab.timer);
    tab.timer = null;
  }
  if (tab.modelRaf) {
    cancelAnimationFrame(tab.modelRaf);
    tab.modelRaf = 0;
  }
  tab.modelAttemptEl = null;
  tab.kind = "review";
  tab.fileMissing = false;
  tab.homeError = "";
  tab.tabState = "done";
  tab.view = "work";
  tab.filePath = s.filePath || tab.filePath || "";
  tab.fileName = s.fileName || s.title || tab.fileName || "历史记录";
  tab.selectedSheet = s.sheet || (s.sheetData && s.sheetData.name) || "";
  tab.sheetData = s.sheetData || null;
  tab.session = s;
  tab.issues = normalizeIssues(s);
  tab.filter = { severity: "all", dimension: "" };
  tab.activeIssueId = "";
  tab.activeFieldAddr = "";
  tab.activeCell = "";
  tab.runId = null;
  tab.starting = false;
  tab.pendingEvents = [];
  tab.failed = false;
  tab.stopped = false;
  tab.errorMsg = "";
  tab.step = STEPS.length;
  tab.progressStatus = "审核完成";
  tab.rawText = s.rawOutput || "";
  tab.reasoningText = s.reasoningOutput || "";
  if (tab.editSaveTimer) {
    clearTimeout(tab.editSaveTimer);
    tab.editSaveTimer = null;
  }
  tab.overrides = Object.assign({}, s.textOverrides || {});
  tab.reviewedOverrides = Object.assign({}, s.reviewedOverrides || s.textOverrides || {});
  tab.editorActive = false;
  tab.editorBuiltKey = "";
  tab.editorModel = null;
  tab.editSaveState = "";
  tab.editSavedAt = 0;
  tab.footOpen = false;
  tab.lastReauditError = "";
  tab.retryMode = "";
}

async function openSession(id) {
  if (!id) return;
  try {
    const s = await api.getSession(id);
    if (!s || !s.result) throw new Error("审核记录内容为空");
    const existing = shared.tabs.find((t) => t.kind === "review" && t.session && t.session.id === id);
    if (existing) {
      closeHistory();
      if (existing !== state) switchTab(existing.id);
      return;
    }
    let tab = state;
    const reuse = state.view === "home" && state.tabState === "new" && !state.filePath && !state.preparing;
    if (!reuse) {
      if (state.timer) {
        clearInterval(state.timer);
        state.timer = null;
      }
      if (state.modelRaf) {
        cancelAnimationFrame(state.modelRaf);
        state.modelRaf = 0;
      }
      state.modelAttemptEl = null;
      tab = createTabState();
      shared.tabs.push(tab);
      shared.activeId = tab.id;
      state = tab;
      if (window.__wb) window.__wb.state = state;
    }
    applySessionToTab(tab, s);
    closeHistory();
    restoreTabView();
    renderTabs();
    updateModelChip();
  } catch (e) {
    toast("打开记录失败：" + errMsg(e));
  }
}

let confirmResolve = null;
function openConfirm(opts) {
  return new Promise((resolve) => {
    if (confirmResolve) {
      const prev = confirmResolve;
      confirmResolve = null;
      prev(false);
    }
    confirmResolve = resolve;
    $("confirmTitle").textContent = opts.title || "确认操作";
    $("confirmDesc").textContent = opts.desc || "";
    $("confirmOk").textContent = opts.confirmText || "确定";
    $("confirmCancel").textContent = opts.cancelText || "取消";
    const modal = $("confirmModal");
    modal.hidden = false;
    modal.classList.remove("is-open");
    void modal.offsetWidth;
    requestAnimationFrame(() => modal.classList.add("is-open"));
    setTimeout(() => {
      try {
        $("confirmCancel").focus();
      } catch {}
    }, 60);
  });
}
function closeConfirm(result) {
  const modal = $("confirmModal");
  if (!modal || modal.hidden) return;
  modal.classList.remove("is-open");
  const r = confirmResolve;
  confirmResolve = null;
  setTimeout(() => {
    modal.hidden = true;
    if (r) r(!!result);
  }, 150);
}

let exitConfirming = false;
async function requestAppExit() {
  if (exitConfirming) return;
  const confirmExit = cachedSettings
    ? cachedSettings.confirmExit !== false
    : state.settings
      ? state.settings.confirmExit !== false
      : true;
  if (confirmExit) {
    const ok = await openConfirm({
      title: "确认退出应用？",
      desc: "退出后将关闭主窗口，当前正在进行的操作会被中断。",
      confirmText: "退出应用",
      cancelText: "取消"
    });
    if (!ok) return;
  }
  exitConfirming = true;
  try {
    await flushSaveTabs();
  } catch {}
  api.windowCtl("close").catch(() => {
    exitConfirming = false;
  });
}

async function deleteSessionById(id) {
  if (!id) return;
  const ok = await openConfirm({
    title: "删除这条审核记录？",
    desc: "删除后，该条记录的评分、问题清单和模型输出将无法恢复。",
    confirmText: "删除记录"
  });
  if (!ok) return;
  try {
    await api.deleteSession(id);
    await refreshHistory();
    if (state.session && state.session.id === id) resetHome();
    toast("已删除记录");
  } catch (e) {
    toast("删除失败：" + errMsg(e));
  }
}

/* ---------------- 首页模板库 ---------------- */
function templateSizeText(bytes) {
  const n = Number(bytes) || 0;
  if (!n) return "";
  if (n < 1024) return n + " B";
  if (n < 1024 * 1024) return Math.round(n / 1024) + " KB";
  return (n / 1024 / 1024).toFixed(1) + " MB";
}

function renderTemplates() {
  const listEl = $("homeTemplateList");
  if (!listEl) return;
  const hasSizes = Object.keys(templateSizes).length > 0;
  const available = hasSizes ? TEMPLATE_LIBRARY.filter((t) => Object.prototype.hasOwnProperty.call(templateSizes, t.fileName)) : TEMPLATE_LIBRARY;
  const toggle = $("btnTemplatesToggle");
  if (!available.length) {
    listEl.innerHTML = '<div class="wb-tpl-empty">模板文件未找到，请检查安装目录下的 assets/templates。</div>';
    if (toggle) toggle.hidden = true;
    return;
  }
  const visible = templateExpanded ? available : available.slice(0, TEMPLATE_PREVIEW_COUNT);
  listEl.innerHTML = visible
    .map((t) => {
      const size = templateSizeText(templateSizes[t.fileName]);
      const dl = templateDownloaded[t.id];
      const resultHtml = dl
        ? `<div class="wb-tpl-result-row"><span class="wb-tpl-result-text" title="${esc(dl.path)}">已保存：${esc(dl.fileName)}</span><button type="button" class="wb-btn small" data-tpl-open="${esc(t.id)}">打开文件</button><button type="button" class="wb-btn ghost small" data-tpl-reveal="${esc(t.id)}">打开文件夹</button></div>`
        : "";
      return (
        `<article class="wb-tpl-card" data-tpl-card="${esc(t.id)}">` +
        `<div class="wb-tpl-card-top"><span class="wb-tpl-cat">${esc(t.category)}</span><span class="wb-tpl-size">${esc(size || "XLSX")}</span></div>` +
        `<div class="wb-tpl-name">${esc(t.title)}</div>` +
        `<div class="wb-tpl-desc">${esc(t.desc)}</div>` +
        `<div class="wb-tpl-foot"><button type="button" class="wb-btn small accent" data-tpl-download="${esc(t.id)}">下载使用</button></div>` +
        `<div class="wb-tpl-result" data-tpl-result="${esc(t.id)}"${dl ? "" : " hidden"}>${resultHtml}</div>` +
        `</article>`
      );
    })
    .join("");
  if (toggle) {
    toggle.hidden = available.length <= TEMPLATE_PREVIEW_COUNT;
    toggle.textContent = templateExpanded ? "收起" : `查看全部（${available.length}）`;
  }
}

async function initTemplates() {
  try {
    const files = api.templateList ? await api.templateList() : [];
    templateSizes = {};
    (files || []).forEach((f) => {
      if (f && f.fileName) templateSizes[f.fileName] = f.size || 0;
    });
  } catch {
    templateSizes = {};
  }
  renderTemplates();
}

function renderTemplateResult(id) {
  const dl = templateDownloaded[id];
  const box = document.querySelector(`[data-tpl-result="${id}"]`);
  if (!dl || !box) return;
  box.hidden = false;
  box.innerHTML =
    `<div class="wb-tpl-result-row"><span class="wb-tpl-result-text" title="${esc(dl.path)}">已保存：${esc(dl.fileName)}</span>` +
    `<button type="button" class="wb-btn small" data-tpl-open="${esc(id)}">打开文件</button>` +
    `<button type="button" class="wb-btn ghost small" data-tpl-reveal="${esc(id)}">打开文件夹</button></div>`;
}

async function downloadTemplateById(id, btn) {
  const tpl = TEMPLATE_LIBRARY.find((t) => t.id === id);
  if (!tpl || !api.templateDownload) {
    toast("当前版本不支持下载模板");
    return;
  }
  if (btn && btn.disabled) return;
  if (btn) {
    btn.disabled = true;
    btn.textContent = "下载中…";
  }
  try {
    const res = await api.templateDownload(tpl.fileName);
    if (!res || !res.ok) throw new Error("下载失败");
    templateDownloaded[id] = res;
    renderTemplateResult(id);
    toast("已下载到系统「下载」文件夹");
  } catch (err) {
    toast("下载模板失败：" + errMsg(err));
  } finally {
    if (btn) {
      btn.disabled = false;
      btn.textContent = "下载使用";
    }
  }
}

/* ---------------- event wiring ---------------- */
function bindEvents() {
  const setMaxUI = (max) => {
    const b = $("winMax");
    if (!b) return;
    b.classList.toggle("is-max", !!max);
    b.title = max ? "向下还原" : "最大化";
  };
  $("winMin").onclick = () => api.windowCtl("min");
  $("winMax").onclick = () => api.windowCtl("max").then((r) => {
    if (r && typeof r.maximized === "boolean") setMaxUI(r.maximized);
  }).catch(() => {});
  if (api.onMaxState) api.onMaxState(setMaxUI);
  api.windowCtl("state").then((r) => {
    if (r && typeof r.maximized === "boolean") setMaxUI(r.maximized);
  }).catch(() => {});
  $("winClose").onclick = () => {
    const toTray = !cachedSettings || cachedSettings.closeToTray !== false;
    if (toTray) {
      if (api.windowCtl) api.windowCtl("hide").catch(() => {});
    } else {
      requestAppExit();
    }
  };
  if (api.onCloseRequest) api.onCloseRequest(() => requestAppExit());
  if ($("btnCheckUpdate")) {
    $("btnCheckUpdate").onclick = checkUpdateManual;
    $("btnGotoUpdate").onclick = () => {
      if (updateInfo && updateInfo.url && api.openExternalUrl) api.openExternalUrl(updateInfo.url);
    };
    if (api.onUpdateAvailable) {
      api.onUpdateAvailable((info) => {
        if (!info || !info.latest) return;
        const notes = info.notes ? "（" + String(info.notes).replace(/\s+/g, " ").slice(0, 60) + "）" : "";
        setUpdateStatus("发现新版本 v" + info.latest + "，当前 v" + (info.current || "") + notes, "new", info.url || "");
        toast("发现新版本 v" + info.latest + "，可在「设置 → 关于」查看并下载");
      });
    }
  }
  if ($("btnCheckContent")) {
    $("btnCheckContent").onclick = contentUpdateManual;
    if (api.onContentUpdated) {
      api.onContentUpdated((info) => {
        if (!info) return;
        const parts = [];
        if (info.knowledge && info.knowledge.updated) parts.push("知识库已更新 " + info.knowledge.updated + " 个文件");
        if (info.templates && info.templates.updated) parts.push("模板库已更新 " + info.templates.updated + " 个文件");
        if (!parts.length) return;
        setContentStatus(parts.join("，") + "（版本 " + ((info.knowledge && info.knowledge.version) || (info.templates && info.templates.version) || "-") + "）", "new");
        toast(parts.join("，"));
        if (info.templates && info.templates.updated) initTemplates();
      });
    }
  }
  $("btnHistory").onclick = openHistory;
  $("btnCloseHistory").onclick = closeHistory;
  $("confirmCancel").onclick = () => closeConfirm(false);
  $("confirmOk").onclick = () => closeConfirm(true);
  $("confirmModal").addEventListener("click", (e) => {
    if (e.target === $("confirmModal")) closeConfirm(false);
  });
  $("historyDrawer").addEventListener("click", (e) => {
    if (e.target === $("historyDrawer")) closeHistory();
  });
  $("historyList").addEventListener("click", (e) => {
    const del = e.target.closest("[data-del-session]");
    if (del) {
      e.stopPropagation();
      deleteSessionById(del.dataset.delSession);
      return;
    }
    const open = e.target.closest("[data-open-session]");
    if (open) openSession(open.dataset.openSession);
  });
  $("homeHistoryList").addEventListener("click", (e) => {
    const del = e.target.closest("[data-del-session]");
    if (del) {
      e.stopPropagation();
      deleteSessionById(del.dataset.delSession);
      return;
    }
    const open = e.target.closest("[data-open-session]");
    if (open) openSession(open.dataset.openSession);
  });

  $("btnPickFile").onclick = (e) => {
    e.stopPropagation();
    chooseFile();
  };
  const btnMissingReselect = $("btnMissingReselect");
  if (btnMissingReselect) btnMissingReselect.onclick = () => chooseFile();
  const btnMissingClose = $("btnMissingClose");
  if (btnMissingClose) btnMissingClose.onclick = () => closeTab(state.id);
  const homeStdForm = $("homeStdForm");
  if (homeStdForm) {
    homeStdForm.addEventListener("submit", (e) => {
      e.preventDefault();
      const input = $("homeStdInput");
      const q = input ? input.value.trim() : "";
      if (input) input.value = "";
      openStandards(q);
    });
  }
  const homeModelBarEl = $("homeModelBar");
  if (homeModelBarEl) {
    homeModelBarEl.addEventListener("click", (e) => {
      e.stopPropagation();
    });
  }
  const homeViewEl = $("homeView");
  if (homeViewEl) {
    homeViewEl.addEventListener("click", (e) => {
      const link = e.target.closest("[data-home-link]");
      if (!link) return;
      const key = link.dataset.homeLink;
      const meta = HOME_QUICK_LINKS.find((x) => x.key === key);
      if (meta && !meta.feedRules) openProviderTab(key, { url: meta.url, name: meta.name });
      else openProviderTab(key);
    });
  }
  const homeEngines = $("homeSearchEngines");
  if (homeEngines) {
    homeEngines.addEventListener("click", (e) => {
      const btn = e.target.closest("[data-home-engine]");
      if (!btn) return;
      const key = btn.dataset.homeEngine;
      if (!HOME_SEARCH_ENGINES[key]) return;
      homeSearchEngine = key;
      homeEngines.querySelectorAll("[data-home-engine]").forEach((x) => x.classList.toggle("active", x === btn));
    });
  }
  const homeSearchForm = $("homeSearchForm");
  if (homeSearchForm) {
    homeSearchForm.addEventListener("submit", (e) => {
      e.preventDefault();
      const input = $("homeSearchInput");
      const q = String((input && input.value) || "").trim();
      if (!q) {
        if (input) input.focus();
        return;
      }
      const eng = HOME_SEARCH_ENGINES[homeSearchEngine] || HOME_SEARCH_ENGINES.bing;
      openProviderTab(homeSearchEngine, { url: eng.query(q), name: eng.name + " 搜索", newTab: true });
      if (input) input.value = "";
    });
  }
  const homeTemplates = $("homeTemplates");
  if (homeTemplates) {
    homeTemplates.addEventListener("click", (e) => {
      const dl = e.target.closest("[data-tpl-download]");
      if (dl) {
        downloadTemplateById(dl.dataset.tplDownload, dl);
        return;
      }
      const open = e.target.closest("[data-tpl-open]");
      if (open) {
        const d = templateDownloaded[open.dataset.tplOpen];
        if (d && api.openFile) {
          api
            .openFile(d.path)
            .then((r) => {
              if (r && r.ok === false) toast("打开文件失败：" + (r.error || ""));
            })
            .catch((err) => toast("打开文件失败：" + errMsg(err)));
        }
        return;
      }
      const reveal = e.target.closest("[data-tpl-reveal]");
      if (reveal) {
        const d = templateDownloaded[reveal.dataset.tplReveal];
        if (d && api.openArtifact) api.openArtifact(d.path).catch(() => {});
      }
    });
  }
  const tplToggle = $("btnTemplatesToggle");
  if (tplToggle) {
    tplToggle.onclick = () => {
      templateExpanded = !templateExpanded;
      renderTemplates();
    };
  }
  $("dropZone").onclick = () => chooseFile();
  $("btnChangeFile").onclick = resetHome;
  $("sheetList").addEventListener("click", (e) => {
    const item = e.target.closest(".wb-sheet-item");
    if (!item) return;
    state.selectedSheet = item.dataset.sheet;
    renderSheetList();
  });
  $("btnStart").onclick = startAudit;
  $("btnNewTab").onclick = openNewTab;
  $("wbTabs").addEventListener("click", (e) => {
    const close = e.target.closest("[data-close-tab]");
    if (close) {
      e.stopPropagation();
      closeTab(close.dataset.closeTab);
      return;
    }
    const tab = e.target.closest("[data-tab-id]");
    if (tab) switchTab(tab.dataset.tabId);
  });

  $("btnStopReview").onclick = stopAudit;
  $("btnProgressBack").onclick = () => {
    stopTimer();
    state.runId = null;
    state.starting = false;
    state.pendingEvents = [];
    state.failed = false;
    state.stopped = false;
    state.errorMsg = "";
    resetModelPanel();
    state.tabState = state.filePath ? "ready" : "new";
    showView("home");
    renderHomeUIFromState();
    renderTabs();
    refreshHistory();
  };
  $("btnProgressRetry").onclick = () => startAudit();

  const editBtn = $("btnEditDoc");
  if (editBtn) editBtn.onclick = () => setLeftMode(state.editorActive ? "grid" : "edit");
  $("btnModeGrid").onclick = () => setLeftMode("grid");
  $("btnModeEdit").onclick = () => setLeftMode("edit");
  $("roundDiff").addEventListener("click", (e) => {
    const btn = e.target.closest("[data-rd-toggle]");
    if (!btn) return;
    const detail = $("roundDiff").querySelector("[data-rd-detail]");
    if (!detail) return;
    detail.hidden = !detail.hidden;
    btn.textContent = detail.hidden ? "查看明细" : "收起明细";
  });
  $("editWrap").addEventListener("click", (e) => {
    if (e.target.closest("#btnEditReset")) {
      resetEditorDraft();
      return;
    }
    if (e.target.closest("#btnReauditRun")) {
      startReaudit();
      return;
    }
    if (e.target.closest("#btnExportModified")) {
      exportModifiedExcel();
      return;
    }
    if (e.target.closest("#btnExportCommented")) {
      exportCommentedExcel();
      return;
    }
  });
  $("editWrap").addEventListener("input", onEditorInput);
  $("editWrap").addEventListener("focusin", onEditorFocusIn);
  $("editWrap").addEventListener(
    "toggle",
    (e) => {
      if (e.target && e.target.matches && e.target.matches("details.wb-et-foot")) state.footOpen = !!e.target.open;
    },
    true
  );
  $("btnExportHtml").onclick = () => doExport("html");
  const exportModTop = $("btnExportModifiedTop");
  if (exportModTop) exportModTop.onclick = () => exportModifiedExcel();
  const exportCmtTop = $("btnExportCommentedTop");
  if (exportCmtTop) exportCmtTop.onclick = () => exportCommentedExcel();
  $("btnCopyAll").onclick = () => copyText(buildAllIssuesText(), "已复制全部问题清单");
  $("btnShowRaw").onclick = () => setModelPanelVisible($("modelPanel").hidden);
  $("btnModelScrollBottom").onclick = () => {
    state.modelAutoScroll = true;
    scrollModelToBottom();
  };
  $("modelOutputBody").addEventListener("scroll", () => {
    const body = $("modelOutputBody");
    state.modelAutoScroll = body.scrollHeight - body.scrollTop - body.clientHeight < 48;
    updateModelScrollBtn();
  });
  $("btnReaudit").onclick = resetHome;

  $("ovDims").addEventListener("click", (e) => {
    const btn = e.target.closest(".wb-dim");
    if (!btn) return;
    const id = btn.dataset.dim;
    state.filter.dimension = state.filter.dimension === id ? "" : id;
    renderIssues();
  });
  $("issueFilters").addEventListener("click", (e) => {
    const sev = e.target.closest("[data-filter-sev]");
    if (sev) {
      state.filter.severity = sev.dataset.filterSev;
      renderIssues();
      return;
    }
    if (e.target.closest("[data-clear-dim]")) {
      state.filter.dimension = "";
      renderIssues();
    }
  });
  $("issueList").addEventListener("click", (e) => {
    const locateBtn = e.target.closest("[data-locate-issue]");
    if (locateBtn) {
      e.stopPropagation();
      const it = state.issues.find((x) => x.id === locateBtn.dataset.locateIssue);
      if (it) {
        state.activeIssueId = it.id;
        state.activeCell = parseLocAddr(it.loc);
        applyActiveCard(false);
        locateIssueInEditor(it, { noFocus: false });
      }
      return;
    }
    const copyBtn = e.target.closest("[data-copy-issue]");
    if (copyBtn) {
      e.stopPropagation();
      copyIssueSuggestion(copyBtn.dataset.copyIssue);
      return;
    }
    if (e.target.closest("[data-clear-filter]")) {
      state.filter = { severity: "all", dimension: "" };
      renderIssues();
      return;
    }
    const card = e.target.closest(".wb-card");
    if (!card) return;
    const it = state.issues.find((x) => x.id === card.dataset.issueId);
    if (it) selectIssue(it, { noRightScroll: true });
  });
  $("gridWrap").addEventListener("click", (e) => {
    const td = e.target.closest("td[data-addr]");
    if (!td) return;
    const addr = td.dataset.addr;
    const list = (state.issueMap && state.issueMap.get(addr)) || [];
    if (!list.length) {
      state.activeIssueId = "";
      state.activeCell = "";
      applyActiveCard(false);
      applyActiveCell(false);
      return;
    }
    let target = list.find((i) => i.id !== state.activeIssueId) || list[0];
    if (!isIssueVisible(target)) {
      state.filter = { severity: "all", dimension: "" };
      renderIssues();
    }
    selectIssue(target, { noLeftScroll: true });
  });

  // 拖拽上传（只响应真实文件拖入，忽略标签页拖动等内部拖拽）
  const isFileDrag = (e) => {
    try {
      return !!(e.dataTransfer && Array.from(e.dataTransfer.types || []).includes("Files"));
    } catch {
      return false;
    }
  };
  document.addEventListener("dragover", (e) => {
    if (!isFileDrag(e)) return;
    if (state.view !== "home" || !$("settingsView").hidden) return;
    e.preventDefault();
    $("dropMask").hidden = false;
  });
  document.addEventListener("dragleave", (e) => {
    if (!isFileDrag(e) && !$("dropMask").hidden) $("dropMask").hidden = true;
    else if (!e.relatedTarget) $("dropMask").hidden = true;
  });
  document.addEventListener("drop", async (e) => {
    if (!isFileDrag(e)) return;
    if (state.view !== "home" || !$("settingsView").hidden) return;
    e.preventDefault();
    $("dropMask").hidden = true;
    const files = e.dataTransfer && e.dataTransfer.files;
    if (!files || !files.length) return;
    const file = files[0];
    const p = api.getPathForFile(file);
    if (!p) {
      showHomeError("无法读取拖入文件的路径，请点击选择文件。");
      return;
    }
    if (!/\.(xlsx|xls)$/i.test(p)) {
      showHomeError("请拖入工作方法说明书 Excel 文件（.xlsx / .xls）。");
      return;
    }
    await loadFile(p);
  });

  document.addEventListener("keydown", (e) => {
    if (state.kind === "standards" && state.view === "standards") {
      const ae = document.activeElement;
      const tag = ae && ae.tagName;
      const si = $("stdSearch");
      if (e.key === "/" && tag !== "INPUT" && tag !== "TEXTAREA") {
        e.preventDefault();
        if (si) si.focus();
        return;
      }
      if (e.key === "Escape" && ae && ae === si) {
        if (si.value) {
          e.preventDefault();
          si.value = "";
          stdState().query = "";
          renderStandardsView();
        } else {
          si.blur();
        }
        return;
      }
    }
    if (e.key !== "Escape") return;
    if (!$("confirmModal").hidden) {
      closeConfirm(false);
    } else if (!$("modelModal").hidden) {
      closeModelModal();
    } else if (!$("customLinkModal").hidden) {
      closeCustomLinkModal();
    } else if (!$("historyDrawer").hidden) {
      closeHistory();
    }
  });

  api.onReviewEvent(handleReviewEvent);
}

/* ---------------- settings ---------------- */
const ICON_CUBE =
  '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linejoin="round"><path d="M12 3.5l7.5 4.3v8.4L12 20.5l-7.5-4.3V7.8Z"/><path d="M12 12.2 4.8 8M12 12.2l7.2-4.2M12 12.2v8.1"/></svg>';

const PROVIDER_PRESETS = [
  { name: "阿里云百炼", baseURL: "https://dashscope.aliyuncs.com/compatible-mode/v1", model: "qwen3.8-flash", color: "#6d4aff", iconImg: "assets/providers/bailian.png" },
  { name: "DeepSeek", baseURL: "https://api.deepseek.com", model: "deepseek-flash", color: "#4d6bfe", iconImg: "assets/providers/deepseek.png" },
  { name: "硅基流动", baseURL: "https://api.siliconflow.cn/v1", model: "deepseek-ai/DeepSeek-V3.2", color: "#6d29f5", iconImg: "assets/providers/siliconflow.png" },
  { name: "火山引擎", baseURL: "https://ark.cn-beijing.volces.com/api/v3", model: "", color: "#1f6feb", iconImg: "assets/providers/volcengine.png" },
  { name: "Kimi", baseURL: "https://api.moonshot.cn/v1", model: "moonshot-v1-8k", color: "#111827", iconImg: "assets/providers/kimi.png" },
  { name: "智谱 BigModel", baseURL: "https://open.bigmodel.cn/api/paas/v4", model: "glm-4", color: "#333333", iconImg: "assets/providers/zhipu.png" },
  { name: "MiniMax", baseURL: "https://api.minimax.chat/v1", model: "abab6.5s-chat", color: "#f43f5e", iconImg: "assets/providers/minimax.png" },
  { name: "OpenRouter", baseURL: "https://openrouter.ai/api/v1", model: "", color: "#111827", iconImg: "assets/providers/openrouter.png" }
];
const PROVIDER_QUICK_LINKS = [
  { key: "deepseek", name: "DeepSeek", desc: "获取 API Key", icon: "assets/providers/deepseek.png" },
  { key: "bailian", name: "阿里云百炼", desc: "获取 API Key", icon: "assets/providers/bailian.png" },
  { key: "volcengine", name: "豆包 · 火山方舟", desc: "获取 API Key", icon: "assets/providers/volcengine.png" },
  { key: "siliconflow", name: "硅基流动", desc: "获取 API Key", icon: "assets/providers/siliconflow.png" },
  { key: "kimi", name: "Kimi", desc: "获取 API Key", icon: "assets/providers/kimi.png" },
  { key: "zhipu", name: "智谱 BigModel", desc: "获取 API Key", icon: "assets/providers/zhipu.png" },
  { key: "minimax", name: "MiniMax", desc: "获取 API Key", icon: "assets/providers/minimax.png" },
  { key: "openrouter", name: "OpenRouter", desc: "获取 API Key", icon: "assets/providers/openrouter.png" }
];
const SETTING_TITLES = { model: "模型接口", prompt: "附加审核要求", misc: "通用", about: "关于", feedback: "支持与反馈" };
const HOME_QUICK_LINKS = [
  { key: "workbuddy", name: "WorkBuddy", url: "https://www.workbuddy.cn/app", feedRules: true },
  { key: "doubao_work", name: "豆包", url: "https://www.doubao.com/", feedRules: true },
  { key: "bing", name: "Bing", url: "https://www.bing.com/" },
  { key: "yandex", name: "Yandex", url: "https://yandex.com/" },
  { key: "google", name: "Google", url: "https://www.google.com/" },
  { key: "dst", name: "DST EHS", url: "https://ehs.ab-inbev.cn/" }
];
const WEB_ICON_DATA = {
  workbuddy: "data:image/svg+xml;base64,PHN2ZyB3aWR0aD0iNDAiIGhlaWdodD0iNDAiIHZpZXdCb3g9IjAgMCA0MCA0MCIgZmlsbD0ibm9uZSIgeG1sbnM9Imh0dHA6Ly93d3cudzMub3JnLzIwMDAvc3ZnIj4KPGcgY2xpcC1wYXRoPSJ1cmwoI2NsaXAwXzU0Ml8zMzcwKSI+CjxyZWN0IHdpZHRoPSI0MCIgaGVpZ2h0PSI0MCIgcng9IjIwIiBmaWxsPSJ1cmwoI3BhaW50MF9saW5lYXJfNTQyXzMzNzApIi8+CjxnIGZpbHRlcj0idXJsKCNmaWx0ZXIwX2ZfNTQyXzMzNzApIj4KPGNpcmNsZSBjeD0iMzEuMzQxMSIgY3k9IjQzLjYxODMiIHI9IjEyLjg3MDQiIGZpbGw9IiNGRkUzNTUiIGZpbGwtb3BhY2l0eT0iMC40OSIgc3R5bGU9ImZpbGw6I0ZGRTM1NTtmaWxsOmNvbG9yKGRpc3BsYXktcDMgMS4wMDAwIDAuODg5MSAwLjMzNDgpO2ZpbGwtb3BhY2l0eTowLjQ5OyIvPgo8L2c+CjxwYXRoIGQ9Ik0yOC41OTMxIDMuMTI3NjJDMjguOTg1MyAyLjc3NTg1IDI5LjAwOTEgMi43NjIyNiAyOS4yOTY4IDIuNzQ0OTlDMjkuNzYyOCAyLjcxMDk2IDMwLjE4OTQgMi45MzQ4OCAzMC45MTYgMy41OTYzNEMzMi42MTMyIDUuMTM4NzUgMzQuOTc2OSA4LjMwOTA0IDM2LjQ0NjIgMTEuMDE2OEwzNy4wMTM4IDEyLjA2ODJMMzcuODE1NiAxMi40NjY4QzM4LjU4OTYgMTIuODU3OSAzOS44NTkzIDEzLjY1OTMgNDAuMzg5OCAxNC4wODk1QzQwLjYyOTcgMTQuMjg3OCA0MC42NjM4IDE0LjI5MjUgNDAuOTEzMyAxNC4xOTU0QzQyLjAzODggMTMuNzU3MiA0My42NTA2IDE0LjMzODIgNDUuMDcyNyAxNS43MDI0QzQ2LjM1MjkgMTYuOTI5NCA0Ny41Nzk0IDE5LjAyNiA0OC4wNDkxIDIwLjc3NTdDNDguMTE3NyAyMS4wNTc0IDQ4LjIwODcgMjEuNjYyOCA0OC4yNDE5IDIyLjExMzRDNDguMzQ5IDIzLjY5NjQgNDcuODQxNCAyNC45NjA4IDQ2Ljg2MzcgMjUuNTMzMUM0Ni42NjQgMjUuNjQ4NCA0Ni42NTA1IDI1LjY3OTUgNDYuNjU2MSAyNi4xNzc0QzQ2LjcwMTEgMjguNTQ4MSA0Ni4wNjIxIDMwLjkxNDQgNDQuNzc4NSAzMy4yMjIxQzQzLjMyOTMgMzUuODEzMyA0MC43NDg5IDM4LjQ5NDUgMzcuMjU2NiA0MS4wMTk5QzM1LjM4MTMgNDIuMzg0NiAzMC45NDQ1IDQ0Ljk3MDEgMjguOTM4MiA0NS44Nzc4QzI0LjEzMjQgNDguMDQxNCAyMC4yNzk0IDQ4Ljg3MDkgMTYuOTMyOSA0OC40NjA5QzE0LjkzNjggNDguMjE5IDEyLjY3NjkgNDcuNDQgMTEuMzQgNDYuNTM1NUMxMC45ODg1IDQ2LjI5MjUgMTAuOTMyNSA0Ni4yNzc0IDEwLjY2MzcgNDYuMzU0M0M5LjIzMjcgNDYuNzY1MSA3LjM1ODY3IDQ1LjkyMDcgNS43NjY1OSA0NC4xNTM1QzUuMTMxNjUgNDMuNDQ3MSA0LjEwNjUgNDEuNzEyNyAzLjc3NDA0IDQwLjc4NDNDMy4wMDU0IDM4LjYxMTggMy4xNTg1MiAzNi42NTA2IDQuMTgyMzYgMzUuNDc5OUM0LjQ0NjcxIDM1LjE3ODUgNC40NTUxMSAzNS4xNjU4IDQuMzk3MzUgMzQuNjU4OUM0LjMwMTk1IDMzLjgyODkgNC4yNTgzNyAzMi42MDA4IDQuMzAxOTIgMzEuODA4TDQuMzM2NjYgMzEuMDY3NEwzLjIyNTAyIDI5LjEwMUMxLjUwMzMgMjYuMDM3NSAwLjQwOTMyNSAyMy40NjQ1IC0wLjAxMjU2MyAyMS40OTkyQy0wLjIzNTIxOSAyMC40MjE4IC0wLjIyMTE5MyAxOS45NDM2IDAuMDUyMjE4NiAxOS41ODk5QzAuMjE4NzEgMTkuMzc2MyAwLjc2NDkyOCAxOS4xNTQ1IDEuNDIzMjIgMTkuMDMyOUMzLjA4MDQxIDE4Ljc0MiA2LjY5NDY2IDE5LjAwNTYgMTAuNzE1NSAxOS43MTU1TDExLjEzMjkgMTkuNzg4TDEyLjA1MTEgMTguOTc2QzEzLjU3NDcgMTcuNjI2NCAxNC41ODcgMTYuODY5NiAxNi40NTMxIDE1LjcwNkMxOC4zOTgxIDE0LjQ4OTEgMjAuNTkyOSAxMy40ODc3IDIzLjA2NDggMTIuNjk1TDIzLjg1NzcgMTIuNDQxNEwyNC4yOTM5IDExLjI5NjRDMjUuODU0NyA3LjE3NjE1IDI3LjQ1MzMgNC4xMzg0NCAyOC41OTMxIDMuMTI3NjJaTTE1LjUxODIgMjQuMjQzQzEzLjc1NDIgMjUuMjYxNSAxMi44NzE4IDI1Ljc3MDYgMTIuMjIzNiAyNi4zNDEzQzkuNTk4OTMgMjguNjUyNiA4LjYxODExIDMyLjMxMzQgOS43MzU0NSAzNS42Mjc0QzEwLjAxMTQgMzYuNDQ1NyAxMC41MjAxIDM3LjMyODMgMTEuNTM4NiAzOS4wOTIzQzEyLjU1NzEgNDAuODU2NCAxMy4wNjcxIDQxLjczODMgMTMuNjM3OCA0Mi4zODY0QzE1Ljk0OTEgNDUuMDExMiAxOS42MTAzIDQ1Ljk5MjkgMjIuOTI0MyA0NC44NzU1QzIzLjc0MjYgNDQuNTk5NSAyNC42MjQ5IDQ0LjA4OTkgMjYuMzg4OCA0My4wNzE0TDM2LjUzNzUgMzcuMjEyMUMzOC4zMDE2IDM2LjE5MzYgMzkuMTg0IDM1LjY4NDUgMzkuODMyMSAzNS4xMTM3QzQyLjQ1NjggMzIuODAyNCA0My40MzczIDI5LjE0MDkgNDIuMzE5OCAyNS44MjY5QzQyLjA0MzggMjUuMDA4NiA0MS41MzQyIDI0LjEyNjQgNDAuNTE1OCAyMi4zNjI0QzM5LjQ5NzMgMjAuNTk4MyAzOC45ODgyIDE5LjcxNTkgMzguNDE3NSAxOS4wNjc4QzM2LjEwNjIgMTYuNDQzMiAzMi40NDU0IDE1LjQ2MjIgMjkuMTMxNCAxNi41Nzk2QzI4LjMxMzEgMTYuODU1NiAyNy40MzEgMTcuMzY1MSAyNS42NjY5IDE4LjM4MzZMMTUuNTE4MiAyNC4yNDNaIiBmaWxsPSJ1cmwoI3BhaW50MV9saW5lYXJfNTQyXzMzNzApIi8+CjxyZWN0IHg9IjE2LjQ5NjEiIHk9IjMxLjMzNDQiIHdpZHRoPSI0LjAwOTA0IiBoZWlnaHQ9IjguMzI2NDYiIHJ4PSIyLjAwNDUyIiB0cmFuc2Zvcm09InJvdGF0ZSgtMzAgMTYuNDk2MSAzMS4zMzQ0KSIgZmlsbD0id2hpdGUiIHN0eWxlPSJmaWxsOndoaXRlO2ZpbGwtb3BhY2l0eToxOyIvPgo8cmVjdCB4PSIyNy4zMTI1IiB5PSIyNS4wODk0IiB3aWR0aD0iNC4wMDkwNCIgaGVpZ2h0PSI4LjMyNjQ2IiByeD0iMi4wMDQ1MiIgdHJhbnNmb3JtPSJyb3RhdGUoLTMwIDI3LjMxMjUgMjUuMDg5NCkiIGZpbGw9IndoaXRlIiBzdHlsZT0iZmlsbDp3aGl0ZTtmaWxsLW9wYWNpdHk6MTsiLz4KPC9nPgo8ZGVmcz4KPGZpbHRlciBpZD0iZmlsdGVyMF9mXzU0Ml8zMzcwIiB4PSI3LjQ3MDMzIiB5PSIxOS43NDc1IiB3aWR0aD0iNDcuNzQyIiBoZWlnaHQ9IjQ3Ljc0MTYiIGZpbHRlclVuaXRzPSJ1c2VyU3BhY2VPblVzZSIgY29sb3ItaW50ZXJwb2xhdGlvbi1maWx0ZXJzPSJzUkdCIj4KPGZlRmxvb2QgZmxvb2Qtb3BhY2l0eT0iMCIgcmVzdWx0PSJCYWNrZ3JvdW5kSW1hZ2VGaXgiLz4KPGZlQmxlbmQgbW9kZT0ibm9ybWFsIiBpbj0iU291cmNlR3JhcGhpYyIgaW4yPSJCYWNrZ3JvdW5kSW1hZ2VGaXgiIHJlc3VsdD0ic2hhcGUiLz4KPGZlR2F1c3NpYW5CbHVyIHN0ZERldmlhdGlvbj0iNS41MDAxOSIgcmVzdWx0PSJlZmZlY3QxX2ZvcmVncm91bmRCbHVyXzU0Ml8zMzcwIi8+CjwvZmlsdGVyPgo8bGluZWFyR3JhZGllbnQgaWQ9InBhaW50MF9saW5lYXJfNTQyXzMzNzAiIHgxPSIyMCIgeTE9IjAiIHgyPSIyMCIgeTI9IjQwIiBncmFkaWVudFVuaXRzPSJ1c2VyU3BhY2VPblVzZSI+CjxzdG9wIHN0b3AtY29sb3I9IiMwRUM4QTkiIHN0eWxlPSJzdG9wLWNvbG9yOiMwRUM4QTk7c3RvcC1jb2xvcjpjb2xvcihkaXNwbGF5LXAzIDAuMDU2NSAwLjc4MzcgMC42NjI1KTtzdG9wLW9wYWNpdHk6MTsiLz4KPHN0b3Agb2Zmc2V0PSIxIiBzdG9wLWNvbG9yPSIjMDFDODg2IiBzdHlsZT0ic3RvcC1jb2xvcjojMDFDODg2O3N0b3AtY29sb3I6Y29sb3IoZGlzcGxheS1wMyAwLjAwMjEgMC43ODU4IDAuNTI0Nik7c3RvcC1vcGFjaXR5OjE7Ii8+CjwvbGluZWFyR3JhZGllbnQ+CjxsaW5lYXJHcmFkaWVudCBpZD0icGFpbnQxX2xpbmVhcl81NDJfMzM3MCIgeDE9IjE0LjY2NDIiIHkxPSIxMS4wNzgzIiB4Mj0iMzMuMzc2MiIgeTI9IjQzLjQ4ODUiIGdyYWRpZW50VW5pdHM9InVzZXJTcGFjZU9uVXNlIj4KPHN0b3Agc3RvcC1jb2xvcj0id2hpdGUiIHN0b3Atb3BhY2l0eT0iMC44IiBzdHlsZT0ic3RvcC1jb2xvcjp3aGl0ZTtzdG9wLW9wYWNpdHk6MC44OyIvPgo8c3RvcCBvZmZzZXQ9IjAuNDM3Njg5IiBzdG9wLWNvbG9yPSJ3aGl0ZSIgc3R5bGU9InN0b3AtY29sb3I6d2hpdGU7c3RvcC1vcGFjaXR5OjE7Ii8+CjwvbGluZWFyR3JhZGllbnQ+CjxjbGlwUGF0aCBpZD0iY2xpcDBfNTQyXzMzNzAiPgo8cmVjdCB3aWR0aD0iNDAiIGhlaWdodD0iNDAiIHJ4PSIyMCIgZmlsbD0id2hpdGUiIHN0eWxlPSJmaWxsOndoaXRlO2ZpbGwtb3BhY2l0eToxOyIvPgo8L2NsaXBQYXRoPgo8L2RlZnM+Cjwvc3ZnPgo=",
  doubao_work: "data:image/png;base64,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"
};
const HOME_SEARCH_ENGINES = {
  bing: { name: "Bing", query: (q) => "https://www.bing.com/search?q=" + encodeURIComponent(q) },
  yandex: { name: "Yandex", query: (q) => "https://yandex.com/search/?text=" + encodeURIComponent(q) },
  google: { name: "Google", query: (q) => "https://www.google.com/search?q=" + encodeURIComponent(q) }
};
const TEMPLATE_LIBRARY = [
  {
    id: "blank",
    fileName: "工作方法说明书空白模板.xlsx",
    title: "工作方法说明书 · 标准空白模板",
    category: "空白模板",
    desc: "温州 SAFE 标准模板，含空白正文页、填写示例页与风险措施库，下载后可直接填写。"
  },
  {
    id: "hotwork",
    fileName: "示例-管道支架焊接与安装（动火作业）.xlsx",
    title: "示例：管道支架焊接与安装",
    category: "动火作业",
    desc: "含动火许可、能量源上锁、氩弧焊与角磨机作业、防火监护与作业监管等完整写法（已脱敏）。"
  },
  {
    id: "height",
    fileName: "示例-车间灯具更换与线槽安装（高处作业）.xlsx",
    title: "示例：车间灯具更换与线槽安装",
    category: "高处作业",
    desc: "含升降车点检、全身式安全带、工具防坠、断电验电上锁挂牌等完整写法（已脱敏）。"
  },
  {
    id: "confined",
    fileName: "示例-污水调节池清淤（有限空间作业）.xlsx",
    title: "示例：污水调节池清淤",
    category: "有限空间作业",
    desc: "含有限空间许可、能量源隔离、强制通风与气体检测、三脚架救援与监护等完整写法（已脱敏）。"
  }
];
const TEMPLATE_PREVIEW_COUNT = 3;
let templateExpanded = false;
let templateSizes = {};
let templateDownloaded = {};
let homeSearchEngine = "bing";
const PENCIL_SVG =
  '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M4 20h4L19 9l-4-4L4 16v4Z"/><path d="m13.5 6.5 4 4"/></svg>';
const TRASH_SVG =
  '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M4 7h16M9 7V5a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2M6.5 7l1 12a1 1 0 0 0 1 .9h7a1 1 0 0 0 1-.9l1-12M10 11v5M14 11v5"/></svg>';

let cachedSettings = null;
let modelDraft = { models: [], activeId: "" };
let editingModelId = null;
let promptSaveTimer = null;
let aboutDataDir = "";
let aboutInfo = null;
const FEEDBACK_EMAIL = "1778148155@qq.com";
const PROJECT_REPO_URL = "https://github.com/ziki-sinner/AI-Reviewer";
const AUTHOR_AVATAR_DATA = "data:image/jpeg;base64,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";
const AUTHOR_PAY_QR_DATA = "data:image/png;base64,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";

function providerNameOf(baseURL) {
  const p = PROVIDER_PRESETS.find((x) => x.baseURL === baseURL);
  if (p) return p.name;
  if (/aliyuncs\.com|dashscope/i.test(String(baseURL || ""))) return "阿里云百炼";
  return "自定义";
}
function activeModelFromSettings(s) {
  if (!s) return null;
  let models = Array.isArray(s.models) ? s.models : [];
  if (!models.length) return { id: "m-default", name: s.model || "默认模型", model: s.model || "", baseURL: s.baseURL || "", apiKey: s.apiKey || "" };
  return models.find((m) => m.id === s.activeModelId) || models[0];
}
function updateModelChip() {
  const btn = $("btnModelChip");
  const m = activeModelFromSettings(state.settings);
  if (btn) {
    if (!m || !m.model) {
      btn.textContent = "未配置模型";
      btn.classList.add("warn");
      btn.title = "尚未配置模型，点击选择或配置";
    } else {
      btn.textContent = "模型：" + (m.name || m.model);
      btn.classList.toggle("warn", !m.apiKey);
      btn.title = !m.apiKey ? "当前模型未填写 API Key，点击选择或配置" : "当前模型：" + (m.name || m.model) + "，点击选择或切换";
    }
  }
  const homeName = $("homeModelName");
  if (homeName) {
    let warn = false;
    if (!m || !m.model) {
      homeName.textContent = "尚未配置";
      warn = true;
    } else {
      const prov = m.provider || providerNameOf(m.baseURL);
      homeName.textContent = (m.name || m.model) + (prov ? " · " + prov : "");
      if (!m.apiKey) {
        homeName.textContent += "（未填写 API Key）";
        warn = true;
      }
    }
    homeName.classList.toggle("warn", warn);
    const homeBar = $("homeModelBar");
    if (homeBar) homeBar.classList.toggle("warn", warn);
  }
}

function renderModelMenu() {
  const menu = $("modelMenu");
  if (!menu) return;
  const s = state.settings || {};
  let models = Array.isArray(s.models) ? s.models : [];
  if (!models.length) {
    const fb = activeModelFromSettings(s);
    models = fb ? [fb] : [];
  }
  const active = activeModelFromSettings(s);
  let html = `<div class="wb-mm-title">选择模型</div>`;
  if (!models.length) {
    html += `<div class="wb-mm-empty">尚未配置模型</div>`;
  } else {
    for (const m of models) {
      const on = !!(active && m.id === active.id);
      const noKey = !m.apiKey;
      const tick = on
        ? `<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"><path d="m5 12.5 4.2 4.2L19 7"/></svg>`
        : "";
      html += `<button type="button" class="wb-mm-item${on ? " active" : ""}" data-model-id="${esc(m.id)}">
        <span class="wb-mm-tick">${tick}</span>
        <span class="wb-mm-info">
          <span class="wb-mm-name">${esc(m.name || m.model || "未命名模型")}${noKey ? `<span class="wb-mm-nokey">未填 Key</span>` : ""}</span>
          <span class="wb-mm-sub">${esc(m.provider || providerNameOf(m.baseURL))} · ${esc(m.model || "未填写模型 ID")}</span>
        </span>
      </button>`;
    }
  }
  html += `<div class="wb-mm-sep"></div>
    <button type="button" class="wb-mm-manage" data-model-manage="1">
      <svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M12 8.5a3.5 3.5 0 1 0 0 7 3.5 3.5 0 0 0 0-7Z"/><path d="M19.4 15a1.7 1.7 0 0 0 .34 1.87l.06.06a2 2 0 1 1-2.83 2.83l-.06-.06a1.7 1.7 0 0 0-1.87-.34 1.7 1.7 0 0 0-1.03 1.56V21a2 2 0 1 1-4 0v-.09A1.7 1.7 0 0 0 8.9 19.3a1.7 1.7 0 0 0-1.87.34l-.06.06a2 2 0 1 1-2.83-2.83l.06-.06A1.7 1.7 0 0 0 4.6 15a1.7 1.7 0 0 0-1.56-1.03H3a2 2 0 1 1 0-4h.09A1.7 1.7 0 0 0 4.7 8.9a1.7 1.7 0 0 0-.34-1.87l-.06-.06a2 2 0 1 1 2.83-2.83l.06.06A1.7 1.7 0 0 0 9 4.6a1.7 1.7 0 0 0 1.03-1.56V3a2 2 0 1 1 4 0v.09A1.7 1.7 0 0 0 15.1 4.7a1.7 1.7 0 0 0 1.87-.34l.06-.06a2 2 0 1 1 2.83 2.83l-.06.06A1.7 1.7 0 0 0 19.4 9c.13.32.34.6.6.82"/></svg>
      <span>配置 / 添加模型…</span>
    </button>`;
  menu.innerHTML = html;
}

function closeModelMenu() {
  const menu = $("modelMenu");
  if (menu) menu.hidden = true;
}

function openModelMenu() {
  const menu = $("modelMenu");
  const btn = $("btnModelChip");
  if (!menu || !btn) return;
  renderModelMenu();
  menu.hidden = false;
  const r = btn.getBoundingClientRect();
  menu.style.top = Math.round(r.bottom + 6) + "px";
  menu.style.right = Math.max(8, Math.round(window.innerWidth - r.right)) + "px";
  menu.style.left = "auto";
}

function toggleModelMenu() {
  const menu = $("modelMenu");
  if (!menu) return;
  if (menu.hidden) openModelMenu();
  else closeModelMenu();
}

async function chooseModelFromMenu(id) {
  const s = state.settings || {};
  const active = activeModelFromSettings(s);
  const list = Array.isArray(s.models) ? s.models : [];
  if (!list.length) {
    closeModelMenu();
    if (active && active.id === id) setModelChipToast();
    return;
  }
  const target = list.find((m) => m.id === id);
  if (!target) return;
  if (active && active.id === id) {
    closeModelMenu();
    return;
  }
  closeModelMenu();
  const patch = {
    models: list.map((m) => ({ ...m })),
    activeModelId: target.id,
    baseURL: target.baseURL || "",
    model: target.model || "",
    apiKey: target.apiKey || ""
  };
  const ok = await persistSettings(patch);
  if (ok) {
    loadModelDraft(cachedSettings);
    const nm = target.name || target.model;
    toast(target.apiKey ? "已切换到模型：" + nm : "已切换到模型：" + nm + "（尚未填写 API Key）");
  }
}

function setModelChipToast() {
  const m = activeModelFromSettings(state.settings);
  if (m && m.model && !m.apiKey) toast("当前模型尚未填写 API Key，可在设置中配置");
}

function loadModelDraft(s) {
  let models = Array.isArray(s.models) ? s.models.map((m) => ({ ...m })) : [];
  if (!models.length) {
    models = [
      {
        id: "m-default",
        name: s.model || "默认模型",
        provider: providerNameOf(s.baseURL || ""),
        model: s.model || "",
        baseURL: s.baseURL || "",
        apiKey: s.apiKey || ""
      }
    ];
  }
  const activeId = s.activeModelId && models.some((m) => m.id === s.activeModelId) ? s.activeModelId : models[0].id;
  modelDraft = { models, activeId };
}
function activeModelDraft() {
  return modelDraft.models.find((m) => m.id === modelDraft.activeId) || modelDraft.models[0] || null;
}
function modelPatch() {
  const a = activeModelDraft() || {};
  return {
    models: modelDraft.models.map((m) => ({ ...m })),
    activeModelId: modelDraft.activeId,
    baseURL: a.baseURL || "",
    model: a.model || "",
    apiKey: a.apiKey || ""
  };
}

function renderModelRows() {
  const box = $("modelRows");
  if (!box) return;
  box.innerHTML = "";
  for (const m of modelDraft.models) {
    const row = h("div", "model-row");
    const nameCell = h("div", "mcol-name");
    const p = PROVIDER_PRESETS.find((x) => x.name === m.provider) || PROVIDER_PRESETS.find((x) => x.baseURL === m.baseURL);
    const ico = h("span", "m-ico");
    if (p && p.iconImg) {
      ico.classList.add("brand-img");
      const img = h("img");
      img.src = p.iconImg;
      img.alt = p.name;
      ico.appendChild(img);
    } else {
      ico.textContent = String(m.name || m.model || "?").trim().slice(0, 1).toUpperCase();
      ico.style.background = "linear-gradient(135deg,#6c9bff,#2f5bd7)";
    }
    nameCell.appendChild(ico);
    nameCell.appendChild(h("span", "m-name", m.name || m.model));
    row.appendChild(nameCell);
    row.appendChild(h("div", "mcol-provider", m.provider || "自定义"));
    const ops = h("div", "mcol-ops");
    const edit = h("button", "op-btn");
    edit.type = "button";
    edit.title = "编辑";
    edit.innerHTML = PENCIL_SVG;
    edit.onclick = () => openModelForm(m, null);
    const del = h("button", "op-btn danger");
    del.type = "button";
    del.title = "删除";
    del.innerHTML = TRASH_SVG;
    del.onclick = () => {
      if (modelDraft.models.length <= 1) {
        toast("至少保留一个模型");
        return;
      }
      modelDraft.models = modelDraft.models.filter((x) => x.id !== m.id);
      if (modelDraft.activeId === m.id) modelDraft.activeId = modelDraft.models[0].id;
      renderModelRows();
      persistSettings(modelPatch());
    };
    const sw = h("label", "switch");
    const cb = h("input");
    cb.type = "checkbox";
    cb.checked = modelDraft.activeId === m.id;
    cb.onchange = () => {
      if (!cb.checked) {
        cb.checked = true;
        toast("至少启用一个模型");
        return;
      }
      modelDraft.activeId = m.id;
      renderModelRows();
      persistSettings(modelPatch());
    };
    sw.appendChild(cb);
    sw.appendChild(h("span", "slider"));
    ops.append(edit, del, sw);
    row.appendChild(ops);
    box.appendChild(row);
  }
}

const PROVIDER_DESC = {
  "阿里云百炼": "通义千问 Qwen",
  "DeepSeek": "V4.1 Flash / Pro",
  "硅基流动": "DeepSeek 等开源模型",
  "火山引擎": "豆包 Doubao",
  "Kimi": "Moonshot 系列",
  "智谱 BigModel": "GLM 系列",
  "MiniMax": "abab 系列",
  "OpenRouter": "海外多模型聚合"
};
function replayStepAnim(el, dir) {
  if (!el) return;
  el.classList.remove("mm-step-in", "mm-step-back");
  void el.offsetWidth;
  el.classList.add(dir === "back" ? "mm-step-back" : "mm-step-in");
}
function openModelModalShell() {
  const modal = $("modelModal");
  modal.hidden = false;
  modal.classList.remove("is-open");
  void modal.offsetWidth;
  requestAnimationFrame(() => modal.classList.add("is-open"));
}
function renderProviderGrid() {
  const grid = $("mmProviders");
  grid.innerHTML = "";
  PROVIDER_PRESETS.forEach((p, idx) => {
    const card = h("button", "mm-prov");
    card.type = "button";
    card.style.setProperty("--i", String(idx));
    const ic = h("span", "mm-prov-ico");
    if (p.iconImg) {
      const img = h("img");
      img.src = p.iconImg;
      img.alt = p.name;
      img.draggable = false;
      ic.appendChild(img);
    } else {
      ic.style.background = p.grad;
      ic.innerHTML = ICON_CUBE;
    }
    card.appendChild(ic);
    const txt = h("span", "mm-prov-txt");
    txt.appendChild(h("span", "mm-prov-name", p.name));
    txt.appendChild(h("span", "mm-prov-desc", PROVIDER_DESC[p.name] || "OpenAI 兼容接口"));
    card.appendChild(txt);
    const ch = h("span", "mm-prov-chev");
    ch.innerHTML =
      '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m9 6 6 6-6 6"/></svg>';
    card.appendChild(ch.firstChild);
    card.onclick = () => openModelForm(null, p);
    grid.appendChild(card);
  });
}
function openModelPicker() {
  editingModelId = null;
  $("mmStepPick").hidden = false;
  $("mmStepForm").hidden = true;
  renderProviderGrid();
  replayStepAnim($("mmStepPick"), "in");
  replayStepAnim($("mmCustom"), "in");
  openModelModalShell();
}
function openModelForm(model, provider) {
  editingModelId = model ? model.id : null;
  $("mmStepPick").hidden = true;
  $("mmStepForm").hidden = false;
  $("mmFormTitle").textContent = model ? "编辑模型" : provider ? "添加 " + provider.name : "自定义模型";
  $("mmName").value = model ? model.name || "" : provider ? provider.name : "";
  $("mmModelId").value = model ? model.model || "" : provider ? provider.model || "" : "";
  $("mmBaseURL").value = model ? model.baseURL || "" : provider ? provider.baseURL : "";
  $("mmKey").value = model ? model.apiKey || "" : "";
  replayStepAnim($("mmStepForm"), "in");
  if ($("modelModal").hidden) openModelModalShell();
  setTimeout(() => $("mmName").focus(), 60);
}
let modalCloseTimer = null;
function closeModelModal() {
  const modal = $("modelModal");
  if (modal.hidden) return;
  modal.classList.remove("is-open");
  clearTimeout(modalCloseTimer);
  modalCloseTimer = setTimeout(() => {
    modal.hidden = true;
  }, 180);
}
function bindModelModal() {
  $("btnAddModel").onclick = openModelPicker;
  $("mmCustom").onclick = () => openModelForm(null, null);
  $("mmClose").onclick = closeModelModal;
  $("mmClose2").onclick = closeModelModal;
  $("mmCancel").onclick = closeModelModal;
  $("mmBack").onclick = () => {
    $("mmStepForm").hidden = true;
    $("mmStepPick").hidden = false;
    replayStepAnim($("mmStepPick"), "back");
  };
  $("modelModal").addEventListener("click", (e) => {
    if (e.target === $("modelModal")) closeModelModal();
  });
  $("mmSave").onclick = async () => {
    const baseURL = $("mmBaseURL").value.trim();
    const modelId = $("mmModelId").value.trim();
    if (!modelId) {
      toast("请填写模型 ID");
      return;
    }
    if (!baseURL || !/^https?:\/\//i.test(baseURL)) {
      toast("Base URL 需以 http:// 或 https:// 开头");
      return;
    }
    const data = {
      name: $("mmName").value.trim() || modelId,
      model: modelId,
      baseURL,
      apiKey: $("mmKey").value.trim(),
      provider: providerNameOf(baseURL)
    };
    if (editingModelId) {
      const idx = modelDraft.models.findIndex((x) => x.id === editingModelId);
      if (idx >= 0) modelDraft.models[idx] = { ...modelDraft.models[idx], ...data };
    } else {
      const id = "m-" + Date.now().toString(36) + Math.random().toString(36).slice(2, 5);
      modelDraft.models.push({ id, ...data });
      modelDraft.activeId = id;
    }
    closeModelModal();
    renderModelRows();
    await persistSettings(modelPatch());
  };
}

let savedFlashTimer = null;
function flashSaved() {
  const el = $("autosaveHint");
  if (!el) return;
  el.textContent = "已自动保存";
  el.classList.remove("saving");
  clearTimeout(savedFlashTimer);
  savedFlashTimer = setTimeout(() => {
    el.textContent = "修改会自动保存";
  }, 1800);
}
async function persistSettings(patch) {
  const el = $("autosaveHint");
  if (el) {
    el.textContent = "正在保存…";
    el.classList.add("saving");
  }
  try {
    cachedSettings = await api.saveSettings(patch);
    state.settings = cachedSettings;
    updateModelChip();
    flashSaved();
    return true;
  } catch (e) {
    if (el) el.textContent = "保存失败";
    toast("保存失败：" + errMsg(e));
    return false;
  }
}

function fillSettingsFields() {
  const s = state.settings || {};
  $("setTemp").value = s.temperature == null ? 0.1 : s.temperature;
  $("setMaxTokens").value = s.maxTokens == null ? 6000 : s.maxTokens;
  const timeoutSec = s.reviewTimeoutSec == null ? 600 : Number(s.reviewTimeoutSec);
  $("setReviewTimeout").value = Math.max(1, Math.round((Number.isFinite(timeoutSec) && timeoutSec > 0 ? timeoutSec : 600) / 60));
  $("setThinking").checked = s.thinking === true;
  const rt = $("setRememberTabs");
  if (rt) rt.checked = s.rememberTabs !== false;
  const ce = $("setConfirmExit");
  if (ce) ce.checked = s.confirmExit !== false;
  const ctt = $("setCloseToTray");
  if (ctt) ctt.value = s.closeToTray === false ? "quit" : "tray";
  const ap = $("setAskAiProvider");
  if (ap) ap.value = s.askAiProvider === "workbuddy" ? "workbuddy" : "doubao_work";
  updateSelAiLabel();
  $("setExtraPrompt").value = s.agentExtraPrompt || "";
}

function setSettingsSection(sec) {
  state.settingsSection = sec;
  document.querySelectorAll(".snav-item[data-sec]").forEach((b) => b.classList.toggle("active", b.dataset.sec === sec));
  document.querySelectorAll(".settings-pane").forEach((p) => {
    p.hidden = p.dataset.pane !== sec;
  });
  $("settingsHeading").textContent = SETTING_TITLES[sec] || "设置";
  if (sec === "about" || sec === "feedback") loadAbout();
  scheduleSaveTabs();
}

async function loadAbout() {
  try {
    const a = await api.getAbout();
    aboutInfo = a;
    aboutDataDir = a.dataDir || "";
    $("aboutVersion").textContent = a.version || "-";
    $("aboutRubric").textContent = a.rubricVersion || "-";
    $("aboutData").textContent = a.dataDir || "-";
  } catch (e) {
    toast("读取应用信息失败：" + errMsg(e));
  }
}

let updateInfo = null;
function setUpdateStatus(text, cls, url) {
  const st = $("updateStatus");
  const go = $("btnGotoUpdate");
  if (st) {
    st.textContent = text || "";
    st.className = "upd-status" + (cls ? " " + cls : "");
  }
  if (go) go.hidden = !url;
  updateInfo = url ? { url } : null;
}
function setContentStatus(text, cls) {
  const st = $("contentStatus");
  if (!st) return;
  st.textContent = text || "";
  st.className = "upd-status" + (cls ? " " + cls : "");
}
async function contentUpdateManual() {
  const btn = $("btnCheckContent");
  if (!api.contentUpdate || (btn && btn.disabled)) return;
  if (btn) {
    btn.disabled = true;
    btn.textContent = "检查中…";
  }
  setContentStatus("正在检查并下载…", "");
  try {
    const r = await api.contentUpdate();
    if (!r || !r.ok) {
      setContentStatus(r && r.configured === false ? "暂时无法检查更新，请稍后再试" : "检查失败：" + ((r && r.message) || "网络异常"), "err");
      return;
    }
    const k = r.knowledge || {};
    const t = r.templates || {};
    const parts = [];
    const errs = [];
    if (k.error) errs.push("知识库失败：" + k.error);
    else if (k.updated) parts.push("知识库已更新 " + k.updated + " 个文件");
    else parts.push("知识库已是最新");
    if (t.error) errs.push("模板库失败：" + t.error);
    else if (t.updated) parts.push("模板库已更新 " + t.updated + " 个文件");
    else parts.push("模板库已是最新");
    const hasUpdate = !!(k.updated || t.updated);
    const text = parts.join("，") + (errs.length ? "；" + errs.join("；") : "");
    setContentStatus(text, errs.length ? "err" : hasUpdate ? "new" : "ok");
    if (hasUpdate) {
      toast(parts.join("，"));
      if (t.updated) initTemplates();
    }
  } catch (e) {
    setContentStatus("检查失败：" + errMsg(e), "err");
  } finally {
    if (btn) {
      btn.disabled = false;
      btn.textContent = "检查内容更新";
    }
  }
}
async function checkUpdateManual() {
  const btn = $("btnCheckUpdate");
  if (!api.checkUpdate || (btn && btn.disabled)) return;
  if (btn) {
    btn.disabled = true;
    btn.textContent = "检查中…";
  }
  setUpdateStatus("正在检查…", "", "");
  try {
    const r = await api.checkUpdate();
    if (!r || !r.ok) {
      const msg = r && r.configured === false ? "暂时无法检查更新，请稍后再试" : "检查失败：" + ((r && r.message) || "网络异常");
      setUpdateStatus(msg, "err", "");
      return;
    }
    if (r.hasUpdate) {
      const notes = r.notes ? "（" + String(r.notes).replace(/\s+/g, " ").slice(0, 80) + "）" : "";
      setUpdateStatus("发现新版本 v" + r.latest + "，当前 v" + r.current + notes, "new", r.url || "");
    } else {
      setUpdateStatus("已是最新版本（v" + r.current + "）", "ok", "");
    }
  } catch (e) {
    setUpdateStatus("检查失败：" + errMsg(e), "err", "");
  } finally {
    if (btn) {
      btn.disabled = false;
      btn.textContent = "检查更新";
    }
  }
}

function buildFeedbackDiag() {
  const s = state.settings || {};
  const m = activeModelFromSettings(s);
  const a = aboutInfo || {};
  const modelText = m && m.model
    ? (m.name || m.model) + "（" + m.model + "）"
    : "未配置";
  const lines = [
    "【工作方法说明书审核 · 诊断信息】",
    "时间：" + new Date().toLocaleString("zh-CN", { hour12: false }),
    "应用版本：" + (a.version || "-"),
    "评分规则版本：" + (a.rubricVersion || "-"),
    "系统：" + (a.os || "-"),
    "Electron " + (a.electron || "-") + " / Chromium " + (a.chrome || "-"),
    "当前模型：" + modelText,
    "接口地址：" + (m && m.baseURL ? m.baseURL : "-"),
    "API Key：" + (m && m.apiKey ? "已填写（不显示）" : "未填写"),
    "深度思考：" + (s.thinking === true ? "开启" : "关闭"),
    "审核超时：" + Math.max(1, Math.round((Number(s.reviewTimeoutSec) > 0 ? Number(s.reviewTimeoutSec) : 600) / 60)) + " 分钟",
    "数据目录：" + (a.dataDir || "-")
  ];
  return lines.join("\n");
}

async function openSettings(sec) {
  const wantSec = SETTING_TITLES[sec] ? sec : "model";
  try {
    const fresh = await api.getSettings();
    cachedSettings = fresh;
    state.settings = fresh;
  } catch (e) {
    toast("读取设置失败：" + errMsg(e));
    return;
  }
  loadModelDraft(cachedSettings);
  renderModelRows();
  fillSettingsFields();
  renderProviderQuickLinks();
  let tab = shared.tabs.find((t) => t.kind === "settings");
  if (!tab) {
    tab = createTabState();
    tab.kind = "settings";
    tab.view = "settings";
    tab.tabState = "settings";
    shared.tabs.push(tab);
  }
  tab.settings = cachedSettings;
  tab.settingsSection = wantSec;
  if (shared.activeId !== tab.id) {
    switchTab(tab.id);
  } else {
    state.settings = cachedSettings;
    showView("settings");
    setSettingsSection(wantSec);
    renderTabs();
  }
  updateModelChip();
  $("autosaveHint").textContent = "修改会自动保存";
}

function closeSettings() {
  closeModelModal();
  const tab = shared.tabs.find((t) => t.kind === "settings");
  if (tab) closeTab(tab.id);
}

function quickOpenMode() {
  return cachedSettings && cachedSettings.quickLinkOpenMode === "window" ? "window" : "tab";
}

function renderProviderQuickLinks() {
  const box = $("providerQuickLinks");
  if (!box) return;
  const mode = quickOpenMode();
  const arrow = `<svg class="pql-out" viewBox="0 0 24 24" width="13" height="13" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M7 17 17 7M9 7h8v8"/></svg>`;
  box.innerHTML =
    `<div class="pql-head">` +
    `<div class="pql-head-text"><span class="pql-title">快捷入口</span><span class="pql-hint">直接去各平台获取 API Key，无需跳出到浏览器</span></div>` +
    `<div class="pql-mode"><span class="pql-mode-label">打开方式</span>` +
    `<div class="pql-seg" id="quickOpenModeSeg" role="group" aria-label="快捷入口打开方式">` +
    `<button type="button" class="pql-seg-btn${mode === "tab" ? " active" : ""}" data-quick-mode="tab" title="在主窗口新标签页打开">主窗口标签页</button>` +
    `<button type="button" class="pql-seg-btn${mode === "window" ? " active" : ""}" data-quick-mode="window" title="在独立窗口中打开">独立窗口</button>` +
    `</div></div></div>` +
    `<div class="pql-grid">` +
    PROVIDER_QUICK_LINKS.map(
      (x) =>
        `<button type="button" class="pql-item" data-provider-link="${esc(x.key)}" title="${mode === "window" ? "在独立窗口打开" : "在主窗口新标签页打开"} ${esc(x.name)}">` +
        `<img class="pql-ico" src="${esc(x.icon)}" alt="" />` +
        `<span class="pql-txt"><span class="pql-name">${esc(x.name)}</span><span class="pql-desc">${esc(x.desc)}</span></span>` +
        arrow +
        `</button>`
    ).join("") +
    `</div>`;
}

function bindSettingsEvents() {
  renderProviderQuickLinks();
  const pql = $("providerQuickLinks");
  if (pql) {
    pql.addEventListener("click", (e) => {
      const modeBtn = e.target.closest ? e.target.closest("[data-quick-mode]") : null;
      if (modeBtn) {
        const mode = modeBtn.dataset.quickMode === "window" ? "window" : "tab";
        if (mode === quickOpenMode()) return;
        persistSettings({ quickLinkOpenMode: mode }).then((ok) => {
          if (!ok) return;
          renderProviderQuickLinks();
          toast(mode === "window" ? "快捷入口将用独立窗口打开" : "快捷入口将在主窗口标签页打开");
        });
        return;
      }
      const btn = e.target.closest ? e.target.closest("[data-provider-link]") : null;
      if (!btn) return;
      openQuickLinkByMode(btn.dataset.providerLink);
    });
  }
  $("btnSettings").onclick = () => openSettings("model");
  $("btnModelChip").onclick = () => toggleModelMenu();
  const homeCfg = $("btnHomeModelConfig");
  if (homeCfg) homeCfg.onclick = (e) => {
    e.stopPropagation();
    openSettings("model");
  };
  const mm = $("modelMenu");
  if (mm) {
    mm.addEventListener("click", (e) => {
      const item = e.target.closest ? e.target.closest("[data-model-id]") : null;
      if (item) {
        chooseModelFromMenu(item.dataset.modelId);
        return;
      }
      if (e.target.closest && e.target.closest("[data-model-manage]")) {
        closeModelMenu();
        openSettings("model");
      }
    });
  }
  document.addEventListener("click", (e) => {
    const menu = $("modelMenu");
    if (!menu || menu.hidden) return;
    const chip = $("btnModelChip");
    if (menu.contains(e.target) || (chip && chip.contains(e.target))) return;
    closeModelMenu();
  });
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape") closeModelMenu();
  });
  if ($("btnCloseSettings")) $("btnCloseSettings").onclick = closeSettings;
  document.querySelectorAll(".snav-item[data-sec]").forEach((btn) => {
    btn.onclick = () => setSettingsSection(btn.dataset.sec);
  });
  $("setTemp").onchange = async () => {
    const ok = await persistSettings({ temperature: Number($("setTemp").value) });
    if (ok) $("setTemp").value = cachedSettings.temperature;
  };
  $("setMaxTokens").onchange = async () => {
    const ok = await persistSettings({ maxTokens: Number($("setMaxTokens").value) });
    if (ok) $("setMaxTokens").value = cachedSettings.maxTokens;
  };
  $("setReviewTimeout").onchange = async () => {
    const mins = Number($("setReviewTimeout").value);
    const sec = Number.isFinite(mins) && mins > 0 ? Math.round(mins * 60) : 600;
    await persistSettings({ reviewTimeoutSec: sec });
    const saved = cachedSettings && cachedSettings.reviewTimeoutSec ? Number(cachedSettings.reviewTimeoutSec) : 600;
    $("setReviewTimeout").value = Math.max(1, Math.round(saved / 60));
  };
  $("setThinking").onchange = () => persistSettings({ thinking: $("setThinking").checked });
  const rt = $("setRememberTabs");
  if (rt) {
    rt.onchange = async () => {
      const on = rt.checked;
      const ok = await persistSettings({ rememberTabs: on });
      if (!ok) {
        rt.checked = !on;
        return;
      }
      rt.checked = cachedSettings.rememberTabs !== false;
      if (on) {
        toast("已开启：退出应用后会记住当前标签页");
        scheduleSaveTabs();
      } else {
        await clearSavedTabs();
        toast("已关闭：退出后不再记住标签页");
      }
    };
  }
  const ctt = $("setCloseToTray");
  if (ctt) {
    ctt.onchange = async () => {
      const toTray = ctt.value !== "quit";
      const ok = await persistSettings({ closeToTray: toTray });
      if (!ok) {
        ctt.value = cachedSettings.closeToTray === false ? "quit" : "tray";
        return;
      }
      ctt.value = cachedSettings.closeToTray === false ? "quit" : "tray";
      toast(toTray ? "关闭窗口时将最小化到托盘" : "关闭窗口时将直接退出应用");
    };
  }
  const ce = $("setConfirmExit");
  if (ce) {
    ce.onchange = async () => {
      const on = ce.checked;
      const ok = await persistSettings({ confirmExit: on });
      if (!ok) {
        ce.checked = !on;
        return;
      }
      ce.checked = cachedSettings.confirmExit !== false;
      toast(on ? "已开启：退出应用前会先提示确认" : "已关闭：点击关闭将直接退出应用");
    };
  }
  const ap = $("setAskAiProvider");
  if (ap) {
    ap.onchange = async () => {
      const val = ap.value === "workbuddy" ? "workbuddy" : "doubao_work";
      const ok = await persistSettings({ askAiProvider: val });
      if (!ok) {
        ap.value = askAiProviderKey();
        return;
      }
      ap.value = askAiProviderKey();
      updateSelAiLabel();
      toast("划词问 AI 默认使用：" + askAiProviderName());
    };
  }
  $("setExtraPrompt").oninput = () => {
    clearTimeout(promptSaveTimer);
    promptSaveTimer = setTimeout(() => {
      persistSettings({ agentExtraPrompt: $("setExtraPrompt").value });
    }, 700);
  };
  $("btnOpenData").onclick = () => api.openDataDir(aboutDataDir || null);
  $("btnCopyMail").onclick = () => copyText(FEEDBACK_EMAIL, "已复制 QQ 邮箱：" + FEEDBACK_EMAIL);
  $("btnCopyDiag").onclick = () => copyText(buildFeedbackDiag(), "已复制诊断信息，请连同问题截图发给作者");
  const btnCopyRepo = $("btnCopyRepo");
  if (btnCopyRepo) btnCopyRepo.onclick = () => copyText(PROJECT_REPO_URL, "已复制项目地址：" + PROJECT_REPO_URL);
  const btnOpenRepo = $("btnOpenRepo");
  if (btnOpenRepo) {
    btnOpenRepo.onclick = () => {
      if (!api.openExternalUrl) {
        toast("当前版本不支持打开外部链接，请手动复制项目地址");
        return;
      }
      api.openExternalUrl(PROJECT_REPO_URL).catch((e) => toast("打开项目地址失败：" + errMsg(e)));
    };
  }
  const btnOpenForum = $("btnOpenForum");
  if (btnOpenForum) btnOpenForum.onclick = () => openQuickLinkByMode("forum");
  const btnOpenPromo = $("btnOpenPromo");
  if (btnOpenPromo) btnOpenPromo.onclick = () => openProviderTab("promo");
  bindModelModal();
}

/* ---------------- 标准查询（审计手册） ---------------- */
const STD_COPY_SVG =
  '<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="8" y="8" width="11" height="11" rx="2"/><path d="M16 8V6a2 2 0 0 0-2-2H6a2 2 0 0 0-2 2v8a2 2 0 0 0 2 2h2"/></svg>';
let stdManual = null;
let stdPromise = null;
let stdLoadError = "";
let stdSearchTimer = null;
const STD_PAGE_SIZE = 60;
const STD_MORE_STEP = 240;

function stdState() {
  if (!state.std) state.std = { query: "", cat: "all", open: new Set() };
  if (!(state.std.open instanceof Set)) state.std.open = new Set(state.std.open || []);
  return state.std;
}
function stdCatName(key) {
  const c = stdManual && stdManual.categories.find((x) => x.key === key);
  return c ? c.name : key;
}
function ensureStdManual(force) {
  if (stdManual && !force) return Promise.resolve(stdManual);
  if (force) { stdManual = null; stdLoadError = ""; }
  if (stdPromise) return stdPromise;
  stdPromise = Promise.resolve()
    .then(() => api.getStandardsManual())
    .then((res) => {
      if (!res || !res.ok) throw new Error((res && res.error) || "无法读取审计手册");
      stdManual = StdCore.parseManual(res.raw);
      stdLoadError = "";
      return stdManual;
    })
    .catch((e) => {
      stdLoadError = errMsg(e);
      throw e;
    })
    .finally(() => { stdPromise = null; });
  return stdPromise;
}
function openStandards(query) {
  let tab = shared.tabs.find((t) => t.kind === "standards");
  if (!tab) {
    tab = createTabState();
    tab.kind = "standards";
    tab.view = "standards";
    tab.tabState = "standards";
    tab.std = { query: "", cat: "all", open: new Set() };
    shared.tabs.push(tab);
  }
  if (!tab.std) tab.std = { query: "", cat: "all", open: new Set() };
  if (!(tab.std.open instanceof Set)) tab.std.open = new Set(tab.std.open || []);
  if (typeof query === "string") tab.std.query = query;
  if (shared.activeId !== tab.id) {
    switchTab(tab.id);
  } else {
    state.view = "standards";
    showView("standards");
    renderStandardsView();
  }
  setTimeout(() => {
    if (state.kind === "standards" && state.view === "standards") {
      const si = $("stdSearch");
      if (si) si.focus();
    }
  }, 60);
}
function renderStandardsView() {
  const view = $("standardsView");
  if (!view) return;
  const st = stdState();
  scheduleSaveTabs();
  const searchEl = $("stdSearch");
  if (searchEl && searchEl.value !== st.query) searchEl.value = st.query;
  const clearBtn = $("stdClear");
  if (clearBtn) clearBtn.hidden = !st.query;

  if (!stdManual) {
    $("stdVersion").textContent = "知识库";
    if (stdLoadError) {
      $("stdCats").innerHTML = "";
      $("stdHot").innerHTML = "";
      $("stdSummary").innerHTML = "";
      $("stdResults").innerHTML = `<div class="std-empty"><div class="std-empty-ico">!</div><div class="std-empty-title">读取知识库失败</div><div class="std-empty-desc">${esc(stdLoadError)}</div><button type="button" class="wb-btn small" data-std-retry="1">重试</button></div>`;
      return;
    }
    $("stdResults").innerHTML = `<div class="std-loading"><span class="wb-spinner"></span><span>正在读取知识库…</span></div>`;
    ensureStdManual()
      .then(() => { if (state.kind === "standards") renderStandardsView(); })
      .catch(() => { if (state.kind === "standards") renderStandardsView(); });
    return;
  }

  const meta = stdManual;
  const verShort = (String(meta.version || "").match(/v[\d.]+/i) || [])[0] || "";
  $("stdVersion").textContent = "知识库" + (verShort ? " · " + verShort : "") + " · 共 " + meta.entries.length + " 条";
  const queryRaw = String(st.query || "");
  const query = queryRaw.trim();
  const matchedAll = StdCore.search(meta.entries, query, "all");
  const counts = { all: matchedAll.length };
  matchedAll.forEach((r) => { counts[r.entry.cat] = (counts[r.entry.cat] || 0) + 1; });

  const catBtnHtml = (c) => `<button type="button" class="std-cat${st.cat === c.key ? " active" : ""}" data-std-cat="${c.key}">
    <span class="std-cat-dot" data-cat="${c.key}"></span>
    <span class="std-cat-name">${esc(c.name)}</span>
    <span class="std-cat-count">${counts[c.key] || 0}</span>
  </button>`;
  let catsHtml = catBtnHtml(meta.categories[0]);
  meta.groups.forEach((g) => {
    catsHtml += `<div class="std-cat-group">${esc(g.title)}</div>`;
    g.keys.forEach((k) => {
      const c = meta.categories.find((x) => x.key === k);
      if (c) catsHtml += catBtnHtml(c);
    });
  });
  $("stdCats").innerHTML = catsHtml;

  $("stdHot").innerHTML =
    `<span class="std-hot-label">常用</span>` +
    meta.hot
      .map((q) => {
        const active = query && q.toLowerCase() === query.toLowerCase();
        return `<button type="button" class="std-hot-chip${active ? " active" : ""}" data-std-hot="${esc(q)}">${esc(q)}</button>`;
      })
      .join("");

  const results = matchedAll.filter((r) => st.cat === "all" || r.entry.cat === st.cat);
  const listKey = query + "|" + st.cat;
  if (st.limitKey !== listKey) { st.limitKey = listKey; st.limit = STD_PAGE_SIZE; }
  const shown = results.slice(0, st.limit || STD_PAGE_SIZE);
  const curCat = meta.categories.find((c) => c.key === st.cat) || meta.categories[0];
  if (!query) {
    $("stdSummary").innerHTML = `<span class="std-sum-cat">${esc(curCat.name)}</span><span class="std-sum-dot">·</span><span class="std-sum-count">共 ${results.length} 条</span>`;
  } else {
    $("stdSummary").innerHTML =
      `<span class="std-sum-q">搜索「${esc(query)}」</span>` +
      (st.cat !== "all" ? `<span class="std-sum-dot">·</span><span class="std-sum-cat">${esc(curCat.name)}</span>` : "") +
      `<span class="std-sum-dot">·</span><span class="std-sum-count">${results.length ? "找到 " + results.length + " 条" : "未找到匹配条款"}</span>`;
  }

  if (!results.length) {
    $("stdResults").innerHTML = `<div class="std-empty">
      <div class="std-empty-ico">?</div>
      <div class="std-empty-title">没有找到相关知识条目</div>
      <div class="std-empty-desc">试试更短的关键词，或清空搜索后按分类浏览。</div>
      <div class="std-empty-actions">
        <button type="button" class="wb-btn small" data-std-empty-clear="1">清空搜索</button>
        ${st.cat !== "all" ? `<button type="button" class="wb-btn small" data-std-cat="all">查看全部条款</button>` : ""}
      </div>
    </div>`;
    return;
  }

  const terms = query ? StdCore.highlightTerms(query) : [];
  const cards = shown
    .map(({ entry: e }) => {
      const hits = terms.length ? StdCore.hitSnippets(e, terms, 2) : [];
      const isSearch = !!query;
      const isShort = (e.plain || "").length <= 240;
      const open = st.open.has(e.id);
      const searchingCls = isSearch && hits.length ? " searching" : "";
      const cls = "std-card" + searchingCls + (open ? " open" : "") + (isShort ? " short" : "");
      const showToggle = isSearch && (!isShort || hits.length > 0);
      const titleHtml = terms.length ? StdCore.highlight(StdCore.esc(e.title), terms) : StdCore.esc(e.title);
      const bodyHtml = terms.length ? StdCore.highlight(e.html, terms) : e.html;
      const hitsHtml = hits.length ? `<div class="std-hits">${hits.map((h) => `<div class="std-hit">${h}</div>`).join("")}</div>` : "";
      const crumb = e.crumb ? `<div class="std-crumb">${esc(e.crumb)}</div>` : "";
      const toggle = showToggle ? `<button type="button" class="std-toggle" data-std-toggle="${e.id}">${open ? "收起" : "展开全文"}</button>` : "";
      return `<article class="${cls}" data-std-id="${e.id}">
        <div class="std-card-top">
          <div class="std-card-titles">
            ${e.code ? `<span class="std-code">${esc(e.code)}</span>` : ""}
            <h3 class="std-title">${titleHtml}</h3>
          </div>
          <div class="std-card-side">
            <span class="std-cat-tag" data-cat="${e.cat}">${esc(stdCatName(e.cat))}</span>
            <button type="button" class="std-copy" data-std-copy="${e.id}" title="复制这条内容">${STD_COPY_SVG}<span>复制</span></button>
          </div>
        </div>
        ${crumb}
        ${hitsHtml}
        <div class="std-body">${bodyHtml}</div>
        ${toggle}
      </article>`;
    })
    .join("");
  const moreHtml =
    results.length > shown.length
      ? `<div class="std-more"><button type="button" class="wb-btn small" data-std-more="1">显示更多（已显示 ${shown.length} / 共 ${results.length} 条）</button></div>`
      : "";
  $("stdResults").innerHTML = `<div class="std-list-inner">${cards}${moreHtml}</div>`;
}
function toggleStdCard(id) {
  if (!id) return;
  const st = stdState();
  const willOpen = !st.open.has(id);
  if (willOpen) st.open.add(id);
  else st.open.delete(id);
  scheduleSaveTabs();
  const cards = document.querySelectorAll("#stdResults .std-card");
  for (const card of cards) {
    if (card.dataset.stdId !== id) continue;
    card.classList.toggle("open", willOpen);
    const btn = card.querySelector("[data-std-toggle]");
    if (btn) btn.textContent = willOpen ? "收起" : "展开全文";
    break;
  }
}
function bindStandardsEvents() {
  const view = $("standardsView");
  if (!view) return;
  const search = $("stdSearch");
  const clear = $("stdClear");
  if (search) {
    search.addEventListener("input", () => {
      if (state.kind !== "standards") return;
      const st = stdState();
      st.query = search.value;
      if (clear) clear.hidden = !search.value;
      clearTimeout(stdSearchTimer);
      stdSearchTimer = setTimeout(() => {
        if (state.kind !== "standards") return;
        renderStandardsView();
        const rr = $("stdResults");
        if (rr) rr.scrollTop = 0;
      }, 90);
    });
  }
  if (clear) {
    clear.addEventListener("mousedown", (e) => {
      e.preventDefault();
    });
    clear.onclick = () => {
      if (state.kind !== "standards") return;
      clearTimeout(stdSearchTimer);
      stdState().query = "";
      if (search) {
        search.value = "";
        search.focus();
      }
      clear.hidden = true;
      renderStandardsView();
      const rr = $("stdResults");
      if (rr) rr.scrollTop = 0;
    };
  }
  view.addEventListener("click", (e) => {
    const target = e.target;
    if (!target || !target.closest) return;
    if (target.closest("#stdReload")) {
      stdManual = null;
      stdLoadError = "";
      renderStandardsView();
      return;
    }
    const catBtn = target.closest("[data-std-cat]");
    if (catBtn) {
      const key = catBtn.dataset.stdCat || "all";
      const st = stdState();
      if (st.cat !== key) {
        st.cat = key;
        st.open.clear();
        renderStandardsView();
        const rr = $("stdResults");
        if (rr) rr.scrollTop = 0;
      }
      return;
    }
    const hotBtn = target.closest("[data-std-hot]");
    if (hotBtn) {
      const st = stdState();
      st.query = hotBtn.dataset.stdHot || "";
      st.cat = "all";
      if (search) {
        search.value = st.query;
        search.focus();
      }
      renderStandardsView();
      const rr = $("stdResults");
      if (rr) rr.scrollTop = 0;
      return;
    }
    if (target.closest("[data-std-more]")) {
      const st = stdState();
      st.limit = (st.limit || STD_PAGE_SIZE) + STD_MORE_STEP;
      renderStandardsView();
      return;
    }
    const toggleBtn = target.closest("[data-std-toggle]");
    if (toggleBtn) {
      toggleStdCard(toggleBtn.dataset.stdToggle);
      return;
    }
    const copyBtn = target.closest("[data-std-copy]");
    if (copyBtn) {
      const e0 = stdManual && stdManual.entries.find((x) => x.id === copyBtn.dataset.stdCopy);
      if (e0) copyText(e0.copy, "已复制知识库条目");
      return;
    }
    if (target.closest("[data-std-retry]")) {
      stdLoadError = "";
      stdManual = null;
      renderStandardsView();
      return;
    }
    if (target.closest("[data-std-empty-clear]")) {
      const st = stdState();
      st.query = "";
      if (search) {
        search.value = "";
        search.focus();
      }
      renderStandardsView();
      return;
    }
  });
}

/* ---------------- 标签页记忆（记住标签页） ---------------- */
let restoringTabs = false;
let tabsSaveTimer = null;

function rememberTabsEnabled() {
  if (cachedSettings) return cachedSettings.rememberTabs !== false;
  if (state.settings) return state.settings.rememberTabs !== false;
  return true;
}

function buildTabsSnapshot() {
  const tabs = [];
  for (const tab of shared.tabs) {
    if (!tab) continue;
    const kind = ["settings", "standards", "web", "convert"].includes(tab.kind) ? tab.kind : "review";
    const item = { id: tab.id, kind };
    if (kind === "settings") {
      item.settingsSection = tab.settingsSection || "model";
    } else if (kind === "convert") {
      item.convert = { cat: (tab.convert && tab.convert.cat) || "temperature" };
    } else if (kind === "standards") {
      const st = tab.std || {};
      const open = st.open instanceof Set ? Array.from(st.open) : Array.isArray(st.open) ? st.open : [];
      item.std = { query: String(st.query || ""), cat: st.cat || "all", open: open.slice(0, 100) };
    } else if (kind === "web") {
      const w = tab.web || {};
      if (!w.key) continue;
      item.web = { key: w.key, name: w.name || "", title: w.title || "", url: w.url || "", feedRules: !!w.feedRules };
    } else {
      item.filePath = tab.filePath || "";
      item.fileName = tab.fileName || (tab.session && tab.session.fileName) || "";
      item.selectedSheet = tab.selectedSheet || "";
      if (tab.tabState === "missing" || tab.fileMissing) {
        item.state = "missing";
      } else if (tab.tabState === "done" && tab.session && tab.session.id) {
        item.state = "done";
        item.sessionId = tab.session.id;
      } else if (tab.filePath) {
        item.state = "file";
      } else {
        item.state = "new";
      }
    }
    tabs.push(item);
  }
  return { version: 1, savedAt: Date.now(), activeTabId: shared.activeId, tabs };
}

function scheduleSaveTabs() {
  if (restoringTabs || !api.saveTabs || !rememberTabsEnabled()) return;
  clearTimeout(tabsSaveTimer);
  tabsSaveTimer = setTimeout(() => {
    tabsSaveTimer = null;
    saveTabsNow();
  }, 300);
}

async function saveTabsNow() {
  if (restoringTabs || !api.saveTabs || !rememberTabsEnabled()) return;
  try {
    await api.saveTabs(buildTabsSnapshot());
  } catch {}
}

async function flushSaveTabs() {
  if (tabsSaveTimer) {
    clearTimeout(tabsSaveTimer);
    tabsSaveTimer = null;
  }
  await saveTabsNow();
}

async function clearSavedTabs() {
  if (tabsSaveTimer) {
    clearTimeout(tabsSaveTimer);
    tabsSaveTimer = null;
  }
  if (!api.saveTabs) return;
  try {
    await api.saveTabs(null);
  } catch {}
}

const WEB_TAB_KEYS = new Set([...HOME_QUICK_LINKS.map((x) => x.key), ...PROVIDER_QUICK_LINKS.map((x) => x.key), "forum", "promo"]);

function webTabMetaFor(key) {
  return (
    HOME_QUICK_LINKS.find((x) => x.key === key) ||
    PROVIDER_QUICK_LINKS.find((x) => x.key === key) ||
    (key === "forum" ? { key: "forum", name: "安全论坛" } : key === "promo" ? { key: "promo", name: "百威温州宣传页" } : null)
  );
}

function assignRestoredId(tab, id, usedIds) {
  const clean = String(id || "");
  if (/^[A-Za-z0-9_-]{3,64}$/.test(clean) && !usedIds.has(clean)) tab.id = clean;
  usedIds.add(tab.id);
}

function markTabMissing(tab, filePath, fileName) {
  tab.filePath = filePath || "";
  tab.fileName = fileName || String(filePath || "").split(/[\\/]/).pop() || "未命名文件";
  tab.sheets = [];
  tab.selectedSheet = "";
  tab.preparing = false;
  tab.homeError = "";
  tab.tabState = "missing";
  tab.fileMissing = true;
  tab.view = "home";
}

async function restoreTabFile(tab, item) {
  const filePath = String(item.filePath || "");
  const fileName = String(item.fileName || "");
  if (!filePath) {
    markTabMissing(tab, "", fileName);
    return;
  }
  let exists = false;
  try {
    const st = await api.statFile(filePath);
    exists = !!(st && st.ok);
  } catch {}
  if (tab.closed) return;
  if (!exists) {
    markTabMissing(tab, filePath, fileName);
    return;
  }
  tab.fileName = fileName || String(filePath).split(/[\\/]/).pop() || filePath;
  await prepareTabFile(tab, filePath, { preferSheet: item.selectedSheet || "" });
}

async function restoreReviewTab(tab, item) {
  if (item.state === "done" && item.sessionId) {
    try {
      const s = await api.getSession(item.sessionId);
      if (s && s.result) {
        if (!tab.closed) applySessionToTab(tab, s);
        return;
      }
    } catch {}
    if (item.filePath) {
      await restoreTabFile(tab, item);
      return;
    }
    if (!tab.closed) markTabMissing(tab, "", item.fileName || tab.fileName);
    return;
  }
  if (item.state === "missing" || item.state === "file") {
    if (item.filePath) {
      await restoreTabFile(tab, item);
      return;
    }
    if (item.state === "missing") {
      markTabMissing(tab, "", item.fileName || "");
      return;
    }
  }
  // 新审核标签：保持空白标签
  tab.tabState = "new";
  tab.view = "home";
  if (item.fileName && !tab.fileName) tab.fileName = item.fileName;
}

async function restoreTabsFromSnapshot() {
  if (!api.loadTabs) return false;
  let snap = null;
  try {
    snap = await api.loadTabs();
  } catch {}
  if (!snap || !Array.isArray(snap.tabs) || !snap.tabs.length) return false;

  restoringTabs = true;
  try {
    const tabs = [];
    const tasks = [];
    const usedIds = new Set();
    const usedWebKeys = new Set();
    const usedCustomUrls = new Set();
    for (const item of snap.tabs) {
      if (!item || typeof item !== "object") continue;
      const kind = ["settings", "standards", "web", "convert"].includes(item.kind) ? item.kind : "review";
      if (kind === "web") {
        const w = item.web || {};
        const key = String(w.key || "");
        const isCustom = key === "custom";
        if (isCustom) {
          if (!/^https?:\/\//i.test(String(w.url || "")) || usedCustomUrls.has(w.url)) continue;
          usedCustomUrls.add(w.url);
        } else {
          if (!key || !WEB_TAB_KEYS.has(key) || usedWebKeys.has(key)) continue;
          usedWebKeys.add(key);
        }
        const meta = webTabMetaFor(key) || { key, name: w.name || "模型平台" };
        const tab = createTabState();
        assignRestoredId(tab, item.id, usedIds);
        tab.kind = "web";
        tab.view = "web";
        tab.tabState = "web";
        tab.web = {
          key,
          name: w.name || meta.name || key,
          title: w.title || w.name || meta.name || key,
          url: w.url || "",
          loading: false,
          pendingLoad: true,
          loaded: false,
          canBack: false,
          canForward: false,
          ready: false,
          error: "",
          feedRules: w.feedRules === true || !!meta.feedRules
        };
        tabs.push(tab);
        continue;
      }
      if (kind === "settings") {
        const tab = createTabState();
        assignRestoredId(tab, item.id, usedIds);
        tab.kind = "settings";
        tab.view = "settings";
        tab.tabState = "settings";
        tab.settingsSection = item.settingsSection || "model";
        tabs.push(tab);
        continue;
      }
      if (kind === "standards") {
        const tab = createTabState();
        assignRestoredId(tab, item.id, usedIds);
        tab.kind = "standards";
        tab.view = "standards";
        tab.tabState = "standards";
        const st = item.std || {};
        tab.std = { query: String(st.query || ""), cat: st.cat || "all", open: new Set(Array.isArray(st.open) ? st.open : []) };
        tabs.push(tab);
        continue;
      }
      if (kind === "convert") {
        const tab = createTabState();
        assignRestoredId(tab, item.id, usedIds);
        tab.kind = "convert";
        tab.view = "convert";
        tab.tabState = "convert";
        tab.convert = { cat: (item.convert && item.convert.cat) || "temperature" };
        tabs.push(tab);
        continue;
      }
      const tab = createTabState();
      assignRestoredId(tab, item.id, usedIds);
      tab.kind = "review";
      tab.filePath = item.filePath || "";
      tab.fileName = item.fileName || "";
      tab.selectedSheet = item.selectedSheet || "";
      tab.tabState = item.state === "done" ? "done" : "preparing";
      tab.view = "home";
      tabs.push(tab);
      tasks.push(
        restoreReviewTab(tab, item).catch(() => {
          if (tab.closed) return;
          markTabMissing(tab, tab.filePath, tab.fileName);
        })
      );
    }
    if (!tabs.length) return false;

    shared.tabs = tabs;
    const active = tabs.find((t) => t.id === snap.activeTabId) || tabs[0];
    state = active;
    shared.activeId = active.id;
    if (window.__wb) {
      window.__wb.state = state;
      window.__wb.shared = shared;
    }
    renderTabs();
    await Promise.all(tasks);
    return true;
  } finally {
    restoringTabs = false;
  }
}

/* ---------------- 自定义快捷网址 ---------------- */
let editingCustomLinkId = "";

function getCustomLinks() {
  const links = cachedSettings && Array.isArray(cachedSettings.customLinks) ? cachedSettings.customLinks : [];
  return links.filter((l) => l && l.id && l.name && /^https?:\/\//i.test(String(l.url || "")));
}
function normalizeLinkUrl(raw) {
  let s = String(raw || "").trim();
  if (!s) return "";
  if (!/^[a-z][a-z0-9+.-]*:\/\//i.test(s)) s = "https://" + s;
  try {
    const u = new URL(s);
    if (u.protocol !== "http:" && u.protocol !== "https:") return "";
    return u.href;
  } catch {
    return "";
  }
}
function linkColorIndex(text) {
  const s = String(text || "");
  let h = 0;
  for (let i = 0; i < s.length; i++) h = (h * 31 + s.charCodeAt(i)) % 997;
  return h % 6;
}
function renderCustomLinks() {
  const box = $("homeCustomLinks");
  if (!box) return;
  const links = getCustomLinks();
  if (!links.length) {
    box.innerHTML = `<div class="wb-custom-empty">还没有自定义网址，点右上角“添加网址”把常用网站放到这里。</div>`;
    return;
  }
  box.innerHTML = links
    .map((l) => {
      const initial = (String(l.name || "?").trim()[0] || "?").toUpperCase();
      const c = linkColorIndex(l.name + l.url);
      return (
        `<div class="wb-custom-chip" data-link-id="${esc(l.id)}">` +
        `<button type="button" class="wb-custom-open" data-cl-open="${esc(l.id)}" title="打开 ${esc(l.url)}">` +
        `<span class="wb-custom-ico c${c}">${esc(initial)}</span>` +
        `<span class="wb-custom-name">${esc(l.name)}</span>` +
        `</button>` +
        `<button type="button" class="wb-custom-mini" data-cl-edit="${esc(l.id)}" title="编辑" aria-label="编辑"><svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M4 20h4l10.5-10.5a2.1 2.1 0 0 0-3-3L5 17v3Z"/><path d="m13.5 6.5 3 3"/></svg></button>` +
        `<button type="button" class="wb-custom-mini danger" data-cl-del="${esc(l.id)}" title="删除" aria-label="删除"><svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M6 6l12 12M18 6 6 18"/></svg></button>` +
        `</div>`
      );
    })
    .join("");
}
function openCustomLinkModal(link) {
  const modal = $("customLinkModal");
  if (!modal) return;
  editingCustomLinkId = link ? link.id : "";
  $("customLinkModalTitle").textContent = link ? "编辑快捷网址" : "添加快捷网址";
  $("customLinkName").value = link ? link.name : "";
  $("customLinkUrl").value = link ? link.url : "";
  const err = $("customLinkError");
  if (err) {
    err.hidden = true;
    err.textContent = "";
  }
  clearTimeout(customLinkCloseTimer);
  modal.hidden = false;
  modal.classList.remove("is-open");
  void modal.offsetWidth;
  requestAnimationFrame(() => modal.classList.add("is-open"));
  setTimeout(() => {
    const inp = link ? $("customLinkUrl") : $("customLinkName");
    if (inp) inp.focus();
  }, 60);
}
let customLinkCloseTimer = null;
function closeCustomLinkModal() {
  const modal = $("customLinkModal");
  editingCustomLinkId = "";
  if (!modal || modal.hidden) return;
  modal.classList.remove("is-open");
  clearTimeout(customLinkCloseTimer);
  customLinkCloseTimer = setTimeout(() => {
    modal.hidden = true;
  }, 180);
}
async function saveCustomLinkFromModal() {
  const nameEl = $("customLinkName");
  const urlEl = $("customLinkUrl");
  const errEl = $("customLinkError");
  const name = String((nameEl && nameEl.value) || "").trim();
  const url = normalizeLinkUrl(urlEl && urlEl.value);
  const showErr = (msg) => {
    if (!errEl) return;
    errEl.textContent = msg;
    errEl.hidden = false;
  };
  if (!name) {
    showErr("请填写名称");
    if (nameEl) nameEl.focus();
    return;
  }
  if (!url) {
    showErr("请填写正确的网址（http:// 或 https:// 开头）");
    if (urlEl) urlEl.focus();
    return;
  }
  const links = getCustomLinks();
  let next;
  if (editingCustomLinkId) {
    next = links.map((l) => (l.id === editingCustomLinkId ? { ...l, name: name.slice(0, 30), url } : l));
  } else {
    next = links.concat([{ id: "lnk-" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6), name: name.slice(0, 30), url }]);
  }
  const wasEdit = !!editingCustomLinkId;
  const ok = await persistSettings({ customLinks: next });
  if (!ok) return;
  closeCustomLinkModal();
  renderCustomLinks();
  toast(wasEdit ? "已更新快捷网址" : "已添加快捷网址");
}
async function deleteCustomLink(id) {
  const links = getCustomLinks();
  const target = links.find((l) => l.id === id);
  if (!target) return;
  const ok = await persistSettings({ customLinks: links.filter((l) => l.id !== id) });
  if (!ok) return;
  renderCustomLinks();
  toast("已删除快捷网址：" + target.name);
}
function openCustomUrlLink(link) {
  if (!link) return;
  if (quickOpenMode() === "window") {
    if (!api.openProviderLink) {
      toast("当前版本不支持打开外部快捷网址");
      return;
    }
    api.openProviderLink("custom", { url: link.url, title: link.name }).catch((e) => toast("打开失败：" + errMsg(e)));
    return;
  }
  const tab = createTabState();
  tab.kind = "web";
  tab.view = "web";
  tab.tabState = "web";
  tab.web = {
    key: "custom",
    name: link.name,
    title: link.name,
    url: link.url,
    loading: true,
    loaded: true,
    pendingLoad: false,
    canBack: false,
    canForward: false,
    ready: false,
    error: "",
    feedRules: false
  };
  shared.tabs.push(tab);
  switchTab(tab.id);
  scheduleSaveTabs();
  if (!api.webTabOpen) {
    tab.web.error = "当前版本不支持内嵌网页";
    tab.web.loading = false;
    renderWebChrome();
    return;
  }
  api.webTabOpen(tab.id, "custom", { url: link.url, title: link.name }).catch((e) => {
    if (tab.closed) return;
    tab.web.error = "页面打开失败：" + errMsg(e);
    tab.web.loading = false;
    if (state === tab) renderWebChrome();
    else renderTabs();
  });
}
function bindCustomLinkEvents() {
  const addBtn = $("btnAddCustomLink");
  if (addBtn) addBtn.addEventListener("click", () => openCustomLinkModal(null));
  const box = $("homeCustomLinks");
  if (box) {
    box.addEventListener("click", (e) => {
      const openBtn = e.target.closest("[data-cl-open]");
      if (openBtn) {
        const link = getCustomLinks().find((l) => l.id === openBtn.dataset.clOpen);
        if (link) openCustomUrlLink(link);
        return;
      }
      const editBtn = e.target.closest("[data-cl-edit]");
      if (editBtn) {
        const link = getCustomLinks().find((l) => l.id === editBtn.dataset.clEdit);
        if (link) openCustomLinkModal(link);
        return;
      }
      const delBtn = e.target.closest("[data-cl-del]");
      if (delBtn) deleteCustomLink(delBtn.dataset.clDel);
    });
  }
  const modal = $("customLinkModal");
  if (modal) {
    modal.addEventListener("click", (e) => {
      if (e.target === modal) closeCustomLinkModal();
    });
  }
  const closeBtn = $("btnCustomLinkClose");
  if (closeBtn) closeBtn.addEventListener("click", closeCustomLinkModal);
  const cancelBtn = $("btnCustomLinkCancel");
  if (cancelBtn) cancelBtn.addEventListener("click", closeCustomLinkModal);
  const saveBtn = $("btnCustomLinkSave");
  if (saveBtn) saveBtn.addEventListener("click", saveCustomLinkFromModal);
  const urlEl = $("customLinkUrl");
  if (urlEl) {
    urlEl.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        saveCustomLinkFromModal();
      }
    });
  }
  const nameEl = $("customLinkName");
  if (nameEl) {
    nameEl.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        const u = $("customLinkUrl");
        if (u) u.focus();
      }
    });
  }
}

/* ---------------- 单位换算 ---------------- */
const CONVERT_ICONS = {
  temperature: `<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M10 13.5V5a2 2 0 1 1 4 0v8.5a4 4 0 1 1-4 0Z"/><path d="M12 9v6"/></svg>`,
  pressure: `<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M4 17a8 8 0 1 1 16 0"/><path d="M12 17l3.8-4.2"/><path d="M6.5 17h11"/></svg>`,
  concentration: `<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M9 3h6M10 3v6l-4.5 8a2.5 2.5 0 0 0 2.2 4h8.6a2.5 2.5 0 0 0 2.2-4L14 9V3"/><path d="M8 16h8"/></svg>`,
  windspeed: `<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M3 8h11a3 3 0 1 0-3-3"/><path d="M3 12h16a3 3 0 1 1-3 3"/><path d="M3 16h7a2.5 2.5 0 1 1-2.5 2.5"/></svg>`,
  length: `<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="m4 16 12-12 4 4L8 20Z"/><path d="m8 12 1.5 1.5M11 9l1.5 1.5M14 6l1.5 1.5"/></svg>`,
  area: `<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="4" y="4" width="16" height="16" rx="2"/><path d="M4 9h5V4M20 15h-5v5"/></svg>`,
  volume: `<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M12 3 4 7.5v9L12 21l8-4.5v-9Z"/><path d="M4 7.5 12 12l8-4.5M12 12v9"/></svg>`,
  mass: `<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M6.5 8h11l2.5 12H4Z"/><path d="M9 8a3 3 0 0 1 6 0"/></svg>`,
  flow: `<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M3 7c3-2 6 2 9 0s6-2 9 0M3 12c3-2 6 2 9 0s6-2 9 0M3 17c3-2 6 2 9 0s6-2 9 0"/></svg>`
};
const converter = {
  values: {},
  concMode: "ratio",
  ratio: { value: 1, unit: "ppm" },
  mass: { value: 1, unit: "ppm", gas: "nh3", mw: 17.03, tempC: 25, pressure: 101.325 },
  lel: { value: 10, unit: "lel", gas: "nh3", lel: 15 }
};

function convertCatMeta(key) {
  return ConvertCore.CATEGORIES.find((c) => c.key === key) || ConvertCore.CATEGORIES[0];
}
function ensureConvertTabCat() {
  if (!state.convert) state.convert = { cat: "temperature" };
  if (!ConvertCore.CATEGORIES.some((c) => c.key === state.convert.cat)) state.convert.cat = "temperature";
  return state.convert.cat;
}
function openConverterTab(cat, toolsTab) {
  let tab = shared.tabs.find((t) => t.kind === "convert");
  if (!tab) {
    tab = createTabState();
    tab.kind = "convert";
    tab.view = "convert";
    tab.tabState = "convert";
    tab.convert = { cat: cat || "temperature" };
    tab.toolsTab = toolsTab || "convert";
    shared.tabs.push(tab);
    renderTabs();
  } else {
    if (cat) {
      if (!tab.convert) tab.convert = { cat };
      tab.convert.cat = cat;
      if (!toolsTab) tab.toolsTab = "convert";
    }
    if (toolsTab) tab.toolsTab = toolsTab;
  }
  switchTab(tab.id);
  scheduleSaveTabs();
}
function gasOptionsHtml(selectedKey) {
  return ConvertCore.GASES.map((g) => `<option value="${g.key}"${g.key === selectedKey ? " selected" : ""}>${esc(g.name)}</option>`).join("");
}
function renderConvRows(el, rows) {
  if (!el) return;
  el.innerHTML = rows
    .map((r) => {
      const text = r.display != null ? r.display : ConvertCore.formatNumber(r.value);
      const canCopy = text !== "—";
      return (
        `<div class="conv-row${r.current ? " current" : ""}">` +
        `<div class="conv-row-main"><span class="conv-row-unit">${esc(r.label)}</span><span class="conv-row-val">${esc(text)}</span></div>` +
        (canCopy ? `<button type="button" class="conv-copy" data-conv-copy="${esc(text)}" title="复制数值">复制</button>` : `<span class="conv-copy disabled">—</span>`) +
        `</div>`
      );
    })
    .join("");
}
function updateWindInfo(raw, unit) {
  const el = $("convWindInfo");
  if (!el) return;
  const ms = ConvertCore.convertValue("windspeed", raw, unit, "ms");
  if (!isFinite(ms) || ms < 0) {
    el.innerHTML = `<div class="conv-wind-line"><span class="conv-wind-label">蒲福风级</span><span class="conv-wind-val">—</span></div>`;
    return;
  }
  const b = ConvertCore.beaufort(ms);
  el.innerHTML =
    `<div class="conv-wind-line"><span class="conv-wind-label">蒲福风级</span><span class="conv-wind-val">${b.level} 级 · ${esc(b.name)}</span></div>` +
    (b.level >= 5
      ? `<div class="conv-wind-warn">五级及以上大风：禁止室外高处作业（SOP-WH-08）；阵风五级以上属于高处作业客观危险因素（SOP-WH-05）。</div>`
      : `<div class="conv-wind-ok">当前风速未达到五级大风阈值（8.0 m/s）。</div>`);
}
function renderLinearConvert(box, cat) {
  const meta = convertCatMeta(cat);
  const units = ConvertCore.getUnits(cat);
  if (!converter.values[cat]) {
    converter.values[cat] = { value: meta.defaultInput != null ? meta.defaultInput : 1, unit: meta.defaultUnit || (units[0] && units[0].key) };
  }
  const st = converter.values[cat];
  box.innerHTML =
    `<div class="conv-head"><div><div class="conv-cat-title">${esc(meta.name)}</div><div class="conv-cat-desc">${esc(meta.desc || "")}</div></div></div>` +
    `<div class="conv-card">` +
    `<div class="conv-input-grid">` +
    `<label class="conv-field"><span>输入数值</span><input id="convValue" class="conv-input" type="number" step="any" inputmode="decimal" value="${esc(String(st.value))}" /></label>` +
    `<label class="conv-field"><span>输入单位</span><select id="convUnit" class="conv-select">${units.map((u) => `<option value="${u.key}"${u.key === st.unit ? " selected" : ""}>${esc(u.label)}</option>`).join("")}</select></label>` +
    `</div>` +
    (cat === "windspeed" ? `<div id="convWindInfo" class="conv-wind-info"></div>` : "") +
    `<div id="convResults" class="conv-results"></div>` +
    (meta.note ? `<div class="conv-note">${esc(meta.note)}</div>` : "") +
    `</div>`;
  const vEl = $("convValue");
  const uEl = $("convUnit");
  const update = () => {
    st.value = vEl.value;
    st.unit = uEl.value;
    const raw = vEl.value === "" ? NaN : Number(vEl.value);
    const rows = units.map((u) => ({
      key: u.key,
      label: u.label,
      value: ConvertCore.convertValue(cat, raw, st.unit, u.key),
      current: u.key === st.unit
    }));
    renderConvRows($("convResults"), rows);
    if (cat === "windspeed") updateWindInfo(raw, st.unit);
  };
  vEl.addEventListener("input", update);
  uEl.addEventListener("change", update);
  update();
}
function renderConcPanel(box) {
  const mode = converter.concMode;
  const tabs =
    `<div class="conv-subtabs" role="tablist">` +
    `<button type="button" class="conv-subtab${mode === "ratio" ? " active" : ""}" data-conc-mode="ratio">比例浓度</button>` +
    `<button type="button" class="conv-subtab${mode === "mass" ? " active" : ""}" data-conc-mode="mass">mg/m³ ↔ ppm</button>` +
    `<button type="button" class="conv-subtab${mode === "lel" ? " active" : ""}" data-conc-mode="lel">可燃气体 %LEL</button>` +
    `</div>`;
  let inner = "";
  if (mode === "ratio") {
    const st = converter.ratio;
    inner =
      `<div class="conv-input-grid">` +
      `<label class="conv-field"><span>输入数值</span><input id="convRatioValue" class="conv-input" type="number" step="any" inputmode="decimal" value="${esc(String(st.value))}" /></label>` +
      `<label class="conv-field"><span>输入单位</span><select id="convRatioUnit" class="conv-select">` +
      `<option value="percent"${st.unit === "percent" ? " selected" : ""}>%（百分比）</option>` +
      `<option value="ppm"${st.unit === "ppm" ? " selected" : ""}>ppm</option>` +
      `<option value="ppb"${st.unit === "ppb" ? " selected" : ""}>ppb</option>` +
      `<option value="ratio"${st.unit === "ratio" ? " selected" : ""}>倍数（1 = 100%）</option>` +
      `</select></label>` +
      `</div>` +
      `<div id="convConcResults" class="conv-results"></div>` +
      `<div class="conv-note">比例换算：1% = 10,000 ppm；1 ppm = 1,000 ppb。</div>`;
  } else if (mode === "mass") {
    const st = converter.mass;
    inner =
      `<div class="conv-input-grid">` +
      `<label class="conv-field"><span>气体种类</span><select id="convMassGas" class="conv-select">${gasOptionsHtml(st.gas)}</select></label>` +
      `<label class="conv-field"><span>分子量（g/mol）</span><input id="convMassMw" class="conv-input" type="number" step="any" inputmode="decimal" value="${esc(String(st.mw))}" /></label>` +
      `</div>` +
      `<div class="conv-input-grid">` +
      `<label class="conv-field"><span>输入数值</span><input id="convMassValue" class="conv-input" type="number" step="any" inputmode="decimal" value="${esc(String(st.value))}" /></label>` +
      `<label class="conv-field"><span>输入单位</span><select id="convMassUnit" class="conv-select">` +
      `<option value="ppm"${st.unit === "ppm" ? " selected" : ""}>ppm</option>` +
      `<option value="ppb"${st.unit === "ppb" ? " selected" : ""}>ppb</option>` +
      `<option value="mgm3"${st.unit === "mgm3" ? " selected" : ""}>mg/m³</option>` +
      `<option value="ugm3"${st.unit === "ugm3" ? " selected" : ""}>μg/m³</option>` +
      `<option value="percent"${st.unit === "percent" ? " selected" : ""}>%VOL</option>` +
      `</select></label>` +
      `</div>` +
      `<div class="conv-input-grid">` +
      `<label class="conv-field"><span>工况温度（℃）</span><input id="convMassTemp" class="conv-input" type="number" step="any" inputmode="decimal" value="${esc(String(st.tempC))}" /></label>` +
      `<label class="conv-field"><span>工况压力（kPa）</span><input id="convMassPressure" class="conv-input" type="number" step="any" inputmode="decimal" value="${esc(String(st.pressure))}" /></label>` +
      `</div>` +
      `<div id="convConcResults" class="conv-results"></div>` +
      `<div id="convConcHint" class="conv-hint"></div>` +
      `<div class="conv-note">mg/m³ = ppm × 分子量 ÷ 摩尔体积；ppm = mg/m³ × 摩尔体积 ÷ 分子量。默认按 25℃、101.325 kPa 计算，可修改工况。</div>`;
  } else {
    const st = converter.lel;
    inner =
      `<div class="conv-input-grid">` +
      `<label class="conv-field"><span>气体种类</span><select id="convLelGas" class="conv-select">${gasOptionsHtml(st.gas)}</select></label>` +
      `<label class="conv-field"><span>LEL（%VOL）</span><input id="convLelPercent" class="conv-input" type="number" step="any" inputmode="decimal" value="${esc(st.lel === "" || st.lel == null ? "" : String(st.lel))}" placeholder="请输入该气体爆炸下限" /></label>` +
      `</div>` +
      `<div class="conv-input-grid">` +
      `<label class="conv-field"><span>输入数值</span><input id="convLelValue" class="conv-input" type="number" step="any" inputmode="decimal" value="${esc(String(st.value))}" /></label>` +
      `<label class="conv-field"><span>输入单位</span><select id="convLelUnit" class="conv-select">` +
      `<option value="lel"${st.unit === "lel" ? " selected" : ""}>%LEL</option>` +
      `<option value="vol"${st.unit === "vol" ? " selected" : ""}>%VOL</option>` +
      `<option value="ppm"${st.unit === "ppm" ? " selected" : ""}>ppm</option>` +
      `</select></label>` +
      `</div>` +
      `<div id="convConcResults" class="conv-results"></div>` +
      `<div class="conv-note">%LEL = 可燃气体浓度 ÷ 爆炸下限（LEL）× 100%；%VOL = %LEL × LEL。常见气体 LEL 已预置，可手动修改。</div>`;
  }
  box.innerHTML =
    `<div class="conv-head"><div><div class="conv-cat-title">浓度</div><div class="conv-cat-desc">ppm · mg/m³ · % · %LEL</div></div></div>` +
    `<div class="conv-card">${tabs}${inner}</div>`;
  bindConcInputs();
  updateConcResults();
}
function bindConcInputs() {
  const mode = converter.concMode;
  const onNum = (el, apply) => {
    if (!el) return;
    el.addEventListener("input", () => {
      apply(el.value);
      updateConcResults();
    });
  };
  if (mode === "ratio") {
    onNum($("convRatioValue"), (v) => { converter.ratio.value = v; });
    const u = $("convRatioUnit");
    if (u) u.addEventListener("change", () => { converter.ratio.unit = u.value; updateConcResults(); });
  } else if (mode === "mass") {
    const gas = $("convMassGas");
    if (gas) {
      gas.addEventListener("change", () => {
        converter.mass.gas = gas.value;
        const g = ConvertCore.GASES.find((x) => x.key === gas.value);
        if (g && g.mw != null) {
          converter.mass.mw = g.mw;
          const mwEl = $("convMassMw");
          if (mwEl) mwEl.value = g.mw;
        }
        updateConcResults();
      });
    }
    const mwEl = $("convMassMw");
    if (mwEl) {
      mwEl.addEventListener("input", () => {
        converter.mass.mw = mwEl.value;
        converter.mass.gas = "custom";
        if (gas) gas.value = "custom";
        updateConcResults();
      });
    }
    onNum($("convMassValue"), (v) => { converter.mass.value = v; });
    onNum($("convMassTemp"), (v) => { converter.mass.tempC = v; });
    onNum($("convMassPressure"), (v) => { converter.mass.pressure = v; });
    const u = $("convMassUnit");
    if (u) u.addEventListener("change", () => { converter.mass.unit = u.value; updateConcResults(); });
  } else {
    const gas = $("convLelGas");
    if (gas) {
      gas.addEventListener("change", () => {
        converter.lel.gas = gas.value;
        const g = ConvertCore.GASES.find((x) => x.key === gas.value);
        const lelEl = $("convLelPercent");
        if (g && g.lel != null) {
          converter.lel.lel = g.lel;
          if (lelEl) lelEl.value = g.lel;
        } else {
          converter.lel.lel = "";
          if (lelEl) lelEl.value = "";
        }
        updateConcResults();
      });
    }
    const lelEl = $("convLelPercent");
    if (lelEl) {
      lelEl.addEventListener("input", () => {
        converter.lel.lel = lelEl.value;
        if (gas) gas.value = "custom";
        converter.lel.gas = "custom";
        updateConcResults();
      });
    }
    onNum($("convLelValue"), (v) => { converter.lel.value = v; });
    const u = $("convLelUnit");
    if (u) u.addEventListener("change", () => { converter.lel.unit = u.value; updateConcResults(); });
  }
}
function updateConcResults() {
  const box = $("convConcResults");
  if (!box) return;
  const mode = converter.concMode;
  if (mode === "ratio") {
    const st = converter.ratio;
    const raw = st.value === "" ? NaN : Number(st.value);
    const r = ConvertCore.convertProportion(raw, st.unit);
    const val = (k) => (r ? r[k] : NaN);
    renderConvRows(box, [
      { label: "百分比（%）", value: val("percent"), current: st.unit === "percent" },
      { label: "ppm", value: val("ppm"), current: st.unit === "ppm" },
      { label: "ppb", value: val("ppb"), current: st.unit === "ppb" },
      { label: "倍数（1 = 100%）", value: val("ratio"), current: st.unit === "ratio" }
    ]);
  } else if (mode === "mass") {
    const st = converter.mass;
    const raw = st.value === "" ? NaN : Number(st.value);
    const r = ConvertCore.convertMassConcentration(raw, st.unit, Number(st.mw), Number(st.tempC), Number(st.pressure));
    const val = (k) => (r ? r[k] : NaN);
    renderConvRows(box, [
      { label: "ppm", value: val("ppm"), current: st.unit === "ppm" },
      { label: "ppb", value: val("ppb"), current: st.unit === "ppb" },
      { label: "mg/m³", value: val("mgm3"), current: st.unit === "mgm3" },
      { label: "μg/m³", value: val("ugm3"), current: st.unit === "ugm3" },
      { label: "%VOL", value: val("percent"), current: st.unit === "percent" }
    ]);
    const hint = $("convConcHint");
    if (hint) {
      hint.textContent = r
        ? `当前工况摩尔体积：${ConvertCore.formatNumber(r.vm, 5)} L/mol（${ConvertCore.formatNumber(Number(st.tempC), 5)}℃、${ConvertCore.formatNumber(Number(st.pressure), 5)} kPa）`
        : "请填写有效的分子量、温度和压力。";
    }
  } else {
    const st = converter.lel;
    const raw = st.value === "" ? NaN : Number(st.value);
    const lelVal = st.lel === "" || st.lel == null ? NaN : Number(st.lel);
    const r = ConvertCore.convertLel(raw, st.unit, lelVal);
    const val = (k) => (r ? r[k] : NaN);
    renderConvRows(box, [
      { label: "%LEL", value: val("lel"), current: st.unit === "lel" },
      { label: "%VOL", value: val("volPercent"), current: st.unit === "vol" },
      { label: "ppm", value: val("ppm"), current: st.unit === "ppm" }
    ]);
  }
}
function renderConverter() {
  if (!window.ConvertCore) return;
  const catsBox = $("convertCats");
  const panel = $("convertPanel");
  if (!catsBox || !panel) return;
  const cat = ensureConvertTabCat();
  catsBox.innerHTML = ConvertCore.CATEGORIES.map(
    (c) =>
      `<button type="button" class="conv-cat${c.key === cat ? " active" : ""}" data-conv-cat="${c.key}">` +
      `<span class="conv-cat-ico" aria-hidden="true">${CONVERT_ICONS[c.key] || ""}</span>` +
      `<span class="conv-cat-text"><span class="conv-cat-name">${esc(c.name)}</span><span class="conv-cat-desc">${esc(c.desc || "")}</span></span>` +
      `</button>`
  ).join("");
  if (cat === "concentration") renderConcPanel(panel);
  else renderLinearConvert(panel, cat);
}
/* ---------------- 实用工具：法律法规查询 ---------------- */
const LAW_SITES = [
  {
    group: "综合法律法规",
    items: [
      { name: "国家法律法规数据库", desc: "全国人大 · 法律、行政法规、地方性法规、司法解释", url: "https://flk.npc.gov.cn/" },
      { name: "中国政府网 · 政策文件库", desc: "国务院政策文件、部门规章与规范性文件", url: "https://www.gov.cn/zhengce/" }
    ]
  },
  {
    group: "安全与应急",
    items: [
      { name: "应急管理部", desc: "安全生产法律法规、部门规章、标准与事故通报", url: "https://www.mem.gov.cn/" },
      { name: "国家消防救援局", desc: "消防法规、技术标准与消防信息公开", url: "https://www.119.gov.cn/" }
    ]
  },
  {
    group: "生态环境",
    items: [
      { name: "生态环境部", desc: "环保法律法规、排放标准、环评与排污许可", url: "https://www.mee.gov.cn/" }
    ]
  },
  {
    group: "职业健康与标准",
    items: [
      { name: "国家卫生健康委", desc: "职业病防治法规、职业健康标准", url: "http://www.nhc.gov.cn/" },
      { name: "国家标准全文公开系统", desc: "GB / GB/T 国家标准全文查询", url: "https://openstd.samr.gov.cn/" },
      { name: "全国标准信息公共服务平台", desc: "国家标准、行业标准、地方标准目录查询", url: "https://std.samr.gov.cn/" }
    ]
  },
  {
    group: "特种设备",
    items: [
      { name: "国家市场监督管理总局", desc: "特种设备安全法规、气瓶与起重机械等监管信息", url: "https://www.samr.gov.cn/" }
    ]
  },
  {
    group: "浙江地方",
    items: [
      { name: "浙江省应急管理厅", desc: "浙江省安全生产法规、地方标准与通知", url: "https://yjt.zj.gov.cn/" },
      { name: "浙江省生态环境厅", desc: "浙江省环保法规、排放标准与政策", url: "https://sthjt.zj.gov.cn/" }
    ]
  }
];

function renderTools() {
  const toolsTab = state.toolsTab === "law" ? "law" : "convert";
  const tabsBox = $("toolsTabs");
  if (tabsBox) {
    tabsBox.querySelectorAll("[data-tools-tab]").forEach((b) => {
      b.classList.toggle("active", b.dataset.toolsTab === toolsTab);
    });
  }
  const body = $("convertBody");
  const law = $("lawPanel");
  const reset = $("btnConvertReset");
  if (body) body.hidden = toolsTab !== "convert";
  if (law) law.hidden = toolsTab !== "law";
  if (reset) reset.hidden = toolsTab !== "convert";
  if (toolsTab === "law") renderLawPanel();
  else renderConverter();
}
function renderLawPanel() {
  const box = $("lawSites");
  if (!box || box.dataset.rendered) return;
  box.innerHTML = LAW_SITES.map(
    (g) =>
      `<div class="wb-law-group"><div class="wb-law-group-title">${esc(g.group)}</div><div class="wb-law-grid">` +
      g.items
        .map(
          (s) =>
            `<button type="button" class="wb-law-card" data-law-url="${esc(s.url)}">` +
            `<span class="wb-law-card-main">` +
            `<span class="wb-law-card-name">${esc(s.name)}</span>` +
            `<span class="wb-law-card-desc">${esc(s.desc)}</span>` +
            `<span class="wb-law-card-host">${esc(s.url.replace(/^https?:\/\//i, "").replace(/\/.*$/, ""))}</span>` +
            `</span>` +
            `<svg class="wb-law-card-go" viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M14 4h6v6"/><path d="M20 4 10 14"/><path d="M18 14v5a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V9a2 2 0 0 1 2-2h5"/></svg>` +
            `</button>`
        )
        .join("") +
      `</div></div>`
  ).join("");
  box.dataset.rendered = "1";
}
function openLawSiteTab(url, title, forceNew) {
  if (!api.webTabOpen) {
    if (api.openExternalUrl) api.openExternalUrl(url).catch((e) => toast("打开官网失败：" + errMsg(e)));
    else toast("当前版本不支持内嵌网页");
    return;
  }
  const exists = forceNew ? null : shared.tabs.find((t) => t.kind === "web" && t.web && t.web.url === url);
  if (exists) {
    switchTab(exists.id);
    return;
  }
  const tab = createTabState();
  tab.kind = "web";
  tab.view = "web";
  tab.tabState = "web";
  tab.web = {
    key: "custom",
    name: title || "法律法规",
    title: title || "法律法规",
    url,
    loading: true,
    loaded: true,
    pendingLoad: false,
    canBack: false,
    canForward: false,
    ready: false,
    error: "",
    feedRules: false
  };
  shared.tabs.push(tab);
  switchTab(tab.id);
  scheduleSaveTabs();
  api.webTabOpen(tab.id, "custom", { url, title: tab.web.title }).catch((e) => {
    if (tab.closed) return;
    tab.web.error = "页面打开失败：" + errMsg(e);
    tab.web.loading = false;
    if (state === tab) renderWebChrome();
    else renderTabs();
  });
}

function bindConverterEvents() {
  const openBtn = $("btnOpenConverter");
  if (openBtn) openBtn.addEventListener("click", () => openConverterTab("temperature"));
  const toolsTabs = $("toolsTabs");
  if (toolsTabs) {
    toolsTabs.addEventListener("click", (e) => {
      const btn = e.target.closest("[data-tools-tab]");
      if (!btn) return;
      state.toolsTab = btn.dataset.toolsTab === "law" ? "law" : "convert";
      renderTools();
      scheduleSaveTabs();
    });
  }
  const lawSites = $("lawSites");
  if (lawSites) {
    lawSites.addEventListener("click", (e) => {
      const card = e.target.closest("[data-law-url]");
      if (!card) return;
      const kwEl = $("lawKeyword");
      const kw = kwEl ? kwEl.value.trim() : "";
      if (kw) copyText(kw, "关键词已复制，进官网后粘贴搜索");
      const nameEl = card.querySelector(".wb-law-card-name");
      openLawSiteTab(card.dataset.lawUrl, nameEl ? nameEl.textContent : "");
    });
  }
  const btnLawBing = $("btnLawBing");
  const btnLawBaidu = $("btnLawBaidu");
  const lawKeyword = $("lawKeyword");
  const runLawSearch = (buildUrl) => {
    const kw = lawKeyword ? lawKeyword.value.trim() : "";
    if (!kw) {
      toast("先输入关键词");
      if (lawKeyword) lawKeyword.focus();
      return;
    }
    openLawSiteTab(buildUrl(kw), "法规搜索：" + kw, true);
  };
  const runLawBaidu = () => runLawSearch((kw) => "https://www.baidu.com/s?wd=" + encodeURIComponent(kw + " 法规 标准"));
  const runLawBing = () => runLawSearch((kw) => "https://www.bing.com/search?q=" + encodeURIComponent(kw + " 法规 标准 官方"));
  if (btnLawBaidu) btnLawBaidu.addEventListener("click", runLawBaidu);
  if (btnLawBing) btnLawBing.addEventListener("click", runLawBing);
  if (lawKeyword) {
    lawKeyword.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        runLawBaidu();
      }
    });
  }
  const cats = $("convertCats");
  if (cats) {
    cats.addEventListener("click", (e) => {
      const btn = e.target.closest("[data-conv-cat]");
      if (!btn) return;
      if (!state.convert) state.convert = { cat: "temperature" };
      state.convert.cat = btn.dataset.convCat;
      renderConverter();
      scheduleSaveTabs();
    });
  }
  const panel = $("convertPanel");
  if (panel) {
    panel.addEventListener("click", (e) => {
      const copy = e.target.closest("[data-conv-copy]");
      if (copy) {
        const val = copy.dataset.convCopy;
        if (val && val !== "—") copyText(val, "已复制：" + val);
        return;
      }
      const mb = e.target.closest("[data-conc-mode]");
      if (mb) {
        converter.concMode = mb.dataset.concMode;
        renderConverter();
      }
    });
  }
  const reset = $("btnConvertReset");
  if (reset) {
    reset.addEventListener("click", () => {
      const cat = ensureConvertTabCat();
      if (cat === "concentration") {
        converter.ratio = { value: 1, unit: "ppm" };
        converter.mass = { value: 1, unit: "ppm", gas: "nh3", mw: 17.03, tempC: 25, pressure: 101.325 };
        converter.lel = { value: 10, unit: "lel", gas: "nh3", lel: 15 };
      } else {
        delete converter.values[cat];
      }
      renderConverter();
      toast("已重置当前换算");
    });
  }
}

/* ---------------- 首页七日天气 ---------------- */
const WMO_MAP = {
  0: { text: "晴", kind: "sun" },
  1: { text: "晴间多云", kind: "partly" },
  2: { text: "多云", kind: "partly" },
  3: { text: "阴", kind: "cloud" },
  45: { text: "雾", kind: "fog" },
  48: { text: "雾凇", kind: "fog" },
  51: { text: "小毛毛雨", kind: "rain" },
  53: { text: "毛毛雨", kind: "rain" },
  55: { text: "浓毛毛雨", kind: "rain" },
  56: { text: "冻毛毛雨", kind: "sleet" },
  57: { text: "强冻毛毛雨", kind: "sleet" },
  61: { text: "小雨", kind: "rain" },
  63: { text: "中雨", kind: "rain" },
  65: { text: "大雨", kind: "heavyrain" },
  66: { text: "冻雨", kind: "sleet" },
  67: { text: "强冻雨", kind: "sleet" },
  71: { text: "小雪", kind: "snow" },
  73: { text: "中雪", kind: "snow" },
  75: { text: "大雪", kind: "snow" },
  77: { text: "米雪", kind: "snow" },
  80: { text: "小阵雨", kind: "rain" },
  81: { text: "阵雨", kind: "rain" },
  82: { text: "强阵雨", kind: "heavyrain" },
  85: { text: "小阵雪", kind: "snow" },
  86: { text: "大阵雪", kind: "snow" },
  95: { text: "雷阵雨", kind: "storm" },
  96: { text: "雷阵雨伴冰雹", kind: "hail" },
  99: { text: "强雷暴伴冰雹", kind: "hail" }
};
const WX_WEEKDAYS = ["周日", "周一", "周二", "周三", "周四", "周五", "周六"];
const wxState = {
  data: null,
  loading: false,
  error: "",
  lastAt: 0,
  pendingForce: false,
  pickerOpen: false,
  cityKeyword: "",
  cityResults: [],
  cityLoading: false,
  cityError: "",
  timer: null
};
function wxInfo(code) {
  return WMO_MAP[Number(code)] || { text: "未知", kind: "cloud" };
}
function wxSvg(kind) {
  const head = `viewBox="0 0 32 32" width="30" height="30" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"`;
  if (kind === "sun") return `<svg ${head}><circle cx="16" cy="16" r="5.6"/><path d="M16 3.8v3.2M16 25v3.2M3.8 16H7M25 16h3.2M7.4 7.4l2.3 2.3M22.3 22.3l2.3 2.3M24.6 7.4l-2.3 2.3M9.7 22.3l-2.3 2.3"/></svg>`;
  if (kind === "partly") return `<svg ${head}><circle cx="12" cy="12" r="4.2"/><path d="M12 4.5v2M5.5 12h2M7.4 7.4l1.4 1.4M16.6 7.4l-1.4 1.4"/><path d="M11 25a4.5 4.5 0 0 1 .4-8.98A6.3 6.3 0 0 1 23.9 17.6 3.9 3.9 0 0 1 23.4 25Z"/></svg>`;
  if (kind === "cloud") return `<svg ${head}><path d="M9.5 24a5 5 0 0 1 .5-9.97A7 7 0 0 1 23.4 15.8 4.2 4.2 0 0 1 22.9 24Z"/></svg>`;
  if (kind === "rain" || kind === "heavyrain") {
    return `<svg ${head}><path d="M9.5 20a5 5 0 0 1 .5-9.97A7 7 0 0 1 23.4 11.8 4.2 4.2 0 0 1 22.9 20Z"/><path d="M11 23.5l-1 3M16 23.5l-1 3M21 23.5l-1 3${kind === "heavyrain" ? "M13.5 26.5l-1 2.5M18.5 26.5l-1 2.5" : ""}"/></svg>`;
  }
  if (kind === "sleet") return `<svg ${head}><path d="M9.5 20a5 5 0 0 1 .5-9.97A7 7 0 0 1 23.4 11.8 4.2 4.2 0 0 1 22.9 20Z"/><path d="M11 23.5l-1 3M16 23.5v3.5M21 23.5l1 3M13 25.5h6"/></svg>`;
  if (kind === "snow") return `<svg ${head}><path d="M9.5 20a5 5 0 0 1 .5-9.97A7 7 0 0 1 23.4 11.8 4.2 4.2 0 0 1 22.9 20Z"/><path d="M11 24.5h.01M15 26h.01M19 24.5h.01M13 27.5h.01M17 28h.01M21 27h.01" stroke-width="2.6"/></svg>`;
  if (kind === "storm") return `<svg ${head}><path d="M9.5 19a5 5 0 0 1 .5-9.97A7 7 0 0 1 23.4 10.8 4.2 4.2 0 0 1 22.9 19Z"/><path d="M16.5 19.5 13 25h4l-2.2 4.5 6.2-6.5h-4l3-3.5"/></svg>`;
  if (kind === "hail") return `<svg ${head}><path d="M9.5 19a5 5 0 0 1 .5-9.97A7 7 0 0 1 23.4 10.8 4.2 4.2 0 0 1 22.9 19Z"/><circle cx="11" cy="24" r="1.4"/><circle cx="16" cy="26" r="1.4"/><circle cx="21" cy="23.5" r="1.4"/><circle cx="14" cy="29" r="1.2"/><circle cx="19" cy="29.5" r="1.2"/></svg>`;
  if (kind === "fog") return `<svg ${head}><path d="M8 12h16M6 16.5h20M8 21h16M10 25.5h12"/><path d="M10 8h5"/></svg>`;
  return `<svg ${head}><path d="M9.5 24a5 5 0 0 1 .5-9.97A7 7 0 0 1 23.4 15.8 4.2 4.2 0 0 1 22.9 24Z"/></svg>`;
}
function wxDayLabel(dateStr, idx) {
  if (idx === 0) return "今天";
  if (idx === 1) return "明天";
  const d = new Date(String(dateStr || "") + "T00:00:00");
  if (isNaN(d.getTime())) return "周—";
  return WX_WEEKDAYS[d.getDay()] || "周—";
}
function wxShortDate(dateStr) {
  const parts = String(dateStr || "").split("-");
  if (parts.length < 3) return "";
  return Number(parts[1]) + "/" + Number(parts[2]);
}
function wxPercent(v) {
  return v === null || v === undefined || !isFinite(Number(v)) ? "—" : Math.round(Number(v)) + "°";
}
function wxDayTips(day) {
  const tips = [];
  if (!day) return tips;
  const code = Number(day.code) || 0;
  const windMs = Math.max(Number(day.windMax) || 0, Number(day.gustMax) || 0);
  const wb = ConvertCore.beaufort(windMs);
  const storm = code >= 95 && code <= 99;
  const hail = code === 96 || code === 99;
  const snowOrSleet = [56, 57, 66, 67, 71, 73, 75, 77, 85, 86].includes(code);
  const fog = code === 45 || code === 48;
  const heavyRain = [65, 82].includes(code) || (Number(day.precipSum) >= 25);
  if (wb.level >= 5) {
    tips.push({
      level: "danger",
      tag: "大风",
      text: `最大风力约 ${wb.level} 级（${wb.name}）：五级及以上大风、雨雪、大雾天气禁止室外高处作业（SOP-WH-08）；阵风五级以上属于高处作业客观危险因素（SOP-WH-05）。吊装、动火与露天作业请按现场许可从严确认。`,
      kb: "SOP-WH-08"
    });
  }
  if (storm) {
    tips.push({
      level: "danger",
      tag: "雷雨",
      text: "雷阵雨/雷暴天气：停止露天高处作业、吊装及室外动火作业，远离孤立高处与金属构架，检查临时用电漏电保护与接地。",
      kb: "临时用电"
    });
  }
  if (hail) {
    tips.push({
      level: "danger",
      tag: "冰雹",
      text: "有冰雹：暂停室外作业、高处作业与吊装作业，注意防砸避险；气温下降时注意保暖防寒。",
      kb: "高处作业"
    });
  }
  if (snowOrSleet) {
    tips.push({
      level: "warn",
      tag: "雨雪",
      text: "有雨雪/冻雨：五级及以上大风和雨雪、大雾天气禁止室外高处作业（SOP-WH-08）；地面湿滑，注意防滑、防冻和保暖防寒。",
      kb: "SOP-WH-08"
    });
  }
  if (fog) {
    tips.push({
      level: "warn",
      tag: "大雾",
      text: "有大雾、能见度低：禁止室外高处作业（SOP-WH-08）；车辆与吊装指挥注意减速慢行。",
      kb: "SOP-WH-08"
    });
  }
  if (heavyRain) {
    tips.push({
      level: "warn",
      tag: "强降雨",
      text: "大雨/暴雨：注意低洼区域积水、边坡与排水，暂停露天高处作业与吊装作业。",
      kb: "高处作业"
    });
  }
  if (Number(day.tempMax) >= 35) {
    tips.push({
      level: "warn",
      tag: "高温",
      text: "最高气温达到 35℃ 及以上：注意防暑降温，合理安排作业时间、及时补水休息，警惕中暑。",
      kb: "高温"
    });
  }
  if (Number(day.tempMin) <= 5) {
    tips.push({
      level: "info",
      tag: "低温",
      text: "最低气温在 5℃ 及以下：注意保暖防寒、设备防冻；路面结冰时注意防滑。",
      kb: ""
    });
  }
  return tips;
}
function renderWeather() {
  const locEl = $("weatherLocName");
  const badgeEl = $("weatherLocBadge");
  const updEl = $("weatherUpdated");
  const errEl = $("weatherError");
  const alertsEl = $("weatherAlerts");
  const daysEl = $("weatherDays");
  if (!alertsEl || !daysEl) return;
  const refreshBtn = $("btnWeatherRefresh");
  if (refreshBtn) refreshBtn.textContent = wxState.loading ? "获取中…" : "刷新";
  const data = wxState.data;
  if (data && data.location) {
    const loc = data.location;
    if (locEl) locEl.textContent = loc.admin && loc.admin !== loc.name ? `${loc.name} · ${loc.admin}` : loc.name;
    if (badgeEl) {
      badgeEl.hidden = false;
      badgeEl.textContent = loc.source === "manual" ? "手动选择" : loc.source === "ip" ? "自动定位" : "默认城市";
      badgeEl.className = "wb-weather-badge " + (loc.source === "default" ? "warn" : "");
      badgeEl.title = data.autoFallback ? "自动定位失败，已使用默认城市温州" : "";
    }
    if (updEl) {
      const cur = data.current || {};
      const cw = wxInfo(cur.code);
      const hhmm = new Date(data.fetchedAt || Date.now());
      const pad = (n) => String(n).padStart(2, "0");
      const parts = [];
      if (cur.temp != null) parts.push(`当前 ${Math.round(Number(cur.temp))}℃ ${cw.text}`);
      if (cur.wind != null) parts.push(`风 ${ConvertCore.beaufort(Number(cur.wind)).level} 级`);
      parts.push(`更新于 ${pad(hhmm.getHours())}:${pad(hhmm.getMinutes())}`);
      updEl.textContent = parts.join(" · ");
    }
  } else {
    if (locEl) locEl.textContent = wxState.loading ? "正在定位并获取天气…" : "天气暂未获取";
    if (badgeEl) badgeEl.hidden = true;
    if (updEl) updEl.textContent = "";
  }
  if (errEl) {
    if (wxState.error && !data) {
      errEl.hidden = false;
      errEl.innerHTML = `<span>天气获取失败：${esc(wxState.error)}</span><button type="button" class="wb-btn ghost small" id="btnWeatherRetry">重试</button>`;
      const retry = $("btnWeatherRetry");
      if (retry) retry.addEventListener("click", () => loadWeather(true));
    } else if (wxState.error && data) {
      errEl.hidden = false;
      errEl.innerHTML = `<span>刷新失败，显示的是上次天气：${esc(wxState.error)}</span><button type="button" class="wb-btn ghost small" id="btnWeatherRetry">重试</button>`;
      const retry = $("btnWeatherRetry");
      if (retry) retry.addEventListener("click", () => loadWeather(true));
    } else {
      errEl.hidden = true;
      errEl.innerHTML = "";
    }
  }
  if (!data) {
    alertsEl.innerHTML = "";
    daysEl.innerHTML = wxState.loading
      ? Array.from({ length: 7 })
          .map(() => `<div class="wx-day wx-day-skeleton"><div class="wx-skel w40"></div><div class="wx-skel wx-skel-ico"></div><div class="wx-skel w60"></div><div class="wx-skel w50"></div></div>`)
          .join("")
      : `<div class="wx-empty">${wxState.error ? "暂时没有天气数据，请点“刷新”重试。" : "正在准备天气…"}</div>`;
    return;
  }
  const days = Array.isArray(data.days) ? data.days : [];
  const dayModels = days.map((d, i) => {
    const w = wxInfo(d.code);
    const tips = wxDayTips(d);
    return {
      d,
      i,
      w,
      tips,
      label: wxDayLabel(d.date, i),
      windLevel: ConvertCore.beaufort(Math.max(Number(d.windMax) || 0, Number(d.gustMax) || 0)).level
    };
  });
  const grouped = new Map();
  for (const m of dayModels) {
    for (const t of m.tips) {
      const key = t.level + "|" + t.tag + "|" + t.text + "|" + (t.kb || "");
      let g = grouped.get(key);
      if (!g) {
        g = { ...t, days: [] };
        grouped.set(key, g);
      }
      g.days.push((m.label + " " + wxShortDate(m.d.date)).trim());
    }
  }
  const levelOrder = { danger: 0, warn: 1, info: 2 };
  const groupedList = Array.from(grouped.values()).sort((a, b) => (levelOrder[a.level] ?? 9) - (levelOrder[b.level] ?? 9));
  const alertHtml = groupedList.map(
    (t) =>
      `<div class="wx-alert ${t.level}">` +
      `<span class="wx-alert-tag">${esc(t.tag)}</span>` +
      `<span class="wx-alert-day">${esc(t.days.join("、"))}</span>` +
      `<span class="wx-alert-text">${esc(t.text)}</span>` +
      (t.kb ? `<button type="button" class="wx-alert-link" data-wx-kb="${esc(t.kb)}">查看 ${esc(t.kb)}</button>` : "") +
      `</div>`
  );
  if (!alertHtml.length) {
    alertsEl.innerHTML = `<div class="wx-alert ok"><span class="wx-alert-tag">平稳</span><span class="wx-alert-text">未来 7 天暂无明显作业气象风险；作业前仍请按对应 SOP 与现场作业许可确认。</span></div>`;
  } else {
    alertsEl.innerHTML = alertHtml.join("");
  }
  daysEl.innerHTML = dayModels
    .map((m) => {
      const d = m.d;
      const tags = [];
      const seen = new Set();
      for (const t of m.tips) {
        if (!seen.has(t.tag)) {
          seen.add(t.tag);
          tags.push(`<span class="wx-tag ${t.level}">${esc(t.tag)}</span>`);
        }
      }
      const hasDanger = m.tips.some((t) => t.level === "danger");
      const hasWarn = m.tips.some((t) => t.level === "warn" || t.level === "info");
      const prob = d.precipProb == null ? null : Math.round(Number(d.precipProb));
      return (
        `<div class="wx-day${m.i === 0 ? " today" : ""}${hasDanger ? " danger" : hasWarn ? " warn" : ""}" title="${esc(m.w.text)} · 风 ${m.windLevel} 级">` +
        `<div class="wx-day-top"><span class="wx-day-name">${esc(m.label)}</span><span class="wx-day-date">${esc(wxShortDate(d.date))}</span></div>` +
        `<div class="wx-ico ${esc(m.w.kind)}">${wxSvg(m.w.kind)}</div>` +
        `<div class="wx-day-text">${esc(m.w.text)}</div>` +
        `<div class="wx-day-temp"><b>${esc(wxPercent(d.tempMax))}</b><span> / ${esc(wxPercent(d.tempMin))}</span></div>` +
        `<div class="wx-day-meta"><span>风 ${m.windLevel} 级</span>${prob != null && prob >= 30 ? `<span>降水 ${prob}%</span>` : ""}</div>` +
        (tags.length ? `<div class="wx-day-tags">${tags.join("")}</div>` : "") +
        `</div>`
      );
    })
    .join("");
}
async function loadWeather(force) {
  if (!api.weatherGet) {
    wxState.error = "当前版本不支持天气功能";
    renderWeather();
    return;
  }
  if (wxState.loading) {
    if (force) wxState.pendingForce = true;
    return;
  }
  if (!force && wxState.data && Date.now() - wxState.lastAt < 2 * 60 * 60 * 1000) {
    renderWeather();
    return;
  }
  wxState.loading = true;
  wxState.error = "";
  renderWeather();
  try {
    const res = await api.weatherGet(!!force);
    if (res && res.ok && Array.isArray(res.days)) {
      wxState.data = res;
      wxState.lastAt = Date.now();
      wxState.error = "";
    } else {
      wxState.error = (res && res.error) || "获取失败";
    }
  } catch (e) {
    wxState.error = errMsg(e);
  }
  wxState.loading = false;
  renderWeather();
  if (wxState.pendingForce) {
    wxState.pendingForce = false;
    loadWeather(true);
  }
}
function updateWeatherPickerUI() {
  const form = $("weatherCityForm");
  if (form) form.hidden = !wxState.pickerOpen;
  renderWeatherCityResults();
}
function renderWeatherCityResults() {
  const box = $("weatherCityResults");
  if (!box) return;
  if (!wxState.pickerOpen) {
    box.hidden = true;
    box.innerHTML = "";
    return;
  }
  box.hidden = false;
  if (wxState.cityLoading) {
    box.innerHTML = `<div class="wx-city-hint">正在搜索城市…</div>`;
    return;
  }
  if (wxState.cityError) {
    box.innerHTML = `<div class="wx-city-hint err">${esc(wxState.cityError)}</div>`;
    return;
  }
  if (!wxState.cityResults.length) {
    box.innerHTML = wxState.cityKeyword
      ? `<div class="wx-city-hint">没有找到“${esc(wxState.cityKeyword)}”，换个城市名试试。</div>`
      : `<div class="wx-city-hint">输入城市名后点“搜索”，例如：温州、上海、杭州。</div>`;
    return;
  }
  box.innerHTML = wxState.cityResults
    .map((c, i) => {
      const meta = [c.admin, c.country].filter(Boolean).join(" · ");
      return (
        `<button type="button" class="wx-city-item" data-wx-city="${i}">` +
        `<span class="wx-city-name">${esc(c.name)}</span>` +
        `<span class="wx-city-admin">${esc(meta)}</span>` +
        `</button>`
      );
    })
    .join("");
}
async function searchWeatherCities(q) {
  const kw = String(q || "").trim();
  if (!kw) {
    toast("请输入城市名称");
    return;
  }
  wxState.cityKeyword = kw;
  wxState.cityLoading = true;
  wxState.cityError = "";
  wxState.cityResults = [];
  renderWeatherCityResults();
  try {
    const res = await api.weatherSearchCity(kw);
    if (res && res.ok) {
      wxState.cityResults = Array.isArray(res.results) ? res.results : [];
    } else {
      wxState.cityError = (res && res.error) || "城市搜索失败，请稍后重试";
    }
  } catch (e) {
    wxState.cityError = errMsg(e);
  }
  wxState.cityLoading = false;
  renderWeatherCityResults();
}
async function selectWeatherCity(c) {
  if (!c) return;
  wxState.pickerOpen = false;
  updateWeatherPickerUI();
  const ok = await persistSettings({
    weatherCity: { name: c.name, admin: c.admin || "", country: c.country || "中国", lat: c.lat, lon: c.lon }
  });
  if (!ok) return;
  toast("已切换城市：" + c.name);
  wxState.cityResults = [];
  await loadWeather(true);
}
async function useAutoWeatherLocation() {
  wxState.pickerOpen = false;
  updateWeatherPickerUI();
  const ok = await persistSettings({ weatherCity: null });
  if (!ok) return;
  toast("已切换为自动定位，正在获取当前位置…");
  await loadWeather(true);
}
function bindWeatherEvents() {
  const locateBtn = $("btnWeatherLocate");
  if (locateBtn) locateBtn.addEventListener("click", useAutoWeatherLocation);
  const refreshBtn = $("btnWeatherRefresh");
  if (refreshBtn) refreshBtn.addEventListener("click", () => loadWeather(true));
  const cityBtn = $("btnWeatherCity");
  if (cityBtn) {
    cityBtn.addEventListener("click", () => {
      wxState.pickerOpen = !wxState.pickerOpen;
      updateWeatherPickerUI();
      if (wxState.pickerOpen) setTimeout(() => { const inp = $("weatherCityInput"); if (inp) inp.focus(); }, 30);
    });
  }
  const cancelBtn = $("btnWeatherCityCancel");
  if (cancelBtn) {
    cancelBtn.addEventListener("click", () => {
      wxState.pickerOpen = false;
      updateWeatherPickerUI();
    });
  }
  const form = $("weatherCityForm");
  if (form) {
    form.addEventListener("submit", (e) => {
      e.preventDefault();
      const inp = $("weatherCityInput");
      searchWeatherCities(inp ? inp.value : "");
    });
  }
  const results = $("weatherCityResults");
  if (results) {
    results.addEventListener("click", (e) => {
      const btn = e.target.closest("[data-wx-city]");
      if (!btn) return;
      const idx = Number(btn.dataset.wxCity);
      const c = wxState.cityResults[idx];
      if (c) selectWeatherCity(c);
    });
  }
  const alerts = $("weatherAlerts");
  if (alerts) {
    alerts.addEventListener("click", (e) => {
      const btn = e.target.closest("[data-wx-kb]");
      if (!btn) return;
      openStandards(btn.dataset.wxKb || "");
    });
  }
}
function initWeather() {
  bindWeatherEvents();
  renderWeather();
  loadWeather(false);
  if (wxState.timer) clearInterval(wxState.timer);
  wxState.timer = setInterval(() => {
    if (!document.hidden) loadWeather(false);
  }, 5 * 60 * 1000);
}

/* ---------------- 划词工具条 ---------------- */
let selPayload = null;
let selShowTimer = null;
let selLastPoint = null;

function askAiProviderKey() {
  return cachedSettings && cachedSettings.askAiProvider === "workbuddy" ? "workbuddy" : "doubao_work";
}
function askAiProviderName() {
  return askAiProviderKey() === "workbuddy" ? "WorkBuddy" : "豆包";
}
function updateSelAiLabel() {
  const label = $("selAiLabel");
  if (label) label.textContent = "问 AI · " + askAiProviderName();
  const bar = $("selBar");
  const aiBtn = bar && bar.querySelector('[data-sel-action="ai"]');
  if (aiBtn) aiBtn.title = "把选中内容发给" + askAiProviderName() + "提问";
}
function hideSelectionBar() {
  const bar = $("selBar");
  if (bar) bar.hidden = true;
  selPayload = null;
}
function captureSelectionForBar(point, target) {
  // 修改说明书模式：文字都在 textarea 里，window.getSelection 取不到，需走 selectionStart/End
  const editWrap = $("editWrap");
  const isEditArea = (n) => !!(n && n.tagName === "TEXTAREA" && n.classList && n.classList.contains("wb-ef-input"));
  const ae = document.activeElement;
  const ta = isEditArea(ae) ? ae : (isEditArea(target) ? target : null);
  if (ta && editWrap && !editWrap.hidden) {
    const s = ta.selectionStart;
    const e = ta.selectionEnd;
    if (typeof s === "number" && typeof e === "number" && e > s) {
      const text = String(ta.value || "").slice(s, e).replace(/\u00a0/g, " ").trim();
      if (!text) return null;
      let rect;
      if (point && typeof point.x === "number") {
        rect = { left: point.x, top: point.y, bottom: point.y, width: 0, height: 0 };
      } else {
        const r = ta.getBoundingClientRect();
        rect = { left: r.left + r.width / 2, top: r.top + 24, bottom: r.top + 24, width: 0, height: 0 };
      }
      return { text: text.slice(0, 4000), context: "edit", rect };
    }
  }
  const sel = window.getSelection && window.getSelection();
  if (!sel || !sel.rangeCount || sel.isCollapsed) return null;
  const text = String(sel.toString() || "").replace(/\u00a0/g, " ").trim();
  if (!text) return null;
  const range = sel.getRangeAt(0);
  const node = range.commonAncestorContainer;
  const el = node && node.nodeType === 3 ? node.parentElement : node;
  if (!el || !el.closest) return null;
  if (el.closest("input, textarea, select, [contenteditable='true'], [contenteditable=''], #selBar")) return null;
  const stdView = $("standardsView");
  const workView = $("workView");
  const inStd = !!(stdView && !stdView.hidden && el.closest("#standardsView"));
  const inWork = !!(workView && !workView.hidden && el.closest("#workView"));
  if (!inStd && !inWork) return null;
  let rect = range.getBoundingClientRect();
  const rects = range.getClientRects();
  if (rects && rects.length) {
    const r = rects[rects.length - 1];
    if (r && (r.width || r.height)) rect = r;
  }
  if (!rect || (!rect.width && !rect.height)) return null;
  return {
    text: text.slice(0, 4000),
    context: inStd ? "standards" : "work",
    rect: { left: rect.left, top: rect.top, bottom: rect.bottom, width: rect.width, height: rect.height }
  };
}
function showSelectionBar(payload) {
  const bar = $("selBar");
  if (!bar) return;
  selPayload = payload;
  const kbBtn = bar.querySelector('[data-sel-action="kb"]');
  if (kbBtn) kbBtn.hidden = payload.context === "standards";
  updateSelAiLabel();
  bar.hidden = false;
  const bw = bar.offsetWidth;
  const bh = bar.offsetHeight;
  let left = payload.rect.left + payload.rect.width / 2 - bw / 2;
  left = Math.max(8, Math.min(left, window.innerWidth - bw - 8));
  let top = payload.rect.top - bh - 8;
  if (top < 8) top = Math.min(window.innerHeight - bh - 8, payload.rect.bottom + 8);
  bar.style.left = Math.round(left) + "px";
  bar.style.top = Math.round(top) + "px";
}
function evaluateSelectionBar(point, target) {
  clearTimeout(selShowTimer);
  selShowTimer = setTimeout(() => {
    const p = captureSelectionForBar(point, target);
    if (p) showSelectionBar(p);
    else hideSelectionBar();
  }, 0);
}
async function waitForWebTabReady(tab, timeoutMs) {
  const start = Date.now();
  while (Date.now() - start < timeoutMs) {
    if (!tab || tab.closed || !shared.tabs.includes(tab)) return false;
    if (tab.web && tab.web.ready) return true;
    await new Promise((r) => setTimeout(r, 200));
  }
  return !!(tab && !tab.closed && tab.web && tab.web.ready);
}
async function askAiWithText(text) {
  const raw = String(text || "").trim();
  if (!raw) return;
  const key = askAiProviderKey();
  const name = askAiProviderName();
  openProviderTab(key);
  const tab = shared.tabs.find((t) => t.kind === "web" && t.web && t.web.key === key);
  if (!tab || !api.webTabFeed) {
    toast("当前版本不支持划词问 AI");
    return;
  }
  toast("正在打开" + name + "并填入选中内容…");
  const ready = await waitForWebTabReady(tab, 20000);
  if (!ready) {
    try { await api.copyText(raw); } catch {}
    toast("页面还在加载，已把选中内容复制到剪贴板，可手动粘贴提问");
    return;
  }
  try {
    const res = await api.webTabFeed(tab.id, "ask", "full", { text: raw, prefix: "请解释以下内容：\n\n" });
    if (res && res.message) toast(res.message);
    else if (res && res.error) toast(res.error);
  } catch (e) {
    try { await api.copyText(raw); } catch {}
    toast("填入失败，已把选中内容复制到剪贴板：" + errMsg(e));
  }
}
function searchBingWithText(text) {
  const q = String(text || "").replace(/\s+/g, " ").trim().slice(0, 180);
  if (!q) return;
  openProviderTab("bing", { url: "https://www.bing.com/search?q=" + encodeURIComponent(q), name: "必应搜索", newTab: true });
}
async function searchKnowledgeWithText(text) {
  const raw = String(text || "").replace(/\s+/g, " ").trim().slice(0, 200);
  if (!raw) return;
  let q = raw;
  try {
    if (!stdManual) await ensureStdManual();
    if (stdManual && StdCore) {
      const exact = StdCore.search(stdManual.entries, raw, "all");
      if (!exact.length) {
        const cands = StdCore.suggestQueries ? StdCore.suggestQueries(raw) : [];
        for (const c of cands) {
          if (StdCore.search(stdManual.entries, c, "all").length) {
            q = c;
            break;
          }
        }
      }
    }
  } catch {}
  openStandards(q.slice(0, 80));
}
function bindSelectionBar() {
  const bar = $("selBar");
  if (!bar) return;
  bar.addEventListener("mousedown", (e) => e.preventDefault());
  bar.addEventListener("click", (e) => {
    const btn = e.target.closest ? e.target.closest("[data-sel-action]") : null;
    if (!btn) return;
    const payload = selPayload;
    if (!payload || !payload.text) return;
    const action = btn.dataset.selAction;
    hideSelectionBar();
    try {
      const sel = window.getSelection();
      if (sel) sel.removeAllRanges();
    } catch {}
    if (action === "ai") askAiWithText(payload.text);
    else if (action === "search") searchBingWithText(payload.text);
    else if (action === "kb") searchKnowledgeWithText(payload.text);
  });
  document.addEventListener("mouseup", (e) => {
    if (e.target && e.target.closest && e.target.closest("#selBar")) return;
    selLastPoint = { x: e.clientX, y: e.clientY };
    evaluateSelectionBar(selLastPoint, e.target);
  });
  document.addEventListener("keyup", (e) => {
    if (e.key === "Escape") {
      hideSelectionBar();
      return;
    }
    if (e.shiftKey || e.key === "Shift" || e.key === "ArrowLeft" || e.key === "ArrowRight" || e.key === "ArrowUp" || e.key === "ArrowDown") {
      evaluateSelectionBar(null, e.target);
    }
  });
  document.addEventListener("mousedown", (e) => {
    if (e.target && e.target.closest && e.target.closest("#selBar")) return;
    hideSelectionBar();
  }, true);
  document.addEventListener("scroll", () => hideSelectionBar(), true);
  window.addEventListener("resize", hideSelectionBar);
  updateSelAiLabel();
}

/* ---------------- 首页：日程与待办 ---------------- */
const WEEK_CN = ["周日", "周一", "周二", "周三", "周四", "周五", "周六"];
let todoSaveTimer = null;
let todoCalTimer = null;
const calState = { y: new Date().getFullYear(), m: new Date().getMonth(), sel: "", holidays: {}, events: {}, calOk: false, slideDir: "" };
const LUNAR_FMT = (() => {
  try {
    return new Intl.DateTimeFormat("zh-CN-u-ca-chinese", { year: "numeric", month: "long", day: "numeric" });
  } catch {
    return null;
  }
})();
const LUNAR_DAY_NAMES = ["初一", "初二", "初三", "初四", "初五", "初六", "初七", "初八", "初九", "初十", "十一", "十二", "十三", "十四", "十五", "十六", "十七", "十八", "十九", "二十", "廿一", "廿二", "廿三", "廿四", "廿五", "廿六", "廿七", "廿八", "廿九", "三十"];
const lunarCache = new Map();
function lunarLabel(d) {
  if (!LUNAR_FMT) return "";
  const key = d.getFullYear() + "-" + d.getMonth() + "-" + d.getDate();
  if (lunarCache.has(key)) return lunarCache.get(key);
  let out = "";
  try {
    const parts = LUNAR_FMT.formatToParts(d);
    let monthName = "";
    let dayNum = 0;
    for (const p of parts) {
      if (p.type === "month") monthName = String(p.value || "");
      else if (p.type === "day") dayNum = Number(String(p.value || "").replace(/[^\d]/g, ""));
    }
    const shortMonth = monthName.replace("十一月", "冬月").replace("十二月", "腊月");
    if (dayNum === 1) out = shortMonth;
    else if (dayNum >= 1 && dayNum <= 30) out = LUNAR_DAY_NAMES[dayNum - 1];
  } catch {
    out = "";
  }
  lunarCache.set(key, out);
  return out;
}
function ensureHolidays(years) {
  if (!api.holidaysGet) return Promise.resolve();
  return api
    .holidaysGet(years || [calState.y])
    .then((r) => {
      if (r && r.ok && r.years && typeof r.years === "object") {
        for (const y of Object.keys(r.years)) {
          if (r.years[y] && typeof r.years[y] === "object") Object.assign(calState.holidays, r.years[y]);
        }
        renderCalendar();
      }
    })
    .catch(() => {});
}
function updateCalSource(text) {
  const el = $("calSource");
  if (!el) return;
  el.textContent = text || "";
  el.title = text || "";
}
function loadWindowsCalendar(force) {
  if (!api.calGet) return Promise.resolve();
  return api
    .calGet(!!force)
    .then((r) => {
      calState.events = {};
      if (r && r.ok && Array.isArray(r.items)) {
        for (const it of r.items) {
          if (!it || !it.date) continue;
          (calState.events[it.date] = calState.events[it.date] || []).push(it);
        }
        calState.calOk = true;
        updateCalSource("Windows 本地日历已读取 " + (r.items.length || 0) + " 条");
      } else {
        calState.calOk = false;
        updateCalSource(r && r.error ? "Windows 日历暂不可用" : "");
      }
    })
    .catch(() => {
      calState.calOk = false;
      updateCalSource("Windows 日历暂不可用");
    });
}
function renderCalFilter() {
  const bar = $("calFilterBar");
  if (!bar) return;
  if (!calState.sel) {
    bar.hidden = true;
    bar.textContent = "";
    return;
  }
  bar.hidden = false;
  bar.innerHTML = "";
  const m = calState.sel.match(/^\d{4}-(\d{2})-(\d{2})$/);
  const label = m ? Number(m[1]) + "月" + Number(m[2]) + "日的待办" : calState.sel + " 的待办";
  const h = calState.holidays[calState.sel];
  const sp = document.createElement("span");
  sp.className = "wb-cal-filter-text";
  sp.textContent = "正在查看 " + label + (h ? " · " + h.name + (h.holiday ? "（休）" : "（调休上班）") : "");
  const btn = document.createElement("button");
  btn.type = "button";
  btn.className = "wb-cal-filter-clear";
  btn.textContent = "显示全部";
  btn.addEventListener("click", () => {
    calState.sel = "";
    const due = $("todoDue");
    if (due) due.value = "";
    renderCalendar();
    renderTodos();
  });
  bar.appendChild(sp);
  bar.appendChild(btn);
}
function renderCalEvents() {
  const box = $("calEvents");
  if (!box) return;
  if (!calState.sel) {
    box.hidden = true;
    box.innerHTML = "";
    return;
  }
  const evs = (calState.events[calState.sel] || []).slice().sort((a, b) => String(a.start || "").localeCompare(String(b.start || "")));
  if (!evs.length) {
    box.hidden = true;
    box.innerHTML = "";
    return;
  }
  box.hidden = false;
  box.innerHTML = "";
  const head = document.createElement("div");
  head.className = "wb-cal-events-h";
  head.textContent = "Windows 日历 · " + evs.length + " 项";
  box.appendChild(head);
  for (const e of evs) {
    const row = document.createElement("div");
    row.className = "wb-cal-event";
    const time = document.createElement("span");
    time.className = "t";
    time.textContent = e.allDay ? "全天" : (e.start || "") + (e.end ? "–" + e.end : "");
    const sub = document.createElement("span");
    sub.className = "s";
    sub.textContent = e.subject || "（无标题）";
    row.appendChild(time);
    row.appendChild(sub);
    if (e.location) {
      const loc = document.createElement("span");
      loc.className = "l";
      loc.textContent = e.location;
      row.appendChild(loc);
    }
    row.title = [e.start, e.end, e.subject, e.location].filter(Boolean).join(" ");
    box.appendChild(row);
  }
}
function renderCalendar() {
  const grid = $("calGrid");
  const title = $("calTitle");
  if (!grid || !title) return;
  const y = calState.y;
  const m = calState.m;
  title.textContent = y + "年" + (m + 1) + "月";
  const today = todoDateStr(0);
  const first = new Date(y, m, 1);
  const offset = (first.getDay() + 6) % 7; // 周一为一周第一天
  let html = "";
  for (let i = 0; i < 42; i++) {
    const d = new Date(y, m, 1 - offset + i);
    const ds = d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0");
    const h = calState.holidays[ds];
    const hasTodo = (state.todos || []).some((t) => t.due === ds && !t.done);
    const hasEv = (calState.events[ds] || []).length > 0;
    const wd = d.getDay();
    const cls = ["wb-cal-cell"];
    if (d.getMonth() !== m) cls.push("other");
    if (ds === today) cls.push("today");
    if (ds === calState.sel) cls.push("sel");
    if (wd === 0 || wd === 6) cls.push("weekend");
    const lunar = lunarLabel(d);
    const tip = [ds, lunar, h ? h.name + (h.holiday ? "（休）" : "（调休上班）") : ""].filter(Boolean).join(" ");
    html +=
      `<button type="button" class="${cls.join(" ")}" data-cal-day="${ds}" title="${esc(tip)}">` +
      `<span class="wb-cal-d">${d.getDate()}</span>` +
      `<span class="wb-cal-lunar">${esc(lunar)}</span>` +
      (h ? `<i class="wb-cal-tag ${h.holiday ? "hui" : "ban"}">${h.holiday ? "休" : "班"}</i>` : "") +
      `<span class="wb-cal-dots">` +
      (hasTodo ? `<i class="dot todo"></i>` : "") +
      (hasEv ? `<i class="dot win"></i>` : "") +
      `</span>` +
      `</button>`;
  }
  grid.innerHTML = html;
  if (calState.slideDir) {
    const dir = calState.slideDir;
    calState.slideDir = "";
    grid.classList.remove("slide-left", "slide-right");
    void grid.offsetWidth;
    grid.classList.add(dir === "next" ? "slide-left" : "slide-right");
  }
  renderCalFilter();
  renderCalEvents();
}
function shiftCalMonth(delta) {
  const d = new Date(calState.y, calState.m + delta, 1);
  calState.y = d.getFullYear();
  calState.m = d.getMonth();
  calState.slideDir = delta > 0 ? "next" : "prev";
  renderCalendar();
  ensureHolidays([calState.y]);
}
function bindCalendar() {
  const grid = $("calGrid");
  if (grid) {
    grid.addEventListener("click", (e) => {
      const btn = e.target && e.target.closest ? e.target.closest("[data-cal-day]") : null;
      if (!btn) return;
      const ds = btn.getAttribute("data-cal-day");
      calState.sel = calState.sel === ds ? "" : ds;
      const due = $("todoDue");
      if (due) due.value = calState.sel || "";
      renderCalendar();
      renderTodos();
    });
  }
  const prev = $("calPrev");
  if (prev) prev.addEventListener("click", () => shiftCalMonth(-1));
  const next = $("calNext");
  if (next) next.addEventListener("click", () => shiftCalMonth(1));
  const todayBtn = $("calTodayBtn");
  if (todayBtn)
    todayBtn.addEventListener("click", () => {
      const now = new Date();
      calState.y = now.getFullYear();
      calState.m = now.getMonth();
      calState.sel = todoDateStr(0);
      const due = $("todoDue");
      if (due) due.value = calState.sel;
      renderCalendar();
      renderTodos();
      ensureHolidays([calState.y]);
      loadWindowsCalendar(false).then(() => renderCalendar());
    });
  const reload = $("calReload");
  if (reload)
    reload.addEventListener("click", async () => {
      if (reload.disabled) return;
      reload.disabled = true;
      reload.textContent = "刷新中…";
      await loadWindowsCalendar(true);
      reload.disabled = false;
      reload.textContent = "刷新日历";
      renderCalendar();
    });
}
function todoDateStr(offsetDays) {
  const d = new Date();
  d.setDate(d.getDate() + (offsetDays || 0));
  return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0");
}
function renderTodoTodayLabel() {
  const el = $("todoToday");
  if (!el) return;
  const d = new Date();
  el.textContent = d.getMonth() + 1 + "月" + d.getDate() + "日 " + WEEK_CN[d.getDay()];
}
function todoDueLabel(due, done) {
  if (!due) return { text: "", cls: "" };
  const today = todoDateStr(0);
  if (due === today) return { text: "今天", cls: "today" };
  if (due === todoDateStr(1)) return { text: "明天", cls: "soon" };
  const m = due.match(/^\d{4}-(\d{2})-(\d{2})$/);
  const show = m ? Number(m[1]) + "月" + Number(m[2]) + "日" : due;
  if (!done && due < today) return { text: "已逾期 · " + show, cls: "over" };
  return { text: show, cls: "" };
}
function sortTodos(items) {
  const today = todoDateStr(0);
  const rank = (t) => {
    if (t.done) return 3;
    if (t.due && t.due < today) return 0;
    if (t.due) return 1;
    return 2;
  };
  return items.slice().sort((a, b) => {
    const ra = rank(a);
    const rb = rank(b);
    if (ra !== rb) return ra - rb;
    if (a.due && b.due && a.due !== b.due) return a.due < b.due ? -1 : 1;
    if (!!a.due !== !!b.due) return a.due ? -1 : 1;
    return (a.createdAt || 0) - (b.createdAt || 0);
  });
}
function renderTodos() {
  renderTodoTodayLabel();
  const box = $("todoList");
  if (!box) return;
  const all = sortTodos(Array.isArray(state.todos) ? state.todos : []);
  const items = calState.sel ? all.filter((t) => t.due === calState.sel) : all;
  box.textContent = "";
  renderCalendar();
  if (!items.length) {
    const em = document.createElement("div");
    em.className = "wb-todo-empty";
    em.textContent = calState.sel
      ? "这一天没有待办，可在上方输入框添加（日期已自动带入）。"
      : "暂无待办，输入一条事项回车即可保存。";
    box.appendChild(em);
    return;
  }
  for (const t of items) {
    const row = document.createElement("div");
    row.className = "wb-todo-item" + (t.done ? " done" : "");
    const cb = document.createElement("input");
    cb.type = "checkbox";
    cb.className = "wb-todo-check";
    cb.checked = !!t.done;
    cb.title = t.done ? "标记为未完成" : "标记为已完成";
    cb.addEventListener("change", () => {
      t.done = cb.checked;
      scheduleSaveTodos();
      renderTodos();
    });
    const main = document.createElement("div");
    main.className = "wb-todo-main";
    const txt = document.createElement("span");
    txt.className = "wb-todo-text";
    txt.textContent = t.text;
    txt.title = t.text;
    main.appendChild(txt);
    const dl = todoDueLabel(t.due, t.done);
    if (dl.text) {
      const chip = document.createElement("span");
      chip.className = "wb-todo-due" + (dl.cls ? " " + dl.cls : "");
      chip.textContent = dl.text;
      main.appendChild(chip);
    }
    const del = document.createElement("button");
    del.type = "button";
    del.className = "wb-todo-del";
    del.title = "删除这条待办";
    del.textContent = "×";
    del.addEventListener("click", () => {
      state.todos = (state.todos || []).filter((x) => x.id !== t.id);
      scheduleSaveTodos();
      renderTodos();
    });
    row.appendChild(cb);
    row.appendChild(main);
    row.appendChild(del);
    box.appendChild(row);
  }
}
function scheduleSaveTodos() {
  if (todoSaveTimer) clearTimeout(todoSaveTimer);
  todoSaveTimer = setTimeout(async () => {
    todoSaveTimer = null;
    try {
      if (api.todosSave) await api.todosSave(state.todos || []);
    } catch {}
  }, 300);
}
async function initTodo() {
  renderTodoTodayLabel();
  try {
    if (api.todosGet) {
      const r = await api.todosGet();
      state.todos = r && Array.isArray(r.items) ? r.items : [];
    } else {
      state.todos = [];
    }
  } catch {
    state.todos = [];
  }
  renderTodos();
  const input = $("todoInput");
  const dueEl = $("todoDue");
  const addBtn = $("btnTodoAdd");
  const add = () => {
    if (!input) return;
    let text = input.value.trim();
    if (!text) return;
    let due = calState.sel || "";
    const prefix = text.match(/^(今天|明天|后天)[，,：:\s]*/);
    if (prefix) {
      const map = { 今天: 0, 明天: 1, 后天: 2 };
      due = todoDateStr(map[prefix[1]]);
      text = text.slice(prefix[0].length).trim();
      if (!text) return;
    }
    state.todos = state.todos || [];
    state.todos.push({
      id: String(Date.now()) + Math.random().toString(36).slice(2, 6),
      text,
      due,
      done: false,
      createdAt: Date.now()
    });
    input.value = "";
    if (dueEl) dueEl.value = calState.sel || "";
    scheduleSaveTodos();
    renderTodos();
  };
  if (input) {
    input.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        add();
      }
    });
  }
  if (addBtn) addBtn.addEventListener("click", add);
  bindCalendar();
  renderCalendar();
  ensureHolidays([calState.y]);
  loadWindowsCalendar(false).then(() => renderCalendar());
  if (todoCalTimer) clearInterval(todoCalTimer);
  todoCalTimer = setInterval(() => {
    if (document.hidden) return;
    ensureHolidays([calState.y]);
    loadWindowsCalendar(false).then(() => renderCalendar());
  }, 30 * 60 * 1000);
}

/* ---------------- 首页板块拖拽排序 ---------------- */
const HOME_SECTION_KEYS = ["audit", "history", "todo", "templates", "writing", "quick", "tools", "weather"];
let homeSortKey = "";
let homeSorting = false;
function setHomeSorting(on) {
  const next = !!on;
  const inner = document.querySelector("#homeView .wb-home-inner");
  if (!inner) return;
  homeSorting = next;
  inner.classList.toggle("home-sorting", next);
  if (!next) {
    homeSortKey = "";
    clearHomeSortMarks(inner);
  }
  const btn = $("btnHomeSort");
  const txt = $("homeSortBtnText");
  if (btn) {
    btn.classList.toggle("active", next);
    btn.setAttribute("aria-pressed", next ? "true" : "false");
    btn.title = next ? "完成排序，退出调整模式" : "调整首页板块顺序";
  }
  if (txt) txt.textContent = next ? "完成排序" : "调整顺序";
}
function getHomeSections() {
  return {
    inner: document.querySelector("#homeView .wb-home-inner"),
    audit: $("homeAuditSlot"),
    history: $("homeHistory"),
    todo: $("homeTodo"),
    templates: $("homeTemplates"),
    writing: $("homeWriting"),
    quick: $("homeQuick"),
    tools: $("homeTools"),
    weather: $("homeWeather")
  };
}
function normalizeHomeOrder(order) {
  const out = [];
  if (Array.isArray(order)) {
    for (const k of order) {
      const key = String(k || "");
      if (HOME_SECTION_KEYS.includes(key) && !out.includes(key)) out.push(key);
    }
  }
  for (const k of HOME_SECTION_KEYS) if (!out.includes(k)) out.push(k);
  return out;
}
function applyHomeOrder(order) {
  const s = getHomeSections();
  if (!s.inner) return;
  const search = $("homeStdForm");
  let anchor = search && search.parentNode === s.inner ? search : s.inner.firstElementChild;
  for (const key of normalizeHomeOrder(order)) {
    const el = s[key];
    if (!el) continue;
    if (anchor && anchor.parentNode === s.inner) anchor.insertAdjacentElement("afterend", el);
    else s.inner.appendChild(el);
    anchor = el;
  }
}
function getHomeOrderFromDom() {
  const order = [];
  const s = getHomeSections();
  if (!s.inner) return HOME_SECTION_KEYS.slice();
  for (const el of s.inner.children) {
    const key = el.dataset && el.dataset.homeSection;
    if (key && HOME_SECTION_KEYS.includes(key) && !order.includes(key)) order.push(key);
  }
  return normalizeHomeOrder(order);
}
function clearHomeSortMarks(inner) {
  const root = inner || document.querySelector("#homeView .wb-home-inner");
  if (!root) return;
  root.querySelectorAll("[data-home-section]").forEach((el) => {
    el.classList.remove("wb-sort-before", "wb-sort-after", "wb-sort-dragging");
    el.removeAttribute("draggable");
  });
}
function makeSortHandle() {
  const h = document.createElement("button");
  h.type = "button";
  h.className = "wb-sort-handle";
  h.title = "按住拖动，调整板块上下顺序";
  h.setAttribute("aria-label", "拖动调整板块顺序");
  h.innerHTML = '<svg viewBox="0 0 10 16" width="10" height="16" fill="currentColor" aria-hidden="true"><circle cx="3" cy="3" r="1.35"/><circle cx="7" cy="3" r="1.35"/><circle cx="3" cy="8" r="1.35"/><circle cx="7" cy="8" r="1.35"/><circle cx="3" cy="13" r="1.35"/><circle cx="7" cy="13" r="1.35"/></svg>';
  return h;
}
function initHomeSort() {
  const s = getHomeSections();
  if (!s.inner) return;
  const hosts = {
    audit: { host: s.audit, mode: "prepend" },
    history: { host: s.history && s.history.querySelector(".wb-home-history-head"), mode: "append" },
    todo: { host: s.todo && s.todo.querySelector(".wb-todo-head"), mode: "append" },
    templates: { host: s.templates && s.templates.querySelector(".wb-tpl-head"), mode: "append" },
    writing: { host: s.writing && s.writing.querySelector(".wb-quick-head"), mode: "append" },
    quick: { host: s.quick && s.quick.querySelector(".wb-quick-head"), mode: "append" },
    tools: { host: s.tools, mode: "append" },
    weather: { host: s.weather && s.weather.querySelector(".wb-weather-head"), mode: "append" }
  };
  for (const key of HOME_SECTION_KEYS) {
    const el = s[key];
    if (!el) continue;
    el.dataset.homeSection = key;
    const cfg = hosts[key];
    if (!cfg || !cfg.host) continue;
    const handle = makeSortHandle();
    if (cfg.mode === "prepend") cfg.host.insertBefore(handle, cfg.host.firstChild);
    else cfg.host.appendChild(handle);
    handle.addEventListener("mousedown", (e) => {
      if (e.button !== 0 || !homeSorting) return;
      el.setAttribute("draggable", "true");
    });
    handle.addEventListener("click", (e) => {
      e.preventDefault();
      e.stopPropagation();
    });
    el.addEventListener("dragstart", (e) => {
      if (!el.draggable) {
        e.preventDefault();
        return;
      }
      homeSortKey = key;
      e.stopPropagation();
      s.inner.querySelectorAll("[data-home-section]").forEach((other) => {
        other.classList.remove("wb-sort-before", "wb-sort-after", "wb-sort-dragging");
      });
      el.classList.add("wb-sort-dragging");
      try {
        e.dataTransfer.effectAllowed = "move";
        e.dataTransfer.setData("application/x-wb-home-section", key);
        e.dataTransfer.setData("text/plain", key);
      } catch {}
    });
    el.addEventListener("dragend", () => {
      homeSortKey = "";
      clearHomeSortMarks(s.inner);
    });
  }
  const sortBtn = $("btnHomeSort");
  if (sortBtn) sortBtn.addEventListener("click", () => setHomeSorting(!homeSorting));
  window.addEventListener("mouseup", () => {
    if (homeSortKey) return;
    s.inner.querySelectorAll("[data-home-section][draggable='true']").forEach((el) => el.removeAttribute("draggable"));
  });
  s.inner.addEventListener("dragover", (e) => {
    if (!homeSortKey) return;
    const over = e.target && e.target.closest && e.target.closest("[data-home-section]");
    if (!over || !s.inner.contains(over)) return;
    e.preventDefault();
    e.stopPropagation();
    try {
      e.dataTransfer.dropEffect = "move";
    } catch {}
    s.inner.querySelectorAll("[data-home-section]").forEach((el) => {
      if (el !== over) el.classList.remove("wb-sort-before", "wb-sort-after");
    });
    if (over.dataset.homeSection === homeSortKey) {
      over.classList.remove("wb-sort-before", "wb-sort-after");
      return;
    }
    const rect = over.getBoundingClientRect();
    const after = e.clientY > rect.top + rect.height / 2;
    over.classList.toggle("wb-sort-before", !after);
    over.classList.toggle("wb-sort-after", after);
  });
  s.inner.addEventListener("drop", (e) => {
    if (!homeSortKey) return;
    const over = e.target && e.target.closest && e.target.closest("[data-home-section]");
    if (!over || !s.inner.contains(over)) return;
    e.preventDefault();
    e.stopPropagation();
    const draggedKey = homeSortKey;
    const overKey = over.dataset.homeSection;
    if (overKey && overKey !== draggedKey) {
      const dragged = s[draggedKey];
      const rect = over.getBoundingClientRect();
      const after = e.clientY > rect.top + rect.height / 2;
      if (after) over.insertAdjacentElement("afterend", dragged);
      else over.insertAdjacentElement("beforebegin", dragged);
      persistSettings({ homeOrder: getHomeOrderFromDom() });
    }
    homeSortKey = "";
    clearHomeSortMarks(s.inner);
  });
}

/* ---------------- init ---------------- */
async function loadInitialSettings() {
  try {
    state.settings = await api.getSettings();
    cachedSettings = state.settings;
  } catch (e) {
    toast("读取设置失败：" + errMsg(e));
  }
  updateModelChip();
  updateSelAiLabel();
}

/* ---------------- 远程公告（OSS announcements.json） ---------------- */
const annState = { items: [], dismissed: [], loaded: false };
function annTime(v, isEnd) {
  const s = String(v || "").trim();
  if (!s) return 0;
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) {
    const p = s.split("-").map((x) => parseInt(x, 10));
    const t = new Date(p[0], p[1] - 1, p[2]).getTime();
    return isEnd ? t + 86400000 - 1 : t;
  }
  const t = Date.parse(s);
  return isNaN(t) ? 0 : t;
}
function annIsActive(it, now) {
  const s = annTime(it.startAt, false);
  const e = annTime(it.endAt, true);
  return (!s || now >= s) && (!e || now <= e);
}
function renderAnnouncements() {
  const now = Date.now();
  const items = Array.isArray(annState.items) ? annState.items : [];
  const dismissed = new Set(annState.dismissed || []);
  const active = items.filter((it) => annIsActive(it, now));
  const banner = $("annBanner");
  if (banner) {
    const pick = active.find((it) => !dismissed.has(it.id));
    banner.hidden = !pick;
    if (pick) {
      banner.classList.toggle("warn", pick.type === "warn");
      const tag = $("annBannerTag");
      if (tag) tag.textContent = pick.type === "warn" ? "提醒" : "消息";
      const txt = $("annBannerText");
      if (txt) txt.textContent = pick.text || "";
      const link = $("annBannerLink");
      if (link) {
        link.hidden = !pick.url;
        link.textContent = pick.linkText || "查看详情";
        link.onclick = pick.url ? () => api.openExternalUrl(pick.url) : null;
      }
      const close = $("annBannerClose");
      if (close) close.onclick = () => dismissAnnouncement(pick.id);
    }
  }
  const dot = $("annDot");
  if (dot) dot.hidden = !active.some((it) => !dismissed.has(it.id));
  renderAnnHistoryList(active);
}
function renderAnnHistoryList(active) {
  const box = $("annHistoryList");
  if (!box) return;
  const items = Array.isArray(annState.items) ? annState.items : [];
  if (!items.length) {
    box.innerHTML = `<div class="wb-ann-empty">暂无消息</div>`;
    return;
  }
  const activeIds = new Set((active || []).map((it) => it.id));
  const ts = (it) => annTime(it.startAt, false) || annTime(it.endAt, false) || 0;
  const sorted = items.slice().sort((a, b) => ts(b) - ts(a));
  box.innerHTML = sorted
    .map((it) => {
      const isActive = activeIds.has(it.id);
      const tag = isActive ? (it.type === "warn" ? "提醒" : "消息") : "已过期";
      const tagCls = isActive ? (it.type === "warn" ? "warn" : "") : "expired";
      const date = String(it.startAt || "").slice(0, 10);
      const link = it.url
        ? `<button type="button" class="wb-ann-item-link" data-ann-url="${esc(it.url)}">${esc(it.linkText || "查看详情")}</button>`
        : "";
      return `<div class="wb-ann-item"><div class="wb-ann-item-head"><span class="wb-ann-item-tag ${tagCls}">${tag}</span>${date ? `<span>${esc(date)}</span>` : ""}</div><div class="wb-ann-item-text">${esc(it.text)}</div>${link}</div>`;
    })
    .join("");
}
async function dismissAnnouncement(id) {
  const key = String(id || "");
  if (!key) return;
  if (!annState.dismissed.includes(key)) annState.dismissed.push(key);
  renderAnnouncements();
  try {
    if (api.announceDismiss) {
      const r = await api.announceDismiss(key);
      if (r && Array.isArray(r.dismissed)) annState.dismissed = r.dismissed;
    }
  } catch {}
  renderAnnouncements();
}
function applyAnnouncementsPayload(p) {
  if (!p) return;
  if (Array.isArray(p.items)) annState.items = p.items;
  if (Array.isArray(p.dismissed)) annState.dismissed = p.dismissed;
  annState.loaded = true;
  renderAnnouncements();
}
async function refreshAnnouncements() {
  try {
    if (!api.announceRefresh) return;
    const r = await api.announceRefresh();
    applyAnnouncementsPayload(r);
  } catch {}
}
function initAnnouncements() {
  const entry = $("btnAnnHistory");
  const panel = $("annHistoryPanel");
  if (entry && panel) {
    entry.onclick = (e) => {
      e.stopPropagation();
      const willOpen = panel.hidden;
      panel.hidden = !willOpen;
      if (willOpen) {
        renderAnnouncements();
        refreshAnnouncements();
      }
    };
    document.addEventListener("click", (e) => {
      if (!panel.hidden && !(e.target && e.target.closest && e.target.closest(".wb-ann-entry-wrap"))) panel.hidden = true;
    });
    document.addEventListener("keydown", (e) => {
      if (e.key === "Escape" && !panel.hidden) panel.hidden = true;
    });
    const list = $("annHistoryList");
    if (list) {
      list.addEventListener("click", (e) => {
        const b = e.target && e.target.closest ? e.target.closest("[data-ann-url]") : null;
        if (b && api.openExternalUrl) api.openExternalUrl(b.dataset.annUrl);
      });
    }
  }
  if (api.onAnnouncements) api.onAnnouncements((p) => applyAnnouncementsPayload(p));
  if (api.announceGet) {
    api
      .announceGet()
      .then((p) => applyAnnouncementsPayload(p))
      .catch(() => {});
  }
}

async function init() {
  applyStaticIcons();
  bindEvents();
  initTemplates();
  bindTabDrag();
  initWebTabBridge();
  bindSettingsEvents();
  bindStandardsEvents();
  bindSelectionBar();
  bindCustomLinkEvents();
  bindConverterEvents();
  initHomeSort();
  await initTodo();
  await loadInitialSettings();
  applyHomeOrder((cachedSettings && cachedSettings.homeOrder) || HOME_SECTION_KEYS);
  renderCustomLinks();
  initWeather();
  initAnnouncements();
  let restored = false;
  if (rememberTabsEnabled()) {
    try {
      restored = await restoreTabsFromSnapshot();
    } catch {}
  }
  if (restored) {
    switchTab(shared.activeId);
  } else {
    showView("home");
    renderHomeUIFromState();
    renderTabs();
  }
  refreshHistory();
  window.__wb = { state, shared, loadFile, startAudit, openSession, renderResult, newTab: openNewTab, switchTab, closeTab, startReaudit, setLeftMode, openProviderTab, openStandards, openConverterTab, loadWeather, wxDayTips, applyHomeOrder, saveTabs: flushSaveTabs };
  scheduleSaveTabs();
}

init();

})();

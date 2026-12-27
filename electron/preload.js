"use strict";
const { contextBridge, ipcRenderer, webUtils } = require("electron");

contextBridge.exposeInMainWorld("api", {
  pickFile: () => ipcRenderer.invoke("file:pick"),
  prepareReview: (filePath) => ipcRenderer.invoke("review:prepare", { filePath }),
  getSheetData: (filePath, sheetName) => ipcRenderer.invoke("review:sheet", { filePath, sheetName }),
  startReview: (filePath, sheetName) => ipcRenderer.invoke("review:start", { filePath, sheetName }),
  stopReview: (runId) => ipcRenderer.invoke("review:stop", { runId }),
  onReviewEvent: (cb) => {
    const listener = (_e, evt) => cb(evt);
    ipcRenderer.on("review:event", listener);
    return () => ipcRenderer.removeListener("review:event", listener);
  },
  exportReview: (sessionId, format) => ipcRenderer.invoke("review:export", { sessionId, format }),
  openProviderLink: (key, opts) => ipcRenderer.invoke("web:open-provider", { key, url: (opts && opts.url) || "", title: (opts && opts.title) || "" }),
  webTabOpen: (tabId, key, opts) => ipcRenderer.invoke("webtab:open", { tabId, key, ...(opts || {}) }),
  webTabSync: (payload) => ipcRenderer.invoke("webtab:sync", payload),
  webTabNavigate: (tabId, action, url) => ipcRenderer.invoke("webtab:navigate", { tabId, action, url }),
  webTabFeedMenu: (tabId) => ipcRenderer.invoke("webtab:feed-menu", tabId),
  webTabFeed: (tabId, action, kind, extra) => ipcRenderer.invoke("webtab:feed-action", { tabId, action, kind, extra }),
  webTabPopout: (tabId) => ipcRenderer.invoke("webtab:popout", { tabId }),
  webTabClose: (tabId) => ipcRenderer.invoke("webtab:close", tabId),
  dstGetState: () => ipcRenderer.invoke("dst:get-state"),
  dstToggle: (key, enabled) => ipcRenderer.invoke("dst:toggle", { key, enabled }),
  dstCmd: (tabId, cmd) => ipcRenderer.invoke("dst:cmd", { tabId, cmd }),
  onDstNotice: (cb) => {
    const listener = (_e, payload) => cb(payload);
    ipcRenderer.on("dst:notice", listener);
    return () => ipcRenderer.removeListener("dst:notice", listener);
  },
  onDstScripts: (cb) => {
    const listener = (_e, scripts) => cb(scripts);
    ipcRenderer.on("dst:scripts", listener);
    return () => ipcRenderer.removeListener("dst:scripts", listener);
  },
  onWebTabEvent: (cb) => {
    const listener = (_e, evt) => cb(evt);
    ipcRenderer.on("webtab:event", listener);
    return () => ipcRenderer.removeListener("webtab:event", listener);
  },
  exportModifiedWorkbook: (sessionId, overrides) => ipcRenderer.invoke("workbook:export-modified", { sessionId, overrides }),
  exportCommentedWorkbook: (sessionId) => ipcRenderer.invoke("workbook:export-commented", { sessionId }),
  saveReviewDraft: (sessionId, overrides) => ipcRenderer.invoke("review:draft", { sessionId, overrides }),
  startReaudit: (sessionId, overrides) => ipcRenderer.invoke("review:reaudit", { sessionId, overrides }),
  agentNew: (text) => ipcRenderer.invoke("agent:new", { text }),
  agentSay: (sessionId, text) => ipcRenderer.invoke("agent:say", { sessionId, text }),
  agentStop: (sessionId) => ipcRenderer.invoke("agent:stop", { sessionId }),
  onEvent: (cb) => {
    const listener = (_e, evt) => cb(evt);
    ipcRenderer.on("agent:event", listener);
    return () => ipcRenderer.removeListener("agent:event", listener);
  },
  getSettings: () => ipcRenderer.invoke("settings:get"),
  loadTabs: () => ipcRenderer.invoke("tabs:load"),
  saveTabs: (data) => ipcRenderer.invoke("tabs:save", data),
  getStandardsManual: () => ipcRenderer.invoke("standards:manual"),
  weatherGet: (force) => ipcRenderer.invoke("weather:get", !!force),
  holidaysGet: (years) => ipcRenderer.invoke("holidays:get", { years: years || [] }),
  calGet: (force) => ipcRenderer.invoke("cal:get", !!force),
  weatherSearchCity: (q) => ipcRenderer.invoke("weather:search-city", q),
  saveSettings: (patch) => ipcRenderer.invoke("settings:save", patch),
  listSessions: () => ipcRenderer.invoke("sessions:list"),
  getSession: (id) => ipcRenderer.invoke("sessions:get", id),
  deleteSession: (id) => ipcRenderer.invoke("sessions:delete", id),
  exportResult: (sessionId, format) => ipcRenderer.invoke("result:export", { sessionId, format }),
  approveCommand: (callId, approved) => ipcRenderer.invoke("agent:approve", { callId, approved }),
  openArtifact: (p) => ipcRenderer.invoke("artifact:open", p),
  openExternalUrl: (url) => ipcRenderer.invoke("app:open-external", url),
  templateList: () => ipcRenderer.invoke("templates:list"),
  templateDownload: (fileName) => ipcRenderer.invoke("templates:download", { fileName }),
  previewFile: (p) => ipcRenderer.invoke("file:preview", p),
  openFile: (p) => ipcRenderer.invoke("file:open", p),
  statFile: (p) => ipcRenderer.invoke("file:stat", p),
  getAbout: () => ipcRenderer.invoke("app:about"),
  checkUpdate: () => ipcRenderer.invoke("app:check-update"),
  contentUpdate: () => ipcRenderer.invoke("content:update"),
  announceGet: () => ipcRenderer.invoke("announce:get"),
  announceRefresh: () => ipcRenderer.invoke("announce:refresh"),
  announceDismiss: (id) => ipcRenderer.invoke("announce:dismiss", id),
  onAnnouncements: (cb) => {
    const listener = (_e, payload) => cb(payload);
    ipcRenderer.on("app:announcements", listener);
    return () => ipcRenderer.removeListener("app:announcements", listener);
  },
  todosGet: () => ipcRenderer.invoke("todos:get"),
  todosSave: (items) => ipcRenderer.invoke("todos:save", items),
  onContentUpdated: (cb) => {
    const listener = (_e, info) => cb(info);
    ipcRenderer.on("app:content-updated", listener);
    return () => ipcRenderer.removeListener("app:content-updated", listener);
  },
  onUpdateAvailable: (cb) => {
    const listener = (_e, info) => cb(info);
    ipcRenderer.on("app:update-available", listener);
    return () => ipcRenderer.removeListener("app:update-available", listener);
  },
  openDataDir: (p) => ipcRenderer.invoke("data:open", p),
  copyText: (text) => ipcRenderer.invoke("clipboard:write", text),
  windowCtl: (action) => ipcRenderer.invoke("window:ctl", action),
  onMaxState: (cb) => {
    const listener = (_e, flag) => cb(!!flag);
    ipcRenderer.on("window:max-state", listener);
    return () => ipcRenderer.removeListener("window:max-state", listener);
  },
  onCloseRequest: (cb) => {
    const listener = () => cb();
    ipcRenderer.on("app:close-request", listener);
    return () => ipcRenderer.removeListener("app:close-request", listener);
  },
  editAction: (action) => ipcRenderer.invoke("edit:action", action),
  getPathForFile: (file) => {
    try {
      return webUtils.getPathForFile(file);
    } catch {
      return file && file.path ? file.path : "";
    }
  }
});

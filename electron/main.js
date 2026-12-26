"use strict";
const { app, BrowserWindow, WebContentsView, ipcMain, dialog, Menu, session, screen, shell, clipboard, protocol } = require("electron");
const fs = require("node:fs");
const path = require("node:path");
const os = require("node:os");
const XLSX = require("xlsx");
const store = require("../services/store.js");
const prompt = require("../services/prompt.js");
const llm = require("../services/llm.js");
const agent = require("../services/agent.js");
const tools = require("../services/tools.js");
const workbook = require("../services/workbook.js");
const review = require("../services/review.js");
const report = require("../services/report.js");

const PROJECT_ROOT = path.join(__dirname, "..");
const INTERNAL_SCHEME = "aireviewer";
const FORUM_PAGE_PATH = path.join(PROJECT_ROOT, "renderer", "forum", "liquid-glass-forum.html");
protocol.registerSchemesAsPrivileged([
  { scheme: INTERNAL_SCHEME, privileges: { standard: true, secure: true, supportFetchAPI: true, stream: true } }
]);
const isTest = process.env.REVIEW_TEST === "1";
const TEST_FILE = process.env.REVIEW_TEST_FILE || "";
const TEST_QUESTION = process.env.REVIEW_TEST_QUESTION || "";

app.setName("ai-reviewer");
if (process.platform === "win32") app.setAppUserModelId("com.ehs.ai-reviewer");
if (isTest && process.env.REVIEW_USER_DATA_DIR) {
  try {
    fs.mkdirSync(process.env.REVIEW_USER_DATA_DIR, { recursive: true });
    app.setPath("userData", process.env.REVIEW_USER_DATA_DIR);
  } catch {}
}

let dataDir = "";
let win = null;
let allowClose = false;
let assetsCache = null;
let settingsCache = null;
const pendingApprovals = new Map();
const runningAgents = new Map();
const runningReviews = new Map();

function probeWritable(dir) {
  try {
    fs.mkdirSync(dir, { recursive: true });
    const p = path.join(dir, ".write-probe-" + process.pid);
    fs.writeFileSync(p, "", { flag: "wx" });
    fs.unlinkSync(p);
    return true;
  } catch {
    return false;
  }
}

function resolveDataDir() {
  const prefer = process.env.REVIEW_DATA_DIR || path.join(app.getPath("appData"), "ai-reviewer-data");
  if (probeWritable(prefer)) return prefer;
  const fallback = path.join(os.tmpdir(), "ai-reviewer-data");
  probeWritable(fallback);
  return fallback;
}

function testLog(obj) {
  if (!isTest) return;
  try {
    fs.appendFileSync(path.join(dataDir, "test-log.jsonl"), JSON.stringify({ time: new Date().toISOString(), ...obj }) + "\n");
  } catch {}
}

function agentLog(entry) {
  try {
    fs.appendFileSync(path.join(dataDir, "agent-log.jsonl"), JSON.stringify({ time: new Date().toISOString(), ...entry }) + "\n");
  } catch {}
}

function emit(sessionId, evt) {
  const brief = { sessionId, ...evt };
  if (brief.type === "delta" && typeof brief.text === "string") brief.text = `[${brief.text.length} chars]`;
  if (brief.session) brief.session = "[session]";
  if (brief.item) brief.item = `[item:${brief.item.kind || ""}:${brief.item.name || ""}]`;
  testLog(brief);
  if (win && !win.isDestroyed()) win.webContents.send("agent:event", { sessionId, ...evt });
}

function loadAssets() {
  if (!assetsCache) assetsCache = prompt.loadAssets(PROJECT_ROOT);
  return assetsCache;
}

function getSettings() {
  if (!settingsCache) settingsCache = store.getSettings(dataDir);
  return settingsCache;
}

function requestApproval(callId) {
  return new Promise((resolve) => {
    const timer = setTimeout(() => {
      if (pendingApprovals.delete(callId)) resolve(false);
    }, 10 * 60 * 1000);
    pendingApprovals.set(callId, (approved) => {
      clearTimeout(timer);
      resolve(approved);
    });
  });
}

function buildAgentSystem() {
  const assets = loadAssets();
  const settings = getSettings();
  const d = new Date();
  const pad = (n) => String(n).padStart(2, "0");
  const today = `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  const workDir = settings.workDir || os.homedir();
  let text =
    assets.agentSystemMd +
    `\n\n# 运行环境\n- 今天日期：${today}\n- 默认工作目录（相对路径基准）：${workDir}\n- 应用数据目录：${dataDir}\n`;
  if (settings.agentExtraPrompt && String(settings.agentExtraPrompt).trim()) {
    text += `\n# 用户附加要求（优先遵守）\n${String(settings.agentExtraPrompt).trim()}\n`;
  }
  if (Array.isArray(settings.rules) && settings.rules.length) {
    const lines = settings.rules
      .map((r, i) => `${i + 1}. ${String((r && r.text) || "").trim()}`)
      .filter((x) => x.length > 3);
    if (lines.length) text += `\n# 用户自定义规则（必须遵守）\n${lines.join("\n")}\n`;
  }
  return text;
}

function publicSession(session) {
  const { agentMessages, ...rest } = session;
  return rest;
}

function createSessionObject(id, text) {
  const title = String(text || "新任务").replace(/\s+/g, " ").trim().slice(0, 40) || "新任务";
  return {
    id,
    title,
    createdAt: new Date().toISOString(),
    transcript: [],
    plan: [],
    artifacts: [],
    agentMessages: [],
    result: null,
    fileName: "",
    sheet: "",
    rubricVersion: ""
  };
}

function safeParseArgs(raw) {
  if (!raw) return {};
  if (typeof raw === "object") return raw;
  try {
    const v = JSON.parse(raw);
    return v && typeof v === "object" ? v : {};
  } catch {
    return {};
  }
}

async function doAgentRun(sessionId, text) {
  const settings = getSettings();
  const session = store.loadSession(dataDir, sessionId);
  const state = { stopped: false, controller: new AbortController() };
  runningAgents.set(sessionId, state);
  const send = (evt) => emit(sessionId, evt);

  session.transcript.push({ role: "user", kind: "text", text });
  if (!Array.isArray(session.agentMessages) || !session.agentMessages.length) {
    session.agentMessages = [{ role: "system", content: buildAgentSystem() }];
  }
  session.agentMessages.push({ role: "user", content: text });
  session.plan = session.plan || [];
  session.artifacts = session.artifacts || [];

  let failedMsg = "";
  const MAX_ROUNDS = Math.max(1, Math.min(40, Number(settings.maxRounds) || 14));
  const enabledTools = settings.toolsEnabled || {};
  const toolDefs = tools.TOOL_DEFS.filter((t) => enabledTools[t.function.name] !== false);
  const workDir = settings.workDir || os.homedir();
  const runStart = Date.now();
  const usage = {
    prompt_tokens: Number(session.usage && session.usage.prompt_tokens) || 0,
    completion_tokens: Number(session.usage && session.usage.completion_tokens) || 0,
    total_tokens: Number(session.usage && session.usage.total_tokens) || 0
  };
  session.model = settings.model;

  try {
    if (!settings.apiKey) throw new Error("未配置 API Key：请点左下角「设置」填写后再试");
    if (!session.agentMessages[0] || session.agentMessages[0].role !== "system") {
      session.agentMessages.unshift({ role: "system", content: buildAgentSystem() });
    }
    // 每次运行刷新一次 system 提示词（设置里的工作目录/附加要求可能变了）
    session.agentMessages[0] = { role: "system", content: buildAgentSystem() };

    for (let round = 0; round < MAX_ROUNDS; round++) {
      if (state.stopped) break;
      send({ type: "status", text: round === 0 ? "正在思考…" : "根据结果继续下一步…" });
      const res = await llm.streamChat({
        baseURL: settings.baseURL,
        apiKey: settings.apiKey,
        model: settings.model,
        temperature: settings.temperature,
        maxTokens: settings.maxTokens,
        messages: session.agentMessages,
        tools: toolDefs,
        enableThinking: settings.thinking === true,
        onDelta: (t) => send({ type: "delta", text: t }),
        onReasoning: (t) => send({ type: "reasoning", text: t }),
        signal: state.controller.signal
      });
      if (res.usage) {
        usage.prompt_tokens += Number(res.usage.prompt_tokens) || 0;
        usage.completion_tokens += Number(res.usage.completion_tokens) || 0;
        usage.total_tokens += Number(res.usage.total_tokens) || 0;
        send({ type: "usage", usage: { ...usage } });
      }
      if (state.stopped) break;

      const hasTools = Array.isArray(res.toolCalls) && res.toolCalls.length > 0;
      if (res.content && res.content.trim()) {
        const item = { role: "assistant", kind: "text", text: res.content };
        if (res.reasoning && res.reasoning.trim()) item.reasoning = res.reasoning;
        session.transcript.push(item);
        send({ type: "item", item });
      }
      if (!hasTools) {
        session.agentMessages.push({ role: "assistant", content: res.content || "" });
        break;
      }
      session.agentMessages.push({
        role: "assistant",
        content: res.content || "",
        tool_calls: res.toolCalls.map((tc) => ({ id: tc.id, type: "function", function: { name: tc.name, arguments: tc.arguments } }))
      });

      for (const tc of res.toolCalls) {
        if (state.stopped) {
          session.agentMessages.push({ role: "tool", tool_call_id: tc.id, content: "用户已停止任务。" });
          continue;
        }
        const args = safeParseArgs(tc.arguments);

        if (tc.name === "update_plan") {
          const steps = tools.normalizePlan(args);
          session.plan = steps;
          send({ type: "plan", steps });
          session.agentMessages.push({ role: "tool", tool_call_id: tc.id, content: `计划已更新（${steps.length} 步）` });
          continue;
        }

        const stepItem = {
          role: "assistant",
          kind: "step",
          callId: tc.id,
          name: tc.name,
          label: tools.toolLabel(tc.name),
          args,
          status: "running",
          summary: "",
          detail: "",
          output: ""
        };
        session.transcript.push(stepItem);
        send({ type: "item", item: stepItem });
        const stepStart = Date.now();

        let toolContent = "";
        try {
          if (tc.name !== "update_plan" && enabledTools[tc.name] === false) {
            stepItem.status = "blocked";
            stepItem.summary = "该工具已在设置中禁用";
            stepItem.durationMs = Date.now() - stepStart;
            toolContent = `工具 ${tc.name} 已在设置中禁用，无法执行。请直接告诉用户去设置里开启，或换一种方式。`;
            send({ type: "item-update", item: stepItem });
            session.agentMessages.push({ role: "tool", tool_call_id: tc.id, content: toolContent });
            continue;
          }
          if (tc.name === "run_powershell") {
            const script = String(args.script || "");
            const reason = String(args.reason || "");
            stepItem.reason = reason;
            stepItem.script = script;
            stepItem.summary = reason || "执行 PowerShell 脚本";
            const blocked = agent.checkScriptBlocked(script);
            if (!script.trim()) {
              stepItem.status = "error";
              stepItem.summary = "缺少 script 参数";
              toolContent = "参数错误：缺少 script";
            } else if (blocked) {
              stepItem.status = "blocked";
              stepItem.summary = `命中禁用规则（${blocked}），已阻止`;
              toolContent = `脚本命中禁用规则（${blocked}），未执行。`;
              agentLog({ callId: tc.id, script, reason, blocked, approved: false });
            } else {
              stepItem.status = "awaiting";
              stepItem.summary = reason || "等待用户确认";
              send({ type: "item-update", item: stepItem });
              const approved = isTest || settings.requireApproval === false ? true : await requestApproval(tc.id);
              if (state.stopped) {
                stepItem.status = "error";
                stepItem.summary = "任务已停止";
                toolContent = "任务已停止，脚本未执行。";
              } else if (!approved) {
                stepItem.status = "denied";
                stepItem.summary = "用户拒绝执行";
                toolContent = "用户拒绝执行该命令。不要重复提交同一脚本，向用户说明并给出替代建议。";
                agentLog({ callId: tc.id, script, reason, approved: false });
              } else {
                stepItem.status = "running";
                stepItem.summary = "正在执行 PowerShell…";
                send({ type: "item-update", item: stepItem });
                const out = await agent.runPowerShell(script, {
                  dataDir,
                  cwd: workDir,
                  timeoutMs: Math.max(10, Number(settings.psTimeoutSec) || 120) * 1000
                });
                stepItem.status = out.ok ? "done" : "error";
                stepItem.ok = out.ok;
                stepItem.output = out.combined || "(无输出)";
                stepItem.exitCode = out.exitCode;
                stepItem.timedOut = out.timedOut;
                stepItem.durationMs = out.durationMs;
                stepItem.summary = out.ok
                  ? `执行完成（退出码 0，${out.durationMs} ms）`
                  : out.timedOut
                    ? `超时被终止（${out.durationMs} ms）`
                    : `执行失败（退出码 ${out.exitCode}）`;
                toolContent = `退出码: ${out.exitCode}${out.timedOut ? "（超时被终止）" : ""}\n输出:\n` + (out.combined || "(无输出)");
                agentLog({ callId: tc.id, script, reason, approved: true, exitCode: out.exitCode, timedOut: out.timedOut, durationMs: out.durationMs });
              }
            }
          } else {
            const r = await tools.executeTool({
              name: tc.name,
              args,
              ctx: { dataDir, assets: loadAssets(), settings, workDir, onStatus: (t) => send({ type: "status", text: t }) }
            });
            stepItem.status = r.ok ? "done" : "error";
            stepItem.ok = r.ok;
            stepItem.summary = r.summary || "";
            stepItem.detail = r.detail || "";
            if (r.artifact) {
              stepItem.artifact = r.artifact;
              session.artifacts.push(r.artifact);
              send({ type: "artifact", artifact: r.artifact });
            }
            if (r.reviewResult) {
              stepItem.reviewResult = r.reviewResult;
              session.result = r.reviewResult.result;
              session.fileName = r.reviewResult.fileName;
              session.sheet = r.reviewResult.sheet;
              session.rubricVersion = r.reviewResult.rubricVersion;
            }
            toolContent = r.modelText || r.summary || "完成";
          }
        } catch (err) {
          stepItem.status = "error";
          stepItem.summary = err && err.message ? err.message : String(err);
          toolContent = "工具执行失败：" + stepItem.summary;
        }
        if (!stepItem.durationMs) stepItem.durationMs = Date.now() - stepStart;
        send({ type: "item-update", item: stepItem });
        session.agentMessages.push({ role: "tool", tool_call_id: tc.id, content: toolContent || "完成" });
      }
    }
  } catch (err) {
    if (!state.stopped) failedMsg = err && err.message ? err.message : String(err);
  } finally {
    runningAgents.delete(sessionId);
    session.usage = usage;
    session.durationMs = Number(session.durationMs || 0) + (Date.now() - runStart);
    if (state.stopped) session.transcript.push({ role: "assistant", kind: "error", text: "任务已手动停止" });
    if (failedMsg) session.transcript.push({ role: "assistant", kind: "error", text: failedMsg });
    try {
      store.saveSession(dataDir, session);
    } catch {}
    send({ type: "done", session: publicSession(session) });
  }
}

function sanitizeOverrides(raw) {
  const out = {};
  if (!raw || typeof raw !== "object") return out;
  let n = 0;
  for (const k of Object.keys(raw)) {
    if (n >= 800) break;
    const addr = String(k || "").toUpperCase();
    if (!/^[A-Z]{1,3}\d{1,5}$/.test(addr)) continue;
    out[addr] = String(raw[k] == null ? "" : raw[k]).replace(/\r\n?/g, "\n").slice(0, 30000);
    n++;
  }
  return out;
}

function computeChanges(session, overrides) {
  const orig = new Map();
  const cells = (session && session.sheetData && session.sheetData.cells) || [];
  for (const c of cells) orig.set(String(c.addr || "").toUpperCase(), c.text == null ? "" : String(c.text));
  const changes = [];
  for (const [addr, raw] of Object.entries(overrides || {})) {
    const before = orig.get(addr) || "";
    const after = String(raw == null ? "" : raw).replace(/\r\n?/g, "\n").trim();
    if (before === after) continue;
    changes.push({ addr, before, after });
  }
  changes.sort((a, b) => {
    const x = XLSX.utils.decode_cell(a.addr);
    const y = XLSX.utils.decode_cell(b.addr);
    return x.r - y.r || x.c - y.c;
  });
  return changes;
}

const PROVIDER_WEB_LINKS = {
  deepseek: { title: "DeepSeek 开放平台", url: "https://platform.deepseek.com/api_keys" },
  bailian: { title: "阿里云百炼", url: "https://bailian.console.aliyun.com/" },
  volcengine: { title: "豆包 · 火山方舟", url: "https://console.volcengine.com/ark/region:ark+cn-beijing/apiKey" },
  siliconflow: { title: "硅基流动", url: "https://cloud.siliconflow.cn/account/ak" },
  kimi: { title: "Kimi 开放平台", url: "https://platform.moonshot.cn/console/api-keys" },
  zhipu: { title: "智谱 BigModel", url: "https://open.bigmodel.cn/usercenter/apikeys" },
  minimax: { title: "MiniMax", url: "https://platform.minimaxi.com/user-center/basic-information/interface-key" },
  openrouter: { title: "OpenRouter", url: "https://openrouter.ai/keys" },
  workbuddy: { title: "WorkBuddy", url: "https://www.workbuddy.cn/app", feedRules: true },
  doubao_work: { title: "豆包", url: "https://www.doubao.com/", feedRules: true },
  bing: { title: "Bing", url: "https://www.bing.com/" },
  yandex: { title: "Yandex", url: "https://yandex.com/" },
  google: { title: "Google", url: "https://www.google.com/" },
  dst: { title: "DST EHS", url: "https://ehs.ab-inbev.cn/" },
  custom: { title: "快捷网址", url: "https://example.com/" }
};
PROVIDER_WEB_LINKS.forum = {
  title: "安全论坛",
  url: INTERNAL_SCHEME + "://forum/liquid-glass-forum.html",
  local: true
};
const providerWindows = new Map();
const WEB_USER_AGENT =
  "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36";

function applyWebUserAgent(wc) {
  try {
    wc.setUserAgent(WEB_USER_AGENT);
  } catch {}
}
function watchPopupUserAgent(wc) {
  wc.on("did-create-window", (child) => {
    try {
      applyWebUserAgent(child.webContents);
    } catch {}
  });
}

function isAllowedProviderNav(url, item) {
  return /^https?:\/\//i.test(url) || (!!(item && item.local) && url.toLowerCase().startsWith(INTERNAL_SCHEME + "://"));
}

function openProviderWindow(key, urlOverride, titleOverride) {
  const item = PROVIDER_WEB_LINKS[key];
  if (!item) return null;
  let w = providerWindows.get(key);
  if (w && !w.isDestroyed()) {
    if (urlOverride && w.webContents.getURL() !== urlOverride) {
      w.loadURL(urlOverride).catch(() => {});
    }
    if (w.isMinimized()) w.restore();
    w.show();
    w.focus();
    return w.id;
  }
  w = new BrowserWindow({
    parent: win || undefined,
    width: 1180,
    height: 820,
    minWidth: 880,
    minHeight: 620,
    title: titleOverride || item.title,
    autoHideMenuBar: true,
    backgroundColor: "#ffffff",
    show: false,
    webPreferences: {
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true
    }
  });
  w.once("ready-to-show", () => {
    if (w && !w.isDestroyed()) w.show();
  });
  applyWebUserAgent(w.webContents);
  watchPopupUserAgent(w.webContents);
  w.webContents.setWindowOpenHandler(({ url }) => {
    if (/^https?:\/\//i.test(url)) {
      return {
        action: "allow",
        overrideBrowserWindowOptions: {
          parent: w,
          width: 1060,
          height: 780,
          autoHideMenuBar: true,
          webPreferences: { contextIsolation: true, nodeIntegration: false, sandbox: true }
        }
      };
    }
    return { action: "deny" };
  });
  w.webContents.on("will-navigate", (e, url) => {
    if (!isAllowedProviderNav(url, item)) e.preventDefault();
  });
  w.on("closed", () => {
    providerWindows.delete(key);
  });
  w.loadURL(urlOverride || item.url).catch(() => {});
  providerWindows.set(key, w);
  return w.id;
}

const webTabs = new Map();
let attachedWebView = null;

function hideAttachedWebView() {
  if (attachedWebView && win && !win.isDestroyed()) {
    try {
      win.contentView.removeChildView(attachedWebView);
    } catch {}
  }
  attachedWebView = null;
}

function sendWebTabEvent(payload) {
  if (win && !win.isDestroyed()) win.webContents.send("webtab:event", payload);
}

function createWebTabView(tabId, key, opts) {
  const item = PROVIDER_WEB_LINKS[key];
  if (!item) throw new Error("未知的快捷链接");
  if (webTabs.has(tabId)) return webTabs.get(tabId);
  const view = new WebContentsView({
    webPreferences: { contextIsolation: true, nodeIntegration: false, sandbox: true }
  });
  view.setBackgroundColor("#ffffff");
  const wc = view.webContents;
  applyWebUserAgent(wc);
  watchPopupUserAgent(wc);
  const startUrl = opts && /^https?:\/\//i.test(String(opts.url || "")) ? String(opts.url) : item.url;
  const startTitle = (opts && opts.title) || item.title;
  const entry = { view, key, title: startTitle, ready: false };
  webTabs.set(tabId, entry);
  const emitState = (extra) => {
    if (!webTabs.has(tabId)) return;
    if (wc.isDestroyed()) return;
    const nav = wc.navigationHistory || wc;
    sendWebTabEvent({
      tabId,
      type: "state",
      url: wc.getURL() || startUrl,
      title: wc.getTitle() || entry.title,
      loading: wc.isLoading(),
      canBack: !!(nav && nav.canGoBack && nav.canGoBack()),
      canForward: !!(nav && nav.canGoForward && nav.canGoForward()),
      ...(extra || {})
    });
  };
  const markReady = () => {
    const first = !entry.ready;
    entry.ready = true;
    emitState(first ? { ready: true } : null);
  };
  wc.setWindowOpenHandler(({ url }) => {
    if (/^https?:\/\//i.test(url)) {
      return {
        action: "allow",
        overrideBrowserWindowOptions: {
          parent: win,
          width: 1060,
          height: 780,
          autoHideMenuBar: true,
          webPreferences: { contextIsolation: true, nodeIntegration: false, sandbox: true }
        }
      };
    }
    return { action: "deny" };
  });
  wc.on("will-navigate", (e, url) => {
    if (!isAllowedProviderNav(url, item)) e.preventDefault();
  });
  wc.on("page-title-updated", () => emitState());
  wc.on("did-start-loading", () => emitState());
  wc.on("did-stop-loading", () => markReady());
  wc.on("did-finish-load", () => markReady());
  wc.on("did-fail-load", (_e, code, desc, _url, isMainFrame) => {
    if (isMainFrame) emitState({ ready: true, error: desc || "加载失败" });
  });
  wc.on("did-navigate", () => emitState());
  wc.on("did-navigate-in-page", (_e, _url, isMainFrame) => {
    if (isMainFrame) emitState();
  });
  wc.on("destroyed", () => {
    if (attachedWebView === view) attachedWebView = null;
    webTabs.delete(tabId);
  });
  wc.loadURL(startUrl).catch(() => {});
  return entry;
}

function destroyWebTab(tabId) {
  const entry = webTabs.get(tabId);
  if (!entry) return;
  if (attachedWebView === entry.view) hideAttachedWebView();
  webTabs.delete(tabId);
  try {
    if (!entry.view.webContents.isDestroyed()) entry.view.webContents.close();
  } catch {}
}

const SAFE_RULES_PATH = path.join(__dirname, "..", "assets", "rules", "safe-rules.md");
const WRITING_PROMPT_PATH = path.join(__dirname, "..", "assets", "rules", "writing-prompt.md");
const TEMPLATES_DIR = path.join(__dirname, "..", "assets", "templates");

function buildFullRulesPrompt(manual) {
  return (
    "你是百威（温州）啤酒有限公司 EHS 工作方法说明书编写助手。请先完整阅读下面的《工作方法说明书审核规则（V3）》，再严格按照规则为我撰写（或修改）一份能通过审核的《风险分析 & 工作方法说明书（S.A.F.E）》。\n\n" +
    "撰写要求：\n" +
    "1. 按模板六列输出 Markdown 表格：活动次序｜技术/工具/设备｜1)检查现场｜2)评估风险｜3)寻找安全方式｜4)对应作业人员。\n" +
    "2. 每条活动拆成可执行步骤；E 列「寻找安全方式」必须逐条对应风险，写清具体动作、使用工具、作用对象和关键参数，禁止“注意安全/做好防护”等空话。\n" +
    "3. 高风险作业必须写全高后果控制措施（动火防火三件套、高处防坠落措施、有限空间通风检测监护、临时用电漏保接地、上锁挂牌、吊装警戒指挥、涉氨防护检测撤离、气瓶固定与间距、压力容器泄压隔离、交叉作业隔离等）。\n" +
    "4. 作业人员要对应到具体活动段，明确持证工种和持续监管/监护人员。\n" +
    "5. 我未提供的现场信息和参数请标注【待确认】，不要编造。\n\n" +
    "====== 以下为《工作方法说明书审核规则（V3）》完整原文 ======\n\n" +
    String(manual || "") +
    "\n\n====== 规则结束 ======\n\n" +
    "我提供的作业信息（请在下面补充/修改后发送）：\n" +
    "- 项目/地点：\n" +
    "- 工作描述/作业内容：\n" +
    "- 使用工具/设备/材料：\n" +
    "- 作业人员及持证情况：\n" +
    "- 作业时间与环境：\n" +
    "- 其他补充："
  );
}

function rulesFeedText(kind) {
  const concise = kind === "concise";
  if (concise) {
    return fs.readFileSync(WRITING_PROMPT_PATH, "utf8");
  }
  const manual = fs.readFileSync(SAFE_RULES_PATH, "utf8");
  return buildFullRulesPrompt(manual);
}

function sendFeedToast(tabId, message) {
  if (!message) return;
  sendWebTabEvent({ tabId, type: "feed", message });
}

function focusWebInputScript() {
  return `(() => {
    const visible = (el) => {
      const r = el.getBoundingClientRect();
      const s = getComputedStyle(el);
      return r.width > 20 && r.height > 14 && s.display !== "none" && s.visibility !== "hidden" && Number(s.opacity) > 0.05;
    };
    const sels = ["textarea", '[contenteditable="true"]', '[contenteditable=""]', '[role="textbox"]', 'input[type="text"]', 'input[type="search"]', 'input:not([type])'];
    const list = [];
    const seen = new Set();
    for (const sel of sels) {
      for (const el of document.querySelectorAll(sel)) {
        if (seen.has(el)) continue;
        seen.add(el);
        if (el.disabled || el.readOnly) continue;
        if (visible(el)) list.push(el);
      }
    }
    if (!list.length) return { ok: false, reason: "no-input" };
    list.sort((a, b) => {
      const ra = a.getBoundingClientRect();
      const rb = b.getBoundingClientRect();
      return rb.bottom - ra.bottom || rb.width * rb.height - ra.width * ra.height;
    });
    const el = list[0];
    try { el.scrollIntoView({ block: "center" }); } catch {}
    try { el.focus(); } catch {}
    try { el.click(); } catch {}
    if ("value" in el && typeof el.value === "string") {
      try { el.setSelectionRange(el.value.length, el.value.length); } catch {}
    } else {
      try {
        const sel = window.getSelection();
        const range = document.createRange();
        range.selectNodeContents(el);
        range.collapse(false);
        sel.removeAllRanges();
        sel.addRange(range);
      } catch {}
    }
    return {
      ok: true,
      tag: el.tagName,
      id: el.id || "",
      cls: el.className ? String(el.className).slice(0, 60) : ""
    };
  })()`;
}

async function focusWebInput(wc) {
  try {
    return await wc.executeJavaScript(focusWebInputScript(), true);
  } catch {
    return { ok: false, reason: "exec-error" };
  }
}

async function readFocusedTextLength(wc) {
  try {
    const n = await wc.executeJavaScript(
      `(() => {
        const el = document.activeElement;
        if (!el) return 0;
        if ("value" in el && typeof el.value === "string") return el.value.length;
        return (el.innerText || el.textContent || "").length;
      })()`,
      true
    );
    return Number(n) || 0;
  } catch {
    return 0;
  }
}

async function feedWebTab(tabId, action, kind, extra) {
  const entry = webTabs.get(tabId);
  if (!entry || !entry.view || entry.view.webContents.isDestroyed()) {
    return { ok: false, error: "页面尚未就绪，请稍后再试" };
  }
  const kindNorm = kind === "concise" ? "concise" : "full";
  const label = kindNorm === "concise" ? "精简撰写版" : "完整审计手册";
  const wc = entry.view.webContents;
  try {
    if (action === "copy") {
      const text = rulesFeedText(kindNorm);
      clipboard.writeText(text);
      const message = "已复制" + label + "（" + text.length + " 字）";
      sendFeedToast(tabId, message);
      return { ok: true, action, kind: kindNorm, length: text.length, message };
    }
    if (action === "paste") {
      const text = rulesFeedText(kindNorm);
      clipboard.writeText(text);
      try { wc.focus(); } catch {}
      const target = await focusWebInput(wc);
      if (!target || !target.ok) {
        const message = "未找到网页输入框，" + label + "已复制到剪贴板，请手动粘贴";
        sendFeedToast(tabId, message);
        return { ok: true, action, kind: kindNorm, mode: "copied", length: text.length, target: target || null, message };
      }
      const before = await readFocusedTextLength(wc);
      wc.paste();
      let after = before;
      for (let i = 0; i < 6; i++) {
        await new Promise((r) => setTimeout(r, 130));
        after = await readFocusedTextLength(wc);
        if (after > before) break;
      }
      const message = "已把" + label + "填入输入框，请在末尾补充作业信息后发送";
      sendFeedToast(tabId, message);
      return {
        ok: true,
        action,
        kind: kindNorm,
        mode: "pasted",
        length: text.length,
        pastedDelta: after - before,
        target,
        message
      };
    }
    if (action === "ask") {
      const raw = String((extra && extra.text) || "").trim();
      if (!raw) return { ok: false, error: "没有可提问的内容" };
      const prefix = String((extra && extra.prefix) || "");
      const text = (prefix ? prefix : "") + raw;
      clipboard.writeText(text);
      try { wc.focus(); } catch {}
      const target = await focusWebInput(wc);
      if (!target || !target.ok) {
        const message = "未找到网页输入框，已把选中内容复制到剪贴板，请手动粘贴提问";
        sendFeedToast(tabId, message);
        return { ok: true, action, mode: "copied", length: text.length, target: target || null, message };
      }
      const before = await readFocusedTextLength(wc);
      wc.paste();
      let after = before;
      for (let i = 0; i < 8; i++) {
        await new Promise((r) => setTimeout(r, 130));
        after = await readFocusedTextLength(wc);
        if (after > before) break;
      }
      const message = after > before ? "已把选中内容填入输入框，请补充问题后发送" : "已把选中内容复制到剪贴板，请在输入框中粘贴";
      sendFeedToast(tabId, message);
      return { ok: true, action, mode: after > before ? "pasted" : "copied", length: text.length, pastedDelta: after - before, target, message };
    }
    if (action === "export") {
      const text = rulesFeedText(kindNorm);
      const filename = kindNorm === "concise" ? "工作方法说明书撰写规则-精简版.md" : "工作方法说明书审核规则-完整版.md";
      let targetPath = extra && extra.targetPath ? String(extra.targetPath) : "";
      if (!targetPath) {
        const r = await dialog.showSaveDialog(win || undefined, {
          title: "导出" + label,
          defaultPath: path.join(app.getPath("documents"), filename),
          filters: [{ name: "Markdown 文件", extensions: ["md"] }]
        });
        if (r.canceled || !r.filePath) return { ok: false, canceled: true };
        targetPath = r.filePath;
      }
      fs.writeFileSync(targetPath, text, "utf8");
      const message = "已导出" + label + "：" + path.basename(targetPath);
      sendFeedToast(tabId, message);
      return { ok: true, action, kind: kindNorm, length: text.length, path: targetPath, message };
    }
    return { ok: false, error: "未知的投喂操作" };
  } catch (e) {
    const message = "投喂规则失败：" + ((e && e.message) || String(e));
    sendFeedToast(tabId, message);
    return { ok: false, error: message };
  }
}

function snapStr(v, max) {
  return String(v == null ? "" : v).slice(0, max);
}

function sanitizeTabsSnapshot(data) {
  if (!data || typeof data !== "object" || !Array.isArray(data.tabs)) return null;
  const ids = new Set();
  const tabs = [];
  for (const t of data.tabs.slice(0, 40)) {
    if (!t || typeof t !== "object") continue;
    const kind = ["settings", "standards", "web", "convert"].includes(t.kind) ? t.kind : "review";
    let id = snapStr(t.id, 64);
    if (!/^[A-Za-z0-9_-]{3,64}$/.test(id) || ids.has(id)) id = "tab-" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
    ids.add(id);
    const base = { id, kind };
    if (kind === "settings") {
      base.settingsSection = snapStr(t.settingsSection, 24) || "model";
    } else if (kind === "standards") {
      const st = t.std && typeof t.std === "object" ? t.std : {};
      base.std = {
        query: snapStr(st.query, 200),
        cat: snapStr(st.cat, 40) || "all",
        open: Array.isArray(st.open) ? st.open.slice(0, 100).map((x) => snapStr(x, 120)) : []
      };
    } else if (kind === "convert") {
      const cv = t.convert && typeof t.convert === "object" ? t.convert : {};
      base.convert = { cat: snapStr(cv.cat, 30) || "temperature" };
    } else if (kind === "web") {
      const w = t.web && typeof t.web === "object" ? t.web : {};
      if (!w.key) continue;
      base.web = {
        key: snapStr(w.key, 40),
        name: snapStr(w.name, 80),
        title: snapStr(w.title, 200),
        url: snapStr(w.url, 2000),
        feedRules: !!w.feedRules
      };
    } else {
      base.state = ["done", "file", "missing", "new"].includes(t.state) ? t.state : "new";
      base.filePath = snapStr(t.filePath, 1000);
      base.fileName = snapStr(t.fileName, 260);
      base.selectedSheet = snapStr(t.selectedSheet, 200);
      base.sessionId = snapStr(t.sessionId, 64);
    }
    tabs.push(base);
  }
  return { version: 1, savedAt: Date.now(), activeTabId: snapStr(data.activeTabId, 64), tabs };
}

/* ---------------- 天气与城市定位 ---------------- */
const DEFAULT_WEATHER_CITY = { name: "温州", admin: "浙江省", country: "中国", lat: 27.99942, lon: 120.66682 };
const CN_CITIES = [
  ["温州", "浙江省", 27.99942, 120.66682], ["杭州", "浙江省", 30.29365, 120.16142], ["宁波", "浙江省", 29.86834, 121.54409],
  ["台州", "浙江省", 28.65638, 121.42076], ["金华", "浙江省", 29.084, 119.64742], ["丽水", "浙江省", 28.46763, 119.92293],
  ["嘉兴", "浙江省", 30.7522, 120.75], ["绍兴", "浙江省", 30.00237, 120.58107], ["湖州", "浙江省", 30.8703, 120.0933],
  ["衢州", "浙江省", 28.93592, 118.87419], ["舟山", "浙江省", 29.98529, 122.20721],
  ["上海", "上海市", 31.22222, 121.45806], ["北京", "北京市", 39.9075, 116.39723], ["天津", "天津市", 39.14222, 117.17667],
  ["重庆", "重庆市", 29.56301, 106.55156], ["南京", "江苏省", 32.06167, 118.77778], ["苏州", "江苏省", 31.30408, 120.59538],
  ["无锡", "江苏省", 31.57786, 120.29389], ["常州", "江苏省", 31.81072, 119.97406], ["南通", "江苏省", 31.98017, 120.89429],
  ["合肥", "安徽省", 31.86389, 117.28083], ["福州", "福建省", 26.06139, 119.30611], ["厦门", "福建省", 24.47979, 118.08187],
  ["泉州", "福建省", 24.91389, 118.58583], ["南昌", "江西省", 28.68299, 115.8582], ["济南", "山东省", 36.66833, 116.99722],
  ["青岛", "山东省", 36.06623, 120.38257], ["烟台", "山东省", 37.46382, 121.40002], ["郑州", "河南省", 34.75778, 113.66509],
  ["武汉", "湖北省", 30.58333, 114.26667], ["长沙", "湖南省", 28.19874, 112.97087], ["广州", "广东省", 23.12736, 113.26439],
  ["深圳", "广东省", 22.54554, 114.0683], ["东莞", "广东省", 23.04889, 113.74472], ["佛山", "广东省", 23.02155, 113.12142],
  ["南宁", "广西壮族自治区", 22.81667, 108.31667], ["海口", "海南省", 20.04583, 110.34167], ["成都", "四川省", 30.66667, 104.06667],
  ["贵阳", "贵州省", 26.64699, 106.63024], ["昆明", "云南省", 25.03889, 102.71833], ["西安", "陕西省", 34.25833, 108.92861],
  ["兰州", "甘肃省", 36.05701, 103.83987], ["西宁", "青海省", 36.61713, 101.77819], ["银川", "宁夏回族自治区", 38.46806, 106.27306],
  ["乌鲁木齐", "新疆维吾尔自治区", 43.79299, 87.61536], ["沈阳", "辽宁省", 41.8057, 123.43147], ["大连", "辽宁省", 38.91222, 121.60222],
  ["长春", "吉林省", 43.88, 125.32278], ["哈尔滨", "黑龙江省", 45.75, 126.65], ["呼和浩特", "内蒙古自治区", 40.81056, 111.65222],
  ["太原", "山西省", 37.86944, 112.56028], ["石家庄", "河北省", 38.04139, 114.47861], ["拉萨", "西藏自治区", 29.65, 91.1],
  ["香港", "香港特别行政区", 22.27832, 114.17469], ["澳门", "澳门特别行政区", 22.19875, 113.54389], ["台北", "台湾省", 25.04776, 121.53185]
].map(([name, admin, lat, lon]) => ({ name, admin, country: "中国", lat, lon }));

let ipLocCache = null;
const weatherForecastCache = new Map();

function fetchJsonTimeout(url, timeoutMs) {
  return fetch(url, {
    signal: AbortSignal.timeout(timeoutMs || 8000),
    headers: { "User-Agent": WEB_USER_AGENT, Accept: "application/json" }
  }).then(async (r) => {
    if (!r.ok) throw new Error("HTTP " + r.status);
    return r.json();
  });
}

async function locateByIp() {
  if (ipLocCache && Date.now() - ipLocCache.at < 6 * 3600 * 1000) return ipLocCache.value;
  try {
    const j = await fetchJsonTimeout("http://ip-api.com/json/?lang=zh-CN&fields=status,country,regionName,city,lat,lon", 4500);
    if (j && j.status === "success" && isFinite(Number(j.lat)) && isFinite(Number(j.lon))) {
      const value = {
        name: String(j.city || j.regionName || "当前位置"),
        admin: String(j.regionName || ""),
        country: String(j.country || "中国"),
        lat: Number(j.lat),
        lon: Number(j.lon),
        source: "ip"
      };
      ipLocCache = { at: Date.now(), value };
      return value;
    }
  } catch {}
  try {
    const j = await fetchJsonTimeout("https://ipwho.is/", 5500);
    if (j && j.success !== false && isFinite(Number(j.latitude)) && isFinite(Number(j.longitude))) {
      const value = {
        name: String(j.city || j.region || "当前位置"),
        admin: String(j.region || ""),
        country: String(j.country || "中国"),
        lat: Number(j.latitude),
        lon: Number(j.longitude),
        source: "ip"
      };
      ipLocCache = { at: Date.now(), value };
      return value;
    }
  } catch {}
  return null;
}

function normalizeCityResult(c) {
  return {
    name: String(c.name || "").slice(0, 40),
    admin: String(c.admin || "").slice(0, 40),
    country: String(c.country || "中国").slice(0, 40),
    lat: Number(c.lat),
    lon: Number(c.lon)
  };
}

async function searchWeatherCity(query) {
  const q = String(query || "").trim().slice(0, 30);
  if (!q) return { ok: true, results: [] };
  const low = q.toLowerCase();
  const local = CN_CITIES.filter((c) => c.name.toLowerCase().includes(low) || c.admin.toLowerCase().includes(low)).slice(0, 8);
  const results = [];
  const seen = new Set();
  const push = (c) => {
    if (!c || !isFinite(c.lat) || !isFinite(c.lon) || !c.name) return;
    const key = c.name + "|" + Math.round(c.lat * 20) + "|" + Math.round(c.lon * 20);
    if (seen.has(key)) return;
    seen.add(key);
    results.push(normalizeCityResult(c));
  };
  local.forEach(push);
  try {
    const tryFetch = async (name) => {
      const url = "https://geocoding-api.open-meteo.com/v1/search?name=" + encodeURIComponent(name) + "&count=8&language=zh&format=json";
      const j = await fetchJsonTimeout(url, 6000);
      return Array.isArray(j && j.results) ? j.results : [];
    };
    let online = await tryFetch(q);
    if (!online.length && /[\u4e00-\u9fff]/.test(q) && !/[市省县区]$/.test(q)) online = await tryFetch(q + "市");
    for (const r of online) {
      push({ name: r.name, admin: r.admin1 || r.admin2 || "", country: r.country || "", lat: r.latitude, lon: r.longitude });
    }
  } catch {}
  return { ok: true, results: results.slice(0, 12) };
}

function weatherNum(v) {
  if (v === null || v === undefined || v === "") return null;
  const n = Number(v);
  return isFinite(n) ? n : null;
}

async function getWeatherData() {
  const s = getSettings();
  const saved = s && s.weatherCity && typeof s.weatherCity === "object" ? s.weatherCity : null;
  let loc;
  let autoFallback = false;
  if (saved && isFinite(Number(saved.lat)) && isFinite(Number(saved.lon))) {
    loc = {
      name: String(saved.name || "手动选择的城市"),
      admin: String(saved.admin || ""),
      country: String(saved.country || "中国"),
      lat: Number(saved.lat),
      lon: Number(saved.lon),
      source: "manual"
    };
  } else {
    const ip = await locateByIp();
    if (ip) loc = ip;
    else {
      loc = { ...DEFAULT_WEATHER_CITY, source: "default" };
      autoFallback = true;
    }
  }
  const cacheKey = loc.lat.toFixed(3) + "," + loc.lon.toFixed(3);
  const hit = weatherForecastCache.get(cacheKey);
  let forecast;
  if (hit && Date.now() - hit.at < 10 * 60 * 1000) {
    forecast = hit.data;
  } else {
    const params = [
      "latitude=" + encodeURIComponent(loc.lat),
      "longitude=" + encodeURIComponent(loc.lon),
      "current=temperature_2m,weather_code,wind_speed_10m,wind_gusts_10m,relative_humidity_2m,apparent_temperature",
      "daily=weather_code,temperature_2m_max,temperature_2m_min,precipitation_probability_max,precipitation_sum,wind_speed_10m_max,wind_gusts_10m_max",
      "timezone=Asia%2FShanghai",
      "forecast_days=7",
      "wind_speed_unit=ms"
    ];
    const j = await fetchJsonTimeout("https://api.open-meteo.com/v1/forecast?" + params.join("&"), 9000);
    if (!j || !j.daily || !Array.isArray(j.daily.time) || !j.daily.time.length) {
      throw new Error((j && j.reason) || "天气数据格式异常");
    }
    forecast = j;
    weatherForecastCache.set(cacheKey, { at: Date.now(), data: j });
  }
  const d = forecast.daily || {};
  const days = (d.time || []).slice(0, 7).map((date, i) => ({
    date,
    code: weatherNum(d.weather_code && d.weather_code[i]) ?? 0,
    tempMax: weatherNum(d.temperature_2m_max && d.temperature_2m_max[i]),
    tempMin: weatherNum(d.temperature_2m_min && d.temperature_2m_min[i]),
    precipProb: weatherNum(d.precipitation_probability_max && d.precipitation_probability_max[i]),
    precipSum: weatherNum(d.precipitation_sum && d.precipitation_sum[i]),
    windMax: weatherNum(d.wind_speed_10m_max && d.wind_speed_10m_max[i]),
    gustMax: weatherNum(d.wind_gusts_10m_max && d.wind_gusts_10m_max[i])
  }));
  const cur = forecast.current || {};
  return {
    ok: true,
    location: loc,
    autoFallback,
    fetchedAt: Date.now(),
    current: {
      temp: weatherNum(cur.temperature_2m),
      code: weatherNum(cur.weather_code) ?? 0,
      wind: weatherNum(cur.wind_speed_10m),
      gust: weatherNum(cur.wind_gusts_10m),
      humidity: weatherNum(cur.relative_humidity_2m),
      feels: weatherNum(cur.apparent_temperature)
    },
    days
  };
}

function registerIpc() {
  ipcMain.handle("tabs:load", async () => {
    try {
      const raw = fs.readFileSync(path.join(dataDir, "tabs.json"), "utf8");
      return sanitizeTabsSnapshot(JSON.parse(raw));
    } catch {
      return null;
    }
  });
  ipcMain.handle("tabs:save", async (_e, data) => {
    const file = path.join(dataDir, "tabs.json");
    try {
      const clean = sanitizeTabsSnapshot(data);
      if (!clean) {
        if (fs.existsSync(file)) fs.unlinkSync(file);
        return { ok: true, cleared: true };
      }
      const tmp = file + ".tmp";
      fs.writeFileSync(tmp, JSON.stringify(clean, null, 2), "utf8");
      fs.renameSync(tmp, file);
      return { ok: true, tabs: clean.tabs.length };
    } catch (e) {
      return { ok: false, error: (e && e.message) || String(e) };
    }
  });
  ipcMain.handle("web:open-provider", async (_e, payload) => {
    const isObj = payload && typeof payload === "object";
    const key = String(isObj ? payload.key || "" : payload || "");
    const url = isObj ? String(payload.url || "") : "";
    const title = isObj ? String(payload.title || "") : "";
    if (key === "custom" && !/^https?:\/\//i.test(url)) throw new Error("快捷网址必须以 http:// 或 https:// 开头");
    const id = openProviderWindow(key, key === "custom" ? url : "", key === "custom" ? title : "");
    if (!id) throw new Error("未知的快捷链接");
    return { ok: true, id };
  });
  ipcMain.handle("webtab:open", async (_e, payload) => {
    const tabId = String((payload && payload.tabId) || "");
    const key = String((payload && payload.key) || "");
    if (!tabId) throw new Error("缺少页面标识");
    createWebTabView(tabId, key, {
      url: (payload && payload.url) || "",
      title: (payload && payload.title) || ""
    });
    return { ok: true };
  });
  ipcMain.handle("webtab:feed-menu", async (_e, tabId) => {
    const id = String(tabId || "");
    const entry = webTabs.get(id);
    if (!entry || entry.view.webContents.isDestroyed()) return { ok: false, error: "页面尚未就绪" };
    const run = (action, kind) => {
      feedWebTab(id, action, kind).catch(() => {});
    };
    const menu = Menu.buildFromTemplate([
      { label: "填入完整审计手册（含撰写指令）", click: () => run("paste", "full") },
      { label: "填入精简撰写版", click: () => run("paste", "concise") },
      { type: "separator" },
      { label: "复制完整审计手册", click: () => run("copy", "full") },
      { label: "复制精简撰写版", click: () => run("copy", "concise") },
      { type: "separator" },
      { label: "导出完整审计手册…", click: () => run("export", "full") },
      { label: "导出精简撰写版…", click: () => run("export", "concise") }
    ]);
    menu.popup({ window: win || undefined });
    return { ok: true };
  });
  ipcMain.handle("webtab:feed-action", async (_e, payload) => {
    const tabId = String((payload && payload.tabId) || "");
    const action = String((payload && payload.action) || "");
    const kind = String((payload && payload.kind) || "full");
    return feedWebTab(tabId, action, kind, payload && payload.extra);
  });
  ipcMain.handle("webtab:sync", async (_e, payload) => {
    if (!win || win.isDestroyed()) return { ok: false };
    const tabId = String((payload && payload.tabId) || "");
    const visible = !!(payload && payload.visible && tabId);
    const entry = visible ? webTabs.get(tabId) : null;
    const rect = payload && payload.rect;
    if (!entry || !rect) {
      hideAttachedWebView();
      return { ok: true };
    }
    if (attachedWebView !== entry.view) {
      hideAttachedWebView();
      win.contentView.addChildView(entry.view);
      attachedWebView = entry.view;
    }
    entry.view.setBounds({
      x: Math.max(0, Math.round(Number(rect.x) || 0)),
      y: Math.max(0, Math.round(Number(rect.y) || 0)),
      width: Math.max(0, Math.round(Number(rect.width) || 0)),
      height: Math.max(0, Math.round(Number(rect.height) || 0))
    });
    return { ok: true };
  });
  ipcMain.handle("webtab:navigate", async (_e, payload) => {
    const tabId = String((payload && payload.tabId) || "");
    const action = String((payload && payload.action) || "");
    const entry = webTabs.get(tabId);
    if (!entry || entry.view.webContents.isDestroyed()) return { ok: false };
    const wc = entry.view.webContents;
    const nav = wc.navigationHistory || wc;
    if (action === "back" && nav.canGoBack && nav.canGoBack()) nav.goBack();
    else if (action === "forward" && nav.canGoForward && nav.canGoForward()) nav.goForward();
    else if (action === "reload") wc.reload();
    else if (action === "stop") wc.stop();
    else if (action === "goto" && /^https?:\/\//i.test(String((payload && payload.url) || ""))) {
      wc.loadURL(String(payload.url)).catch(() => {});
    }
    return { ok: true };
  });
  ipcMain.handle("webtab:popout", async (_e, payload) => {
    const tabId = String((payload && payload.tabId) || "");
    const entry = webTabs.get(tabId);
    if (!entry) return { ok: false };
    const item = PROVIDER_WEB_LINKS[entry.key];
    const wc = entry.view.webContents;
    const url = !wc.isDestroyed() ? wc.getURL() || item.url : item.url;
    const title = !wc.isDestroyed() ? wc.getTitle() || item.title : item.title;
    const id = openProviderWindow(entry.key, url, title);
    destroyWebTab(tabId);
    return { ok: !!id, id };
  });
  ipcMain.handle("webtab:close", async (_e, tabId) => {
    destroyWebTab(String(tabId || ""));
    return { ok: true };
  });
  ipcMain.handle("file:pick", async () => {
    const r = await dialog.showOpenDialog(win, {
      title: "选择工作方法说明书",
      properties: ["openFile"],
      filters: [{ name: "工作方法说明书 Excel", extensions: ["xlsx", "xls"] }, { name: "所有文件", extensions: ["*"] }]
    });
    return r.canceled || !r.filePaths.length ? null : r.filePaths[0];
  });

  ipcMain.handle("review:prepare", async (_e, payload) => {
    const filePath = payload && payload.filePath;
    if (!filePath || !fs.existsSync(filePath)) throw new Error("文件不存在：" + String(filePath || ""));
    if (!/\.(xlsx|xls)$/i.test(filePath)) throw new Error("请选择工作方法说明书 Excel 文件（.xlsx / .xls）");
    const wb = workbook.readWorkbookFile(filePath);
    let recommended = "";
    try {
      recommended = workbook.detectTargetSheet(wb).sheet.name;
    } catch {}
    const sheets = wb.sheets.map((s) => {
      const cnt = workbook.countActivityRows(s);
      const skipped = /风险措施库|变更记录/.test(s.name);
      const sample = /空白|填写模板/.test(s.name);
      let note = "";
      if (skipped) note = "非正文工作表（措施库 / 变更记录），通常跳过";
      else if (!cnt.headerRow) note = "未检测到“活动次序”表头，可能不是活动正文页";
      else if (sample) note = "空白模板 / 示例页";
      else note = `识别到 ${cnt.rows} 个活动步骤`;
      return {
        name: s.name,
        cellCount: s.cells.length,
        headerRow: cnt.headerRow,
        activityRows: cnt.rows,
        skipped,
        sample,
        note,
        recommended: s.name === recommended
      };
    });
    return { ok: true, filePath, fileName: path.basename(filePath), sheets, recommended };
  });

  ipcMain.handle("review:sheet", async (_e, payload) => {
    const { filePath, sheetName } = payload || {};
    if (!filePath || !fs.existsSync(filePath)) throw new Error("文件不存在");
    const wb = workbook.readWorkbookFile(filePath);
    const sheet = wb.sheets.find((s) => s.name === sheetName);
    if (!sheet) throw new Error("未找到工作表：" + String(sheetName || ""));
    return { ok: true, fileName: wb.fileName, sheet: workbook.sheetGrid(sheet) };
  });

  ipcMain.handle("review:start", async (_e, payload) => {
    const { filePath, sheetName } = payload || {};
    if (!filePath || !fs.existsSync(filePath)) throw new Error("文件不存在：" + String(filePath || ""));
    const settings = getSettings();
    if (!settings.apiKey) throw new Error("未配置 API Key：请点右上角「设置」填写后再试");
    const runId = "run-" + Date.now().toString(36) + "-" + Math.random().toString(36).slice(2, 6);
    const state = { stopped: false, controller: new AbortController() };
    runningReviews.set(runId, state);
    const send = (evt) => {
      if (win && !win.isDestroyed()) win.webContents.send("review:event", { runId, ...evt });
    };
    setImmediate(async () => {
      try {
        const assets = loadAssets();
        const rs = await review.runReviewPipeline({
          filePath,
          assets,
          settings,
          sheetName,
          signal: state.controller.signal,
          onStatus: (text) => send({ type: "status", text }),
          onAttempt: (attempt) => send({ type: "model-attempt", attempt }),
          onDelta: (text) => send({ type: "model", kind: "content", text }),
          onReasoning: (text) => send({ type: "model", kind: "reasoning", text })
        });
        if (state.stopped) {
          send({ type: "error", message: "已停止审核" });
          return;
        }
        send({ type: "status", text: "正在整理问题清单与结果概览…" });
        const wb = workbook.readWorkbookFile(filePath);
        const sheet = wb.sheets.find((s) => s.name === rs.sheet) || wb.sheets[0];
        const issues = report.buildIssues(rs.result, assets.rubric);
        const stats = report.buildStats(rs.result, issues, assets.rubric);
        const session = {
          id: store.newSessionId(),
          title: `${rs.fileName} · ${rs.sheet}`,
          createdAt: new Date().toISOString(),
          fileName: rs.fileName,
          filePath,
          sheet: rs.sheet,
          rubricVersion: rs.rubricVersion,
          model: settings.model || "",
          result: rs.result,
          sheetData: workbook.sheetGrid(sheet),
          issues,
          stats,
          validationErrors: rs.validationErrors || [],
          analysis: rs.analysis || "",
          rawOutput: rs.raw || "",
          reasoningOutput: rs.reasoning || "",
          round: 1,
          textOverrides: {},
          reviewedOverrides: {}
        };
        store.saveSession(dataDir, session);
        send({ type: "done", session });
      } catch (err) {
        const raw = err && err.message ? err.message : String(err);
        const msg = state.stopped || /取消|abort/i.test(raw) ? "已停止审核" : raw;
        send({ type: "error", message: msg });
      } finally {
        runningReviews.delete(runId);
      }
    });
    return { ok: true, runId };
  });

  ipcMain.handle("review:stop", async (_e, payload) => {
    const runId = payload && payload.runId;
    const state = runningReviews.get(runId);
    if (state) {
      state.stopped = true;
      try {
        state.controller.abort(new Error("已取消"));
      } catch {}
    }
    return { ok: true };
  });

  ipcMain.handle("review:draft", async (_e, payload) => {
    const { sessionId, overrides } = payload || {};
    const session = store.loadSession(dataDir, sessionId);
    if (!session || !session.result) throw new Error("审核结果不存在，无法保存修改草稿");
    session.textOverrides = sanitizeOverrides(overrides);
    store.saveSession(dataDir, session);
    return { ok: true, savedAt: new Date().toISOString() };
  });

  ipcMain.handle("review:reaudit", async (_e, payload) => {
    const { sessionId, overrides } = payload || {};
    const session = store.loadSession(dataDir, sessionId);
    if (!session || !session.result) throw new Error("审核结果不存在，无法重新审核");
    const filePath = session.filePath;
    if (!filePath || !fs.existsSync(filePath)) throw new Error("原始 Excel 文件不存在或已移动，无法重新审核：" + String(filePath || ""));
    const settings = getSettings();
    if (!settings.apiKey) throw new Error("未配置 API Key：请点右上角「设置」填写后再试");
    const cleanOverrides = sanitizeOverrides(overrides);
    const runId = "run-" + Date.now().toString(36) + "-" + Math.random().toString(36).slice(2, 6);
    const state = { stopped: false, controller: new AbortController() };
    runningReviews.set(runId, state);
    const send = (evt) => {
      if (win && !win.isDestroyed()) win.webContents.send("review:event", { runId, ...evt });
    };
    setImmediate(async () => {
      try {
        const assets = loadAssets();
        const rs = await review.runReviewPipeline({
          filePath,
          assets,
          settings,
          sheetName: session.sheet,
          overrides: cleanOverrides,
          signal: state.controller.signal,
          onStatus: (text) => send({ type: "status", text }),
          onAttempt: (attempt) => send({ type: "model-attempt", attempt }),
          onDelta: (text) => send({ type: "model", kind: "content", text }),
          onReasoning: (text) => send({ type: "model", kind: "reasoning", text })
        });
        if (state.stopped) {
          send({ type: "error", message: "已停止审核" });
          return;
        }
        send({ type: "status", text: "正在对比上一轮并生成复审结果…" });
        const issues = report.buildIssues(rs.result, assets.rubric);
        const stats = report.buildStats(rs.result, issues, assets.rubric);
        const now = new Date().toISOString();
        const rounds = Array.isArray(session.rounds) ? session.rounds.slice() : [];
        if (!rounds.length) {
          const prevIssues =
            Array.isArray(session.issues) && session.issues.length ? session.issues : report.buildIssues(session.result, assets.rubric);
          const prevStats = session.stats || report.buildStats(session.result, prevIssues, assets.rubric);
          rounds.push({
            n: 1,
            reviewedAt: session.createdAt,
            model: session.model || "",
            result: session.result,
            issues: prevIssues,
            stats: prevStats,
            validationErrors: session.validationErrors || [],
            overrides: sanitizeOverrides(session.reviewedOverrides || {}),
            changes: [],
            analysis: session.analysis || ""
          });
        }
        const prevRound = rounds[rounds.length - 1];
        const prevIssues =
          Array.isArray(prevRound.issues) && prevRound.issues.length ? prevRound.issues : report.buildIssues(prevRound.result, assets.rubric);
        const diff = report.diffIssues(prevIssues, issues);
        const newRound = {
          n: (Number(prevRound.n) || rounds.length) + 1,
          reviewedAt: now,
          model: settings.model || "",
          result: rs.result,
          issues,
          stats,
          validationErrors: rs.validationErrors || [],
          overrides: cleanOverrides,
          changes: computeChanges(session, cleanOverrides),
          analysis: rs.analysis || "",
          diff: {
            fixed: diff.fixed,
            remainingCount: diff.remaining.length,
            added: diff.added,
            scorePrev: prevRound.result ? prevRound.result.total : null,
            scoreNow: rs.result.total,
            gradePrev: prevRound.result ? prevRound.result.grade : "",
            gradeNow: rs.result.grade,
            auditPrev: prevRound.result ? prevRound.result.audit_result : "",
            auditNow: rs.result.audit_result
          }
        };
        rounds.push(newRound);
        session.rounds = rounds;
        session.round = newRound.n;
        session.result = rs.result;
        session.issues = issues;
        session.stats = stats;
        session.validationErrors = rs.validationErrors || [];
        session.analysis = rs.analysis || "";
        session.rawOutput = rs.raw || "";
        session.reasoningOutput = rs.reasoning || "";
        session.model = settings.model || session.model || "";
        session.textOverrides = cleanOverrides;
        session.reviewedOverrides = cleanOverrides;
        session.updatedAt = now;
        store.saveSession(dataDir, session);
        send({ type: "done", session });
      } catch (err) {
        const raw = err && err.message ? err.message : String(err);
        const msg = state.stopped || /取消|abort/i.test(raw) ? "已停止审核" : raw;
        send({ type: "error", message: msg });
      } finally {
        runningReviews.delete(runId);
      }
    });
    return { ok: true, runId };
  });

  ipcMain.handle("review:export", async (_e, payload) => {
    const { sessionId, format } = payload || {};
    const session = store.loadSession(dataDir, sessionId);
    if (!session || !session.result) throw new Error("审核结果不存在");
    const isHtml = format === "html";
    const base = String(session.fileName || session.title || "审核结果")
      .replace(/\.(xlsx|xls)$/i, "")
      .replace(/[\\/:*?"<>|]/g, "_");
    const sheetTag = String(session.sheet || "审核").replace(/[\\/:*?"<>|]/g, "_");
    const defaultName = `${base}-${sheetTag}-${isHtml ? "审核报告.html" : "问题清单.xlsx"}`;
    const r = await dialog.showSaveDialog(win, {
      title: isHtml ? "导出 HTML 审核报告" : "导出问题清单 (Excel)",
      defaultPath: path.join(store.ensureDir(path.join(dataDir, "exports")), defaultName),
      filters: isHtml ? [{ name: "HTML 报告", extensions: ["html"] }] : [{ name: "Excel 工作簿", extensions: ["xlsx"] }]
    });
    if (r.canceled || !r.filePath) return null;
    const assets = loadAssets();
    if (isHtml) {
      fs.writeFileSync(r.filePath, report.buildHtmlReport(session, assets.rubric), "utf8");
    } else {
      fs.writeFileSync(r.filePath, report.buildXlsx(session, assets.rubric));
    }
    return r.filePath;
  });

  ipcMain.handle("agent:new", async (_e, payload) => {
    const text = String((payload && payload.text) || "").trim();
    if (!text) throw new Error("请输入目标");
    const sessionId = store.newSessionId();
    const session = createSessionObject(sessionId, text);
    store.saveSession(dataDir, session);
    setImmediate(() => doAgentRun(sessionId, text));
    return { sessionId, session: publicSession(session) };
  });

  ipcMain.handle("agent:say", async (_e, payload) => {
    const { sessionId, text } = payload || {};
    const clean = String(text || "").trim();
    if (!sessionId) throw new Error("缺少会话编号");
    if (!clean) throw new Error("请输入内容");
    store.loadSession(dataDir, sessionId);
    setImmediate(() => doAgentRun(sessionId, clean));
    return { ok: true };
  });

  ipcMain.handle("agent:stop", async (_e, payload) => {
    const id = payload && payload.sessionId;
    const state = runningAgents.get(id);
    if (state) {
      state.stopped = true;
      try {
        state.controller.abort();
      } catch {}
      for (const [callId, resolver] of pendingApprovals.entries()) {
        pendingApprovals.delete(callId);
        resolver(false);
      }
    }
    return { ok: true };
  });

  ipcMain.handle("agent:approve", async (_e, payload) => {
    const { callId, approved } = payload || {};
    const resolver = pendingApprovals.get(callId);
    if (resolver) {
      pendingApprovals.delete(callId);
      resolver(!!approved);
    }
    return { ok: true };
  });

  ipcMain.handle("settings:get", async () => getSettings());

  ipcMain.handle("settings:save", async (_e, patch) => {
    const clean = {};
    for (const k of ["baseURL", "model", "apiKey", "workDir", "agentExtraPrompt", "theme"]) {
      if (patch && typeof patch[k] === "string") clean[k] = patch[k].trim();
    }
    for (const k of ["temperature", "maxTokens", "maxRounds", "psTimeoutSec", "reviewTimeoutSec"]) {
      if (patch && patch[k] !== undefined) clean[k] = Number(patch[k]);
    }
    if (patch && patch.requireApproval !== undefined) clean.requireApproval = !!patch.requireApproval;
    if (patch && patch.thinking !== undefined) clean.thinking = !!patch.thinking;
    if (patch && Array.isArray(patch.rules)) {
      clean.rules = patch.rules
        .slice(0, 50)
        .map((r) => ({
          id: String((r && r.id) || "").slice(0, 40),
          text: String((r && r.text) || "").trim().slice(0, 4000)
        }))
        .filter((r) => r.text);
    }
    if (patch && patch.toolsEnabled && typeof patch.toolsEnabled === "object") {
      clean.toolsEnabled = {};
      for (const k of Object.keys(patch.toolsEnabled)) clean.toolsEnabled[k] = !!patch.toolsEnabled[k];
    }
    if (patch && Array.isArray(patch.models)) {
      clean.models = patch.models
        .slice(0, 30)
        .map((m) => ({
          id: String((m && m.id) || ""),
          name: String((m && m.name) || ""),
          model: String((m && m.model) || ""),
          baseURL: String((m && m.baseURL) || ""),
          apiKey: String((m && m.apiKey) || ""),
          provider: String((m && m.provider) || "自定义")
        }))
        .filter((m) => m.id && m.model);
      clean.models.forEach((m) => {
        if (m.baseURL && !/^https?:\/\//i.test(m.baseURL)) throw new Error("模型 " + (m.name || m.model) + " 的 Base URL 需以 http:// 或 https:// 开头");
      });
    }
    if (patch && typeof patch.activeModelId === "string") clean.activeModelId = patch.activeModelId;
    if (patch && (patch.quickLinkOpenMode === "tab" || patch.quickLinkOpenMode === "window")) {
      clean.quickLinkOpenMode = patch.quickLinkOpenMode;
    }
    if (patch && patch.rememberTabs !== undefined) clean.rememberTabs = !!patch.rememberTabs;
    if (patch && Array.isArray(patch.homeOrder)) {
      const allowed = ["audit", "history", "templates", "writing", "quick", "tools", "weather"];
      const seen = [];
      for (const k of patch.homeOrder.slice(0, 20)) {
        const key = String(k || "");
        if (allowed.includes(key) && !seen.includes(key)) seen.push(key);
      }
      clean.homeOrder = seen;
    }
    if (patch && patch.confirmExit !== undefined) clean.confirmExit = !!patch.confirmExit;
    if (patch && (patch.askAiProvider === "doubao_work" || patch.askAiProvider === "workbuddy")) {
      clean.askAiProvider = patch.askAiProvider;
    }
    if (patch && patch.weatherCity !== undefined) {
      if (patch.weatherCity === null) {
        clean.weatherCity = null;
      } else if (typeof patch.weatherCity === "object") {
        const c = patch.weatherCity;
        const lat = Number(c.lat);
        const lon = Number(c.lon);
        if (isFinite(lat) && isFinite(lon) && lat >= -90 && lat <= 90 && lon >= -180 && lon <= 180) {
          clean.weatherCity = {
            name: String(c.name || "").trim().slice(0, 40),
            admin: String(c.admin || "").trim().slice(0, 40),
            country: String(c.country || "中国").trim().slice(0, 40),
            lat,
            lon,
            source: "manual"
          };
        }
      }
    }
    if (patch && Array.isArray(patch.customLinks)) {
      clean.customLinks = [];
      for (const item of patch.customLinks.slice(0, 30)) {
        if (!item || typeof item !== "object") continue;
        const name = String(item.name || "").trim().slice(0, 30);
        const url = String(item.url || "").trim().slice(0, 500);
        if (!name || !/^https?:\/\/\S+$/i.test(url)) continue;
        const id = /^[A-Za-z0-9_-]{4,40}$/.test(String(item.id || "")) ? String(item.id) : "lnk-" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
        clean.customLinks.push({ id, name, url });
      }
    }
    if (clean.baseURL && !/^https?:\/\//i.test(clean.baseURL)) throw new Error("baseURL 需以 http:// 或 https:// 开头");
    if (clean.model === "") throw new Error("model 不能为空");
    if (clean.workDir) {
      try {
        if (!fs.statSync(clean.workDir).isDirectory()) throw new Error("not dir");
      } catch {
        throw new Error("默认工作目录不存在：" + clean.workDir);
      }
    }
    settingsCache = store.saveSettings(dataDir, clean);
    return settingsCache;
  });

  ipcMain.handle("sessions:list", async () => store.listSessions(dataDir));
  ipcMain.handle("sessions:get", async (_e, id) => {
    const s = store.loadSession(dataDir, id);
    return publicSession(s);
  });

  ipcMain.handle("sessions:delete", async (_e, id) => {
    store.deleteSession(dataDir, id);
    return { deleted: true };
  });

  ipcMain.handle("workbook:export-modified", async (_e, payload) => {
    const { sessionId, overrides } = payload || {};
    const session = store.loadSession(dataDir, sessionId);
    if (!session || !session.result) throw new Error("审核结果不存在，无法导出");
    const src = session.filePath;
    if (!src || !fs.existsSync(src)) throw new Error("原 Excel 文件不存在或已移动：" + String(src || ""));
    const clean = sanitizeOverrides(overrides && typeof overrides === "object" ? overrides : session.textOverrides || {});
    const map = {};
    for (const c of computeChanges(session, clean)) map[c.addr] = c.after;
    if (!Object.keys(map).length) throw new Error("当前没有修改可导出");
    const base = (session.fileName || session.title || "工作方法说明书").replace(/\.(xlsx|xls)$/i, "").replace(/[\\/:*?"<>|]/g, "_");
    const srcDir = path.dirname(src);
    const defaultDir = fs.existsSync(srcDir) ? srcDir : store.ensureDir(path.join(dataDir, "exports"));
    const r = await dialog.showSaveDialog(win, {
      title: "导出修改后的 Excel",
      defaultPath: path.join(defaultDir, `${base}-修改后.xlsx`),
      filters: [{ name: "Excel 工作簿", extensions: ["xlsx"] }]
    });
    if (r.canceled || !r.filePath) return null;
    let outPath = r.filePath;
    if (!/\.xlsx$/i.test(outPath)) outPath += ".xlsx";
    workbook.exportModifiedWorkbook(src, session.sheet || (session.sheetData && session.sheetData.name), map, outPath);
    return outPath;
  });

  ipcMain.handle("result:export", async (_e, payload) => {
    const { sessionId, format } = payload || {};
    const session = store.loadSession(dataDir, sessionId);
    if (!session.result) throw new Error("该会话还没有审核结果");
    const isMd = format !== "json";
    const base = (session.fileName || session.title || "审核结果").replace(/\.(xlsx|xls)$/i, "").replace(/[\\/:*?"<>|]/g, "_");
    const defaultName = `${base}-审核结果-${session.id}.${isMd ? "md" : "json"}`;
    const r = await dialog.showSaveDialog(win, {
      title: "导出审核结果",
      defaultPath: path.join(store.ensureDir(path.join(dataDir, "exports")), defaultName),
      filters: isMd ? [{ name: "Markdown", extensions: ["md"] }] : [{ name: "JSON", extensions: ["json"] }]
    });
    if (r.canceled || !r.filePath) return null;
    const content = isMd ? store.sessionMarkdown(session) : JSON.stringify(session.result, null, 2);
    fs.writeFileSync(r.filePath, content, "utf8");
    return r.filePath;
  });

  ipcMain.handle("artifact:open", async (_e, p) => {
    if (p && fs.existsSync(p)) shell.showItemInFolder(p);
    return { ok: true };
  });

  ipcMain.handle("app:open-external", async (_e, url) => {
    if (!/^https?:\/\//i.test(String(url || ""))) throw new Error("只支持打开 http/https 链接");
    await shell.openExternal(String(url));
    return { ok: true };
  });

  ipcMain.handle("templates:list", async () => {
    try {
      return fs
        .readdirSync(TEMPLATES_DIR)
        .filter((name) => /\.xlsx$/i.test(name))
        .map((name) => {
          const st = fs.statSync(path.join(TEMPLATES_DIR, name));
          return { fileName: name, size: st.size };
        });
    } catch {
      return [];
    }
  });

  ipcMain.handle("templates:download", async (_e, payload) => {
    const name = payload && payload.fileName ? path.basename(String(payload.fileName)) : "";
    if (!name || !/\.xlsx$/i.test(name)) throw new Error("模板文件名无效");
    const src = path.join(TEMPLATES_DIR, name);
    if (!fs.existsSync(src)) throw new Error("模板文件不存在：" + name);
    const dir = isTest && process.env.REVIEW_DOWNLOAD_DIR ? process.env.REVIEW_DOWNLOAD_DIR : app.getPath("downloads");
    fs.mkdirSync(dir, { recursive: true });
    const ext = path.extname(name);
    const base = name.slice(0, -ext.length);
    let dest = path.join(dir, name);
    let idx = 1;
    while (fs.existsSync(dest)) {
      dest = path.join(dir, `${base} (${idx})${ext}`);
      idx += 1;
    }
    fs.copyFileSync(src, dest);
    return { ok: true, path: dest, fileName: path.basename(dest), size: fs.statSync(dest).size };
  });

  ipcMain.handle("app:about", async () => ({
    version: app.getVersion(),
    dataDir,
    workDir: getSettings().workDir || os.homedir(),
    rubricVersion: loadAssets().rubric.version,
    electron: process.versions.electron,
    chrome: process.versions.chrome,
    os: `${os.type()} ${os.release()} (${os.arch()})`
  }));

  ipcMain.handle("standards:manual", async () => {
    try {
      const parts = [fs.readFileSync(SAFE_RULES_PATH, "utf8")];
      const kbDir = path.join(__dirname, "..", "assets", "knowledge");
      const kbFiles = ["sop-procedures.md", "glossary.md"].filter((f) => fs.existsSync(path.join(kbDir, f)));
      for (const f of kbFiles) parts.push(fs.readFileSync(path.join(kbDir, f), "utf8"));
      return { ok: true, raw: parts.join("\n\n") };
    } catch (e) {
      return { ok: false, error: (e && e.message) || String(e) };
    }
  });

  ipcMain.handle("weather:get", async () => {
    try {
      return await getWeatherData();
    } catch (e) {
      return { ok: false, error: (e && e.message) || String(e) };
    }
  });

  ipcMain.handle("weather:search-city", async (_e, q) => {
    try {
      return await searchWeatherCity(q);
    } catch (e) {
      return { ok: false, error: (e && e.message) || String(e) };
    }
  });

  ipcMain.handle("data:open", async (_e, p) => {
    const target = p || dataDir;
    if (fs.existsSync(target)) await shell.openPath(target);
    return { ok: true };
  });

  ipcMain.handle("file:open", async (_e, p) => {
    if (!p || !fs.existsSync(p)) return { ok: false, error: "文件不存在" };
    const err = await shell.openPath(p);
    return err ? { ok: false, error: err } : { ok: true };
  });

  ipcMain.handle("file:stat", async (_e, p) => {
    try {
      const st = fs.statSync(p);
      return { ok: true, size: st.size };
    } catch {
      return { ok: false };
    }
  });

  ipcMain.handle("clipboard:write", async (_e, text) => {
    clipboard.writeText(String(text || ""));
    return { ok: true };
  });

  ipcMain.handle("window:ctl", async (_e, action) => {
    if (!win) return { ok: false };
    if (action === "min") win.minimize();
    else if (action === "max") {
      if (win.isMaximized()) win.unmaximize();
      else win.maximize();
    } else if (action === "close") {
      allowClose = true;
      win.close();
    }
    return { ok: true, maximized: win.isMaximized() };
  });

  ipcMain.handle("edit:action", async (_e, action) => {
    if (!win) return { ok: false };
    const wc = win.webContents;
    const map = {
      undo: () => wc.undo(),
      redo: () => wc.redo(),
      cut: () => wc.cut(),
      copy: () => wc.copy(),
      paste: () => wc.paste(),
      selectAll: () => wc.selectAll()
    };
    if (map[action]) map[action]();
    return { ok: true };
  });

  ipcMain.handle("file:preview", async (_e, p) => {
    try {
      if (!p || !fs.existsSync(p)) return { ok: false, error: "文件不存在" };
      const ext = path.extname(p).toLowerCase();
      if (ext === ".xlsx" || ext === ".xls") {
        const wb = workbook.readWorkbookFile(p);
        const sheets = wb.sheets.map((s) => {
          const map = new Map(s.cells.map((c) => [c.addr, c.text]));
          let maxR = 0;
          let maxC = 0;
          for (const c of s.cells) {
            const rc = XLSX.utils.decode_cell(c.addr);
            if (rc.r > maxR) maxR = rc.r;
            if (rc.c > maxC) maxC = rc.c;
          }
          const rowLimit = Math.min(maxR + 1, 60);
          const colLimit = Math.min(maxC + 1, 16);
          const rows = [];
          for (let r = 0; r < rowLimit; r++) {
            const row = [];
            for (let c = 0; c < colLimit; c++) row.push(map.get(XLSX.utils.encode_cell({ r, c })) || "");
            rows.push(row);
          }
          return {
            name: s.name,
            rows,
            totalRows: s.cells.length ? maxR + 1 : 0,
            totalCols: s.cells.length ? maxC + 1 : 0,
            truncated: maxR + 1 > rowLimit || maxC + 1 > colLimit
          };
        });
        return { ok: true, kind: "xlsx", fileName: path.basename(p), sheets };
      }
      if ([".txt", ".md", ".json", ".csv", ".log", ".ps1", ".yml", ".yaml", ".xml", ".js", ".html", ".css"].includes(ext)) {
        let text = fs.readFileSync(p, "utf8");
        const full = text.length;
        if (text.length > 30000) text = text.slice(0, 30000) + `\n…（已截断，完整 ${full} 字符）`;
        return { ok: true, kind: "text", fileName: path.basename(p), text };
      }
      return { ok: false, error: "暂不支持预览该类型（支持 xlsx / xls / txt / md / json / csv 等）" };
    } catch (e) {
      return { ok: false, error: e && e.message ? e.message : String(e) };
    }
  });
}

function createWindow() {
  const area = screen.getPrimaryDisplay().workAreaSize;
  const statePath = path.join(dataDir, "window.json");
  let state = {};
  try {
    state = JSON.parse(fs.readFileSync(statePath, "utf8"));
  } catch {}
  const clamp = (v, fb, min, max) => Math.max(Math.min(min, max), Math.min(Number.isFinite(v) ? v : fb, max));
  const iconPath = path.join(PROJECT_ROOT, "build", "icon.png");
  win = new BrowserWindow({
    ...(fs.existsSync(iconPath) ? { icon: iconPath } : {}),
    frame: false,
    width: clamp(state.width, 1240, 980, area.width),
    height: clamp(state.height, 840, 640, area.height),
    minWidth: 980,
    minHeight: 640,
    show: false,
    useContentSize: true,
    autoHideMenuBar: true,
    backgroundColor: "#f5f6f8",
    webPreferences: {
      preload: path.join(__dirname, "preload.js"),
      nodeIntegration: false,
      contextIsolation: true,
      sandbox: true,
      webSecurity: true,
      devTools: !app.isPackaged,
      spellcheck: false,
      webviewTag: false
    }
  });
  if (win.removeMenu) win.removeMenu();
  Menu.setApplicationMenu(null);

  win.webContents.setWindowOpenHandler(() => ({ action: "deny" }));
  win.webContents.on("will-navigate", (e) => e.preventDefault());
  win.webContents.on("will-redirect", (e) => e.preventDefault());
  win.webContents.on("will-attach-webview", (e) => e.preventDefault());
  win.webContents.on("before-input-event", (event, input) => {
    if (input.type !== "keyDown") return;
    const key = String(input.key || "").toLowerCase();
    if (app.isPackaged && (key === "f5" || key === "f12" || (input.control && ["r", "u", "s", "p"].includes(key)))) {
      event.preventDefault();
    }
  });

  win.once("ready-to-show", () => {
    if (!isTest) win.show();
  });
  win.on("close", (e) => {
    if (!allowClose) {
      const wc = win && win.webContents;
      if (wc && !wc.isDestroyed() && !wc.isCrashed() && !wc.isLoading()) {
        e.preventDefault();
        wc.send("app:close-request");
        return;
      }
    }
    try {
      const b = win.getContentBounds();
      fs.writeFileSync(statePath, JSON.stringify({ width: b.width, height: b.height, maximized: win.isMaximized() }), "utf8");
    } catch {}
  });
  win.loadFile(path.join(PROJECT_ROOT, "renderer", "index.html"));

  if (isTest && TEST_FILE) {
    win.webContents.once("did-finish-load", async () => {
      const outFile = path.join(dataDir, "test-result.json");
      try {
        const sessionId = store.newSessionId();
        const text = `审核 ${TEST_FILE}`;
        store.saveSession(dataDir, createSessionObject(sessionId, text));
        await doAgentRun(sessionId, text);
        let after = store.loadSession(dataDir, sessionId);
        const out = {
          ok: true,
          sessionId,
          title: after.title,
          total: after.result ? after.result.total : null,
          grade: after.result ? after.result.grade : null,
          gaps: after.result ? after.result.gaps.length : null,
          plan: after.plan,
          artifacts: after.artifacts,
          transcript: after.transcript.map((i) => ({ role: i.role, kind: i.kind, name: i.name, status: i.status, label: i.label, summary: i.summary, text: i.text ? i.text.slice(0, 80) : undefined }))
        };
        if (TEST_QUESTION) {
          if (!after.result) throw new Error("第一阶段未得到审核结果，跳过追问");
          await doAgentRun(sessionId, TEST_QUESTION);
          const after2 = store.loadSession(dataDir, sessionId);
          const lastText = [...after2.transcript].reverse().find((i) => i.kind === "text" && i.role === "assistant");
          out.chatAnswer = lastText ? lastText.text : "";
          out.transcript2 = after2.transcript.map((i) => ({ role: i.role, kind: i.kind, name: i.name, status: i.status, summary: i.summary }));
        }
        fs.writeFileSync(outFile, JSON.stringify(out), "utf8");
        app.exit(0);
      } catch (err) {
        fs.writeFileSync(outFile, JSON.stringify({ ok: false, error: err && err.message ? err.message : String(err) }), "utf8");
        app.exit(1);
      }
    });
  }
}

const gotLock = isTest ? true : app.requestSingleInstanceLock();
if (!gotLock) {
  app.quit();
} else {
  app.on("second-instance", () => {
    if (win) {
      if (win.isMinimized()) win.restore();
      win.show();
      win.focus();
    }
  });

  app.whenReady().then(() => {
    dataDir = resolveDataDir();
    testLog({ event: "ready", dataDir });
    protocol.handle(INTERNAL_SCHEME, async (request) => {
      try {
        const u = new URL(request.url);
        if (u.host !== "forum") return new Response("Not Found", { status: 404 });
        const data = await fs.promises.readFile(FORUM_PAGE_PATH);
        return new Response(data, {
          status: 200,
          headers: { "content-type": "text/html; charset=utf-8", "cache-control": "no-store" }
        });
      } catch {
        return new Response("Not Found", { status: 404 });
      }
    });
    session.defaultSession.setPermissionRequestHandler((_wc, _perm, cb) => cb(false));
    session.defaultSession.setPermissionCheckHandler(() => false);
    session.defaultSession.on("will-download", (e) => e.preventDefault());
    registerIpc();
    createWindow();
  });

  app.on("window-all-closed", () => app.quit());
}

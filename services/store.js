"use strict";
const fs = require("node:fs");
const path = require("node:path");
const crypto = require("node:crypto");

const HOME_SECTION_KEYS = ["audit", "history", "todo", "templates", "writing", "quick", "tools", "weather"];
function normalizeHomeOrder(value) {
  const out = [];
  if (Array.isArray(value)) {
    for (const k of value) {
      const key = String(k || "");
      if (HOME_SECTION_KEYS.includes(key) && !out.includes(key)) out.push(key);
    }
  }
  for (const k of HOME_SECTION_KEYS) if (!out.includes(k)) out.push(k);
  return out;
}

const DEFAULT_SETTINGS = {
  baseURL: "https://dashscope.aliyuncs.com/compatible-mode/v1",
  model: "qwen3.8-flash",
  temperature: 0.1,
  maxTokens: 6000,
  reviewTimeoutSec: 600,
  thinking: false,
  rules: [],
  apiKey: "",
  maxRounds: 14,
  psTimeoutSec: 120,
  requireApproval: true,
  workDir: "",
  agentExtraPrompt: "",
  theme: "light",
  models: [],
  activeModelId: "",
  quickLinkOpenMode: "tab",
  rememberTabs: true,
  homeOrder: HOME_SECTION_KEYS.slice(),
  confirmExit: true,
  closeToTray: true,
  askAiProvider: "doubao_work",
  weatherCity: null,
  customLinks: [],
  toolsEnabled: {
    list_dir: true,
    read_excel: true,
    read_file: true,
    write_file: true,
    write_excel: true,
    search_library: true,
    run_powershell: true,
    review_work_method: true
  }
};

function ensureDir(d) {
  fs.mkdirSync(d, { recursive: true });
  return d;
}

function sessionsDir(dataDir) {
  return ensureDir(path.join(dataDir, "sessions"));
}

function newSessionId() {
  const d = new Date();
  const pad = (n) => String(n).padStart(2, "0");
  const stamp =
    d.getFullYear() + pad(d.getMonth() + 1) + pad(d.getDate()) + "-" + pad(d.getHours()) + pad(d.getMinutes()) + pad(d.getSeconds());
  return stamp + "-" + crypto.randomBytes(2).toString("hex");
}

function safeId(id) {
  if (!/^[A-Za-z0-9_-]{4,64}$/.test(String(id || ""))) throw new Error("无效的会话编号");
  return String(id);
}

function saveSession(dataDir, session) {
  const dir = sessionsDir(dataDir);
  const file = path.join(dir, safeId(session.id) + ".json");
  const tmp = file + ".tmp";
  fs.writeFileSync(tmp, JSON.stringify(session, null, 2), "utf8");
  fs.renameSync(tmp, file);
  return file;
}

function loadSession(dataDir, id) {
  const file = path.join(sessionsDir(dataDir), safeId(id) + ".json");
  return JSON.parse(fs.readFileSync(file, "utf8"));
}

function deleteSession(dataDir, id) {
  const file = path.join(sessionsDir(dataDir), safeId(id) + ".json");
  if (fs.existsSync(file)) fs.unlinkSync(file);
  return true;
}

function listSessions(dataDir) {
  const dir = sessionsDir(dataDir);
  const out = [];
  for (const name of fs.readdirSync(dir)) {
    if (!name.endsWith(".json")) continue;
    try {
      const s = JSON.parse(fs.readFileSync(path.join(dir, name), "utf8"));
      let issueCount = Array.isArray(s.issues) ? s.issues.length : 0;
      if (!issueCount && s.result) {
        const gapN = (s.result.gaps || []).length;
        const dedN = (s.result.scores || []).reduce((a, x) => a + ((x.deductions || []).length), 0);
        issueCount = gapN + dedN;
      }
      out.push({
        id: s.id,
        title: s.title || s.fileName || "未命名任务",
        fileName: s.fileName,
        sheet: s.sheet || "",
        createdAt: s.createdAt,
        total: s.result ? s.result.total : null,
        grade: s.result ? s.result.grade : "",
        summary: s.result ? s.result.summary : "",
        issueCount
      });
    } catch {}
  }
  out.sort((a, b) => String(b.createdAt).localeCompare(String(a.createdAt)));
  return out;
}

function settingsPath(dataDir) {
  return path.join(ensureDir(dataDir), "settings.json");
}

function getSettings(dataDir) {
  let stored = {};
  try {
    stored = JSON.parse(fs.readFileSync(settingsPath(dataDir), "utf8"));
  } catch {}
  const merged = { ...DEFAULT_SETTINGS, ...stored };
  merged.toolsEnabled = { ...DEFAULT_SETTINGS.toolsEnabled, ...(stored.toolsEnabled || {}) };
  merged.quickLinkOpenMode = merged.quickLinkOpenMode === "window" ? "window" : "tab";
  merged.homeOrder = normalizeHomeOrder(merged.homeOrder);
  delete merged.homeLayout;
  merged.askAiProvider = merged.askAiProvider === "workbuddy" ? "workbuddy" : "doubao_work";
  merged.customLinks = Array.isArray(merged.customLinks)
    ? merged.customLinks
        .slice(0, 30)
        .filter((l) => l && typeof l === "object" && String(l.name || "").trim() && /^https?:\/\/\S+$/i.test(String(l.url || "").trim()))
        .map((l) => ({ id: String(l.id || ""), name: String(l.name).trim().slice(0, 30), url: String(l.url).trim().slice(0, 500) }))
    : [];
  if (!merged.weatherCity || typeof merged.weatherCity !== "object" || !isFinite(Number(merged.weatherCity.lat)) || !isFinite(Number(merged.weatherCity.lon))) {
    merged.weatherCity = null;
  }
  // 旧默认 qwen-plus 已落后，自动迁移到千问 3.8 Flash（保留原 baseURL / API Key / 名称后缀）
  const isLegacyQwenPlus = (v) => String(v || "").trim().toLowerCase() === "qwen-plus";
  const isAliQwenEndpoint = (u) => /aliyuncs\.com|dashscope/i.test(String(u || ""));
  if (isLegacyQwenPlus(merged.model) && isAliQwenEndpoint(merged.baseURL)) {
    merged.model = "qwen3.8-flash";
  }
  if (Array.isArray(merged.models)) {
    merged.models = merged.models.map((m) => {
      if (!m || !isLegacyQwenPlus(m.model) || !isAliQwenEndpoint(m.baseURL)) return m;
      const name = String(m.name || "");
      return {
        ...m,
        model: "qwen3.8-flash",
        name: /qwen-plus/i.test(name) ? name.replace(/qwen-plus/gi, "qwen3.8-flash") : name
      };
    });
  }
  if (!merged.apiKey) {
    if (process.env.DASHSCOPE_API_KEY) merged.apiKey = process.env.DASHSCOPE_API_KEY;
    else if (process.env.DEEPSEEK_API_KEY) merged.apiKey = process.env.DEEPSEEK_API_KEY;
  }
  return merged;
}

function saveSettings(dataDir, patch) {
  let stored = {};
  try {
    stored = JSON.parse(fs.readFileSync(settingsPath(dataDir), "utf8"));
  } catch {}
  const next = { ...DEFAULT_SETTINGS, ...stored, ...patch };
  next.temperature = Math.max(0, Math.min(1, Number(next.temperature) || 0));
  next.maxTokens = Math.max(1000, Math.min(16000, Number(next.maxTokens) || 6000));
  next.reviewTimeoutSec = Math.max(30, Math.min(7200, Math.round(Number(next.reviewTimeoutSec) || 600)));
  next.maxRounds = Math.max(1, Math.min(40, Math.round(Number(next.maxRounds) || 14)));
  next.psTimeoutSec = Math.max(10, Math.min(600, Math.round(Number(next.psTimeoutSec) || 120)));
  next.requireApproval = next.requireApproval !== false;
  next.rememberTabs = next.rememberTabs !== false;
  next.homeOrder = normalizeHomeOrder(next.homeOrder);
  delete next.homeLayout;
  next.confirmExit = next.confirmExit !== false;
  next.closeToTray = next.closeToTray !== false;
  next.thinking = next.thinking === true;
  next.rules = Array.isArray(next.rules)
    ? next.rules
        .slice(0, 50)
        .map((r) => ({
          id: String((r && r.id) || "").slice(0, 40),
          text: String((r && r.text) || "").trim().slice(0, 4000)
        }))
        .filter((r) => r.text)
    : [];
  next.toolsEnabled = { ...DEFAULT_SETTINGS.toolsEnabled, ...(next.toolsEnabled || {}) };
  fs.writeFileSync(settingsPath(dataDir), JSON.stringify(next, null, 2), "utf8");
  return getSettings(dataDir);
}

function sessionMarkdown(session) {
  const r = session.result;
  const L = [];
  L.push("# 工作方法说明书审核报告");
  L.push("");
  L.push(`- 文件：${session.fileName}`);
  L.push(`- 正文工作表：${session.sheet || (r && r.sheet) || ""}`);
  L.push(`- 审核时间：${session.createdAt}`);
  L.push(`- 评分规则版本：${session.rubricVersion || ""}`);
  L.push("");
  L.push(`## 评审结论`);
  L.push("");
  L.push(`**总分：${r.total} / 100（${r.grade}）**`);
  L.push("");
  L.push(r.summary || "");
  L.push("");
  L.push("## 评分明细");
  L.push("");
  for (const s of r.scores || []) {
    L.push(`### ${s.dimension_id} ${s.dimension}：${s.score} / ${s.max}`);
    L.push("");
    if (!s.deductions || !s.deductions.length) {
      L.push("无扣分。");
    } else {
      for (const d of s.deductions) {
        L.push(`- 扣 ${Math.abs(d.points)} 分｜${d.reason}｜规则 ${d.rule_id}｜位置 ${d.loc}${d.quote ? `｜原文：“${d.quote}”` : ""}`);
      }
    }
    L.push("");
  }
  L.push("## GAP 清单");
  L.push("");
  if (!r.gaps || !r.gaps.length) L.push("无。");
  for (const g of r.gaps || []) {
    L.push(`### ${g.id}　严重度：${g.severity}　类型：${g.type}`);
    L.push("");
    L.push(`- 要求：${g.requirement}`);
    L.push(`- 现状：${g.current}`);
    L.push(`- 位置：${g.loc}`);
    L.push(`- 原文：${g.quote ? `“${g.quote}”` : "（无）"}`);
    L.push(`- 修改建议：${g.suggestion}`);
    L.push("");
  }
  if (session.validationErrors && session.validationErrors.length) {
    L.push("## 校验提示");
    L.push("");
    for (const e of session.validationErrors) L.push(`- ${e}`);
    L.push("");
  }
  L.push("## 自检");
  L.push("");
  const sum = (r.scores || []).reduce((a, s) => a + (Number(s.score) || 0), 0);
  L.push(`- 分项相加 = 总分：${Math.abs(sum - r.total) < 0.01 ? "是" : "否"}`);
  L.push(`- 原始模型输出已保存在会话数据中${session.raw ? "（" + session.raw.length + " 字符）" : ""}`);
  L.push("");
  return L.join("\n");
}

module.exports = {
  DEFAULT_SETTINGS,
  ensureDir,
  newSessionId,
  saveSession,
  loadSession,
  deleteSession,
  listSessions,
  getSettings,
  saveSettings,
  sessionMarkdown
};

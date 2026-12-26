"use strict";
const { spawn } = require("node:child_process");
const fs = require("node:fs");
const path = require("node:path");
const crypto = require("node:crypto");

const MAX_OUTPUT = 6000;
const DEFAULT_TIMEOUT_MS = 120000;

// 高危命令黑名单：命中即拒绝执行（即使界面点了允许也不跑）
const BLOCK_RULES = [
  { name: "格式化磁盘", re: /\b(format-volume|format\.com\b|format\s+[a-zA-Z]:)/i },
  { name: "关机/重启", re: /\b(shutdown|restart-computer|stop-computer)\b/i },
  { name: "删除注册表", re: /\breg(\.exe)?\s+delete\b/i },
  { name: "修改系统注册表", re: /\b(set-itemproperty|new-itemproperty|remove-itemproperty|set-item)\b[^\n]*\b(hklm|hkcu|registry)::?/i },
  { name: "分区/引导操作", re: /\b(diskpart|bcdedit|cipher\s+\/w|clear-disk|initialize-disk)\b/i },
  {
    name: "递归删除根目录或系统目录",
    re: /\b(remove-item|rd|rmdir)\b[^\n]*(?:['"]?\b[a-z]:[\\/]?(?=['"]?(?:[\s,;)|]|$))|c:[\\/]+windows\b|c:[\\/]+program\s+files\b|c:[\\/]+users[\\/]+[^\\/\s'"]+[\\/]?(?:\*)?(?=['"]?(?:[\s,;)|]|$)))/i
  },
  { name: "关闭防护/篡改安全设置", re: /\b(set-mppreference|add-mppreference|netsh\s+advfirewall\s+set)\b/i }
];

function checkScriptBlocked(script) {
  const s = String(script || "");
  for (const rule of BLOCK_RULES) {
    if (rule.re.test(s)) return rule.name;
  }
  return "";
}

function truncate(text, max) {
  const t = String(text || "");
  if (t.length <= max) return t;
  return t.slice(0, max) + `\n…（已截断，共 ${t.length} 字符）`;
}

function isPowerShellAvailable() {
  return process.platform === "win32";
}

function runPowerShell(script, { dataDir, cwd, timeoutMs } = {}) {
  return new Promise((resolve) => {
    if (!isPowerShellAvailable()) {
      resolve({ ok: false, exitCode: null, stdout: "", stderr: "", combined: "当前系统不是 Windows，无法执行 PowerShell", timedOut: false, durationMs: 0 });
      return;
    }
    const started = Date.now();
    const scriptsDir = path.join(dataDir || process.cwd(), "scripts");
    try {
      fs.mkdirSync(scriptsDir, { recursive: true });
    } catch {}
    const id = crypto.randomBytes(4).toString("hex");
    const file = path.join(scriptsDir, `run-${id}.ps1`);
    // PowerShell 5 读无 BOM 的 UTF-8 中文会乱码，这里补 BOM；并强制输出 UTF-8 供 Node 解码
    const prelude = "[Console]::OutputEncoding = [System.Text.Encoding]::UTF8\r\n$OutputEncoding = [System.Text.Encoding]::UTF8\r\n";
    fs.writeFileSync(file, "\uFEFF" + prelude + String(script || ""), "utf8");

    const child = spawn(
      "powershell.exe",
      ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", file],
      { cwd: cwd || process.env.USERPROFILE || process.cwd(), windowsHide: true }
    );
    let stdout = "";
    let stderr = "";
    let timedOut = false;
    let finished = false;
    const limit = timeoutMs || DEFAULT_TIMEOUT_MS;

    const timer = setTimeout(() => {
      timedOut = true;
      try {
        spawn("taskkill.exe", ["/PID", String(child.pid), "/T", "/F"], { windowsHide: true });
      } catch {
        try {
          child.kill();
        } catch {}
      }
    }, limit);

    child.stdout.on("data", (d) => {
      if (stdout.length < MAX_OUTPUT * 4) stdout += d.toString("utf8");
    });
    child.stderr.on("data", (d) => {
      if (stderr.length < MAX_OUTPUT * 4) stderr += d.toString("utf8");
    });
    const done = (code) => {
      if (finished) return;
      finished = true;
      clearTimeout(timer);
      const combined = truncate(
        [stdout.trim() ? stdout.trim() : "", stderr.trim() ? "[stderr]\n" + stderr.trim() : ""].filter(Boolean).join("\n"),
        MAX_OUTPUT
      );
      resolve({
        ok: !timedOut && code === 0,
        exitCode: code,
        stdout: truncate(stdout, MAX_OUTPUT),
        stderr: truncate(stderr, MAX_OUTPUT),
        combined,
        timedOut,
        durationMs: Date.now() - started
      });
    };
    child.on("error", (err) => {
      stderr += String(err && err.message ? err.message : err);
      done(-1);
    });
    child.on("close", (code) => done(code));
  });
}

module.exports = { runPowerShell, checkScriptBlocked, BLOCK_RULES, isPowerShellAvailable };

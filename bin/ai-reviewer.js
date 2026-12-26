#!/usr/bin/env node
"use strict";
const { spawn } = require("node:child_process");
const path = require("node:path");

let electronPath;
try {
  electronPath = require("electron");
} catch {
  console.error("找不到 electron，请先在项目目录执行 npm install");
  process.exit(1);
}
if (typeof electronPath !== "string") {
  console.error("electron 可执行文件尚未安装完成");
  process.exit(1);
}

const appRoot = path.join(__dirname, "..");
const args = [appRoot, ...process.argv.slice(2)];
const child = spawn(electronPath, args, { stdio: "inherit", windowsHide: false });
child.on("exit", (code, signal) => {
  if (signal) process.kill(process.pid, signal);
  else process.exit(code == null ? 0 : code);
});

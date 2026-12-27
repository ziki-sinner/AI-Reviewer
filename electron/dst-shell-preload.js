"use strict";
const { contextBridge, ipcRenderer } = require("electron");

contextBridge.exposeInMainWorld("dstShell", {
  ready: () => ipcRenderer.invoke("dst-win:ready"),
  toggle: (key, enabled) => ipcRenderer.invoke("dst-win:toggle", { key, enabled }),
  cmd: (cmd) => ipcRenderer.invoke("dst-win:cmd", { cmd }),
  onScripts: (cb) => {
    ipcRenderer.on("dst-win:scripts", (_e, s) => cb(s));
  },
  onNotice: (cb) => {
    ipcRenderer.on("dst-win:notice", (_e, t) => cb(t));
  }
});

// Ponte segura entre a interface e o processo principal
const { contextBridge, ipcRenderer, webUtils } = require("electron");

contextBridge.exposeInMainWorld("api", {
  pickFile: () => ipcRenderer.invoke("file:pick"),
  readFile: p => ipcRenderer.invoke("file:read", p),
  writeFile: (p, data) => ipcRenderer.invoke("file:write", p, data),
  backup: (name, data) => ipcRenderer.invoke("file:backup", name, data),
  openBackups: () => ipcRenderer.invoke("file:openBackups"),
  reveal: p => ipcRenderer.invoke("file:reveal", p),
  saveAs: (name, data) => ipcRenderer.invoke("file:saveAs", name, data),
  pathForFile: f => { try { return webUtils.getPathForFile(f); } catch { return ""; } },
  onFileChanged: cb => ipcRenderer.on("file:changed", (_e, p) => cb(p)),
  setPending: n => ipcRenderer.send("pending:set", n),
  info: () => ipcRenderer.invoke("app:info"),
  checkUpdates: () => ipcRenderer.invoke("update:check"),
  installUpdate: () => ipcRenderer.invoke("update:install"),
  downloadUpdate: () => ipcRenderer.invoke("update:download"),
  onUpdate: cb => ipcRenderer.on("update:status", (_e, s) => cb(s)),
  setTheme: mode => ipcRenderer.invoke("theme:set", mode),
  print: () => ipcRenderer.invoke("print"),
});

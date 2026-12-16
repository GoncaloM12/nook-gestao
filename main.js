// Processo principal: janela, acesso ao Excel no disco, cópias de segurança e atualizações.
const { app, BrowserWindow, ipcMain, dialog, shell, nativeTheme, Menu } = require("electron");
const path = require("path");
const fs = require("fs");
const fsp = fs.promises;

// pasta de dados da app (definições da janela e cópias de segurança), igual em Windows e Mac
app.setName("Nook Gestão");
app.setPath("userData", path.join(app.getPath("appData"), "Nook Gestão"));

let win = null;
let pendingCount = 0;
let quitting = false;
let watcher = null, watchTimer = null, ignoreWatchUntil = 0;

// ---------------------------------------------------------------- atualizações (releases do GitHub)
let autoUpdater = null;
function sendUpdate(state, extra = {}) { if (win && !win.isDestroyed()) win.webContents.send("update:status", { state, ...extra }); }
function setupUpdater() {
  if (!app.isPackaged) return;            // em desenvolvimento não há releases para comparar
  try { ({ autoUpdater } = require("electron-updater")); } catch { return; }
  autoUpdater.autoDownload = false;          // só descarrega depois de o utilizador aceitar
  autoUpdater.autoInstallOnAppQuit = true;
  autoUpdater.on("checking-for-update", () => sendUpdate("checking"));
  autoUpdater.on("update-available", i => sendUpdate("available", { version: i.version }));
  autoUpdater.on("update-not-available", () => sendUpdate("none"));
  autoUpdater.on("download-progress", p => sendUpdate("downloading", { percent: Math.round(p.percent) }));
  autoUpdater.on("update-downloaded", i => sendUpdate("ready", { version: i.version }));
  autoUpdater.on("error", e => sendUpdate("error", { message: String(e && e.message || e).split("\n")[0] }));
}
function checkUpdates() {
  if (!autoUpdater) { sendUpdate(app.isPackaged ? "error" : "dev", { message: "As atualizações só funcionam na app instalada." }); return; }
  autoUpdater.checkForUpdates().catch(e => sendUpdate("error", { message: String(e.message || e).split("\n")[0] }));
}

// ---------------------------------------------------------------- janela
function createWindow() {
  const state = readWindowState();
  win = new BrowserWindow({
    width: state.width || 1320, height: state.height || 860, x: state.x, y: state.y, minWidth: 900, minHeight: 600,
    title: "Nook Gestão", backgroundColor: nativeTheme.shouldUseDarkColors ? "#17161a" : "#f6f4f1", show: false,
    icon: path.join(__dirname, "build", process.platform === "win32" ? "icon.ico" : "icon.png"),
    webPreferences: { preload: path.join(__dirname, "preload.js"), contextIsolation: true, nodeIntegration: false, sandbox: true, spellcheck: false },
  });
  if (state.maximized) win.maximize();
  win.loadFile(path.join(__dirname, "src", "index.html"));
  win.once("ready-to-show", () => win.show());
  // links externos abrem no browser
  win.webContents.setWindowOpenHandler(({ url }) => { if (/^https?:/.test(url)) shell.openExternal(url); return { action: "deny" }; });
  win.webContents.on("will-navigate", e => e.preventDefault());
  win.on("close", e => {
    saveWindowState();
    if (quitting || !pendingCount) return;
    const r = dialog.showMessageBoxSync(win, {
      type: "warning", buttons: ["Voltar à app", "Sair sem guardar"], defaultId: 0, cancelId: 0, title: "Alterações por guardar",
      message: `Tem ${pendingCount} ${pendingCount === 1 ? "alteração" : "alterações"} por guardar no Excel.`,
      detail: "Se sair agora, as alterações ficam guardadas na app e aparecem da próxima vez que a abrir, mas ainda não estão no Excel.",
    });
    if (r === 0) e.preventDefault();
  });
}
const stateFile = () => path.join(app.getPath("userData"), "janela.json");
function readWindowState() { try { return JSON.parse(fs.readFileSync(stateFile(), "utf8")); } catch { return {}; } }
function saveWindowState() {
  if (!win || win.isDestroyed()) return;
  try { fs.writeFileSync(stateFile(), JSON.stringify({ ...win.getNormalBounds(), maximized: win.isMaximized() })); } catch {}
}

// ---------------------------------------------------------------- ficheiro Excel
const toAB = buf => buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
async function readFile(p) {
  const [buf, st] = await Promise.all([fsp.readFile(p), fsp.stat(p)]);
  return { path: p, name: path.basename(p), data: toAB(buf), mtime: st.mtimeMs };
}
function watchFile(p) {
  if (watcher) { watcher.close(); watcher = null; }
  if (!p) return;
  try {
    watcher = fs.watch(p, () => {
      if (Date.now() < ignoreWatchUntil) return;
      clearTimeout(watchTimer);
      watchTimer = setTimeout(() => { if (win && !win.isDestroyed()) win.webContents.send("file:changed", p); }, 800);
    });
  } catch {}
}
ipcMain.handle("file:pick", async () => {
  const r = await dialog.showOpenDialog(win, { title: "Abrir o Excel de controlo", properties: ["openFile"], filters: [{ name: "Excel", extensions: ["xlsx", "xlsm"] }] });
  if (r.canceled || !r.filePaths[0]) return null;
  const f = await readFile(r.filePaths[0]); watchFile(f.path); return f;
});
ipcMain.handle("file:read", async (_e, p) => {
  try { const f = await readFile(p); watchFile(f.path); return f; }
  catch (e) { return { error: e.code === "ENOENT" ? "O ficheiro já não está nesse sítio." : e.message }; }
});
ipcMain.handle("file:write", async (_e, p, data) => {
  ignoreWatchUntil = Date.now() + 3000;
  const tmp = p + ".nook-tmp";
  try {
    await fsp.writeFile(tmp, Buffer.from(data));
    await fsp.rename(tmp, p).catch(async () => { await fsp.copyFile(tmp, p); await fsp.unlink(tmp); });
    return { ok: true, mtime: (await fsp.stat(p)).mtimeMs };
  } catch (e) {
    fsp.unlink(tmp).catch(() => {});
    const busy = ["EBUSY", "EPERM", "EACCES"].includes(e.code);
    return { error: busy ? "O ficheiro está aberto noutro programa (provavelmente o Excel). Feche-o e tente de novo." : e.message };
  }
});
// cópia de segurança antes de guardar: pasta de dados da app, guarda as últimas 30
ipcMain.handle("file:backup", async (_e, name, data) => {
  const dir = path.join(app.getPath("userData"), "Cópias de segurança");
  await fsp.mkdir(dir, { recursive: true });
  const stamp = new Date().toISOString().slice(0, 16).replace("T", " ").replace(":", "h");
  const out = path.join(dir, `${name.replace(/\.xlsx$/i, "")} - ${stamp}.xlsx`);
  await fsp.writeFile(out, Buffer.from(data));
  const files = (await fsp.readdir(dir)).filter(f => f.endsWith(".xlsx")).sort();
  for (const f of files.slice(0, Math.max(0, files.length - 30))) await fsp.unlink(path.join(dir, f)).catch(() => {});
  return out;
});
ipcMain.handle("file:openBackups", () => {
  const dir = path.join(app.getPath("userData"), "Cópias de segurança");
  fs.mkdirSync(dir, { recursive: true }); return shell.openPath(dir);
});
ipcMain.handle("file:reveal", (_e, p) => shell.showItemInFolder(p));
ipcMain.handle("file:saveAs", async (_e, name, data) => {
  const r = await dialog.showSaveDialog(win, { defaultPath: name, filters: [{ name: "Excel", extensions: ["xlsx"] }] });
  if (r.canceled || !r.filePath) return null;
  await fsp.writeFile(r.filePath, Buffer.from(data)); return r.filePath;
});

// ---------------------------------------------------------------- outros
ipcMain.on("pending:set", (_e, n) => { pendingCount = n | 0; });
ipcMain.handle("app:info", () => ({ version: app.getVersion(), packaged: app.isPackaged, platform: process.platform }));
ipcMain.handle("update:check", () => checkUpdates());
ipcMain.handle("update:download", () => { if (autoUpdater) autoUpdater.downloadUpdate().catch(e => sendUpdate("error", { message: String(e.message || e).split("\n")[0] })); });
ipcMain.handle("update:install", () => { quitting = true; if (autoUpdater) autoUpdater.quitAndInstall(true, true); });   // instala em silêncio e volta a abrir a app
ipcMain.handle("theme:set", (_e, mode) => { nativeTheme.themeSource = ["light", "dark"].includes(mode) ? mode : "system"; });
ipcMain.handle("print", () => win.webContents.print({ printBackground: true }));

// só uma janela da app de cada vez: clicar no ícone com a app aberta traz a janela para a frente
if (!app.requestSingleInstanceLock()) app.quit();
app.on("second-instance", () => {
  if (!win || win.isDestroyed()) { if (app.isReady()) createWindow(); return; }
  if (win.isMinimized()) win.restore();
  if (!win.isVisible()) win.show();
  win.focus();
});

app.whenReady().then(() => {
  if (process.platform !== "darwin") Menu.setApplicationMenu(null);
  createWindow();
  setupUpdater();
  if (autoUpdater) { setTimeout(checkUpdates, 4000); setInterval(checkUpdates, 3 * 3600 * 1000); }   // ao abrir e de 3 em 3 horas
  app.on("activate", () => { if (!BrowserWindow.getAllWindows().length) createWindow(); });
});
app.on("before-quit", () => { if (!pendingCount) quitting = true; });
app.on("window-all-closed", () => { if (process.platform !== "darwin") app.quit(); });

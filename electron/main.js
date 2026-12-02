const { app, BrowserWindow, dialog, ipcMain } = require("electron");
const { spawn } = require("child_process");
const fs = require("fs");
const net = require("net");
const path = require("path");

const resourceRoot = process.resourcesPath || path.join(__dirname, "..");
const backendDir = path.join(resourceRoot, "app-backend");
const serverExe = path.join(backendDir, "dist_windows", "fiches_at.exe");
const toolsDir = path.join(backendDir, "tools");
const lualatexMarker = path.join(toolsDir, "lualatex_relative.txt");
const pathMapFile = path.join(toolsDir, "miktex_path_map.json");
const port = 5000;

let serverProcess = null;
let mainWindow = null;

ipcMain.handle("choose-folder", async () => {
  const parent = mainWindow || null;
  const result = await dialog.showOpenDialog(parent, {
    title: "Choisir le dossier de destination",
    properties: ["openDirectory", "createDirectory"],
  });
  return result.canceled ? "" : (result.filePaths[0] || "");
});

function sleep(milliseconds) {
  return new Promise(resolve => setTimeout(resolve, milliseconds));
}

function portOpen() {
  return new Promise(resolve => {
    const socket = net.connect({ host: "127.0.0.1", port });
    socket.setTimeout(800);
    socket.once("connect", () => { socket.destroy(); resolve(true); });
    socket.once("error", () => { socket.destroy(); resolve(false); });
    socket.once("timeout", () => { socket.destroy(); resolve(false); });
  });
}

async function waitForServer() {
  for (let attempt = 0; attempt < 240; attempt += 1) {
    if (await portOpen()) return;
    await sleep(500);
  }
  throw new Error("Le serveur local ne répond pas sur le port 5000.");
}

function findLualatex() {
  if (fs.existsSync(lualatexMarker)) {
    const relative = fs.readFileSync(lualatexMarker, "utf8").trim();
    if (relative) {
      const candidate = path.isAbsolute(relative) ? relative : path.join(toolsDir, relative);
      if (fs.existsSync(candidate)) return candidate;
    }
  }
  const miktexRoot = path.join(toolsDir, "miktex");
  if (!fs.existsSync(miktexRoot)) return "";
  const stack = [miktexRoot];
  while (stack.length) {
    const current = stack.pop();
    let entries = [];
    try { entries = fs.readdirSync(current, { withFileTypes: true }); } catch (_) { continue; }
    for (const entry of entries) {
      const full = path.join(current, entry.name);
      if (entry.isDirectory()) stack.push(full);
      else if (entry.name.toLowerCase() === "lualatex.exe") return full;
    }
  }
  return "";
}

// The portable MiKTeX configuration created on the build machine contains
// absolute paths (fontconfig in particular). Rewrite them at launch and drop
// the font cache so it is rebuilt for this installation.
function removeDirectoryContents(target) {
  let entries = [];
  try { entries = fs.readdirSync(target, { withFileTypes: true }); } catch (_) { return; }
  for (const entry of entries) {
    const full = path.join(target, entry.name);
    try {
      if (entry.isDirectory()) fs.rmSync(full, { recursive: true, force: true });
      else fs.unlinkSync(full);
    } catch (_) { /* best effort */ }
  }
}

function patchPortableConfig() {
  let tokens = [];
  try {
    tokens = JSON.parse(fs.readFileSync(pathMapFile, "utf8")).tokens || [];
  } catch (_) {
    tokens = [];
  }
  const miktexRoot = path.join(toolsDir, "miktex");
  if (!fs.existsSync(miktexRoot)) return;
  const replacements = [];
  for (const token of tokens) {
    const from = String(token.from || "");
    const to = String(token.to || "").split("{{TOOLS}}").join(toolsDir);
    if (from && to) replacements.push([from, to]);
  }
  const textExtensions = new Set([".ini", ".cfg", ".conf", ".txt", ".xml", ".dat", ".lua"]);
  const stack = [miktexRoot];
  while (stack.length) {
    const current = stack.pop();
    let entries = [];
    try { entries = fs.readdirSync(current, { withFileTypes: true }); } catch (_) { continue; }
    for (const entry of entries) {
      const full = path.join(current, entry.name);
      if (entry.isDirectory()) {
        stack.push(full);
        continue;
      }
      if (!textExtensions.has(path.extname(entry.name).toLowerCase())) continue;
      let text;
      try { text = fs.readFileSync(full, "utf8"); } catch (_) { continue; }
      let updated = text;
      for (const [from, to] of replacements) {
        if (updated.includes(from)) updated = updated.split(from).join(to);
      }
      if (updated !== text) {
        try { fs.writeFileSync(full, updated, "utf8"); } catch (_) { /* read-only install */ }
      }
    }
  }
  const fontCache = path.join(miktexRoot, "texmfs", "data", "fontconfig", "cache");
  if (fs.existsSync(fontCache)) removeDirectoryContents(fontCache);
  const luaCache = path.join(miktexRoot, "texmfs", "data", "luatex-cache");
  if (fs.existsSync(luaCache)) removeDirectoryContents(luaCache);
}

function backendEnvironment() {
  const env = { ...process.env };
  const desktop = app.getPath("desktop");
  const dataDir = path.join(desktop, "Fiches Alg Telecom");
  fs.mkdirSync(dataDir, { recursive: true });
  env.FICHES_DATA_DIR = dataDir;

  patchPortableConfig();
  const lualatex = findLualatex();
  if (!lualatex) throw new Error("LuaLaTeX est introuvable dans l’installation (dossier tools/miktex).");
  env.PATH = [path.dirname(lualatex), env.PATH || ""].join(path.delimiter);
  env.MIKTEX_DISABLE_INSTALLER = "1";
  env.MIKTEX_DISABLE_MAINTENANCE = "1";
  const cache = path.join(dataDir, "miktex-cache");
  fs.mkdirSync(cache, { recursive: true });
  env.FICHES_MIKTEX_CACHE = cache;
  env.TEXMFCACHE = cache;
  env.TEXMFVAR = cache;
  env.VARTEXMF = cache;
  return env;
}

function ensureBackend() {
  if (!fs.existsSync(serverExe)) {
    throw new Error("Le moteur de l’application est introuvable : " + serverExe);
  }
}

async function startServer() {
  if (await portOpen()) return;
  ensureBackend();
  serverProcess = spawn(serverExe, [], {
    cwd: path.dirname(serverExe),
    env: backendEnvironment(),
    windowsHide: true,
  });
  serverProcess.stdout.on("data", chunk => process.stdout.write(chunk));
  serverProcess.stderr.on("data", chunk => process.stderr.write(chunk));
  await waitForServer();
}

function createWindow() {
  const iconPath = path.join(resourceRoot, "icon.ico");
  mainWindow = new BrowserWindow({
    width: 1440,
    height: 900,
    minWidth: 1024,
    minHeight: 700,
    title: "Fiches Algérie Télécom",
    backgroundColor: "#f4f7fb",
    icon: fs.existsSync(iconPath) ? iconPath : undefined,
    webPreferences: {
      nodeIntegration: false,
      contextIsolation: true,
      preload: path.join(__dirname, "preload.js"),
    },
  });
  mainWindow.setMenuBarVisibility(false);
  mainWindow.loadURL(`http://127.0.0.1:${port}`);
  mainWindow.on("closed", () => { mainWindow = null; });
}

app.whenReady().then(async () => {
  try {
    await startServer();
    createWindow();
  } catch (error) {
    dialog.showErrorBox("Fiches Algérie Télécom", String(error && error.message ? error.message : error));
    app.quit();
  }
});

app.on("window-all-closed", () => {
  if (serverProcess && !serverProcess.killed) serverProcess.kill();
  app.quit();
});

app.on("before-quit", () => {
  if (serverProcess && !serverProcess.killed) serverProcess.kill();
});

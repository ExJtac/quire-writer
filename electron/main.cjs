const { app, BrowserWindow, dialog, ipcMain, net, protocol } = require('electron');
const { mkdtemp, rename, rm, writeFile } = require('node:fs/promises');
const path = require('node:path');
const { pathToFileURL } = require('node:url');
const { convertLegacyWord } = require('./legacy-word.cjs');

const startUrl = 'quire://app/index.html';
const dist = path.join(__dirname, '..', 'dist');
let window;

protocol.registerSchemesAsPrivileged([
  { scheme: 'quire', privileges: { standard: true, secure: true, supportFetchAPI: true, codeCache: true } },
]);

function allowAppResource(request) {
  const url = new URL(request.url);
  if (request.method !== 'GET' || url.host !== 'app') return new Response(null, { status: 404 });
  const relative = decodeURIComponent(url.pathname).slice(1);
  if (relative !== 'index.html' && !/^assets\/[A-Za-z0-9._-]+$/.test(relative)) {
    return new Response(null, { status: 404 });
  }
  return net.fetch(pathToFileURL(path.join(dist, relative)).toString());
}

function authorized(event) {
  if (!window || event.sender !== window.webContents || event.senderFrame?.url !== startUrl || event.senderFrame.parent) {
    throw new Error('Invalid desktop request.');
  }
  return window;
}

const documentFile = { extension: 'docx', description: 'Word document', filename: /^[^<>:"/\\|?*\u0000-\u001F]{1,140}\.docx$/i };
const legacyFiles = {
  doc: { extension: 'doc', description: 'Word 97–2003 document', filename: /^[^<>:"/\\|?*\u0000-\u001F]{1,140}\.doc$/i },
  dot: { extension: 'dot', description: 'Word 97–2003 template', filename: /^[^<>:"/\\|?*\u0000-\u001F]{1,140}\.dot$/i },
};
const macroFile = { extension: 'docm', description: 'Macro-enabled Word document', filename: /^[^<>:"/\\|?*\u0000-\u001F]{1,140}\.docm$/i };
const templateFile = { extension: 'dotx', description: 'Word template', filename: /^[^<>:"/\\|?*\u0000-\u001F]{1,140}\.dotx$/i };
const macroTemplateFile = { extension: 'dotm', description: 'Macro-enabled Word template', filename: /^[^<>:"/\\|?*\u0000-\u001F]{1,140}\.dotm$/i };
const archiveFile = { extension: 'zip', description: 'ZIP archive', filename: /^[^<>:"/\\|?*\u0000-\u001F]{1,140}\.zip$/i };
const attachmentFile = {
  description: 'attachment',
  filename: /^(?!(?:CON|PRN|AUX|NUL|COM[1-9¹²³]|LPT[1-9¹²³])(?:\.|$))(?!\s)[^<>:"/\\|?*\u0000-\u001F\u007F]{1,180}(?<![.\s])$/i,
  limit: 64 * 1024 * 1024,
  allowEmpty: true,
};

async function saveFile(event, name, bytes, type, transform) {
  const owner = authorized(event);
  if (typeof name !== 'string' || !type.filename.test(name)
      || !(bytes instanceof ArrayBuffer)
      || (!type.allowEmpty && bytes.byteLength === 0)
      || (type.limit && bytes.byteLength > type.limit)) {
    throw new Error('Invalid ' + type.description + ' save request.');
  }
  const result = await dialog.showSaveDialog(owner, {
    title: 'Save ' + type.description,
    defaultPath: path.join(app.getPath('documents'), name),
    ...(type.extension && { filters: [{ name: type.description, extensions: [type.extension] }] }),
  });
  if (result.canceled || !result.filePath) return false;

  const output = transform ? await transform(bytes) : bytes;
  const destination = result.filePath;
  const temporaryDirectory = await mkdtemp(path.join(path.dirname(destination), '.quire-save-'));
  try {
    const temporary = path.join(temporaryDirectory, 'bytes');
    await writeFile(temporary, Buffer.from(output), { flag: 'wx' });
    await rename(temporary, destination);
  } finally {
    await rm(temporaryDirectory, { recursive: true, force: true });
  }
  return true;
}

function createWindow() {
  window = new BrowserWindow({
    width: 1280,
    height: 860,
    minWidth: 390,
    minHeight: 460,
    backgroundColor: '#f1efeb',
    webPreferences: {
      preload: path.join(__dirname, 'preload.cjs'),
      sandbox: true,
      contextIsolation: true,
      nodeIntegration: false,
    },
  });
  window.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  window.webContents.on('will-navigate', (event, destination) => {
    if (destination !== startUrl) event.preventDefault();
  });
  window.webContents.on('will-prevent-unload', (event) => {
    const choice = dialog.showMessageBoxSync(window, {
      type: 'warning',
      message: 'This draft still has unsaved changes.',
      buttons: ['Keep editing', 'Close anyway'],
      defaultId: 0,
      cancelId: 0,
    });
    if (choice === 1) event.preventDefault();
  });
  window.webContents.session.setPermissionRequestHandler((_contents, _permission, callback) => callback(false));
  window.on('closed', () => { window = undefined; });
  void window.loadURL(startUrl);
}

app.whenReady().then(() => {
  protocol.handle('quire', allowAppResource);
  ipcMain.handle('quire:save-docx', (event, name, bytes) => saveFile(event, name, bytes, documentFile));
  ipcMain.handle('quire:save-docm', (event, name, bytes) => saveFile(event, name, bytes, macroFile));
  ipcMain.handle('quire:save-dotx', (event, name, bytes) => saveFile(event, name, bytes, templateFile));
  ipcMain.handle('quire:save-dotm', (event, name, bytes) => saveFile(event, name, bytes, macroTemplateFile));
  ipcMain.handle('quire:save-legacy', (event, name, bytes, format) => {
    if (format !== 'doc' && format !== 'dot') throw new Error('Invalid legacy Word save format.');
    return saveFile(event, name, bytes, legacyFiles[format], (source) => convertLegacyWord(source, format + 'x'));
  });
  ipcMain.handle('quire:import-legacy', (event, bytes, format) => {
    authorized(event);
    if (format !== 'doc' && format !== 'dot') throw new Error('Invalid legacy Word import format.');
    return convertLegacyWord(bytes, format);
  });
  ipcMain.handle('quire:save-zip', (event, name, bytes) => saveFile(event, name, bytes, archiveFile));
  ipcMain.handle('quire:save-attachment', (event, name, bytes) => saveFile(event, name, bytes, attachmentFile));
  ipcMain.handle('quire:print', (event) => {
    const owner = authorized(event);
    return new Promise((resolve, reject) => {
      owner.webContents.print({ printBackground: true }, (success, reason) => {
        if (success || /cancel/i.test(reason ?? '')) resolve();
        else reject(new Error(reason || 'Printing failed.'));
      });
    });
  });
  createWindow();
  app.on('activate', () => { if (!window) createWindow(); });
});

app.on('window-all-closed', () => { if (process.platform !== 'darwin') app.quit(); });

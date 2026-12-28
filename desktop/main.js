const { screen, app, BrowserWindow, dialog, ipcMain, Menu, net, shell } = require('electron');
const fs = require('node:fs/promises');
const path = require('node:path');

const DOCS = ['docx', 'docm', 'dotx', 'dotm', 'doc', 'dot', 'odt', 'ott', 'fodt', 'rtf', 'txt', 'md', 'html', 'htm'];
const SHEETS = ['xlsx', 'xlsm', 'xltx', 'xltm', 'xlsb', 'xls', 'xlt', 'ods', 'ots', 'fods', 'csv', 'tsv', 'dif', 'slk', 'dbf'];
const SLIDES = ['pptx', 'pptm', 'ppsx', 'ppsm', 'potx', 'potm', 'ppt', 'pps', 'pot', 'odp', 'otp', 'fodp', 'odg', 'otg', 'fodg'];
const ALL = ['lop', ...DOCS, ...SHEETS, ...SLIDES, 'pdf'];
const NAMES = { lop: 'Lonewalker project', docx: 'Word document', odt: 'OpenDocument text', rtf: 'Rich text', html: 'Web page', md: 'Markdown', txt: 'Plain text', xlsx: 'Excel workbook', ods: 'OpenDocument spreadsheet', csv: 'CSV', pptx: 'PowerPoint presentation', odp: 'OpenDocument presentation', pdf: 'PDF' };
const extOf = (p) => path.extname(p).slice(1).toLowerCase();

const BG = '#eceff3';
let win = null;
let dirty = false;
let ready = false;
let waiting = null;
/** The page may only touch files the user picked in a dialog, opened from the system, or has in Recent. */
const allowed = new Set();
const recentFile = () => path.join(app.getPath('userData'), 'allowed.json');

async function allow(p) {
  p = path.resolve(p);
  allowed.delete(p);
  allowed.add(p);
  await fs.writeFile(recentFile(), JSON.stringify([...allowed].slice(-100))).catch(() => {});
  return p;
}
function check(p) {
  p = path.resolve(String(p));
  if (!allowed.has(p)) throw new Error('This file needs to be opened again with Open file.');
  return p;
}
async function read(p) {
  try {
    const b = await fs.readFile(p);
    return { name: path.basename(p), ref: p, bytes: new Uint8Array(b) };
  } catch (e) {
    throw new Error(e.code === 'ENOENT' ? 'The file was moved or deleted.' : `The file can't be read (${e.code}).`);
  }
}
/** Write beside the target and swap it in, so a crash mid-save can't leave a half-written file. */
async function write(p, bytes) {
  const tmp = path.join(path.dirname(p), `.~${path.basename(p)}.${process.pid}.tmp`);
  try {
    await fs.writeFile(tmp, bytes);
    await fs.rename(tmp, p);
  } catch (e) {
    await fs.rm(tmp, { force: true }).catch(() => {});
    if (['EBUSY', 'EPERM', 'EACCES'].includes(e.code)) throw new Error("The file can't be written. It may be open in another program or read-only.");
    throw new Error(`The file can't be written (${e.code}).`);
  }
}
const fromArgs = (argv) => argv.slice(app.isPackaged ? 1 : 2).find((a) => !a.startsWith('-') && ALL.includes(extOf(a)));
async function openFromSystem(p) {
  if (!p) return;
  if (!ready) { waiting = p; return; }
  try {
    win.webContents.send('file', await read(await allow(p)));
  } catch (e) {
    dialog.showErrorBox("Couldn't open this file", e.message);
  }
}

function createWindow() {
  ready = false;
  win = new BrowserWindow({
    width: 1200, height: 820, minWidth: 380, minHeight: 480, title: 'Lonewalker Office', icon: path.join(__dirname, 'icon.png'), autoHideMenuBar: true, backgroundColor: BG, show: false,
    webPreferences: { preload: path.join(__dirname, 'preload.js'), contextIsolation: true, nodeIntegration: false, sandbox: true, spellcheck: true },
  });
  win.once('ready-to-show', () => win.show());
  win.loadFile(path.join(__dirname, 'app', 'index.html'));
  // The only other window is the one the audience sees while presenting. It goes on the second screen if there is one.
  win.webContents.setWindowOpenHandler(({ url, frameName }) => {
    if (frameName !== 'lonewalker-show' || (url && url !== 'about:blank')) return { action: 'deny' };
    const here = screen.getDisplayMatching(win.getBounds()), other = screen.getAllDisplays().find((d) => d.id !== here.id);
    return { action: 'allow', overrideBrowserWindowOptions: { title: 'Slides', autoHideMenuBar: true, backgroundColor: '#000000', icon: path.join(__dirname, 'icon.png'), ...(other ? { ...other.bounds, fullscreen: true } : { width: 960, height: 580 }), webPreferences: { preload: undefined, contextIsolation: true, nodeIntegration: false, sandbox: true } } };
  });
  win.webContents.on('did-create-window', (w) => {
    w.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
    w.webContents.on('will-navigate', (e) => e.preventDefault());
    const main = win, end = () => { if (!w.isDestroyed()) w.close(); };
    main.once('closed', end); w.once('closed', () => { if (!main.isDestroyed()) main.removeListener('closed', end); });
  });
  win.webContents.on('will-navigate', (e) => e.preventDefault());
  win.webContents.session.setPermissionRequestHandler((_w, p, cb) => cb(p === 'fullscreen' || p === 'clipboard-sanitized-write'));
  win.webContents.on('context-menu', (_e, m) => {
    const items = m.dictionarySuggestions.slice(0, 4).map((s) => ({ label: s, click: () => win.webContents.replaceMisspelling(s) }));
    if (items.length) items.push({ type: 'separator' });
    if (m.isEditable) items.push({ role: 'cut' }, { role: 'copy' }, { role: 'paste' });
    else if (m.selectionText) items.push({ role: 'copy' });
    if (items.length) Menu.buildFromTemplate(items).popup();
  });
  win.on('close', (e) => { if (dirty) { e.preventDefault(); win.webContents.send('closing'); } });
  // If the page dies there is nobody left to answer the question above.
  win.webContents.on('render-process-gone', () => { dirty = false; });
  win.on('closed', () => { win = null; dirty = false; });
}

ipcMain.handle('open', async () => {
  const r = await dialog.showOpenDialog(win, { properties: ['openFile'], filters: [{ name: 'All supported files', extensions: ALL }, { name: 'Lonewalker projects', extensions: ['lop'] }, { name: 'Documents', extensions: DOCS }, { name: 'Spreadsheets', extensions: SHEETS }, { name: 'Presentations', extensions: SLIDES }, { name: 'PDF', extensions: ['pdf'] }, { name: 'All files', extensions: ['*'] }] });
  return r.canceled ? null : read(await allow(r.filePaths[0]));
});
ipcMain.handle('openRef', (_e, ref) => read(check(ref)));
ipcMain.handle('save', (_e, ref, bytes) => write(check(ref), bytes));
ipcMain.handle('saveAs', async (_e, name, bytes) => {
  const ext = extOf(name);
  const r = await dialog.showSaveDialog(win, { defaultPath: path.join(app.getPath('documents'), path.basename(name)), filters: [{ name: NAMES[ext] ?? ext.toUpperCase(), extensions: [ext] }] });
  if (r.canceled || !r.filePath) return null;
  const p = extOf(r.filePath) === ext ? r.filePath : `${r.filePath}.${ext}`;
  await write(p, bytes);
  await allow(p);
  return { name: path.basename(p), ref: path.resolve(p) };
});
ipcMain.handle('pdf', async (_e, name) => {
  const r = await dialog.showSaveDialog(win, { defaultPath: path.join(app.getPath('documents'), path.basename(name)), filters: [{ name: 'PDF', extensions: ['pdf'] }] });
  if (r.canceled || !r.filePath) return false;
  // The window colour would otherwise show through in the page margins.
  win.setBackgroundColor('#ffffff');
  try {
    await write(r.filePath, await win.webContents.printToPDF({ preferCSSPageSize: true, printBackground: true }));
  } finally {
    win.setBackgroundColor(BG);
  }
  return true;
});
ipcMain.handle('version', () => app.getVersion());
/** Fonts the user asked for. The plain browser name makes Google send whole .ttf files instead of slices. */
ipcMain.handle('get', async (_e, url) => {
  if (!/^https:\/\//i.test(url)) throw new Error('Only https:// addresses can be used.');
  let r;
  try { r = await net.fetch(url, { headers: { 'User-Agent': 'Mozilla/5.0' }, credentials: 'omit', signal: AbortSignal.timeout(60000) }); } catch { throw new Error("The download didn't work. Check your connection and the address."); }
  if (!r.ok) throw new Error(`The source answered with an error (${r.status}).`);
  const b = new Uint8Array(await r.arrayBuffer());
  if (b.length > 50e6) throw new Error('This file is too big.');
  return b;
});
ipcMain.on('openExternal', (_e, url) => { if (/^(https?|mailto|tel):/i.test(url)) shell.openExternal(url); });
ipcMain.on('dirty', (_e, d) => { dirty = d; win?.setDocumentEdited(d); });
ipcMain.on('close', () => { dirty = false; win?.close(); });
ipcMain.on('ready', () => { ready = true; const p = waiting; waiting = null; openFromSystem(p); });

if (!app.requestSingleInstanceLock()) app.quit();
else {
  app.on('second-instance', (_e, argv, cwd) => {
    if (!win) return;
    if (win.isMinimized()) win.restore();
    win.focus();
    const f = fromArgs(argv);
    if (f) openFromSystem(path.resolve(cwd, f));
  });
  app.on('open-file', (e, p) => { e.preventDefault(); if (app.isReady() && !win) createWindow(); openFromSystem(p); });
  app.whenReady().then(async () => {
    for (const p of JSON.parse(await fs.readFile(recentFile(), 'utf8').catch(() => '[]'))) allowed.add(p);
    // Editing shortcuts are handled in the page; macOS still needs a menu for them to exist.
    Menu.setApplicationMenu(process.platform === 'darwin' ? Menu.buildFromTemplate([{ role: 'appMenu' }, { label: 'Edit', submenu: [{ role: 'cut' }, { role: 'copy' }, { role: 'paste' }, { role: 'selectAll' }] }, { role: 'windowMenu' }]) : null);
    waiting ??= fromArgs(process.argv) ?? null;
    createWindow();
    app.on('activate', () => { if (!win) createWindow(); });
  });
  app.on('window-all-closed', () => { if (process.platform !== 'darwin') app.quit(); });
}

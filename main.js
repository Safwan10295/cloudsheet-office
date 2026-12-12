// Runs the VibeOffice pages (public/) as a desktop app and adds OneDrive.
// The pages talk to a desktop shell through a small "host_*" command set (public/common/suite.js);
// this file answers those commands, so the pages themselves are unchanged.
const { app, BrowserWindow, Menu, dialog, ipcMain, shell, safeStorage, protocol, net, session } = require('electron');
const crypto = require('crypto');
const fs = require('fs/promises');
const fsSync = require('fs');
const path = require('path');
const { pathToFileURL } = require('url');
const createOneDrive = require('./onedrive');

const ORIGIN = 'app://cloudsheet';
const PUBLIC = path.join(__dirname, 'public');
const APPS = {
  ledger: ['xlsx', 'xlsm', 'xltx', 'xltm', 'xls', 'xlt', 'csv', 'tsv', 'xml'],
  quire: ['docx', 'docm', 'dotx', 'dotm', 'doc', 'dot', 'rtf', 'htm', 'html', 'txt', 'md', 'markdown', 'zip'],
  lectern: ['pptx', 'pptm', 'ppsx', 'ppsm', 'potx', 'potm', 'ppt', 'pps', 'pot']
};
// Formats that become the window's own file after Save As (the others are exports).
const DOCUMENT_TYPES = new Set(['docx', 'docm', 'dotx', 'dotm', 'md', 'mdzip', 'xlsx', 'xlsm', 'xltx', 'xltm', 'xmlss', 'pptx', 'pptm', 'ppsx', 'ppsm', 'potx', 'potm']);
const EXTENSION = { html: 'htm', mdzip: 'zip', xmlss: 'xml' };

protocol.registerSchemesAsPrivileged([{ scheme: 'app', privileges: { standard: true, secure: true, supportFetchAPI: true } }]);

const extOf = name => path.extname(name).slice(1).toLowerCase();
const appFor = name => Object.keys(APPS).find(a => APPS[a].includes(extOf(name)));
const hash = text => crypto.createHash('sha256').update(text).digest('hex').slice(0, 24);
const fail = (code, message, file) => Object.assign(new Error(message), { code, file });

function createShell({ onedrive, dialogs = dialog, show = true }) {
  const docs = new Map(); // webContents.id -> state of an app window
  const dataDir = app.getPath('userData');
  const settingsFile = path.join(dataDir, 'settings.json');
  const recentFile = path.join(dataDir, 'recent.json');
  const readJson = (file, fallback) => { try { return JSON.parse(fsSync.readFileSync(file, 'utf8')); } catch { return fallback; } };
  const settings = { 'vibeoffice.look': 'paper2016', ...readJson(settingsFile, {}) };
  let recent = readJson(recentFile, []);
  let quitting = false;
  let startWindow = null;

  async function writeFile(file, bytes) {
    await fs.mkdir(path.dirname(file), { recursive: true });
    const tmp = `${file}.cloudsheet-tmp`;
    await fs.writeFile(tmp, bytes);
    await fs.rename(tmp, file);
  }

  async function mtime(file) {
    try { return (await fs.stat(file)).mtimeMs; } catch { return null; }
  }

  function remember(doc) {
    if (!doc.file) return;
    const key = hash(doc.cloud ? `onedrive:${doc.cloud.id}` : doc.file);
    recent = [{ key, file: doc.file, cloud: doc.cloud, time: Date.now() }, ...recent.filter(e => e.key !== key)].slice(0, 30);
    writeFile(recentFile, JSON.stringify(recent)).catch(console.error);
  }

  function watchClose(win, state) {
    win.on('close', event => {
      if (state.allowClose) return;
      event.preventDefault();
      state.answered = false;
      win.webContents.executeJavaScript("window.dispatchEvent(new Event('vo-close'))").catch(() => {});
      // A page that never takes the request in hand must not trap the window.
      setTimeout(async () => {
        if (state.answered || win.isDestroyed()) return;
        const r = await dialogs.showMessageBox(win, { type: 'warning', buttons: ['Wait', 'Close anyway'], cancelId: 0, message: 'This window is not responding. Unsaved changes will be lost if you close it.' });
        if (r.response === 1) { state.allowClose = true; win.destroy(); }
      }, 4000);
    });
  }

  function makeWindow(url, state) {
    const win = new BrowserWindow({
      width: 1360, height: 860, show,
      webPreferences: { preload: path.join(__dirname, 'preload.js') }
    });
    const id = win.webContents.id;
    if (state) { docs.set(id, state); watchClose(win, state); }
    win.on('closed', () => {
      docs.delete(id);
      if (quitting && !docs.size) app.quit();
    });
    // The pages may only show our own files.
    win.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
    win.webContents.on('will-navigate', (event, to) => { if (!to.startsWith(`${ORIGIN}/`)) event.preventDefault(); });
    // Closing is asked through vo-close instead.
    win.webContents.on('will-prevent-unload', event => event.preventDefault());
    win.loadURL(url);
    return win;
  }

  function openStart() {
    if (startWindow && !startWindow.isDestroyed()) { startWindow.focus(); return startWindow; }
    startWindow = makeWindow(`${ORIGIN}/index.html`);
    return startWindow;
  }

  const newState = (appName, extra) => ({ app: appName, token: crypto.randomBytes(9).toString('hex'), allowClose: false, ...extra });
  const openDocument = state => makeWindow(`${ORIGIN}/${state.app}/?doc&t=${state.token}`, state);

  async function fileState(file, cloud) {
    const appName = appFor(file);
    if (!appName) throw new Error(`Can't open ${path.basename(file)}: unsupported file type.`);
    return newState(appName, { file, cloud, mtime: await mtime(file), start: { bytes: await fs.readFile(file), name: path.basename(file), saved: true, bound: true } });
  }

  // Opens a file in its own window, or brings forward the window that has it.
  async function openPath(file, cloud) {
    for (const [id, doc] of docs) {
      if (cloud ? doc.cloud?.id === cloud.id : doc.file === file) {
        BrowserWindow.getAllWindows().find(w => w.webContents.id === id)?.focus();
        return null;
      }
    }
    const state = await fileState(file, cloud);
    remember(state);
    return openDocument(state);
  }

  // A OneDrive file is worked on as a local copy; saving uploads it.
  async function openCloud(id) {
    const got = await onedrive.download(id);
    const file = path.join(dataDir, 'OneDrive', hash(got.id), path.basename(got.name));
    for (const doc of docs.values()) if (doc.cloud?.id === got.id) return openPath(doc.file, doc.cloud);
    await writeFile(file, got.data);
    return openPath(file, { id: got.id, etag: got.etag, folderId: got.folderId });
  }

  // Writes the window's own file. For OneDrive the upload goes first, so a failure changes nothing.
  async function save(state, bytes, replace) {
    if (state.cloud) {
      let item;
      try {
        item = await onedrive.upload({ id: state.cloud.id, etag: replace ? undefined : state.cloud.etag, name: path.basename(state.file), data: bytes });
      } catch (error) {
        if (/changed on OneDrive/.test(error.message)) throw fail('changed', error.message);
        throw fail('io', `OneDrive: ${error.message}.`);
      }
      state.cloud = { ...state.cloud, etag: item.etag };
    } else {
      const now = await mtime(state.file);
      if (now === null) throw fail('missing', 'The file was moved or deleted.');
      if (!replace && now !== state.mtime) throw fail('changed', 'Changed by another program.');
    }
    await writeFile(state.file, bytes);
    state.mtime = await mtime(state.file);
    remember(state);
  }

  // Asks OneDrive folder and file name in a window of our own.
  const pickers = new Map(); // webContents.id -> resolve
  function pickCloudTarget(parent, name, type) {
    return new Promise(resolve => {
      const picker = new BrowserWindow({ width: 560, height: 640, parent, modal: true, show, webPreferences: { preload: path.join(__dirname, 'preload.js') } });
      const id = picker.webContents.id;
      pickers.set(id, result => { pickers.delete(id); resolve(result); if (!picker.isDestroyed()) picker.close(); });
      picker.on('closed', () => { if (pickers.has(id)) { pickers.delete(id); resolve(null); } });
      picker.loadURL(`${ORIGIN}/onedrive.html?save=${encodeURIComponent(`${name}.${EXTENSION[type] || type}`)}`);
    });
  }

  async function choose(state, win, { purpose, types, type, name, title }) {
    const ordered = [...types].sort((a, b) => (b.id === type) - (a.id === type));
    if (purpose === 'saveAs' && (await onedrive.status()).signedIn) {
      const r = await dialogs.showMessageBox(win, { message: 'Where do you want to save?', buttons: ['This computer', 'OneDrive', 'Cancel'], cancelId: 2 });
      if (r.response === 2) return null;
      if (r.response === 1) {
        const target = await pickCloudTarget(win, name, type);
        if (!target) return null;
        state.choice = { cloud: target, name: target.name, type, saveAs: true };
        return { name: target.name, type };
      }
    }
    const dir = state.file && !state.cloud ? path.dirname(state.file) : app.getPath('documents');
    const r = await dialogs.showSaveDialog(win, {
      title, defaultPath: path.join(dir, `${name}.${EXTENSION[type] || type}`),
      filters: ordered.map(t => ({ name: t.label, extensions: [EXTENSION[t.id] || t.id] }))
    });
    if (r.canceled) return null;
    const ext = extOf(r.filePath);
    const picked = ordered.find(t => (EXTENSION[t.id] || t.id) === ext)?.id || type;
    state.choice = { file: r.filePath, name: path.basename(r.filePath), type: picked, saveAs: purpose === 'saveAs' };
    return { name: state.choice.name, type: picked };
  }

  async function writeChosen(state, bytes) {
    const choice = state.choice;
    if (!choice) throw fail('io', 'Nothing was chosen.');
    const bound = choice.saveAs && DOCUMENT_TYPES.has(choice.type);
    let { name } = choice;
    if (choice.cloud) {
      let item;
      try { item = await onedrive.upload({ folderId: choice.cloud.folderId, name: choice.cloud.name, data: bytes }); }
      catch (error) { throw fail('io', `OneDrive: ${error.message}.`); }
      name = item.name;
      const file = path.join(dataDir, 'OneDrive', hash(item.id), path.basename(item.name));
      await writeFile(file, bytes);
      if (bound) Object.assign(state, { file, cloud: { id: item.id, etag: item.etag, folderId: item.folderId }, mtime: await mtime(file) });
    } else {
      await writeFile(choice.file, bytes);
      if (bound) Object.assign(state, { file: choice.file, cloud: undefined, mtime: await mtime(choice.file) });
    }
    state.choice = null;
    if (bound) remember(state);
    return { name, type: choice.type, bound };
  }

  async function openDialog(state, win) {
    const r = await dialogs.showOpenDialog(win, { properties: ['openFile', 'multiSelections'], filters: [{ name: 'Office files', extensions: Object.values(APPS).flat() }] });
    let opened = 0, here = null;
    for (const file of r.canceled ? [] : r.filePaths) {
      if (!here && state && appFor(file) === state.app) { here = path.basename(file); state.next = file; }
      else { await openPath(file); opened++; }
    }
    return { opened, here };
  }

  const recoveryFile = state => path.join(dataDir, 'Recovery', `${state.token}-${path.basename(state.draftName || 'document')}`);

  const commands = {
    host_open: (_a, ctx) => openDialog(ctx.state, ctx.win),
    async host_reopen({ go }, { state, win }) {
      const file = state.next;
      state.next = null;
      if (!go || !file) return null;
      Object.assign(state, await fileState(file), { allowClose: false });
      remember(state);
      win.loadURL(`${ORIGIN}/${state.app}/?doc&t=${state.token}`);
      return null;
    },
    host_document({ t }, { state }) {
      if (!state?.start || t !== state.token) return null;
      const { name, saved, bound } = state.start;
      return { fileName: name, name, saved, draft: false, lossState: null, bound, readOnly: false };
    },
    host_document_bytes({ t }, { state }) {
      if (!state?.start || t !== state.token) throw new Error('No document.');
      const { bytes } = state.start;
      state.start = null;
      return new Uint8Array(bytes).buffer;
    },
    host_new_document(bytes, { headers }) {
      const name = path.basename(decodeURIComponent(headers['X-Name']));
      const appName = appFor(name);
      if (!appName) throw new Error('Unsupported file type.');
      openDocument(newState(appName, { start: { bytes: Buffer.from(bytes), name, saved: !headers['X-Made'], bound: false } }));
      return null;
    },
    host_new_window({ page, start = {} }) {
      if (page === 'licenses') { makeWindow(`${ORIGIN}/oss-licenses.html`); return null; }
      if (!APPS[page]) throw new Error('No such page.');
      const query = start.template ? `template=${encodeURIComponent(start.template)}` : 'new';
      makeWindow(`${ORIGIN}/${page}/?${query}`, newState(page));
      return null;
    },
    host_closing(_a, { state }) { if (state) state.answered = true; return null; },
    host_close_window(_a, { state, win }) {
      if (!state) return false;
      state.allowClose = true;
      // Answer the page before the window goes away.
      setImmediate(() => { if (!win.isDestroyed()) win.close(); });
      return true;
    },
    async host_save(bytes, { state, headers }) {
      if (!state?.file) throw fail('missing', 'This document has no file of its own yet.');
      await save(state, Buffer.from(bytes), !!headers['X-Replace']);
      return null;
    },
    host_choose: (args, { state, win }) => choose(state, win, args),
    host_write_chosen: (bytes, { state }) => writeChosen(state, Buffer.from(bytes)),
    host_cancel_choice(_a, { state }) { state.choice = null; return null; },

    // Unsaved work is copied to a Recovery folder while editing.
    async host_set_draft(data, { state }) {
      const bytes = Buffer.from(data);
      const headLength = bytes.readUInt32LE(0);
      const info = JSON.parse(bytes.subarray(4, 4 + headLength).toString('utf8'));
      const previous = state.draftName && recoveryFile(state);
      state.draftName = info.draftName || info.name || 'document';
      if (previous && previous !== recoveryFile(state)) await fs.rm(previous, { force: true });
      await writeFile(recoveryFile(state), bytes.subarray(4 + headLength));
      return null;
    },
    async host_clear_draft(_a, { state }) {
      if (state?.draftName) await fs.rm(recoveryFile(state), { force: true });
      return null;
    },

    host_recent(_a, { state }) {
      return recent.map(e => ({
        key: e.key, app: appFor(e.file), name: path.basename(e.file), folder: e.cloud ? 'OneDrive' : path.dirname(e.file),
        time: e.time, size: 0, saved: true, preview: false, draft: null,
        open: [...docs.values()].some(d => d.file === e.file), here: state?.file === e.file
      }));
    },
    async host_open_recent({ key }) {
      const entry = recent.find(e => e.key === key);
      if (!entry) throw new Error('That file is no longer in Recent Files.');
      if (entry.cloud) await openCloud(entry.cloud.id); else await openPath(entry.file);
      return null;
    },
    host_recent_preview: () => new ArrayBuffer(0),
    host_recent_remove({ key }) { recent = recent.filter(e => e.key !== key); return writeFile(recentFile, JSON.stringify(recent)).then(() => null); },
    host_recent_clear() { recent = []; return writeFile(recentFile, '[]').then(() => null); },
    host_discard_draft: () => null,
    host_set_preview: () => null,
    host_show_recent() { openStart(); return null; },
    host_windows(_a, { state, win }) {
      return BrowserWindow.getAllWindows()
        .filter(w => docs.get(w.webContents.id)?.app === state?.app)
        .map(w => ({ id: String(w.id), title: w.getTitle(), current: w === win }));
    },
    host_focus({ id }) { BrowserWindow.fromId(+id)?.focus(); return null; },
    host_versions: () => [],
    host_open_version: () => null,
    host_allow_access: () => false,
    host_open_url({ url }) {
      if (/^https:\/\/(vibeoffice\.work|github\.com\/tcchen2026\/VibeOffice)(\/|$)/.test(url)) shell.openExternal(url);
      return null;
    },
    async host_set_setting({ key, value }) {
      if (!/^[a-z][a-z0-9]*\.[\w.-]{1,64}$/.test(key)) throw new Error('Not a setting.');
      if (value === null || value === undefined) delete settings[key]; else settings[key] = value;
      await writeFile(settingsFile, JSON.stringify(settings));
      return null;
    },

    // Used by our OneDrive window.
    od_status: () => onedrive.status(),
    od_signin: ({ clientId }) => onedrive.signIn(clientId),
    od_signout: () => onedrive.signOut(),
    od_list: ({ folderId }) => onedrive.list(folderId),
    async od_open({ id }) { await openCloud(id); return null; },
    od_picked(args, { event }) { pickers.get(event.sender.id)?.(args.target); return null; }
  };

  async function invoke(event, cmd, args, headers = {}) {
    try {
      // Only our own top-level pages may call in.
      if (!event.senderFrame?.url.startsWith(`${ORIGIN}/`)) throw new Error('Not allowed.');
      if (!Object.hasOwn(commands, cmd)) throw new Error(`Unknown command ${cmd}`);
      const state = docs.get(event.sender.id);
      const value = await commands[cmd](args || {}, { event, state, headers, win: BrowserWindow.fromWebContents(event.sender) });
      return { value };
    } catch (error) {
      return { error: { code: error.code, message: error.message, file: error.file } };
    }
  }

  protocol.handle('app', request => {
    let relative = decodeURIComponent(new URL(request.url).pathname).slice(1) || 'index.html';
    if (relative.endsWith('/')) relative += 'index.html';
    const root = relative.startsWith('onedrive.') ? path.join(__dirname, 'ui') : PUBLIC;
    const file = path.join(root, relative);
    if (!file.startsWith(root + path.sep)) return new Response('', { status: 403 });
    return net.fetch(pathToFileURL(file).toString());
  });
  // Nothing in a page may reach the internet; only onedrive.js (outside the pages) does.
  session.defaultSession.webRequest.onBeforeRequest({ urls: ['http://*/*', 'https://*/*'] }, (_details, done) => done({ cancel: true }));

  ipcMain.on('host:boot', event => {
    event.returnValue = { settings, platform: process.platform === 'darwin' ? 'macos' : process.platform === 'win32' ? 'windows' : 'linux' };
  });
  ipcMain.handle('host:invoke', (event, cmd, args, headers) => invoke(event, cmd, args, headers));

  return { openStart, openPath, openCloud, docs, quit: () => { quitting = true; } };
}

function buildMenu(host) {
  Menu.setApplicationMenu(Menu.buildFromTemplate([
    ...(process.platform === 'darwin' ? [{ role: 'appMenu' }] : []),
    { label: 'Go', submenu: [
      { label: 'Start Center', accelerator: 'CmdOrCtrl+Shift+H', click: () => host.openStart() },
      { label: 'OneDrive…', accelerator: 'CmdOrCtrl+Shift+O', click: () => host.openOneDrive() },
      { label: 'Show Recovery Folder', click: async () => {
        const dir = path.join(app.getPath('userData'), 'Recovery');
        await fs.mkdir(dir, { recursive: true });
        shell.openPath(dir);
      } }
    ] },
    { role: 'editMenu' },
    { role: 'windowMenu' }
  ]));
}

module.exports = { createShell, ORIGIN };

if (!process.env.CLOUDSHEET_TEST) {
  if (!app.requestSingleInstanceLock()) app.quit();
  else {
    let host;
    const pending = []; // files Finder asks for before the app is ready
    app.on('open-file', (event, file) => {
      event.preventDefault();
      if (host) host.openPath(file).catch(e => dialog.showErrorBox('Could not open', e.message));
      else pending.push(file);
    });
    app.whenReady().then(async () => {
      host = createShell({ onedrive: createOneDrive({ dir: app.getPath('userData'), safeStorage, openExternal: url => shell.openExternal(url) }) });
      let oneDriveWindow = null;
      host.openOneDrive = () => {
        if (oneDriveWindow && !oneDriveWindow.isDestroyed()) return oneDriveWindow.focus();
        oneDriveWindow = new BrowserWindow({ width: 560, height: 640, webPreferences: { preload: path.join(__dirname, 'preload.js') } });
        oneDriveWindow.loadURL(`${ORIGIN}/onedrive.html`);
      };
      buildMenu(host);
      for (const file of pending) await host.openPath(file).catch(e => dialog.showErrorBox('Could not open', e.message));
      if (!pending.length) { host.openStart(); host.openOneDrive(); }
      app.on('activate', () => { if (!BrowserWindow.getAllWindows().length) host.openStart(); });
      app.on('second-instance', () => host.openStart());
    });
    app.on('before-quit', () => host?.quit());
    app.on('window-all-closed', () => { if (process.platform !== 'darwin') app.quit(); });
  }
}

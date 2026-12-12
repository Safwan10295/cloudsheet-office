// Drives the real app with real keystrokes. OneDrive and the file dialogs are stand-ins.
process.env.CLOUDSHEET_TEST = '1';
const { app, BrowserWindow } = require('electron');
const fs = require('fs');
const os = require('os');
const path = require('path');
const { createShell } = require('../main');

const out = process.argv.find(a => a.startsWith('--out='))?.slice(6) || fs.mkdtempSync(path.join(os.tmpdir(), 'cloudsheet-'));
app.setPath('userData', fs.mkdtempSync(path.join(os.tmpdir(), 'cloudsheet-data-')));
const wait = ms => new Promise(r => setTimeout(r, ms));

const cloud = { files: new Map(), etag: 1, conflict: false, uploads: [] };
const onedrive = {
  status: async () => ({ signedIn: true, user: 'tester' }),
  list: async () => [],
  download: async id => ({ id, name: 'Budget.xlsx', etag: `e${cloud.etag}`, folderId: 'f', data: cloud.files.get(id) }),
  upload: async ({ id, etag, name, data }) => {
    if (id && etag && cloud.conflict) throw new Error('This file changed on OneDrive since you opened it.');
    const key = id || 'item1';
    cloud.files.set(key, Buffer.from(data));
    cloud.uploads.push({ key, name, etag });
    return { id: key, name: name || 'Budget.xlsx', etag: `e${++cloud.etag}`, folderId: 'f' };
  }
};
const localFile = path.join(out, 'local.xlsx');
const dialogs = {
  showSaveDialog: async () => ({ canceled: false, filePath: localFile }),
  showMessageBox: async () => ({ response: 0 }),
  showOpenDialog: async () => ({ canceled: true, filePaths: [] })
};

app.on('window-all-closed', () => {});
app.whenReady().then(async () => {
  const host = createShell({ onedrive, dialogs });
  const errors = [];
  app.on('web-contents-created', (_e, contents) => contents.on('console-message', e => { if (e.level === 'error') errors.push(e.message); }));
  let failed = 0;
  const check = (name, ok) => { console.log(`${ok ? 'ok    ' : 'FAILED'} ${name}`); if (!ok) failed++; };

  const loaded = async win => {
    if (win.webContents.isLoading()) await new Promise(r => win.webContents.once('did-finish-load', r));
    await wait(1500);
  };
  const run = (win, js) => win.webContents.executeJavaScript(js);
  const key = async (win, keyCode, modifiers = []) => {
    win.webContents.sendInputEvent({ type: 'keyDown', keyCode, modifiers });
    if (keyCode.length === 1 && !modifiers.length) win.webContents.sendInputEvent({ type: 'char', keyCode });
    if (keyCode === 'Enter') win.webContents.sendInputEvent({ type: 'char', keyCode: '\r' });
    win.webContents.sendInputEvent({ type: 'keyUp', keyCode, modifiers });
    await wait(40);
  };
  const type = async (win, text) => { for (const ch of text) await key(win, ch); await key(win, 'Enter'); };
  const shot = async (win, name) => { try {
    await wait(500);
    await win.webContents.capturePage();
    await wait(200);
    fs.writeFileSync(path.join(out, `${name}.png`), (await win.webContents.capturePage()).toPNG());
    } catch (e) { console.log(`(no screenshot of ${name}: ${e.message})`); }
  };
  const mod = process.platform === 'darwin' ? 'meta' : 'control';

  try {
    const start = host.openStart();
    await loaded(start);
    check('start screen shows the three apps', await run(start, "['ledger','quire','lectern'].every(a => document.body.innerHTML.toLowerCase().includes(a))"));
    await shot(start, 'start');

    await run(start, "window.__TAURI_INTERNALS__.invoke('host_new_window', { page: 'ledger', start: { new: true } })");
    await wait(500);
    const sheet = BrowserWindow.getAllWindows().find(w => w !== start);
    await loaded(sheet);
    sheet.focus();
    check('spreadsheet opens with a ribbon', await run(sheet, "document.documentElement.dataset.layout === 'ribbon'"));
    await type(sheet, '1200');
    await type(sheet, '350');
    await type(sheet, '=SUM(A1:A2)');
    await shot(sheet, 'spreadsheet');
    await key(sheet, 's', [mod]);
    await wait(2000);
    check('first save writes the chosen file', fs.existsSync(localFile) && fs.statSync(localFile).size > 1000);

    const size = fs.statSync(localFile).mtimeMs;
    await type(sheet, '99');
    await key(sheet, 's', [mod]);
    await wait(2000);
    check('second save updates the same file', fs.statSync(localFile).mtimeMs > size);

    cloud.files.set('item1', fs.readFileSync(localFile));
    const fromCloud = await host.openCloud('item1');
    await loaded(fromCloud);
    fromCloud.focus();
    check('OneDrive file opens', /Budget/.test(await run(fromCloud, 'document.title')));
    await shot(fromCloud, 'onedrive-file');
    await type(fromCloud, '5');
    await key(fromCloud, 's', [mod]);
    await wait(2000);
    check('saving uploads to OneDrive', cloud.uploads.length === 1 && cloud.uploads[0].key === 'item1' && cloud.uploads[0].etag === 'e1');

    cloud.conflict = true;
    await type(fromCloud, '6');
    await key(fromCloud, 's', [mod]);
    await wait(2000);
    check('a changed OneDrive file is not overwritten', cloud.uploads.length === 1);
    check('the user is asked what to do', await run(fromCloud, "/changed by another program/.test(document.body.innerText)"));
    await shot(fromCloud, 'conflict');

    // Save As straight to OneDrive, through our folder window.
    cloud.conflict = false;
    dialogs.showMessageBox = async () => ({ response: 1 });
    const before = BrowserWindow.getAllWindows();
    await run(sheet, "void (window.__pick = window.__TAURI_INTERNALS__.invoke('host_choose', { purpose: 'saveAs', types: [{ id: 'xlsx', label: 'Excel' }], type: 'xlsx', name: 'Plan' }))");
    await wait(2500);
    const picker = BrowserWindow.getAllWindows().find(w => !before.includes(w));
    await shot(picker, 'onedrive-save');
    await run(picker, "setTimeout(() => document.getElementById('save').click(), 100); 0");
    const picked = await run(sheet, 'window.__pick');
    check('Save As offers OneDrive', picked?.name === 'Plan.xlsx');
    const written = await run(sheet, "window.__TAURI_INTERNALS__.invoke('host_write_chosen', new Uint8Array([80, 75, 3, 4]))");
    check('Save As uploads the new file', written.bound && cloud.uploads.at(-1).name === 'Plan.xlsx');

    // File > Open replaces the document in the same window.
    const other = path.join(out, 'other.xlsx');
    fs.copyFileSync(localFile, other);
    dialogs.showOpenDialog = async () => ({ canceled: false, filePaths: [other] });
    const opened = await run(sheet, "window.__TAURI_INTERNALS__.invoke('host_open', {})");
    await run(sheet, "setTimeout(() => window.__TAURI_INTERNALS__.invoke('host_reopen', { go: true }), 100); 0");
    await wait(3000);
    check('File > Open loads the chosen file', opened.here === 'other.xlsx' && /other/.test(await run(sheet, 'document.title')));

    // Closing with unsaved changes asks first and keeps the window.
    sheet.focus();
    await type(sheet, '7');
    sheet.close();
    await wait(2000);
    check('closing unsaved work asks first', !sheet.isDestroyed() && await run(sheet, "/save the changes/i.test(document.body.innerText)"));
    if (!sheet.isDestroyed()) await shot(sheet, 'close-question');

    // The other two apps, and closing an untouched window.
    for (const page of ['quire', 'lectern']) {
      const seen = BrowserWindow.getAllWindows();
      await run(start, `window.__TAURI_INTERNALS__.invoke('host_new_window', { page: '${page}', start: { new: true } })`);
      await wait(500);
      const win = BrowserWindow.getAllWindows().find(w => !seen.includes(w));
      await loaded(win);
      await shot(win, page);
      win.close();
      await wait(1500);
      check(`${page} opens and closes`, win.isDestroyed());
    }
  } catch (error) {
    check(`no crash: ${error.stack}`, false);
  }
  if (errors.length) console.log('Console errors:\n' + [...new Set(errors)].join('\n'));
  console.log(`Output in ${out}`);
  app.exit(failed ? 1 : 0);
});

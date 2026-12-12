// Presents this shell to the pages the way VibeOffice's own desktop shell does.
const { contextBridge, ipcRenderer } = require('electron');

const boot = ipcRenderer.sendSync('host:boot');
const empty = 'data:application/json,%7B%7D'; // no update checks

contextBridge.exposeInMainWorld('cloudsheetBridge', {
  invoke: (cmd, args, headers) => ipcRenderer.invoke('host:invoke', cmd, args, headers)
});

// The pages expect ordinary window properties (they delete one after reading it).
contextBridge.executeInMainWorld({
  args: [boot.settings, { platform: boot.platform, version: 5, appVersion: 'v2026.11.22-6657e9', edition: 'direct', sandboxed: false, updates: empty, whatsnew: empty }],
  func: (settings, host) => {
    window.__VO_HOST__ = Object.freeze(host);
    window.__VO_SETTINGS__ = settings;
    window.__TAURI_INTERNALS__ = {
      async invoke(cmd, args, options) {
        const { value, error } = await window.cloudsheetBridge.invoke(cmd, args, options && options.headers);
        if (error) throw error; // a plain object keeps its code across the bridge
        return value;
      }
    };
  }
});

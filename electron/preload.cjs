const { contextBridge, ipcRenderer, webUtils } = require('electron');
const call = async (n, ...a) => { const r = await ipcRenderer.invoke(n, ...a); if (!r.ok) throw new Error(r.error); return r.value; };
const names = ['open', 'read', 'recents', 'forget', 'save', 'pick', 'write', 'backups', 'settings', 'savePrefs', 'keep', 'drop', 'recovery', 'about', 'checkUpdate', 'applyUpdate'];
contextBridge.exposeInMainWorld('native', {
  ...Object.fromEntries(names.map(n => [n, (...a) => call(n, ...a)])),
  /** 끌어다 놓은 실제 파일의 경로. 화면이 임의 경로를 지어낼 수 없다 */
  pathOf: file => { const p = webUtils.getPathForFile(file); if (p) ipcRenderer.sendSync('grant', p); return p || null; },
  prefs: () => ipcRenderer.sendSync('prefs'),
  onUpdate: fn => ipcRenderer.on('update', (_, s) => fn(s)),
  onFiles: fn => { ipcRenderer.on('files', (_, l) => fn(l)); ipcRenderer.send('ready'); }
});

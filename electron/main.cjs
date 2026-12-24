// 데스크톱 본체. 화면은 ExcelLocal.html 그대로이고, 여기서는 파일 입출력과 창 관리만 맡는다.
const { app, BrowserWindow, dialog, ipcMain, session, shell, Menu } = require('electron');
const fs = require('node:fs/promises'), fss = require('node:fs'), path = require('node:path'), crypto = require('node:crypto'), { spawn } = require('node:child_process'), { createUpdater } = require('./updater.cjs');

if (process.env.EXCEL_LOCAL_DATA) app.setPath('userData', process.env.EXCEL_LOCAL_DATA);
// 화면 쪽 차단(CSP)과 별개로 브라우저 엔진 자체의 통신도 막는다.
app.commandLine.appendSwitch('host-resolver-rules', 'MAP * ~NOTFOUND');
for (const s of ['disable-background-networking', 'disable-component-update', 'disable-domain-reliability', 'no-pings']) app.commandLine.appendSwitch(s);

const EXT = /\.(xlsx|xlsm|xls|xlsb|ods|csv|tsv|txt)$/i, PAGE = path.join(__dirname, '..', 'ExcelLocal.html');
const dir = (...p) => path.join(app.getPath('userData'), ...p);
const key = p => process.platform === 'win32' ? path.resolve(p).toLowerCase() : path.resolve(p);
let win = null, ready = false;
const granted = new Set(), queue = [], backed = new Set();
/** 화면은 사용자가 고른(대화상자·끌어놓기·최근 목록·명령줄) 경로만 읽고 쓸 수 있다. */
const grant = p => { granted.add(key(p)); return p; };
const check = p => { if (typeof p !== 'string' || !granted.has(key(p))) throw new Error('허용되지 않은 경로입니다.'); return p; };

const readJson = (f, d) => { try { return JSON.parse(fss.readFileSync(f, 'utf8')); } catch { return d; } };
async function writeAtomic(file, data) {
  const tmp = path.join(path.dirname(file), `~el-${crypto.randomBytes(5).toString('hex')}.tmp`);
  try { await fs.writeFile(tmp, data, { flag: 'wx', flush: true }); await fs.rename(tmp, file); } catch (e) { await fs.rm(tmp, { force: true }).catch(() => {}); throw e; }
}
const writeJson = async (f, v) => { await fs.mkdir(path.dirname(f), { recursive: true }); await writeAtomic(f, JSON.stringify(v)); };
const say = e => ({ ENOENT: '파일을 찾을 수 없습니다.', EACCES: '이 위치에 접근할 권한이 없습니다.', EROFS: '읽기 전용 위치입니다.', ENOSPC: '디스크 공간이 부족합니다.' })[e.code] || (['EBUSY', 'EPERM'].includes(e.code) ? '다른 프로그램(엑셀 등)에서 열려 있거나 읽기 전용인 파일입니다. 그 프로그램에서 닫은 뒤 다시 시도하세요.' : e.message);
const handle = (n, fn) => ipcMain.handle(n, async (e, ...a) => {
  if (e.senderFrame !== win?.webContents.mainFrame) throw new Error('거부됨');
  try { return { ok: true, value: await fn(...a) }; } catch (x) { return { ok: false, error: say(x) }; }
});

const recents = () => readJson(dir('recent.json'), []).filter(p => typeof p === 'string');
async function remember(p) { await writeJson(dir('recent.json'), [p, ...recents().filter(x => key(x) !== key(p))].slice(0, 12)); }
async function load(p) {
  const st = await fs.stat(check(p));
  if (st.size > 500 * 1048576) throw new Error('500MB가 넘는 파일은 열 수 없습니다.');
  const data = await fs.readFile(p);
  await remember(p).catch(() => {});
  return { path: p, name: path.basename(p), data, mtime: st.mtimeMs };
}
/** 덮어쓰기 전에 원본을 백업 폴더에 남긴다. 실행할 때마다 파일당 한 번, 최근 40개까지. */
async function backup(p) {
  if (backed.has(key(p)) || !fss.existsSync(p)) return;
  await fs.mkdir(dir('backup'), { recursive: true });
  const t = new Date(), stamp = new Date(t - t.getTimezoneOffset() * 6e4).toISOString().slice(0, 19).replace(/[-:]/g, '').replace('T', '-');
  await fs.copyFile(p, dir('backup', `${stamp}_${crypto.randomBytes(2).toString('hex')}_${path.basename(p)}`));
  backed.add(key(p));
  const all = (await fs.readdir(dir('backup'))).sort();
  for (const f of all.slice(0, Math.max(0, all.length - 40))) await fs.rm(dir('backup', f), { force: true });
}
async function save(p, data) { await backup(p); await writeAtomic(p, Buffer.from(data)); await remember(p).catch(() => {}); return { path: p, name: path.basename(p), mtime: (await fs.stat(p)).mtimeMs }; }

handle('open', async () => { const r = await dialog.showOpenDialog(win, { title: '파일 열기', properties: ['openFile', 'multiSelections'], filters: [{ name: '엑셀·CSV', extensions: ['xlsx', 'xlsm', 'xls', 'xlsb', 'ods', 'csv', 'tsv', 'txt'] }] }); return r.filePaths.map(grant); });
handle('read', load);
handle('recents', () => recents().map(p => { grant(p); return { path: p, name: path.basename(p), dir: path.dirname(p) }; }));
handle('forget', () => writeJson(dir('recent.json'), []));
handle('save', async (p, data, mtime, force) => {
  check(p);
  if (!/\.xlsx$/i.test(p)) throw new Error('엑셀(.xlsx) 파일에만 바로 저장할 수 있습니다.');
  const st = await fs.stat(p).catch(() => null);
  if (!force && st && mtime && Math.abs(st.mtimeMs - mtime) > 1) return { changed: true };
  return save(p, data);
});
handle('pick', async (name, from) => {
  const ext = path.extname(name).slice(1).toLowerCase(), base = from && granted.has(key(from)) ? path.dirname(from) : app.getPath('documents');
  const r = await dialog.showSaveDialog(win, { title: '저장', defaultPath: path.join(base, path.basename(name)), filters: [{ name: { xlsx: '엑셀 파일', csv: 'CSV 파일', zip: 'ZIP 파일' }[ext] || ext, extensions: [ext] }] });
  if (r.canceled || !r.filePath) return null;
  return grant(path.extname(r.filePath).toLowerCase() === '.' + ext ? r.filePath : r.filePath + '.' + ext);
});
handle('write', (p, data) => save(check(p), data));
handle('backups', async () => { await fs.mkdir(dir('backup'), { recursive: true }); const e = await shell.openPath(dir('backup')); if (e) throw new Error(e); });

/* ----- 비정상 종료 복구 ----- */
const ID = /^[a-z0-9-]{1,60}$/;
// 화면 설정·계산식. 브라우저 저장소는 비정상 종료 때 사라질 수 있어 파일에 차례대로 쓴다
let prefsJob = Promise.resolve();
handle('savePrefs', v => { if (!v || typeof v !== 'object' || JSON.stringify(v).length > 2e6) throw new Error('저장할 수 없는 설정입니다.'); const p = prefsJob.catch(() => {}).then(() => writeJson(dir('prefs.json'), v)); prefsJob = p; return p; });
ipcMain.on('prefs', e => { e.returnValue = e.senderFrame === win?.webContents.mainFrame ? readJson(dir('prefs.json'), {}) : {}; });
const settings = () => ({ recovery: true, update: true, ...readJson(dir('settings.json'), {}) });
handle('settings', async v => { const s = settings(); if (v) { for (const k of ['recovery', 'update']) if (typeof v[k] === 'boolean') s[k] = v[k]; await writeJson(dir('settings.json'), s); if (!s.recovery) await fs.rm(dir('recovery'), { recursive: true, force: true }); if (v.update) updater.check(); } return s; });

/* ----- 자동 업데이트 ----- */
// 개발 중(포장 전)에만 시험용 주소를 쓸 수 있다. 배포본은 updater.cjs의 GitHub 주소로 고정된다.
const fake = !app.isPackaged && process.env.EXCEL_LOCAL_UPDATE ? JSON.parse(process.env.EXCEL_LOCAL_UPDATE) : null;
const portable = process.env.PORTABLE_EXECUTABLE_DIR, exeDir = path.dirname(process.execPath);
const kind = fake ? fake.kind : !app.isPackaged || process.platform !== 'win32' ? null : portable ? 'portable' : fss.existsSync(path.join(exeDir, 'Uninstall ExcelLocal.exe')) ? 'setup' : null;
const updater = createUpdater({
  version: app.getVersion(), kind, dir: dir('update'), beside: portable || dir(), ...(fake && { base: fake.base, ok: u => u.hostname === '127.0.0.1' }),
  notify: s => { if (win && ready) win.webContents.send('update', s); },
  run: (file, again) => { const args = ['--updated', '/S', ...(again ? ['--force-run'] : [])]; if (fake) return fss.writeFileSync(dir('ran.json'), JSON.stringify([path.basename(file), ...args])); spawn(file, args, { detached: true, stdio: 'ignore' }).on('error', () => {}).unref(); }
});
let ending = false; // Windows가 종료되는 중에는 설치를 시작하지 않는다
handle('about', () => ({ version: app.getVersion(), kind, state: updater.state }));
handle('checkUpdate', () => updater.check());
handle('applyUpdate', async () => { if (kind === 'portable') { const s = await updater.fetchPortable(); if (s.state === 'saved' && !fake) shell.showItemInFolder(s.file); return; } updater.apply(); setImmediate(() => win?.close()); });
app.on('quit', () => { try { if (!ending) updater.finish(settings().update); } catch {} });
const autoCheck = () => { if (kind && settings().update && !['ready', 'available', 'saved'].includes(updater.state.state)) updater.check(); };
handle('keep', async (id, name, data) => { if (!ID.test(id)) throw new Error('잘못된 이름'); await fs.mkdir(dir('recovery'), { recursive: true }); await writeAtomic(dir('recovery', id + '.xlsx'), Buffer.from(data)); await writeJson(dir('recovery', id + '.json'), { name: String(name), at: Date.now() }); });
handle('drop', async id => { if (!ID.test(id)) throw new Error('잘못된 이름'); for (const x of ['.json', '.xlsx']) await fs.rm(dir('recovery', id + x), { force: true }); });
handle('recovery', async () => {
  const out = [];
  for (const f of await fs.readdir(dir('recovery')).catch(() => [])) if (f.endsWith('.json')) { const id = f.slice(0, -5), m = readJson(dir('recovery', f), null), data = await fs.readFile(dir('recovery', id + '.xlsx')).catch(() => null); if (m && data) out.push({ id, ...m, data }); }
  return out;
});

/* ----- 창 ----- */
const fromArgs = (argv, cwd) => argv.slice(1).filter(a => !a.startsWith('-') && EXT.test(a)).map(a => path.resolve(cwd, a)).filter(p => fss.existsSync(p)).map(grant);
function deliver(l) { queue.push(...l); if (ready && queue.length) win.webContents.send('files', queue.splice(0)); }
ipcMain.on('ready', e => { if (e.sender === win?.webContents) { ready = true; deliver([]); } });
ipcMain.on('grant', (e, p) => { if (e.sender === win?.webContents && typeof p === 'string' && EXT.test(p)) grant(p); e.returnValue = true; });

function create() {
  const b = { width: 1360, height: 860, ...readJson(dir('window.json'), {}) };
  win = new BrowserWindow({ width: b.width, height: b.height, minWidth: 820, minHeight: 520, show: false, backgroundColor: '#f3f5f4', title: '엑셀 로컬', icon: path.join(__dirname, '..', 'assets', 'icon.png'),
    webPreferences: { preload: path.join(__dirname, 'preload.cjs'), contextIsolation: true, sandbox: true, nodeIntegration: false, spellcheck: false, devTools: !app.isPackaged } });
  if (b.max) win.maximize();
  const wc = win.webContents;
  wc.setWindowOpenHandler(() => ({ action: 'deny' }));
  wc.on('will-navigate', e => e.preventDefault());
  wc.on('will-prevent-unload', e => { if (dialog.showMessageBoxSync(win, { type: 'warning', title: '엑셀 로컬', message: '저장하지 않은 변경이 있습니다.', detail: '저장하지 않고 닫을까요?', buttons: ['돌아가기', '저장 안 하고 닫기'], defaultId: 0, cancelId: 0, noLink: true }) === 1) e.preventDefault(); else updater.cancel(); });
  win.on('session-end', () => { ending = true; });
  wc.on('render-process-gone', (_, d) => { if (d.reason !== 'clean-exit') { ready = false; dialog.showErrorBox('엑셀 로컬', '화면이 예기치 않게 종료되어 다시 엽니다. 자동 보관된 작업이 있으면 복구할 수 있습니다.'); wc.reload(); } });
  win.on('close', () => { try { const s = win.getNormalBounds(); fss.mkdirSync(dir(), { recursive: true }); fss.writeFileSync(dir('window.json'), JSON.stringify({ width: s.width, height: s.height, max: win.isMaximized() })); } catch {} });
  win.on('closed', () => { win = null; ready = false; });
  win.once('ready-to-show', () => win.show());
  win.loadFile(PAGE);
}
if (!app.requestSingleInstanceLock()) app.quit();
else {
  app.on('second-instance', (_, argv, cwd) => { if (!win) return; if (win.isMinimized()) win.restore(); win.focus(); deliver(fromArgs(argv, cwd)); });
  app.whenReady().then(() => {
    Menu.setApplicationMenu(null);
    const s = session.defaultSession;
    s.webRequest.onBeforeRequest((d, cb) => cb({ cancel: !/^(file|blob|data|devtools):/i.test(d.url) }));
    s.setPermissionRequestHandler((_, p, cb) => cb(false));
    // 저장은 모두 IPC로 처리하므로 브라우저식 다운로드는 쓰지 않는다
    s.on('will-download', e => e.preventDefault());
    queue.push(...fromArgs(app.isPackaged ? process.argv : process.argv.slice(1), process.cwd()));
    create();
    setTimeout(autoCheck, fake ? 500 : 5000); setInterval(autoCheck, 6 * 3600e3).unref();
  });
  app.on('window-all-closed', () => app.quit());
}

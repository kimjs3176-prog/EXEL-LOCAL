// EXE 본체 검증. EXE=경로 를 주면 패키징된 실행 파일을, 없으면 소스 상태를 실행한다.
import { createRequire } from 'node:module';
import { mkdtemp, readFile, readdir, writeFile, utimes, mkdir, rm } from 'node:fs/promises';
import { existsSync } from 'node:fs';
import { spawnSync } from 'node:child_process';
import { tmpdir } from 'node:os';
import path from 'node:path';
import http from 'node:http';
import { createHash } from 'node:crypto';
import assert from 'node:assert/strict';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
const req = createRequire(import.meta.url);
let pw; try { pw = await import('playwright'); } catch { pw = createRequire('/')('playwright'); }
const { _electron, chromium } = pw.default || pw;
const EXE = process.env.EXE && path.resolve(process.env.EXE), dir = await mkdtemp(path.join(tmpdir(), '엑셀 로컬-')), data = path.join(dir, 'data');
const extra = process.platform === 'linux' ? ['--no-sandbox'] : [];
const xlsx = async (n, v) => { const w = new ExcelJS.Workbook(); w.addWorksheet('자료').addRows([['이름', '값'], ['가', v]]); const f = path.join(dir, n); await w.xlsx.writeFile(f); return f; };
const val = async (f, a) => { const w = new ExcelJS.Workbook(); await w.xlsx.load(await readFile(f)); return w.worksheets[0].getCell(a).value; };
const env = { ...process.env, EXCEL_LOCAL_DATA: data }; delete env.ELECTRON_RUN_AS_NODE;
const errors = [];
const run = async (...files) => { const a = await _electron.launch({ executablePath: EXE || req('electron'), args: [...(EXE ? [] : ['.']), ...extra, ...files], env, timeout: 60000 }); const p = await a.firstWindow(); p.on('pageerror', e => errors.push(e.message)); p.setDefaultTimeout(15000); p.on('dialog', d => d.dismiss().catch(() => {})); await p.waitForFunction(() => window.app); return [a, p]; };
const opened = (p, n) => p.waitForFunction(n => app.books.length === n, n);
const edit = async (p, a, t) => { await p.fill('.addr', a); await p.press('.addr', 'Enter'); await p.keyboard.type(t); await p.keyboard.press('Enter'); };
const pick = (a, f) => a.evaluate(({ dialog }, f) => { dialog.showSaveDialog = async () => ({ canceled: !f, filePath: f }); }, f);

const f1 = await xlsx('신청 현황.xlsx', 1), f2 = await xlsx('둘째.xlsx', 2);
let [a, p] = await run(f1);
await opened(p, 1); console.log('통과 명령줄(더블클릭)로 열기');
await edit(p, 'B2', '10'); await p.keyboard.press('Control+s'); await p.waitForFunction(() => !app.book.dirty);
assert.equal(await val(f1, 'B2'), 10); const bk = await readdir(path.join(data, 'backup')); assert.equal(bk.length, 1); assert.equal(await val(path.join(data, 'backup', bk[0]), 'B2'), 1); assert.ok(!(await readdir(dir)).some(x => x.endsWith('.tmp'))); console.log('통과 원본에 저장 + 백업');
await edit(p, 'B2', '11'); await utimes(f1, new Date(), new Date(Date.now() + 5000)); await p.keyboard.press('Control+s'); await p.click('dialog >> text=취소'); assert.equal(await val(f1, 'B2'), 10); await p.waitForFunction(() => !app.saving); await p.keyboard.press('Control+s'); await p.click('dialog footer >> text=덮어쓰기'); await p.waitForFunction(() => !app.book.dirty); assert.equal(await val(f1, 'B2'), 11); console.log('통과 외부 변경 감지');
const g = path.join(dir, '다른 이름.xlsx'); await pick(a, g); await p.keyboard.press('Control+Shift+S'); await p.waitForFunction(() => app.book.name === '다른 이름.xlsx'); assert.equal(await val(g, 'B2'), 11); console.log('통과 다른 이름으로 저장');
const second = spawnSync(EXE || req('electron'), [...(EXE ? [] : ['.']), ...extra, f2], { env, timeout: 30000 }); assert.equal(second.error, undefined); await opened(p, 2); console.log('통과 실행 중 파일 추가로 열기');
assert.match(await p.evaluate(() => native.read('/etc/passwd').then(() => '읽힘', e => e.message)), /허용되지 않은/);
assert.equal(await p.evaluate(() => typeof require + typeof process), 'undefinedundefined');
assert.equal(await p.evaluate(() => fetch('https://example.com').then(() => 'ok', () => 'blocked')), 'blocked');
assert.equal(await a.evaluate(({ net }) => net.fetch('https://example.com').then(() => 'ok', () => 'blocked')), 'blocked'); console.log('통과 임의 경로·외부 통신 차단');
await edit(p, 'B2', '77'); await p.evaluate(() => app.keepAll(true)); assert.equal((await readdir(path.join(data, 'recovery'))).length, 2);
if (process.env.SHOTS) { await mkdir(process.env.SHOTS, { recursive: true }); await p.screenshot({ path: path.join(process.env.SHOTS, 'exe-main.png') }); }
await p.click('.tools button:has-text("일괄 계산")'); await p.click('dialog .tabs >> text=내 계산식'); await p.click('.tile:has-text("직접 만들기")'); await p.fill('.formula', '[값]*2'); await p.click('text=다음에도 쓰게 저장'); await p.fill('dialog[aria-label="내 계산식으로 저장"] input', '두배'); await p.click('dialog[aria-label="내 계산식으로 저장"] footer >> text=저장'); await p.keyboard.press('Escape'); await p.click('text=전체 기능 보기'); await p.waitForTimeout(300);
const gone = new Promise(r => a.process().once('exit', r)); await a.evaluate(() => process.kill(process.pid, 'SIGKILL')).catch(() => {}); a.process().kill('SIGKILL'); await gone;
[a, p] = await run(); await p.click('dialog footer >> text=복구하기'); await opened(p, 1); assert.equal(await p.evaluate(() => app.book.sheets[0].get(1, 1).v), 77); console.log('통과 비정상 종료 복구');
assert.deepEqual(await p.evaluate(() => [document.body.classList.contains('simple'), native.prefs().formulas]), [false, [{ name: '두배', f: '[값]*2' }]]); console.log('통과 화면 설정·내 계산식 유지');
const h = path.join(dir, '복구본.xlsx'); await pick(a, h); await p.keyboard.press('Control+s'); await p.waitForFunction(() => !app.book.dirty && !app.saving); assert.equal(await val(h, 'B2'), 77); assert.equal((await readdir(path.join(data, 'recovery'))).length, 0);
// 저장하면 매크로가 사라지는 파일은 원본에 바로 쓰지 않는다
const m = await xlsx('매크로.xlsx', 3), z = await JSZip.loadAsync(await readFile(m)); z.file('xl/vbaProject.bin', 'x'); await writeFile(m, await z.generateAsync({ type: 'nodebuffer' })); const before = await readFile(m);
await a.evaluate(({ dialog }, f) => { dialog.showOpenDialog = async () => ({ filePaths: [f] }); dialog.showSaveDialog = async (_, o) => { globalThis.offered = o.defaultPath; return { canceled: true }; }; }, m);
await p.keyboard.press('Control+o'); await opened(p, 2); await edit(p, 'B2', '9'); await p.keyboard.press('Control+s'); await p.waitForFunction(() => !app.saving);
assert.equal(path.basename(await a.evaluate(() => globalThis.offered)), '매크로_수정.xlsx'); assert.ok(before.equals(await readFile(m))); await p.evaluate(async () => { app.book.dirty = false; await app.close(app.book); }); await opened(p, 1); console.log('통과 매크로 파일 원본 보호');
await edit(p, 'B2', '5'); await a.evaluate(({ dialog, BrowserWindow }) => { globalThis.asked = 0; dialog.showMessageBoxSync = () => { globalThis.asked++; return 0; }; BrowserWindow.getAllWindows()[0].close(); }); await p.waitForTimeout(500); assert.equal(await a.evaluate(() => globalThis.asked), 1); assert.equal(await p.evaluate(() => app.books.length), 1); console.log('통과 닫을 때 저장 확인');
await p.evaluate(async () => { app.book.dirty = false; await app.close(app.book); }); await p.waitForSelector('.recent button'); assert.ok((await p.textContent('.recent')).includes('신청 현황.xlsx')); if (process.env.SHOTS) await p.screenshot({ path: path.join(process.env.SHOTS, 'exe-start.png') }); console.log('통과 최근 파일');
await a.close();
// 자동 업데이트: 받아서 알리고, 저장 안 한 문서가 있으면 멈추고, 닫을 때 설치 프로그램을 부른다
if (!EXE) {
  const body = Buffer.from('new'), hash = createHash('sha256').update(body).digest('hex'); let hits = 0;
  const srv = http.createServer((q, r) => { hits++; r.end(q.url.endsWith('.txt') ? ['Setup', 'Portable'].map(k => `${hash}  ExcelLocal-${k}-99.0.0.exe`).join('\n') : body); }); await new Promise(r => srv.listen(0, '127.0.0.1', r)); srv.unref();
  const use = kind => { env.EXCEL_LOCAL_UPDATE = JSON.stringify({ kind, base: `http://127.0.0.1:${srv.address().port}` }); }, ran = path.join(data, 'ran.json');
  use('setup'); [a, p] = await run(f1); await opened(p, 1); await p.waitForSelector('.upd >> text=지금 업데이트'); if (process.env.SHOTS) await p.screenshot({ path: path.join(process.env.SHOTS, 'exe-update.png') });
  await edit(p, 'B2', '6'); await a.evaluate(({ dialog }) => { globalThis.asked = 0; dialog.showMessageBoxSync = () => { globalThis.asked++; return 0; }; }); await p.click('.upd >> text=지금 업데이트'); await p.waitForTimeout(700); assert.equal(await a.evaluate(() => globalThis.asked), 1); assert.ok(!existsSync(ran));
  await p.evaluate(() => { app.book.dirty = false; }); let gone = new Promise(r => a.process().once('exit', r)); await p.click('.upd >> text=지금 업데이트').catch(() => {}); await gone; assert.deepEqual(JSON.parse(await readFile(ran)), ['ExcelLocal-Setup-99.0.0.exe', '--updated', '/S', '--force-run']); await rm(ran); console.log('통과 업데이트 받아 설치 시작');
  [a, p] = await run(); await p.waitForSelector('.upd >> text=지금 업데이트'); await p.click('text=도움말'); if (process.env.SHOTS) { await p.locator('.help h3:text-is("업데이트")').scrollIntoViewIfNeeded(); await p.screenshot({ path: path.join(process.env.SHOTS, 'exe-update-help.png') }); } await p.click('label:has-text("닫을 때 설치")'); await p.waitForFunction(() => app.settings.update === false); await a.close(); assert.ok(!existsSync(ran)); const n = hits;
  [a, p] = await run(); await p.waitForTimeout(1500); assert.equal(hits, n); assert.equal(await p.evaluate(async () => (await native.settings()).recovery), true); await a.close(); console.log('통과 업데이트 끄면 접속하지 않음');
  use('portable'); [a, p] = await run(); await p.click('text=도움말'); await p.click('text=지금 확인'); await p.waitForSelector('.help >> text=새 버전 99.0.0이 있습니다'); await p.click('dialog footer >> text=닫기'); await p.click('.upd >> text=새 버전 받기'); await p.waitForSelector('.upd >> text=같은 폴더에 받았습니다'); assert.ok(existsSync(path.join(data, 'ExcelLocal-Portable-99.0.0.exe'))); await a.close(); console.log('통과 무설치본 새 버전 받기');
}
assert.deepEqual(errors, []); console.log('데스크톱 검증 완료', EXE || '(소스)');

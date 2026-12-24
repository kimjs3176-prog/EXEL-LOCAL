// Windows 전용: 설치된 옛 버전이 실제 GitHub Releases의 최신판으로 스스로 바뀌는지 확인한다.
// 사용법: node test/update.mjs <설치된 ExcelLocal.exe>
import { createRequire } from 'node:module';
import { spawn, spawnSync } from 'node:child_process';
import { readFileSync, existsSync } from 'node:fs';
import path from 'node:path';
import assert from 'node:assert/strict';
const { chromium } = await import('playwright').then(m => m.default || m, () => createRequire('/')('playwright'));
const exe = path.resolve(process.argv[2]), port = 9900 + Math.floor(Math.random() * 90), wait = ms => new Promise(r => setTimeout(r, ms));
const ver = () => existsSync(exe) ? spawnSync('powershell', ['-NoProfile', '-Command', `(Get-Item '${exe}').VersionInfo.ProductVersion`]).stdout.toString().trim() : '';
const running = () => spawnSync('tasklist', ['/FI', 'IMAGENAME eq ExcelLocal.exe']).stdout.toString().includes('ExcelLocal.exe');
const before = ver(); console.log('설치된 버전', before);
spawn(exe, [`--remote-debugging-port=${port}`], { stdio: 'ignore', detached: true }).unref();
let br, t = Date.now(); while (!br) { try { br = await chromium.connectOverCDP(`http://127.0.0.1:${port}`); } catch (e) { if (Date.now() - t > 60000) throw e; await wait(500); } }
let p; while (!(p = br.contexts()[0]?.pages()[0])) await wait(200);
await p.waitForFunction(() => window.app?.about); await p.click('text=전체 기능 보기'); // 업데이트 뒤에도 남아야 할 설정
try { await p.waitForSelector('.upd >> text=지금 업데이트', { timeout: 240000 }); } catch (e) { console.log(await p.evaluate(() => app.upd)); throw e; }
const next = await p.evaluate(() => app.upd.version); console.log('통과 새 버전 받기', next, `(${Date.now() - t}ms)`);
await p.click('.upd >> text=지금 업데이트').catch(() => {});
t = Date.now(); while (!ver().startsWith(next)) { if (Date.now() - t > 180000) throw new Error(`업데이트되지 않음: ${ver()}`); await wait(1000); }
assert.notEqual(before, next); console.log('통과 설치본 교체', before, '→', ver());
while (!running()) { if (Date.now() - t > 240000) throw new Error('다시 실행되지 않음'); await wait(1000); } console.log('통과 다시 실행');
await wait(3000); spawnSync('taskkill', ['/IM', 'ExcelLocal.exe', '/T', '/F']);
assert.equal(JSON.parse(readFileSync(path.join(process.env.APPDATA, 'exel-local', 'prefs.json'), 'utf8')).simple, false); console.log('통과 사용자 설정 유지'); process.exit(0);

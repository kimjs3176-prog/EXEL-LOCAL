// 완성된 Windows EXE를 그대로 실행해 열기 → 수정 → 저장을 확인한다.
// 배포본은 Node 디버거가 막혀 있어(fuse) 화면 쪽 디버깅 포트로 접속한다.
import { createRequire } from 'node:module';
import { mkdtemp, readFile, readdir } from 'node:fs/promises';
import { spawn, spawnSync } from 'node:child_process';
import { tmpdir } from 'node:os';
import path from 'node:path';
import assert from 'node:assert/strict';
import ExcelJS from 'exceljs';
let pw; try { pw = await import('playwright'); } catch { pw = createRequire('/')('playwright'); }
const { chromium } = pw.default || pw, exe = path.resolve(process.argv[2]), port = 9300 + Math.floor(Math.random() * 500);
const dir = await mkdtemp(path.join(tmpdir(), '엑셀 로컬-')), data = path.join(dir, 'data'), f = path.join(dir, '신청 현황.xlsx');
const w = new ExcelJS.Workbook(); w.addWorksheet('자료').addRows([['값'], [1], [{ formula: 'A2*2', result: 2 }]]); await w.xlsx.writeFile(f);
const child = spawn(exe, [f, `--remote-debugging-port=${port}`, ...(process.platform === 'linux' ? ['--no-sandbox'] : [])], { env: { ...process.env, EXCEL_LOCAL_DATA: data }, stdio: 'ignore' });
let ok = false;
try {
  let br; const t = Date.now();
  while (!br) { try { br = await chromium.connectOverCDP(`http://127.0.0.1:${port}`); } catch (e) { if (Date.now() - t > 90000) throw e; await new Promise(r => setTimeout(r, 500)); } }
  let p; while (!(p = br.contexts()[0]?.pages()[0])) await new Promise(r => setTimeout(r, 200));
  p.setDefaultTimeout(20000); await p.waitForFunction(() => window.app?.books.length === 1); console.log(`통과 실행·열기 (${Date.now() - t}ms)`);
  await p.fill('.addr', 'A2'); await p.press('.addr', 'Enter'); await p.keyboard.type('21'); await p.keyboard.press('Enter'); await p.keyboard.press('Control+s'); await p.waitForFunction(() => !app.book.dirty);
  const r = new ExcelJS.Workbook(); await r.xlsx.load(await readFile(f)); assert.equal(r.worksheets[0].getCell('A2').value, 21); assert.equal(r.worksheets[0].getCell('A3').value.result, 42); assert.equal((await readdir(path.join(data, 'backup'))).length, 1); console.log('통과 저장·백업');
  assert.equal(await p.evaluate(() => fetch('https://example.com').then(() => 'ok', () => 'blocked')), 'blocked'); console.log('통과 외부 통신 차단'); ok = true;
} catch (e) { console.error(e); } finally { if (process.platform === 'win32') spawnSync('taskkill', ['/pid', child.pid, '/T', '/F']); else child.kill('SIGKILL'); }
process.exit(ok ? 0 : 1);

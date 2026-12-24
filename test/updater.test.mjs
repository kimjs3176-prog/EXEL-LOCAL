import test from 'node:test';
import assert from 'node:assert/strict';
import http from 'node:http';
import crypto from 'node:crypto';
import path from 'node:path';
import { tmpdir } from 'node:os';
import { mkdtempSync, existsSync, readFileSync, writeFileSync } from 'node:fs';
import updater from '../electron/updater.cjs';
const { createUpdater, parseSums, newer, allowed } = updater;

const EXE = Buffer.from('새 설치 파일'), sha = b => crypto.createHash('sha256').update(b).digest('hex');
async function setup(opt = {}, { version = '2.0.0', body = EXE, sums } = {}) {
  const hits = [], srv = http.createServer((q, r) => { hits.push(q.url); if (q.url === '/latest/download/SHA256SUMS.txt') { r.writeHead(302, { location: '/sums' }); r.end(); } else if (q.url === '/sums') r.end(sums ?? ['Setup', 'Portable'].map(k => `${sha(EXE)}  ExcelLocal-${k}-${version}.exe`).join('\n')); else if (q.url.startsWith('/download/')) r.end(body); else { r.writeHead(404); r.end(); } });
  await new Promise(r => srv.listen(0, '127.0.0.1', r)); srv.unref();
  const root = mkdtempSync(path.join(tmpdir(), 'el-up-')), ran = [], states = [], make = () => createUpdater({ version: '1.9.10', kind: 'setup', dir: path.join(root, 'update'), beside: root, run: (...a) => ran.push(a), notify: s => states.push(s.state), base: `http://127.0.0.1:${srv.address().port}`, ok: u => u.hostname === '127.0.0.1', ...opt });
  return { u: make(), make, hits, ran, states, root, srv };
}
test('버전 비교와 목록 읽기, 허용 주소', () => {
  assert.ok(newer('1.10.0', '1.9.9')); assert.ok(!newer('1.2.0', '1.2.0')); assert.ok(!newer('1.1.9', '1.2.0'));
  assert.equal(parseSums(`${'a'.repeat(64)}  ../ExcelLocal-Setup-9.0.0.exe`, 'setup'), null); assert.equal(parseSums(`${'a'.repeat(64)} *ExcelLocal-Setup-9.0.0.exe\r\n`, 'setup').version, '9.0.0');
  for (const [u, w] of [['https://github.com/a', true], ['https://objects.githubusercontent.com/a', true], ['http://github.com/a', false], ['https://github.com.evil.kr/a', false], ['https://evilgithubusercontent.com/a', false], ['https://github.com:8443/a', false]]) assert.equal(allowed(new URL(u)), w, u);
});
test('설치본: 받아 두었다가 끝날 때 설치, 두 번 실패하면 자동 설치 중단', async () => {
  const x = await setup(); assert.equal((await x.u.check()).state, 'ready'); assert.equal(x.u.finish(false), false); assert.ok(x.u.finish(true)); assert.deepEqual(x.ran[0].slice(1), [false]);
  const n = x.hits.length; let u = x.make(); await u.check(); assert.ok(!x.hits.slice(n).some(h => h.startsWith('/download'))); assert.ok(u.finish(true));
  u = x.make(); await u.check(); assert.equal(u.finish(true), false); u.apply(); assert.ok(u.finish(false)); assert.equal(x.ran.at(-1)[1], true);
});
test('바뀐 파일은 설치하지 않음', async () => {
  const x = await setup({}, { body: Buffer.from('변조') }), s = await x.u.check(); assert.equal(s.state, 'error'); assert.match(s.message, /원본과 달라/); assert.equal(x.u.finish(true), false);
  const y = await setup(); await y.u.check(); writeFileSync(path.join(y.root, 'update', 'ExcelLocal-Setup-2.0.0.exe'), '나중에 변조'); y.u.apply(); assert.equal(y.u.finish(true), false); assert.equal(y.ran.length, 0);
});
test('최신이면 받지 않음, 연결 실패는 안내, 허용 밖 이동은 거부', async () => {
  const x = await setup({}, { version: '1.9.10' }); assert.equal((await x.u.check()).state, 'latest'); assert.ok(!x.hits.some(h => h.startsWith('/download')));
  x.srv.close(); x.srv.closeAllConnections(); assert.match((await x.u.check()).message, /연결할 수 없습니다/);
  const y = await setup({ ok: undefined }); assert.match((await y.u.check()).message, /허용되지 않은/); assert.equal(y.hits.length, 0);
});
test('무설치본: 누르면 옆에 새 파일로 받음', async () => {
  const x = await setup({ kind: 'portable' }); assert.equal((await x.u.check()).state, 'available'); const s = await x.u.fetchPortable(); assert.equal(s.state, 'saved'); assert.ok(readFileSync(path.join(x.root, 'ExcelLocal-Portable-2.0.0.exe')).equals(EXE)); assert.ok(!existsSync(s.file + '.part')); assert.equal(x.u.finish(true), false);
});

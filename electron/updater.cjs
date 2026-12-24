// 자동 업데이트. 통신하는 유일한 코드로, 정해진 GitHub 주소에서 받기만 한다.
// 화면(브라우저 엔진)의 통신은 계속 막혀 있고, 이 모듈은 열린 문서나 파일 경로를 알지 못한다.
const fs = require('node:fs'), fsp = require('node:fs/promises'), path = require('node:path'), crypto = require('node:crypto'), https = require('node:https'), tls = require('node:tls');

const BASE = 'https://github.com/kimjs3176-prog/EXEL-LOCAL/releases';
const allowed = u => u.protocol === 'https:' && !u.port && (u.hostname === 'github.com' || u.hostname.endsWith('.githubusercontent.com'));
const LINE = /^([0-9a-f]{64}) [ *](ExcelLocal-(Setup|Portable)-(\d{1,5}\.\d{1,5}\.\d{1,5})\.exe)$/;
const newer = (a, b) => { const x = a.split('.').map(Number), y = b.split('.').map(Number); for (let i = 0; i < 3; i++) if (x[i] !== y[i]) return x[i] > y[i]; return false; };
/** SHA256SUMS.txt에서 이 설치 방식에 맞는 파일을 고른다 */
function parseSums(text, kind) { for (const l of text.split(/\r?\n/)) { const m = LINE.exec(l.trim()); if (m && m[3].toLowerCase() === kind) return { sha: m[1], name: m[2], version: m[4] }; } return null; }
/** 기관 보안 장비가 쓰는 인증서도 인정하도록 Windows 인증서 저장소를 함께 쓴다 */
let agent; const secure = () => agent ||= new https.Agent({ ca: (() => { try { return [...new Set([...tls.getCACertificates('default'), ...tls.getCACertificates('system')])]; } catch { return undefined; } })() });

function open(url, { ok = allowed, hops = 5 } = {}) {
  return new Promise((res, rej) => {
    const u = new URL(url); if (!ok(u)) return rej(new Error('허용되지 않은 업데이트 주소입니다.'));
    const plain = u.protocol === 'http:', req = (plain ? require('node:http') : https).get(u, { agent: plain ? undefined : secure(), headers: { 'User-Agent': 'ExcelLocal-Updater' }, timeout: 30000 }, r => {
      if ([301, 302, 303, 307, 308].includes(r.statusCode) && r.headers.location) { r.resume(); return hops ? res(open(new URL(r.headers.location, u).href, { ok, hops: hops - 1 })) : rej(new Error('업데이트 주소를 찾지 못했습니다.')); }
      if (r.statusCode !== 200) { r.resume(); return rej(new Error(`업데이트 서버 응답 오류 (${r.statusCode})`)); }
      res(r);
    });
    req.on('timeout', () => req.destroy(new Error('업데이트 서버가 응답하지 않습니다.'))); req.on('error', rej);
  });
}
const hashFile = f => { const h = crypto.createHash('sha256'), fd = fs.openSync(f, 'r'), b = Buffer.alloc(1 << 20); try { for (let n; (n = fs.readSync(fd, b, 0, b.length, null));) h.update(b.subarray(0, n)); } finally { fs.closeSync(fd); } return h.digest('hex'); };

/**
 * kind: 'setup' 설치본 · 'portable' 무설치본 · null 업데이트 대상 아님
 * dir: 받은 파일을 둘 곳, beside: 무설치본이 있는 폴더, run(파일, 다시 실행 여부): 설치 시작, notify(상태): 화면에 알림
 */
function createUpdater({ version, kind, dir, beside, run, notify, base = BASE, ok }) {
  let state = { state: 'idle' }, found = null, file = null, busy = null, relaunch = false, asked = false;
  const set = (s, more) => { state = { state: s, version: found?.version, ...more }; notify(state); return state; };
  const triesFile = path.join(dir, 'tries.json'), tries = () => { try { const t = JSON.parse(fs.readFileSync(triesFile, 'utf8')); return t.version === found?.version ? t.n : 0; } catch { return 0; } };
  async function download(to) {
    const tmp = to + '.part', r = await open(`${base}/download/v${found.version}/${found.name}`, { ok }), total = +r.headers['content-length'] || 0; let n = 0, shown = 0;
    try {
      const out = fs.createWriteStream(tmp);
      r.on('data', b => { n += b.length; if (n > 5e8) r.destroy(new Error('업데이트 파일이 너무 큽니다.')); const p = total ? Math.floor(n / total * 100) : 0; if (p >= shown + 5) { shown = p; set('downloading', { percent: p }); } });
      await require('node:stream/promises').pipeline(r, out);
      if (hashFile(tmp) !== found.sha) throw new Error('받은 업데이트 파일이 원본과 달라 설치하지 않았습니다.');
      await fsp.rename(tmp, to);
    } catch (e) { await fsp.rm(tmp, { force: true }).catch(() => {}); throw e; }
  }
  async function check() {
    if (!kind) return set('unsupported');
    if (file) return set('ready');
    set('checking');
    const r = await open(`${base}/latest/download/SHA256SUMS.txt`, { ok }); let text = ''; r.setEncoding('utf8'); for await (const s of r) { text += s; if (text.length > 1e5) { r.destroy(); break; } }
    found = parseSums(text, kind);
    if (!found) throw new Error('업데이트 정보를 읽지 못했습니다.');
    if (!newer(found.version, version)) { found = null; await fsp.rm(dir, { recursive: true, force: true }).catch(() => {}); return set('latest'); }
    if (kind === 'portable') return set('available');
    await fsp.mkdir(dir, { recursive: true }); const to = path.join(dir, found.name);
    for (const f of await fsp.readdir(dir)) if (f !== found.name && f !== 'tries.json') await fsp.rm(path.join(dir, f), { force: true });
    if (!fs.existsSync(to) || hashFile(to) !== found.sha) { set('downloading', { percent: 0 }); await download(to); }
    file = to; return set('ready');
  }
  const once = fn => busy ||= fn().catch(e => set('error', { message: ['ENOTFOUND', 'ECONNREFUSED', 'ECONNRESET', 'ETIMEDOUT', 'EAI_AGAIN', 'ENETUNREACH'].includes(e.code) ? '인터넷이나 GitHub에 연결할 수 없습니다.' : e.message })).finally(() => { busy = null; });
  return {
    get state() { return state; },
    check: () => once(check),
    /** 무설치본: 지금 쓰는 파일은 실행 중이라 바꿀 수 없으므로 옆에 새 파일로 받는다 */
    fetchPortable: () => once(async () => { if (kind !== 'portable' || !found) throw new Error('받을 새 버전이 없습니다.'); set('downloading', { percent: 0 }); const to = path.join(beside, found.name); await download(to); return set('saved', { file: to }); }),
    /** 사용자가 '지금 업데이트'를 누름. 창을 닫지 않기로 하면 cancel */
    apply() { if (!file) throw new Error('준비된 업데이트가 없습니다.'); relaunch = asked = true; }, cancel() { relaunch = asked = false; },
    /** 프로그램이 끝날 때 호출. 두 번 실패한 버전은 직접 누를 때만 다시 설치한다 */
    finish(auto) {
      if (!file || (!asked && (!auto || tries() >= 2))) return false;
      if (hashFile(file) !== found.sha) return false;
      fs.writeFileSync(triesFile, JSON.stringify({ version: found.version, n: tries() + 1 })); run(file, relaunch); return true;
    }
  };
}
module.exports = { createUpdater, parseSums, newer, allowed, BASE };

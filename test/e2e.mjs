// 빌드된 ExcelLocal.html을 file://로 열어 실제 조작을 검증한다. (playwright 필요)
import { createRequire } from 'node:module';
import { mkdtemp, readFile, mkdir } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import path from 'node:path';
import assert from 'node:assert/strict';
import ExcelJS from 'exceljs';
let pw; try { pw = await import('playwright'); } catch { pw = createRequire('/')('playwright'); }
const { chromium } = pw.default || pw;
const url = 'file://' + path.resolve('ExcelLocal.html'), shots = process.env.SHOTS; if (shots) await mkdir(shots, { recursive: true });
const br = await chromium.launch(), dir = await mkdtemp(path.join(tmpdir(), 'el-'));
const errors = [], requests = [];
const start = async () => { const p = await br.newPage({ viewport: { width: 1360, height: 820 } }); p.on('pageerror', e => errors.push(e.message)); p.on('console', m => m.type() === 'error' && errors.push(m.text())); p.on('request', r => { if (!/^(file|blob|data):/.test(r.url())) requests.push(r.url()); }); await p.addInitScript(() => { delete window.showSaveFilePicker; }); await p.goto(url); return p; };
const shot = async (p, n) => { const bad = await p.evaluate(() => [...document.querySelectorAll('dialog *')].some(e => [...e.childNodes].some(t => t.nodeType === 3 && /^(null|undefined|NaN|false)$/.test(t.data)))); if (bad) errors.push('빈 값이 글자로 표시됨: ' + n); return shots && p.screenshot({ path: path.join(shots, n + '.png') }); };
const cell = (p, a) => p.evaluate(a => { const m = /([A-Z]+)(\d+)/.exec(a), c = [...m[1]].reduce((n, x) => n * 26 + x.charCodeAt(0) - 64, 0) - 1; return app.sheet.get(m[2] - 1, c)?.v ?? null; }, a);
const go = async (p, a) => { await p.fill('.addr', a); await p.press('.addr', 'Enter'); };
const tool = (p, t) => p.click(`.tools button:has-text("${t}")`);
const save = async p => { const [d] = await Promise.all([p.waitForEvent('download'), p.click('.bar button:text-is("저장")')]); const f = path.join(dir, Date.now() + '.xlsx'); await d.saveAs(f); const w = new ExcelJS.Workbook(); await w.xlsx.load(await readFile(f)); return { w, f, name: d.suggestedFilename() }; };
const cases = {
  async '편집'(p) {
    await p.click('text=새 문서'); await p.keyboard.type('10'); await p.keyboard.press('Enter'); await p.keyboard.type('20'); await p.keyboard.press('Enter'); await p.keyboard.type('=SUM(A1:A2)'); await p.keyboard.press('Enter');
    assert.equal(await cell(p, 'A3'), 30);
    await go(p, 'A1'); await p.keyboard.type('15'); await p.keyboard.press('Tab'); assert.equal(await cell(p, 'A3'), 35);
    await p.keyboard.press('Control+z'); assert.equal(await cell(p, 'A3'), 30); await p.keyboard.press('Control+y'); assert.equal(await cell(p, 'A3'), 35);
    // 한글 조합 입력
    await go(p, 'B1'); const cdp = await p.context().newCDPSession(p); await cdp.send('Input.imeSetComposition', { text: '하', selectionStart: 1, selectionEnd: 1 }); await cdp.send('Input.imeSetComposition', { text: '한', selectionStart: 1, selectionEnd: 1 }); await cdp.send('Input.insertText', { text: '한' }); await p.keyboard.press('Enter'); assert.equal(await cell(p, 'B1'), '한');
    await go(p, 'A1:A3'); await p.keyboard.press('Control+c'); await go(p, 'C1'); await p.keyboard.press('Control+v'); assert.equal(await p.evaluate(() => app.sheet.get(2, 2).f), 'SUM(C1:C2)'); assert.equal(await cell(p, 'C3'), 35);
    await go(p, 'A1:B2'); await p.keyboard.press('Control+b'); await go(p, 'A2'); await p.click('.scroller', { button: 'right', position: { x: 80, y: 60 } }); await p.click('.menu >> text=위에 1행 삽입'); assert.equal(await p.evaluate(() => app.sheet.get(3, 0).f), 'SUM(A1:A3)');
    await p.fill('.fx', '=A1*2'); await p.press('.fx', 'Enter'); assert.equal(await cell(p, 'A2'), 30);
    const { w } = await save(p); assert.equal(w.worksheets[0].getCell('A4').value.result, 65); assert.equal(w.worksheets[0].getCell('A1').font.bold, true);
  },
  async '값 가져오기'(p) {
    await p.click('text=예제로 둘러보기'); await shot(p, '1-grid'); await tool(p, '값 가져오기');
    await p.click('.colpick:has-text("사업자등록번호") input'); await p.click('.colpick:has-text("대표자") input'); await shot(p, '2-lookup'); await p.click('text=매칭 시작');
    await p.waitForSelector('dialog[aria-label="매칭 결과 확인"]'); await p.click('.tabs >> text=전체'); await shot(p, '3-review'); await p.click('text=표에 적용');
    assert.equal(await cell(p, 'E1'), '사업자등록번호'); assert.equal(await cell(p, 'E2'), '000-00-00001'); assert.equal(await cell(p, 'E5'), null); assert.equal(await cell(p, 'F4'), '박다솜'); assert.equal(await cell(p, 'G5'), '없음'); await shot(p, '4-applied');
    const { f } = await save(p); const q = await start(); await q.setInputFiles('input[type=file]', f); await q.waitForSelector('.fileitem'); assert.equal(await cell(q, 'E2'), '000-00-00001'); await q.close();
  },
  async '교차 검증'(p) {
    await p.click('text=예제로 둘러보기'); await tool(p, '교차 검증'); await p.click('label:has-text("법인 표기 무시")'); await shot(p, '5-compare'); await p.click('text=검증 시작');
    await p.waitForSelector('dialog[aria-label="교차 검증 결과"]'); await shot(p, '6-result');
    assert.deepEqual(await p.$$eval('.sum tbody td', l => l.map(x => x.textContent).slice(1)), ['5', '4', '1', '1', '2', '2', '0', '0']);
    assert.match(await p.textContent('dialog'), /표기만 다를 수 있음: 바른농기계/);
    await p.click('text=결과를 새 파일로 만들기'); assert.deepEqual(await p.$$eval('.sheettabs button', l => l.map(x => x.textContent)), ['요약', '상세', '+']);
  },
  async '나머지 도구'(p) {
    await p.click('text=예제로 둘러보기');
    await tool(p, '시트 합치기'); await p.click('dialog >> button:text-is("합치기")'); assert.equal(await cell(p, 'A9'), '예제_업체대장.xlsx');
    await tool(p, '중복 찾기'); await p.click('.checks label:has-text("업체명")'); await p.click('text=비슷한 것도 찾기'); await p.click('dialog footer >> text=중복 찾기'); await p.click('dialog >> text=닫기 >> visible=true').catch(() => {});
    await p.keyboard.press('Escape'); await tool(p, '집계표'); await p.click('dialog footer >> text=/^집계$/'); assert.ok(await p.evaluate(() => app.book.name.startsWith('집계표')));
    await p.click('.fname:has-text("예제_신청현황")'); await go(p, 'C1'); await p.click('text=내림차순'); assert.equal(await cell(p, 'C2'), 20000000);
    await p.click('.bar >> text=필터'); await p.click('.fb >> nth=1'); await p.fill('.fmenu input[type=search]', '김제'); await p.click('.fmenu >> text=적용'); assert.equal(await p.evaluate(() => app.sheet.filterHidden.size), 6); await shot(p, '7-filter');
    await go(p, 'A1'); await tool(p, '데이터 정리'); await p.click('dialog >> text=법인 표기 통일'); await p.click('dialog >> text=/^적용$/'); assert.equal(await cell(p, 'A2'), '다솜바이오(주)');
    await tool(p, '시트 나누기'); await p.selectOption('section select >> nth=0', { label: '지역' }); await p.click('dialog footer >> text=나누기'); assert.equal(await p.$$eval('.sheettabs button', l => l.length), 8);
    await p.keyboard.press('Control+f'); await p.fill('dialog input >> nth=0', '가온'); await shot(p, '8-find');
    await p.click('dialog footer >> text=닫기'); await p.click('text=도움말'); await shot(p, '9-help');
  },
  async '큰 파일과 외부 통신 차단'(p) {
    const w = new ExcelJS.Workbook(), s = w.addWorksheet('큰시트'); s.addRow(['번호', '이름', '금액', '두배']); for (let i = 1; i <= 50000; i++) s.addRow([i, '이름' + i, i * 10, { formula: `C${i + 1}*2`, result: i * 20 }]);
    const f = path.join(dir, 'big.xlsx'); await w.xlsx.writeFile(f); const t = Date.now(); await p.setInputFiles('input[type=file]', f); await p.waitForSelector('.fileitem', { timeout: 60000 }); const t1 = Date.now();
    await go(p, 'C2'); await p.keyboard.type('5'); await p.keyboard.press('Enter'); assert.equal(await cell(p, 'D2'), 10); const t2 = Date.now(); await p.keyboard.press('Control+End'); assert.match(await p.inputValue('.addr'), /D50001/); console.log(`  5만 행: 열기 ${t1 - t}ms, 첫 수정 ${t2 - t1}ms`);
    assert.equal(await p.evaluate(() => fetch('https://example.com').then(() => 'ok', () => 'blocked')), 'blocked'); errors.splice(0, errors.length, ...errors.filter(e => !/example\.com|Content Security|Fetch API/.test(e)));
  }
};
let fail = 0;
await Promise.all(Object.entries(cases).map(async ([n, fn]) => { const p = await start(); p.setDefaultTimeout(15000); try { await fn(p); console.log('통과', n); } catch (e) { fail++; console.log('실패', n, e.message.slice(0, 900)); await shot(p, 'fail-' + n); } }));
if (errors.length) { fail++; console.log('오류', errors.slice(0, 5)); }
if (requests.filter(u => !/example\.com/.test(u)).length) { fail++; console.log('외부 요청', requests); }
await br.close(); process.exit(fail ? 1 : 0);

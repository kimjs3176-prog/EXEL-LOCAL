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
const br = await chromium.launch({ env: { ...process.env, LC_ALL: 'C.UTF-8' } }), dir = await mkdtemp(path.join(tmpdir(), 'el-'));
const errors = [], requests = [];
const start = async () => { const p = await br.newPage({ viewport: { width: 1360, height: 820 } }); p.on('pageerror', e => errors.push(e.message)); p.on('console', m => m.type() === 'error' && errors.push(m.text())); p.on('request', r => { if (!/^(file|blob|data):/.test(r.url())) requests.push(r.url()); }); await p.addInitScript(() => { delete window.showSaveFilePicker; }); await p.goto(url); return p; };
const shot = async (p, n) => { const bad = await p.evaluate(() => [...document.querySelectorAll('dialog *')].some(e => [...e.childNodes].some(t => t.nodeType === 3 && /^(null|undefined|NaN|false)$/.test(t.data)))); if (bad) errors.push('빈 값이 글자로 표시됨: ' + n); return shots && p.screenshot({ path: path.join(shots, n + '.png') }); };
const cell = (p, a) => p.evaluate(a => { const m = /([A-Z]+)(\d+)/.exec(a), c = [...m[1]].reduce((n, x) => n * 26 + x.charCodeAt(0) - 64, 0) - 1; return app.sheet.get(m[2] - 1, c)?.v ?? null; }, a);
const go = async (p, a) => { await p.fill('.addr', a); await p.press('.addr', 'Enter'); };
const tool = (p, t) => p.click(`.tools button:has-text("${t}")`);
const full = p => p.click('text=전체 기능 보기');
const save = async p => { const [d] = await Promise.all([p.waitForEvent('download'), p.click('.bar button:text-is("저장")')]); const f = path.join(dir, Date.now() + '.xlsx'); await d.saveAs(f); const w = new ExcelJS.Workbook(); await w.xlsx.load(await readFile(f)); return { w, f, name: d.suggestedFilename() }; };
const cases = {
  async '편집'(p) {
    await full(p); await p.click('text=새 문서'); await p.keyboard.type('10'); await p.keyboard.press('Enter'); await p.keyboard.type('20'); await p.keyboard.press('Enter'); await p.keyboard.type('=SUM(A1:A2)'); await p.keyboard.press('Enter');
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
    await p.click('text=예제로 둘러보기'); await tool(p, '교차 검증'); await p.click('summary:has-text("세부 설정")'); await p.click('label:has-text("법인 표기 무시")'); await shot(p, '5-compare'); await p.click('text=검증 시작');
    await p.waitForSelector('dialog[aria-label="교차 검증 결과"]'); await shot(p, '6-result');
    assert.deepEqual(await p.$$eval('.sum tbody td', l => l.map(x => x.textContent).slice(1)), ['5', '4', '1', '1', '2', '2', '0', '0']);
    assert.match(await p.textContent('dialog'), /표기만 다를 수 있음: 바른농기계/);
    await p.click('text=결과를 새 파일로 만들기'); assert.deepEqual(await p.$$eval('.sheettabs button', l => l.map(x => x.textContent)), ['요약', '상세', '+']);
  },
  async '나머지 도구'(p) {
    await p.click('text=예제로 둘러보기'); await full(p);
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
  async '간편 화면과 시작 안내'(p) {
    await shot(p, '10-welcome'); assert.equal(await p.locator('.starts button').count(), 6);
    assert.equal(await p.locator('.bar button:visible:has-text("병합")').count(), 0); assert.equal(await p.locator('.tools button:visible').count(), 5);
    await p.click('.starts >> text=다른 파일에서 값 찾아 채우기'); assert.ok(await p.locator('dialog footer button.primary').isDisabled());
    const mk = async (n, rows) => { const w = new ExcelJS.Workbook(), s = w.addWorksheet('자료'); rows.forEach(r => s.addRow(r)); const f = path.join(dir, n); await w.xlsx.writeFile(f); return f; };
    const a = await mk('명단.xlsx', [['업체명', '금액'], ['가온농산', 1], ['누리팜', 2]]), b = await mk('대장.xlsx', [['상호', '전화'], ['(주)누리팜', '02'], ['가온농산', '01']]);
    await p.setInputFiles('input[type=file]', a); await p.waitForSelector('.filebox >> text=명단.xlsx'); assert.ok(await p.locator('dialog footer button.primary').isDisabled());
    await p.setInputFiles('input[type=file]', b); await p.waitForSelector('.filebox >> text=대장.xlsx'); await shot(p, '11-guide'); await p.click('dialog footer >> text=다음');
    await p.waitForSelector('dialog.wide'); await p.click('.colpick:has-text("전화") input'); await shot(p, '12-lookup-simple'); await p.click('text=매칭 시작'); await p.click('text=표에 적용'); assert.equal(await cell(p, 'C2'), '01'); assert.equal(await cell(p, 'C3'), '02');
    await p.keyboard.press('Control+z'); await tool(p, '값 가져오기'); await p.waitForSelector('.note2'); assert.ok(await p.isChecked('.colpick:has-text("전화") input')); await p.click('.note2 button'); assert.ok(!await p.isChecked('.colpick:has-text("전화") input')); await p.keyboard.press('Escape');
    const saved = await p.evaluate(() => JSON.stringify(localStorage)); assert.ok(!/가온|누리팜/.test(saved), '자료 값이 저장되면 안 됨');
    await p.click('.morebtn'); await p.click('.menu >> text=/^중복 찾기/'); await p.waitForSelector('dialog'); await p.keyboard.press('Escape');
    await full(p); await p.reload(); assert.ok(await p.locator('.bar button:has-text("병합")').isVisible()); await p.click('text=간편하게 보기'); assert.equal(await p.locator('.bar button:visible:has-text("병합")').count(), 0);
  },
  async '일괄 계산'(p) {
    await p.click('text=예제로 둘러보기'); await tool(p, '일괄 계산'); await shot(p, '13-batch-first');
    await p.click('.tile:has-text("비중")'); await shot(p, '14-batch'); assert.match(await p.textContent('dialog table'), /%/); await p.click('dialog footer >> text=모든 행에 적용');
    const last = () => p.evaluate(() => { const s = app.sheet, c = s.used().cols - 1; return { h: s.get(0, c)?.v, f: s.get(1, c)?.f, v: s.get(1, c)?.v, c }; });
    let r = await last(); assert.equal(r.h, '비중'); assert.match(r.f, /SUM\(\$C\$2/); await shot(p, '15-batch-done');
    await p.keyboard.press('Control+z'); assert.notEqual((await last()).h, '비중');
    await tool(p, '일괄 계산'); await p.click('dialog .tabs >> text=내 계산식'); await p.click('.tile:has-text("직접 만들기")'); await p.fill('.formula', 'ROUND('); assert.ok(await p.locator('dialog .warn').count() + await p.locator('dialog table').count() >= 1);
    await p.fill('.formula', ''); const heads = await p.$$eval('.chips.click button', l => l.map(x => x.textContent)); await p.click(`.chips.click button:text-is("${heads[2]}")`); await p.keyboard.type('*2'); await shot(p, '16-batch-custom');
    await p.click('text=다음에도 쓰게 저장'); await p.fill('dialog[aria-label="내 계산식으로 저장"] input', '두배'); await p.click('dialog[aria-label="내 계산식으로 저장"] footer >> text=저장'); await p.waitForSelector('.tile:has-text("두배")');
    await p.click('dialog footer >> text=모든 행에 적용'); r = await last(); assert.equal(r.h, '두배'); assert.equal(r.v, await cell(p, 'C2') * 2);
    await tool(p, '일괄 계산'); await p.click('.tile:has-text("반올림")'); await p.selectOption('[aria-label="결과 위치"]', { index: 3 }); await p.click('dialog footer >> text=모든 행에 적용'); assert.match(await p.textContent('.toast'), /값으로/); assert.equal(await p.evaluate(() => app.sheet.get(1, 2).f), undefined);
  },
  async '여러 시트 일괄 적용'(p) {
    const w = new ExcelJS.Workbook(); for (const n of ['1월', '2월', '메모']) { const s = w.addWorksheet(n); s.addRow(n === '메모' ? ['내용', '비고'] : ['품목', '수량', '단가']); s.addRow(n === '메모' ? ['a', 'b'] : ['가', 2, 100]); s.addRow(n === '메모' ? ['c', 'd'] : ['나', 3, 200]); }
    const f = path.join(dir, 'multi.xlsx'); await w.xlsx.writeFile(f); await p.setInputFiles('input[type=file]', f); await p.waitForSelector('.fileitem');
    await tool(p, '일괄 계산'); await p.click('.tile:has-text("두 열 계산")'); await p.click('summary:has-text("다른 시트")'); for (const n of ['2월', '메모']) await p.click(`.checks.col label:has-text("${n}")`); await shot(p, '17-multi'); await p.click('dialog footer >> text=모든 행에 적용');
    assert.match(await p.textContent('.toast'), /2개 시트, 4행.*건너뜀: 메모/); assert.deepEqual(await p.evaluate(() => app.book.sheets.map(s => s.get(2, 3)?.v ?? null)), [600, 600, null]);
    const { w: o } = await save(p); assert.equal(o.getWorksheet('2월').getCell('D3').formula, 'IF(OR(B3="",C3=""),"",B3*C3)');
    await p.keyboard.press('Control+z'); assert.deepEqual(await p.evaluate(() => app.book.sheets.map(s => s.used().cols)), [3, 3, 2]);
  },
  async '자료 점검'(p) {
    const w = new ExcelJS.Workbook(), s = w.addWorksheet('자료'); [['사번', '금액', '이름'], [1, 10, '가'], [2, '20', '나'], [2, 30, '다'], [4, '없음', null]].forEach(r => s.addRow(r)); const f = path.join(dir, 'check.xlsx'); await w.xlsx.writeFile(f);
    await p.click('.starts >> text=잘못된 자료 찾기'); await p.setInputFiles('input[type=file]', f); await p.click('dialog footer >> text=다음'); await p.waitForSelector('dialog table.click'); await shot(p, '18-inspect');
    await p.click('dialog table.click tr:has-text("번호 중복")'); assert.equal(await p.inputValue('.addr'), 'A3');
    await p.click('.morebtn'); await p.click('.menu >> text=자료 점검'); await p.click('text=노란색으로 표시'); assert.ok(await p.evaluate(() => app.sheet.get(2, 0).s.fill && app.sheet.get(2, 0).v === 2));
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

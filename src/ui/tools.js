// 업무 도구 대화상자
import { h, fill, dialog, toast, fmt } from './dom.js';
import { readTable, detectHeader, findHeader } from '../core/table.js';
import { suggestKey, match, pickValue, compare, mergeTables, duplicates, aggregate, cleanCells, splitTable, CLEANERS, AGG_NAME, Cancelled, keyText, fmtOnly } from '../core/tools.js';
import { KEY_OPTS } from '../core/text.js';
import { colName, addr } from '../core/refs.js';
import { display, plain } from '../core/value.js';
import { RECIPES, buildFormula, preview, applyBatch, resultFormat } from '../core/batch.js';
import { inspect, KINDS } from '../core/inspect.js';
import { FUNCTIONS } from '../core/formula.js';
import { store, recall, remember } from './store.js';
import { Book } from '../core/model.js';
import { saveXlsx, zipFiles } from '../core/io.js';

const YELLOW = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2B3' } }, HEAD = { font: { bold: true }, fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCE9E4' } } };
const STAT = { same: '일치', auto: '유사 확정', review: '확인 필요', manual: '직접 확정', none: '없음', empty: '기준값 빈칸' };
const opts = (list, val) => list.map(([v, t]) => h('option', { value: v, selected: String(v) === String(val) }, t));
const select = (list, val, on, label) => h('select', { 'aria-label': label, onchange: e => on(e.target.value) }, opts(list, val));
const check = (label, val, on, tip) => h('label.check', { title: tip }, h('input', { type: 'checkbox', checked: val, onchange: e => on(e.target.checked) }), label);
const headed = rows => { rows[0] = rows[0].map(c => ({ ...c, s: HEAD })); return rows; };
/** 처음에는 접어 두는 세부 설정. 전체 화면 모드에서는 펼쳐 보인다 */
const more = (title, ...kids) => h('details.more', { open: !store.get('simple', true) }, h('summary', title), kids);
const section = (title, ...kids) => h('section', h('h3', title), kids);

const oldNote = reset => h('p.note2', '지난번에 같은 양식에서 쓴 설정을 불러왔습니다.', h('button.link', { onclick: reset }, '처음부터 다시 설정'));
const nameOf = (t, c) => t.headers.find(x => x.c === c)?.name;

export class Tools {
  constructor(app) { this.app = app; }
  sheets() { return this.app.books.flatMap(b => b.sheets.map(s => ({ b, s }))); }
  /** 표 하나 고르기. get()은 readTable 결과 */
  picker(title, init, onchange) {
    const st = { sheet: init, header: detectHeader(init), count: 1, fill: true, skipTotal: true }, el = h('div.picker');
    const read = () => { st.table = readTable(st.sheet, st); };
    const paint = () => {
      const t = st.table;
      fill(el, 
        h('label.field', h('span', title), h('select', { onchange: e => { st.sheet = this.sheets().find(x => x.s.id === +e.target.value).s; st.header = detectHeader(st.sheet); st.count = 1; up(); } },
          this.app.books.map(b => h('optgroup', { label: b.name }, b.sheets.map(s => h('option', { value: s.id, selected: s === st.sheet }, s.name + (this.app.books.length > 1 ? ` — ${b.name}` : ''))))))),
        h('div.inline', h('b', `자료 ${fmt(t.rows.length)}행`), h('span.hint', `머리글은 ${st.header + 1}행${st.count > 1 ? `부터 ${st.count}줄` : ''}${st.skipTotal && t.totals ? ` · 합계 ${t.totals}행 제외` : ''}`)),
        h('details.more', { open: st.open, ontoggle: e => { st.open = e.target.open; } }, h('summary', '머리글 위치가 다른가요?'), h('div.inline', '머리글', h('input.num', { type: 'number', min: 1, value: st.header + 1, 'aria-label': title + ' 머리글 행', onchange: e => { st.header = Math.max(0, (+e.target.value || 1) - 1); up(); } }), '행부터',
          h('input.num', { type: 'number', min: 1, max: 5, value: st.count, 'aria-label': title + ' 머리글 줄 수', onchange: e => { st.count = Math.min(5, Math.max(1, +e.target.value || 1)); up(); } }), '줄',
          st.sheet.merges.length ? check('병합된 칸을 같은 값으로 채워 읽기', st.fill, v => { st.fill = v; up(); }) : null,
          t.totals ? check(`합계·소계로 보이는 ${t.totals}행 제외`, st.skipTotal, v => { st.skipTotal = v; up(); }) : null)),
        h('div.chips', t.headers.slice(0, 14).map(x => h('span', x.name)), t.headers.length > 14 ? h('span', `외 ${t.headers.length - 14}개`) : null));
    };
    const up = () => { read(); paint(); onchange(); };
    read(); paint();
    return { el, st, get table() { return st.table; }, get label() { const x = st.sheet; return `${x.book.name} / ${x.name}`; } };
  }
  second(not) { const l = this.sheets().map(x => x.s); return l.find(s => s.book !== not.book) || l.find(s => s !== not) || not; }
  keyOptions(o, zero = true) {
    return h('div.checks', check('띄어쓰기 무시', o.space, v => o.space = v), check('하이픈·기호 무시', o.symbol, v => o.symbol = v, '123-45-67890과 1234567890을 같게 봅니다'), check('영문 대소문자 무시', o.case, v => o.case = v),
      check('법인 표기 무시', o.corp, v => o.corp = v, '㈜, 주식회사, 농업회사법인 등을 빼고 비교합니다'), zero ? check('앞자리 0 무시', o.zero, v => o.zero = v, '00123과 123을 같게 봅니다') : null);
  }
  /** 긴 작업 실행: 진행률과 취소 버튼 */
  async run(d, actions, fn) {
    const bar = h('progress', { max: 1, value: 0 }), t = h('span', '처리 중…'); let stop = false;
    d.setActions([['취소', () => { stop = true; }]]);
    d.el.querySelector('footer').prepend(h('div.prog', bar, t));
    const inputs = d.body; inputs.inert = true;
    const tick = p => { bar.value = p; t.textContent = `처리 중… ${Math.round(p * 100)}%`; return new Promise(r => setTimeout(() => r(!stop && d.el.isConnected))); };
    try { await tick(0); return await fn(tick); } catch (e) { if (e instanceof Cancelled) toast('작업을 취소했습니다'); else { console.error(e); toast('처리하지 못했습니다: ' + e.message, 'error'); } return null; } finally { inputs.inert = false; d.setActions(actions); }
  }
  result(name, sheets) { const b = new Book(name + '.xlsx'); for (const [n, rows, w] of sheets) { const s = b.addSheet(n, rows); s.freeze = { r: 1, c: 0 }; s.colW = w || []; } b.dirty = true; this.app.addBook(b); this.app.grid.autofit(b.sheets[0].colW.length ? [] : b.sheets[0].rows[0].map((_, i) => i)); for (const s of b.sheets.slice(1)) if (!s.colW.length) s.colW = (s.rows[0] || []).map(() => 130); return b; }

  /* ===== 값 가져오기 ===== */
  lookup() {
    const cur = this.app.sheet, st = { pairs: [], cols: [], key: { ...KEY_OPTS }, auto: 90, review: 70, how: 'first', info: true };
    const body = h('div'), A = this.picker('값을 채울 표', cur, () => reset()), B = this.picker('값을 찾아올 표', this.second(cur), () => reset()), map = h('div');
    const reset = () => {
      const k = suggestKey(A.table, B.table);
      st.pairs = [{ a: k?.a, b: k?.b, mode: k?.exact ? 'exact' : 'fuzzy' }];
      st.cols = []; st.old = false;
      const m = recall('lookup', A.table, B.table), id = (t, n) => t.headers.find(x => x.name === n)?.c;
      if (m) { st.old = true; st.pairs = m.pairs.map(p => ({ a: id(A.table, p.a), b: id(B.table, p.b), mode: p.mode })); st.cols = m.cols.map(c => ({ b: id(B.table, c.b), to: c.to == null ? 'new' : id(A.table, c.to) })); Object.assign(st, { key: { ...m.key }, auto: m.auto, review: m.review, how: m.how, info: m.info }); }
      paint();
    };
    const paint = () => {
      const a = A.table.headers.map(x => [x.c, x.name]), b = B.table.headers.map(x => [x.c, x.name]);
      fill(map, st.old ? oldNote(() => { st.old = false; const k = suggestKey(A.table, B.table); st.pairs = [{ a: k?.a, b: k?.b, mode: k?.exact ? 'exact' : 'fuzzy' }]; st.cols = []; paint(); }) : null,
        section('1. 무엇이 같으면 같은 자료인가요?',
          st.pairs.map((p, i) => h('div.pair', select(a, p.a, v => p.a = +v, '대상 열'), h('span', '='), select(b, p.b, v => p.b = +v, '참조 열'), select([['exact', '똑같아야 함'], ['fuzzy', '비슷해도 됨']], p.mode, v => { p.mode = v; paint(); }, '비교 방식'), st.pairs.length > 1 ? h('button.x', { 'aria-label': '조건 삭제', onclick: () => { st.pairs.splice(i, 1); paint(); } }, '×') : null)),
          h('button.link', { onclick: () => { st.pairs.push({ a: a[Math.min(1, a.length - 1)][0], b: b[Math.min(1, b.length - 1)][0], mode: 'exact' }); paint(); } }, '+ 조건 추가 (동명이인은 지역·생년월일 등을 함께 지정)'),
          more('세부 설정', this.keyOptions(st.key),
          st.pairs.some(p => p.mode === 'fuzzy') ? h('div.inline', '유사도', h('input.num', { type: 'number', min: 50, max: 100, value: st.auto, 'aria-label': '자동 확정 기준', onchange: e => st.auto = +e.target.value }), '% 이상은 자동 확정,', h('input.num', { type: 'number', min: 30, max: 100, value: st.review, 'aria-label': '확인 기준', onchange: e => st.review = +e.target.value }), '% 이상은 직접 확인') : null)),
        section('2. 어떤 값을 가져올까요?',
          h('div.cols', B.table.headers.map(x => { const c = st.cols.find(y => y.b === x.c); return h('div.colpick' + (c ? '.on' : ''), check(x.name, !!c, v => { v ? st.cols.push({ b: x.c, to: 'new' }) : st.cols.splice(st.cols.indexOf(c), 1); paint(); }), c ? select([['new', '→ 새 열로 추가'], ...a.map(([v, t]) => [v, `→ '${t}' 열의 빈칸 채우기`])], c.to, v => c.to = v === 'new' ? v : +v, '넣을 위치') : null); })),
          more('세부 설정', h('div.inline', '같은 자료가 여러 행이면', select([['first', '첫 번째 값'], ['sum', '숫자 합계'], ['join', '모두 쉼표로 연결']], st.how, v => st.how = v, '중복 처리')),
          h('div.checks', check("'매칭 결과'·'유사도'·'찾은 이름' 열도 추가", st.info, v => st.info = v)))));
    };
    reset(); body.append(h('div.two', A.el, B.el), map);
    const go = async () => {
      if (!st.cols.length) return toast('가져올 열을 하나 이상 선택하세요', 'error');
      if (A.st.sheet === B.st.sheet) return toast('서로 다른 시트를 선택하세요', 'error');
      if (st.review > st.auto) return toast('직접 확인 기준은 자동 확정 기준보다 낮아야 합니다', 'error');
      const m = await this.run(d, acts, t => match(A.table, B.table, st.pairs, { key: st.key, auto: st.auto / 100, review: st.review / 100 }, t));
      if (m) { remember('lookup', { pairs: st.pairs.map(p => ({ a: nameOf(A.table, p.a), b: nameOf(B.table, p.b), mode: p.mode })), cols: st.cols.map(c => ({ b: nameOf(B.table, c.b), to: c.to === 'new' ? null : nameOf(A.table, c.to) })), key: st.key, auto: st.auto, review: st.review, how: st.how, info: st.info }, A.table, B.table); d.close(); this.lookupReview(A, B, st, m); }
    };
    const acts = [['취소', c => c()], ['매칭 시작', go, 'primary']];
    const d = dialog('값 가져오기 — 다른 표에서 같은 자료를 찾아 채우기', body, acts, { wide: true });
  }
  lookupReview(A, B, st, m) {
    const ta = A.table, tb = B.table, ca = st.pairs.map(p => p.a), cb = st.pairs.map(p => p.b);
    const count = k => m.rows.filter(r => r.status === k).length;
    let tab = count('review') ? 'review' : 'all', page = 0; const body = h('div');
    const paint = () => {
      const dup = m.rows.filter(r => r.pick != null && r.dup > 1).length, list = tab === 'all' ? m.rows : tab === 'dup' ? m.rows.filter(r => r.pick != null && r.dup > 1) : m.rows.filter(r => r.status === tab), N = 100, pages = Math.max(1, Math.ceil(list.length / N)); page = Math.min(page, pages - 1);
      const tb1 = (k, t, n) => n || k === 'all' ? h('button' + (tab === k ? '.on' : ''), { onclick: () => { tab = k; page = 0; paint(); } }, `${t} ${fmt(n)}`) : null;
      fill(body, h('div.tabs', tb1('all', '전체', m.rows.length), ['same', 'auto', 'review', 'manual', 'none', 'empty'].map(k => tb1(k, STAT[k], count(k))), tb1('dup', '참조 중복', dup)),
        tab === 'review' ? h('p.hint', '비슷한 후보가 있지만 확신할 수 없는 자료입니다. 맞는 후보를 고르면 확정되고, 그대로 두면 값을 넣지 않습니다.', h('button.link', { onclick: () => { for (const r of m.rows) if (r.status === 'review') { r.pick = r.cands[0].i; r.status = 'manual'; r.dup = m.rowsOf(r.pick).length; } tab = 'manual'; paint(); } }, '모두 1순위로 확정')) : tab === 'dup' ? h('p.hint', "참조 표에 같은 자료가 여러 행 있습니다. '" + { first: '첫 번째 값', sum: '숫자 합계', join: '모두 연결' }[st.how] + "' 방식으로 가져옵니다.") : null,
        h('div.tablewrap', h('table', h('thead', h('tr', ['행', '채울 표의 자료', '결과', '유사도', '찾은 자료', ...st.cols.map(c => tb.headers.find(x => x.c === c.b).name)].map(x => h('th', x)))),
          h('tbody', list.slice(page * N, page * N + N).map(r => h('tr', h('td.n', r.r + 1), h('td', keyText(ta, r.r, ca)), h('td', h('span.tag.' + r.status, STAT[r.status])), h('td.n', r.pick != null || r.cands.length ? Math.round((r.cands.find(c => c.i === r.pick) || r.cands[0])?.score * 100) + '%' : ''),
            h('td', r.status === 'same' || !r.cands.length ? (r.pick != null ? keyText(tb, tb.rows[r.pick], cb) + (r.dup > 1 ? ` (${r.dup}행)` : '') : '—') :
              select([['', '선택 안 함'], ...r.cands.map(c => [c.i, `${keyText(tb, tb.rows[c.i], cb)} · ${Math.round(c.score * 100)}%`])], r.pick ?? '', v => { r.pick = v === '' ? null : +v; r.status = v === '' ? 'review' : 'manual'; r.dup = r.pick == null ? 0 : m.rowsOf(r.pick).length; paint(); }, '후보 선택')),
            st.cols.map(c => h('td', r.pick != null ? display(pickValue(tb, m.rowsOf(r.pick), c.b, st.how)) : ''))))))),
        pages > 1 ? h('div.pager', h('button', { disabled: !page, onclick: () => { page--; paint(); } }, '이전'), `${page + 1} / ${pages}`, h('button', { disabled: page + 1 >= pages, onclick: () => { page++; paint(); } }, '다음')) : null);
    };
    paint();
    dialog('매칭 결과 확인', body, [['닫기', c => c()], ['표에 적용', c => {
      const s = A.st.sheet, b = s.book, ch = [], end = s.used().cols; let col = end, skipped = 0;
      const put = (r, k, cell) => ch.push({ s, r, c: k, cell }), hr = ta.header + ta.count - 1, hs = s.get(ta.header, ta.headers[ta.headers.length - 1].c)?.s;
      for (const x of st.cols) {
        const to = x.to === 'new' ? col++ : x.to;
        if (x.to === 'new') put(hr, to, { v: tb.headers.find(y => y.c === x.b).name, s: hs });
        for (const r of m.rows) if (r.pick != null) { const old = s.get(r.r, to); if (x.to !== 'new' && old && (old.v != null && old.v !== '' || old.f != null)) { skipped++; continue; } const v = pickValue(tb, m.rowsOf(r.pick), x.b, st.how); if (v) put(r.r, to, old?.s ? { v: v.v, s: { ...old.s, ...(v.s || {}) } } : v); }
      }
      if (st.info) { ['매칭 결과', '유사도', '찾은 이름'].forEach((t, i) => put(hr, col + i, { v: t, s: hs })); for (const r of m.rows) { put(r.r, col, { v: STAT[r.status] }); if (r.pick != null) { put(r.r, col + 1, { v: r.cands.find(q => q.i === r.pick)?.score ?? 1, s: { numFmt: '0%' } }); put(r.r, col + 2, { v: keyText(tb, tb.rows[r.pick], cb) }); } } }
      b.edit('값 가져오기', ch); c(); this.app.show(b, s); this.app.grid.autofit(Array.from({ length: s.used().cols - end }, (_, i) => end + i)); this.app.grid.reveal(ta.header, end); this.app.grid.draw();
      toast(`${fmt(m.rows.filter(r => r.pick != null).length)}행에 값을 가져왔습니다${skipped ? ` (이미 값이 있는 ${fmt(skipped)}칸은 그대로 둠)` : ''}. Ctrl+Z로 되돌릴 수 있습니다`);
    }, 'primary']], { wide: true });
  }

  /* ===== 교차 검증 ===== */
  compare() {
    const cur = this.app.sheet, st = { others: [], key: { ...KEY_OPTS }, tol: 0, zeroBlank: false, sumDup: false, mark: true };
    const A = this.picker('기준 표', cur, () => { st.others.forEach(init); paint(); }), list = h('div');
    const init = o => {
      const common = A.table.headers.map(x => [x, findHeader(o.p.table.headers, x.name)]).filter(x => x[1]);
      const k = suggestKey(A.table, o.p.table);
      o.keys = [{ a: k?.a, b: k?.b }];
      o.vals = common.filter(([x, y]) => x.c !== k?.a && y.c !== k?.b).map(([x, y]) => ({ a: x.c, b: y.c }));
      const m = !o.fresh && recall('compare', A.table, o.p.table), ix = l => l.map(p => ({ a: A.table.headers.find(x => x.name === p.a)?.c, b: o.p.table.headers.find(x => x.name === p.b)?.c }));
      o.old = !!m; if (m) { o.keys = ix(m.keys); o.vals = ix(m.vals); }
    };
    const add = sheet => { const o = {}; o.p = this.picker('비교할 표', sheet, () => { init(o); paint(); }); init(o); st.others.push(o); paint(); };
    const paint = () => {
      const a = A.table.headers.map(x => [x.c, x.name]);
      fill(list, ...st.others.map((o, i) => {
        const b = o.p.table.headers.map(x => [x.c, x.name]);
        const rows = (arr, min) => arr.map((p, j) => h('div.pair', select(a, p.a, v => p.a = +v, '기준 열'), h('span', '='), select(b, p.b, v => p.b = +v, '비교 열'), arr.length > min ? h('button.x', { 'aria-label': '삭제', onclick: () => { arr.splice(j, 1); paint(); } }, '×') : null));
        return h('div.card', st.others.length > 1 ? h('button.x.rm', { 'aria-label': '비교 표 삭제', onclick: () => { st.others.splice(i, 1); paint(); } }, '×') : null, o.p.el, o.old ? oldNote(() => { o.fresh = true; init(o); paint(); }) : null,
          h('div.two', h('div', h('h4', '같은 자료를 찾는 열'), rows(o.keys, 1), h('button.link', { onclick: () => { o.keys.push({ a: a[0][0], b: b[0][0] }); paint(); } }, '+ 열 추가')),
            h('div', h('h4', '값이 같은지 확인할 열'), o.vals.length ? rows(o.vals, 0) : h('p.hint', '선택한 열이 없으면 있고 없음만 확인합니다.'), h('button.link', { onclick: () => { o.vals.push({ a: a[Math.min(1, a.length - 1)][0], b: b[Math.min(1, b.length - 1)][0] }); paint(); } }, '+ 열 추가'))));
      }), h('button.link', { onclick: () => add(this.second(A.st.sheet)) }, '+ 비교할 표 추가 (여러 파일을 한 번에 대조)'));
    };
    const others = this.sheets().map(x => x.s).filter(s => s.book !== cur.book); add(others[0] || this.second(cur));
    const used = new Set([others[0]?.book]); for (const s of others) if (!used.has(s.book)) { used.add(s.book); add(s); }
    const body = h('div', A.el, list, more('세부 설정 (띄어쓰기·법인 표기·허용 오차 등)', this.keyOptions(st.key), h('div.inline', '숫자 차이', h('input.num', { type: 'number', min: 0, step: 'any', value: 0, 'aria-label': '허용 오차', onchange: e => st.tol = Math.abs(+e.target.value) || 0 }), '까지는 같은 값으로 봄'),
      h('div.checks', check('빈칸과 0을 같게', false, v => st.zeroBlank = v), check('같은 자료가 여러 행이면 숫자를 합산해 비교', false, v => st.sumDup = v), check('다른 칸을 원본 표에 노란색으로 표시', true, v => st.mark = v))));
    const go = async () => {
      if (st.others.some(o => o.p.st.sheet === A.st.sheet)) return toast('기준 표와 다른 시트를 선택하세요', 'error');
      const r = await this.run(d, acts, t => compare(A.table, st.others.map(o => ({ t: o.p.table, label: o.p.label, keys: o.keys, vals: o.vals })), { key: st.key, tol: st.tol, zeroBlank: st.zeroBlank, sumDup: st.sumDup }, t));
      if (r) { for (const o of st.others) { const n = l => l.map(p => ({ a: nameOf(A.table, p.a), b: nameOf(o.p.table, p.b) })); remember('compare', { keys: n(o.keys), vals: n(o.vals) }, A.table, o.p.table); } d.close(); this.compareResult(A, st, r); }
    };
    const acts = [['취소', c => c()], ['검증 시작', go, 'primary']], d = dialog('교차 검증 — 여러 표의 자료가 서로 맞는지 대조하기', body, acts, { wide: true });
  }
  compareResult(A, st, { recs, stats }) {
    const name = (t, c) => t.headers.find(x => x.c === c)?.name ?? colName(c), T = { diff: '값 다름', onlyA: '기준에만 있음', onlyB: '비교에만 있음', dup: '중복', empty: '기준값 빈칸' };
    const sum = [['비교한 표', '양쪽에 있음', '모두 일치', '값 다른 자료', '값 다른 칸', '기준에만 있음', '비교에만 있음', '중복 자료', '기준값 빈칸 행'], ...stats.map(s => [s.label, s.both, s.same, s.diff, s.cells, s.onlyA, s.onlyB, s.dup, s.empty])];
    const desc = r => r.type === 'dup' ? `기준 ${r.na}행 · 비교 ${r.nb}행` : r.type === 'empty' ? (r.side === 'a' ? '기준 표' : '비교 표') : r.near ? `표기만 다를 수 있음: ${r.near.text} (${Math.round(r.near.score * 100)}%)` : '';
    const rows = recs.map(r => { const o = st.others[r.src]; return [r.label, T[r.type], r.key, r.type === 'diff' ? name(A.table, r.ca) + (name(A.table, r.ca) !== name(o.p.table, r.cb) ? ` ↔ ${name(o.p.table, r.cb)}` : '') : '', r.va, r.vb, r.delta, r.a != null ? r.a + 1 : null, r.b != null ? r.b + 1 : null, desc(r)]; });
    const cols = ['비교한 표', '구분', '자료', '항목', '기준 값', '비교 값', '차이', '기준 행', '비교 행', '참고'];
    const goto = r => { const s = r.a != null ? A.st.sheet : st.others[r.src].p.st.sheet; d.close(); this.app.show(s.book, s); this.app.grid.select(r.a ?? r.b, (r.a != null ? r.ca : r.cb) ?? 0); };
    let tab = 'all'; const box = h('div');
    const paint = () => {
      const ix = recs.map((r, i) => i).filter(i => tab === 'all' || recs[i].type === tab);
      fill(box, h('div.tabs', ['all', ...Object.keys(T)].map(k => { const n = k === 'all' ? recs.length : recs.filter(r => r.type === k).length; return n || k === 'all' ? h('button' + (k === tab ? '.on' : ''), { onclick: () => { tab = k; paint(); } }, `${T[k] || '전체'} ${fmt(n)}`) : null; })),
        ix.length ? h('div.tablewrap', h('table.click', h('thead', h('tr', cols.slice(stats.length > 1 ? 0 : 1).map(c => h('th', c)))), h('tbody', ix.slice(0, 500).map(i => h('tr', { tabIndex: 0, onclick: () => goto(recs[i]), onkeydown: e => e.key === 'Enter' && goto(recs[i]) }, rows[i].slice(stats.length > 1 ? 0 : 1).map((c, j) => h('td' + (typeof c === 'number' ? '.n' : ''), c?.v !== undefined ? display(c) : typeof c === 'number' ? fmt(c) : c ?? ''))))))) : h('p.ok', '다른 점이 없습니다. 모든 자료가 일치합니다.'),
        ix.length > 500 ? h('p.hint', `처음 500건만 보여 줍니다. 전체 ${fmt(ix.length)}건은 결과 파일로 확인하세요.`) : null);
    };
    paint();
    if (st.mark) {
      const by = new Map(), mk = (s, r, c) => { if (r == null || c == null) return; if (!by.has(s)) by.set(s, new Map()); by.get(s).set(r + ':' + c, [r, c]); };
      for (const r of recs) if (r.type === 'diff') { mk(A.st.sheet, r.a, r.ca); mk(st.others[r.src].p.st.sheet, r.b, r.cb); }
      const books = new Map(); for (const [s, m] of by) { if (!books.has(s.book)) books.set(s.book, []); for (const [r, c] of m.values()) { const x = s.get(r, c) || { v: null }; books.get(s.book).push({ s, r, c, cell: { ...x, s: { ...x.s, fill: YELLOW } } }); } }
      for (const [b, l] of books) b.edit('차이 표시', l);
      this.app.refresh();
    }
    const d = dialog('교차 검증 결과', h('div', h('div.tablewrap.sum', h('table', h('thead', h('tr', sum[0].map(x => h('th', x)))), h('tbody', stats.map((s, i) => h('tr', sum[i + 1].map((x, j) => h('td' + (j ? '.n' : ''), j ? fmt(x) : x))))))), recs.length ? h('p.hint', '행을 누르면 원본의 해당 칸으로 이동합니다.') : null, box), [['닫기', c => c()], ['결과를 새 파일로 만들기', c => {
      const cell = x => x == null || x === '' ? undefined : x?.v !== undefined ? { v: x.v, s: fmtOnly(x) } : { v: x };
      this.result('교차검증 결과', [['요약', headed(sum.map(r => r.map(cell)))], ['상세', headed([cols, ...rows].map(r => r.map(cell)))]]); c();
    }, 'primary']], { wide: true });
  }

  /* ===== 시트 합치기 ===== */
  merge() {
    const all = this.sheets().map(x => ({ ...x, on: x.s.used().rows > 0, header: detectHeader(x.s) })); let source = true;
    const body = h('div', h('p.hint', '머리글 이름이 같은 열끼리 맞춰 한 시트로 모읍니다. 열 순서가 달라도 됩니다.'), h('div.tablewrap', h('table', h('thead', h('tr', ['', '파일', '시트', '머리글 행', '행 수'].map(x => h('th', x)))), h('tbody', all.map(x => h('tr', h('td', h('input', { type: 'checkbox', checked: x.on, 'aria-label': x.s.name + ' 포함', onchange: e => x.on = e.target.checked })), h('td', x.b.name), h('td', x.s.name), h('td', h('input.num', { type: 'number', min: 1, value: x.header + 1, 'aria-label': '머리글 행', onchange: e => x.header = Math.max(0, e.target.value - 1) })), h('td.n', fmt(x.s.used().rows))))))), h('div.checks', check('원본 파일·시트 이름 열 추가', true, v => source = v)));
    dialog('시트 합치기', body, [['취소', c => c()], ['합치기', c => {
      const l = all.filter(x => x.on); if (l.length < 2) return toast('시트를 두 개 이상 선택하세요', 'error');
      const list = l.map(x => ({ t: readTable(x.s, { header: x.header }), book: x.b.name, sheet: x.s.name })), rows = mergeTables(list, { source }), tot = list.reduce((a, x) => a + x.t.totals, 0);
      c(); this.result('합친 자료', [['합친 자료', headed(rows)]]); toast(`${l.length}개 시트, ${fmt(rows.length - 1)}행을 합쳤습니다${tot ? ` (합계·소계로 보이는 ${tot}행 제외)` : ''}`);
    }, 'primary']], { wide: true });
  }

  /* ===== 중복 찾기 ===== */
  dedupe() {
    const st = { cols: new Set(), key: { ...KEY_OPTS }, fuzzy: false, min: 85 }, box = h('div');
    const paint = () => fill(box, section('같은지 비교할 열', h('div.checks', P.table.headers.map(x => check(x.name, st.cols.has(x.c), v => v ? st.cols.add(x.c) : st.cols.delete(x.c))))), section('비교 방법', more('세부 설정', this.keyOptions(st.key)), h('div.checks', check('비슷한 것도 찾기 (오타·표기 차이)', st.fuzzy, v => { st.fuzzy = v; paint(); })), st.fuzzy ? h('div.inline', '유사도', h('input.num', { type: 'number', min: 50, max: 100, value: st.min, 'aria-label': '유사도', onchange: e => st.min = +e.target.value }), '% 이상') : null));
    const P = this.picker('검사할 표', this.app.sheet, () => { st.cols.clear(); paint(); }); paint();
    const go = async () => {
      if (!st.cols.size) return toast('비교할 열을 선택하세요', 'error');
      const cols = [...st.cols], g = await this.run(d, acts, t => duplicates(P.table, cols, { key: st.key, fuzzy: st.fuzzy, min: st.min / 100 }, t));
      if (!g) return;
      d.close(); if (!g.length) return toast('중복된 자료가 없습니다');
      const t = P.table, s = P.st.sheet, extra = g.reduce((a, x) => a + x.rows.length - 1, 0), drop = new Set(); g.forEach(x => x.rows.slice(1).forEach(r => { if (!st.fuzzy || r.score === 1) drop.add(r.r); }));
      const heads = t.headers, cnt = h('b', fmt(drop.size));
      dialog('중복 결과', h('div', h('p.msg', `${fmt(g.length)}개 묶음에서 중복 ${fmt(extra)}행을 찾았습니다. 삭제할 행으로 `, cnt, '행이 선택되어 있습니다.', st.fuzzy ? ' 표기가 다른 행은 직접 확인하고 선택하세요.' : ''), h('div.tablewrap', h('table', h('thead', h('tr', ['삭제', '묶음', '행', '유사도', ...heads.map(x => x.name)].map(x => h('th', x)))), h('tbody', g.slice(0, 300).flatMap((x, i) => x.rows.map((r, j) => h('tr' + (j ? '' : '.first'), h('td', h('input', { type: 'checkbox', checked: drop.has(r.r), 'aria-label': `${r.r + 1}행 삭제`, onchange: e => { e.target.checked ? drop.add(r.r) : drop.delete(r.r); cnt.textContent = fmt(drop.size); } })), h('td.n', i + 1), h('td.n', r.r + 1), h('td.n', Math.round(r.score * 100) + '%'), heads.map(y => h('td', display(t.cell(r.r, y.c)))))))))), g.length > 300 ? h('p.hint', `처음 300개 묶음만 보여 줍니다. 나머지도 삭제 대상에 포함됩니다.`) : null),
        [['닫기', c => c()], ['노란색으로 표시', c => { s.book.edit('중복 표시', g.flatMap(x => x.rows.flatMap(r => cols.map(k => { const y = s.get(r.r, k) || { v: null }; return { s, r: r.r, c: k, cell: { ...y, s: { ...y.s, fill: YELLOW } } }; })))); c(); this.app.show(s.book, s); }],
          ['목록을 새 파일로', c => { c(); this.result('중복 목록', [['중복 목록', headed([['묶음', '행', '유사도', ...heads.map(x => x.name)].map(v => ({ v })), ...g.flatMap((x, i) => x.rows.map(r => [{ v: i + 1 }, { v: r.r + 1 }, { v: r.score, s: { numFmt: '0%' } }, ...heads.map(y => { const q = t.cell(r.r, y.c); return q?.v != null ? { v: q.v, s: fmtOnly(q) } : undefined; })]))])]]); }],
          ['선택한 행 삭제', c => { if (!drop.size) return toast('삭제할 행을 선택하세요', 'error'); s.book.remove(s, 'r', [...drop]); c(); this.app.show(s.book, s); toast(`${fmt(drop.size)}행을 삭제했습니다. Ctrl+Z로 되돌릴 수 있습니다`); }, 'primary']], { wide: true });
    };
    const acts = [['취소', c => c()], ['중복 찾기', go, 'primary']], d = dialog('중복 찾기', h('div', P.el, box), acts, { wide: true });
  }

  /* ===== 집계 ===== */
  aggregate() {
    let by = [], vals = []; const box = h('div');
    const reset = () => { const t = P.table, num = t.headers.filter(x => t.rows.slice(0, 50).some(r => typeof t.cell(r, x.c)?.v === 'number') && !/번호|코드|일자|날짜|연도/.test(x.name)); by = [(t.headers.find(x => !num.includes(x)) || t.headers[0])?.c]; vals = num.slice(0, 1).map(x => ({ c: x.c, fn: 'sum' })); paint(); };
    const paint = () => { const l = P.table.headers.map(x => [x.c, x.name]); fill(box, section('묶을 기준', by.map((c, i) => h('div.pair', select(l, c, v => by[i] = +v, '기준 열'), by.length > 1 ? h('button.x', { 'aria-label': '삭제', onclick: () => { by.splice(i, 1); paint(); } }, '×') : null)), h('button.link', { onclick: () => { by.push(l[0][0]); paint(); } }, '+ 기준 추가')),
      section('계산할 값', vals.map((x, i) => h('div.pair', select(l, x.c, v => x.c = +v, '값 열'), select(Object.entries(AGG_NAME), x.fn, v => x.fn = v, '계산 방법'), h('button.x', { 'aria-label': '삭제', onclick: () => { vals.splice(i, 1); paint(); } }, '×'))), h('button.link', { onclick: () => { vals.push({ c: l[l.length - 1][0], fn: 'sum' }); paint(); } }, '+ 값 추가'))); };
    const P = this.picker('집계할 표', this.app.sheet, () => reset()); reset();
    dialog('집계표 만들기', h('div', P.el, box), [['취소', c => c()], ['집계', c => { const r = aggregate(P.table, by, vals); c(); this.result('집계표', [['집계', headed(r.rows)]]); toast(`${fmt(r.groups)}개 항목으로 집계했습니다${r.bad ? `. 숫자가 아닌 값 ${fmt(r.bad)}개는 계산에서 빠졌습니다` : ''}`, r.bad ? 'error' : ''); }, 'primary']], { wide: true });
  }

  /* ===== 데이터 정리 ===== */
  clean() {
    const g = this.app.grid, s = this.app.sheet, ops = new Set(['trim']), u = s.used(), c2 = Math.min(g.sel.c2, u.cols - 1), coords = []; const single = g.sel.r1 === g.sel.r2 && g.sel.c1 === c2;
    const rs = single ? readTable(s).rows.filter(r => !s.rowHidden(r)) : g.rows(); for (const r of rs) if (r < u.rows) for (let c = g.sel.c1; c <= c2; c++) coords.push([r, c]);
    const pv = h('div'); let ch = [];
    const paint = () => { ch = cleanCells(s, coords, Object.keys(CLEANERS).filter(k => ops.has(k))); fill(pv, h('p.msg', h('b', fmt(ch.length)), '칸이 바뀝니다'), ch.length ? h('div.tablewrap', h('table', h('thead', h('tr', ['위치', '지금', '바뀐 뒤'].map(x => h('th', x)))), h('tbody', ch.slice(0, 50).map(x => h('tr', h('td', addr(x.r, x.c)), h('td', h('code', plain(s.get(x.r, x.c)))), h('td', h('code', display(x.cell)))))))) : ''); };
    paint();
    dialog('데이터 정리', h('div', h('p.hint', single ? `${colName(g.sel.c1)}열의 자료 ${fmt(coords.length)}칸이 대상입니다. 일부만 정리하려면 먼저 범위를 선택하세요.` : `선택한 ${fmt(coords.length)}칸이 대상입니다.`), h('div.checks.col', Object.entries(CLEANERS).map(([k, [t]]) => check(t, ops.has(k), v => { v ? ops.add(k) : ops.delete(k); paint(); }))), pv), [['취소', c => c()], ['적용', c => { if (!ch.length) return toast('바뀌는 칸이 없습니다', 'error'); g.apply('데이터 정리', ch); c(); toast(`${fmt(ch.length)}칸을 정리했습니다`); }, 'primary']], { wide: true });
  }

  /* ===== 시트 나누기 ===== */
  split() {
    let col, how = 'sheets'; const box = h('div');
    const paint = () => { const l = P.table.headers.map(x => [x.c, x.name]); if (!l.some(x => x[0] === col)) col = l[0]?.[0]; const n = splitTable(P.table, col).length; fill(box, section('나누는 기준', h('div.pair', select(l, col, v => { col = +v; paint(); }, '기준 열'), h('b', `${fmt(n)}개로 나뉩니다`))), section('결과', h('div.pair', select([['sheets', '한 파일 안에 시트로'], ['files', '각각 엑셀 파일로 (ZIP 저장)']], how, v => how = v, '결과 형태')))); };
    const P = this.picker('나눌 표', this.app.sheet, () => paint()); paint();
    dialog('시트 나누기', h('div', P.el, box), [['취소', c => c()], ['나누기', async c => {
      const parts = splitTable(P.table, col); if (parts.length > 300) return toast(`${fmt(parts.length)}개는 너무 많습니다. 300개 이하로 나뉘는 열을 고르세요`, 'error');
      c(); const w = P.table.headers.map(x => P.st.sheet.colW[x.c] || 110);
      if (how === 'sheets') { this.result('나눈 자료', parts.map(p => [p.name, headed(p.rows), w])); return; }
      const files = [], seen = new Set(); for (const p of parts) { const b = new Book('x'), s = b.addSheet(p.name, headed(p.rows)); s.colW = w; let n = p.name.replace(/[\\/:*?"<>|\x00-\x1f]/g, '_').replace(/[. ]+$/, '').slice(0, 80) || '_', k = 2; const n0 = n; while (seen.has(n.toLowerCase())) n = `${n0} (${k++})`; seen.add(n.toLowerCase()); files.push([n + '.xlsx', await saveXlsx(b)]); }
      await this.app.saveBlob('나눈 자료.zip', await zipFiles(files), 'application/zip');
    }, 'primary']], { wide: true });
  }

  /* ===== 일괄 계산 ===== */
  batch() {
    const cats = ['숫자', '글자', '날짜', '조건', '내 계산식'], st = { cat: '숫자', id: null, v: {}, blank: true, to: '', name: null, asValue: false, custom: '', also: new Set() };
    const list = h('div'), form = h('div'), pv = h('div'), saved = () => store.get('formulas', []);
    const T = () => P.table, find = () => RECIPES.find(r => r.id === st.id), names = () => T().headers.map(x => [x.name, x.name]);
    const src = () => st.id === 'custom' ? st.custom : find() ? buildFormula(find(), st.v, st.blank) : '';
    const autoName = () => st.id === 'custom' ? (st.label || '계산 결과') : find()?.name(st.v) || '계산 결과', nf = () => find()?.nf || null;
    const guess = r => { // 열 종류에 맞는 첫 열을 미리 골라 둔다
      const t = T(), rows = t.rows.slice(0, 40), kind = x => { const v = rows.map(q => t.cell(q, x.c)).filter(c => c?.v != null); return !v.length ? '' : v.every(c => typeof c.v === 'number') ? (/[ymd]/i.test(v[0].s?.numFmt || '') ? '날짜' : '숫자') : v.every(c => typeof c.v === 'string' && /^(19|20)\d\d[-./]/.test(c.v)) ? '날짜' : '글자'; };
      const fit = t.headers.filter(x => !/번호|코드|연번|순번/.test(x.name) || r.cat === '글자').filter(x => kind(x) === (r.cat === '조건' ? (r.id === 'gsum' ? '글자' : '숫자') : r.cat)), nums = t.headers.filter(x => kind(x) === '숫자'), pool = fit.length ? fit : t.headers; let i = 0; st.v = {};
      for (const a of r.a) st.v[a.k] = a.type === 'cols' ? (r.cat === '숫자' ? pool.map(x => x.name) : []) : a.type === 'col' ? (r.id === 'gsum' && a.k === 'b' ? nums[0] || pool[0] : pool[i++ % pool.length])?.name : a.def;
    };
    const choose = (id, f) => { st.id = id; st.name = null; st.label = null; if (id === 'custom') { st.custom = f?.f ?? st.custom; st.label = f?.name; } else guess(find()); paint(); setTimeout(() => form.scrollIntoView({ block: 'nearest' })); };
    const paintList = () => {
      const mine = saved(), tile = (t, d, on, fn, del) => h('div.tile' + (on ? '.on' : ''), h('button', { type: 'button', 'aria-pressed': String(on), onclick: fn }, h('b', t), h('small', d)), del && h('button.x', { 'aria-label': t + ' 삭제', onclick: del }, '×'));
      fill(list, h('div.tabs', cats.map(k => h('button' + (st.cat === k ? '.on' : ''), { onclick: () => { st.cat = k; paintList(); } }, k))),
        h('div.tiles', st.cat === '내 계산식' ? [tile('직접 만들기', '열 이름으로 식 쓰기', st.id === 'custom' && !st.label, () => choose('custom', { f: '' })), mine.map((m, i) => tile(m.name, m.f, st.id === 'custom' && st.label === m.name, () => choose('custom', m), () => { mine.splice(i, 1); store.set('formulas', mine); paintList(); }))] : RECIPES.filter(r => r.cat === st.cat).map(r => tile(r.t, r.d, st.id === r.id, () => choose(r.id)))));
    };
    const input = a => {
      const set = v => { st.v[a.k] = v; paintOut(); };
      if (a.type === 'cols') return h('div.field', h('span', a.label), h('div.checks', T().headers.map(x => check(x.name, st.v[a.k].includes(x.name), v => set(T().headers.map(y => y.name).filter(n => n === x.name ? v : st.v[a.k].includes(n)))))));
      return h('label.field', h('span', a.label), a.type === 'col' ? select(names(), st.v[a.k], set, a.label) : a.type === 'select' ? select(a.list, st.v[a.k], set, a.label) : h('input', { type: a.type === 'num' ? 'number' : 'text', step: 'any', value: st.v[a.k], 'aria-label': a.label, oninput: e => set(e.target.value) }));
    };
    const same = () => this.sheets().map(x => x.s).filter(s => s !== P.st.sheet && s.used().rows > 1);
    const paintForm = () => {
      if (!st.id) { fill(form, h('p.hint', '위에서 할 계산을 고르세요. 고르면 결과를 미리 보여 줍니다.')); return; }
      const custom = st.id === 'custom'; let area;
      if (custom) {
        area = h('textarea.formula', { value: st.custom, rows: 2, spellcheck: false, placeholder: '예: [수량]*[단가]   또는   IF([점수]>=60,"합격","불합격")', 'aria-label': '계산식', oninput: e => { st.custom = e.target.value; paintOut(); } });
        const put = t => { area.setRangeText(t, area.selectionStart, area.selectionEnd, 'end'); st.custom = area.value; area.focus(); paintOut(); };
        fill(form, section('2. 계산식', area, h('div.chips.click', T().headers.map(x => h('button', { type: 'button', onclick: () => put(`[${x.name}]`) }, x.name))), more('쓰는 방법과 함수', h('p.hint', '[열이름]은 그 행의 값, [열이름:전체]는 열 전체입니다. 예: [금액]/SUM([금액:전체])'), h('p.hint', FUNCTIONS.join(', '))),
          h('button.link', { onclick: () => { const i = h('input', { type: 'text', value: st.label || '' }); const q = dialog('내 계산식으로 저장', h('label.field', h('span', '이름'), i), [['취소', c => c()], ['저장', c => { const n = i.value.trim(); if (!n || !st.custom.trim()) return toast('이름과 계산식을 입력하세요', 'error'); store.set('formulas', [{ name: n, f: st.custom }, ...saved().filter(x => x.name !== n)]); st.label = n; c(); paintList(); toast(`'${n}'을(를) 저장했습니다`); }, 'primary']]); i.focus(); return q; } }, '다음에도 쓰게 저장')), pv, out);
      } else fill(form, section(`2. ${find().t}`, h('div.args', find().a.map(input))), pv, out);
    };
    const out = h('div');
    const paintOut = () => {
      const cols = T().headers.map(x => [x.c, `'${x.name}' 열에 덮어쓰기`]), others = same();
      fill(out, section('3. 결과를 넣을 곳', h('div.pair', select([['', '새 열 추가'], ...cols], st.to, v => { st.to = v; paintOut(); }, '결과 위치'), st.to === '' ? h('input', { type: 'text', value: st.name ?? autoName(), 'aria-label': '새 열 이름', oninput: e => st.name = e.target.value }) : null),
        more('세부 설정', h('div.checks', check('수식 대신 계산된 값만 넣기', st.asValue, v => { st.asValue = v; }, '나중에 원본 열을 지우거나 바꿔도 결과가 그대로 남습니다'), st.id !== 'custom' && find().blank ? check('빈칸인 행은 결과도 비워 두기', st.blank, v => { st.blank = v; paintPv(); }) : null)),
        others.length ? more(`다른 시트·파일에도 똑같이 적용 (${others.length}개 중 선택)`, h('p.hint', '계산에 쓰는 열 이름이 같은 시트에만 적용됩니다.'), h('div.checks.col', others.map(s => check(`${s.name} — ${s.book.name}`, st.also.has(s), v => v ? st.also.add(s) : st.also.delete(s))))) : null));
      paintPv();
    };
    const paintPv = () => {
      if (!st.id) { fill(pv); return; }
      try {
        if (!src().trim()) { fill(pv); return; }
        const ops = find(); if (ops?.a.some(a => a.type === 'cols' && !st.v[a.k].length)) throw new Error('열을 하나 이상 고르세요');
        const r = preview(T(), src(), T().rows.slice(0, 3)), f = resultFormat(T(), r.refs, nf()), used = T().headers.filter(x => r.refs.has(x.c)).slice(0, 5);
        fill(pv, section('미리 보기', h('div.tablewrap', h('table', h('thead', h('tr', h('th', '행'), used.map(x => h('th', x.name)), h('th', '계산 결과'))), h('tbody', r.list.map(x => h('tr', h('td.n', x.r + 1), used.map(y => h('td', display(T().cell(x.r, y.c)))), h('td', { title: '=' + x.f }, h('b', x.v === undefined ? '엑셀에서 계산' : display({ v: x.v, s: f && typeof x.v === 'number' ? { numFmt: f } : undefined }))))))) ), r.why ? h('p.hint', `${r.why}: 이 프로그램이 계산하지 못하는 함수입니다. 수식은 들어가며 엑셀에서 열면 계산됩니다.`) : null));
      } catch (e) { fill(pv, h('p.warn', e.message)); }
    };
    const paint = () => { paintList(); paintForm(); if (st.id) paintOut(); else fill(pv); };
    const P = this.picker('계산할 표', this.app.sheet, () => { st.to = ''; st.also.clear(); if (st.id && st.id !== 'custom') guess(find()); paint(); });
    const go = c => {
      if (!st.id) return toast('할 계산을 고르세요', 'error');
      const f = src(), done = [], skip = []; let rows = 0, errors = 0, forced = false, first = null;
      try {
        if (find()?.a.some(a => a.type === 'cols' && !st.v[a.k].length)) throw new Error('열을 하나 이상 고르세요');
        const to = st.to === '' ? null : +st.to, toName = to == null ? null : nameOf(T(), to);
        for (const t of [T(), ...[...st.also].map(s => readTable(s))]) {
          const main = t === T(); let k = to;
          if (!main && to != null) { k = t.headers.find(x => x.name === toName)?.c; if (k == null) { skip.push(t.sheet.name); continue; } }
          try { const r = applyBatch(t, f, { to: k, name: (st.name ?? autoName()) || '계산 결과', nf: nf(), asValue: st.asValue }); done.push({ s: t.sheet, r }); rows += r.rows; errors += r.errors; forced ||= r.forced; if (main) first = r; } catch (e) { if (main) throw e; skip.push(t.sheet.name); }
        }
      } catch (e) { return toast(e.message, 'error'); }
      const by = new Map(); for (const { s, r } of done) by.set(s.book, [...(by.get(s.book) || []), ...r.changes]);
      for (const [b, l] of by) b.edit('일괄 계산', l);
      for (const { s, r } of done) if (st.to === '') s.colW[r.target] = Math.max(s.colW[r.target] || 0, 110);
      c(); const s = P.st.sheet; this.app.show(s.book, s); this.app.grid.reveal(T().header, first.target); this.app.grid.draw(); this.app.changed();
      toast(`${done.length > 1 ? `${done.length}개 시트, ` : ''}${fmt(rows)}행을 계산했습니다${forced ? ' (같은 열에 덮어써서 값으로 넣음)' : ''}${errors ? `. 오류가 난 ${fmt(errors)}칸을 확인하세요` : ''}${skip.length ? `. 열 이름이 달라 건너뜀: ${skip.slice(0, 3).join(', ')}${skip.length > 3 ? ` 외 ${skip.length - 3}개` : ''}` : ''}`, errors || skip.length ? 'error' : '');
    };
    dialog('일괄 계산 — 모든 행에 같은 계산 적용하기', h('div', P.el, section('1. 어떤 계산을 할까요?', list), form), [['취소', c => c()], ['모든 행에 적용', go, 'primary']], { wide: true });
    paint();
  }

  /* ===== 자료 점검 ===== */
  inspect() {
    const box = h('div'); let found = [];
    const paint = () => {
      found = inspect(P.table);
      const go = x => { d.close(); this.app.show(P.st.sheet.book, P.st.sheet); this.app.grid.select(x.rows[0], x.c); };
      fill(box, found.length ? [h('p.msg', '확인이 필요한 항목입니다. 누르면 첫 번째 칸으로 이동합니다. 자료를 고치지는 않습니다.'), h('div.tablewrap', h('table.click', h('thead', h('tr', ['점검 내용', '열', '칸 수', '예', '위치'].map(x => h('th', x)))), h('tbody', found.map(x => h('tr', { tabIndex: 0, onclick: () => go(x), onkeydown: e => e.key === 'Enter' && go(x) }, h('td', h('span.tag.' + (['error', 'biz', 'mixed', 'date', 'email'].includes(x.kind) ? 'none' : 'review'), KINDS[x.kind])), h('td', x.name), h('td.n', fmt(x.rows.length)), h('td', plain(P.table.cell(x.rows[0], x.c)) || '(빈칸)'), h('td', x.rows.slice(0, 6).map(r => addr(r, x.c)).join(', ') + (x.rows.length > 6 ? ' …' : '')))))))] : h('p.ok', '이상한 곳을 찾지 못했습니다.'));
    };
    const P = this.picker('점검할 표', this.app.sheet, () => paint());
    const d = dialog('자료 점검', h('div', P.el, box), [['닫기', c => c()], ['노란색으로 표시', c => {
      if (!found.length) return toast('표시할 칸이 없습니다', 'error');
      const s = P.st.sheet, m = new Map(); for (const x of found) for (const r of x.rows) m.set(r + ':' + x.c, [r, x.c]);
      s.book.edit('점검 표시', [...m.values()].map(([r, k]) => { const y = s.get(r, k) || { v: null }; return { s, r, c: k, cell: { ...y, s: { ...y.s, fill: YELLOW } } }; })); c(); this.app.show(s.book, s); toast(`${fmt(m.size)}칸을 표시했습니다`);
    }, 'primary']], { wide: true });
    paint();
  }

  /* ===== 시작 안내 ===== */
  guide(kind) {
    const G = { lookup: ['다른 파일에서 값 찾아 채우기', 2, ['값을 채울 파일과 값이 들어 있는 파일을 엽니다.', '같은 자료인지 비교할 열은 자동으로 골라 드립니다.', '애매한 것만 직접 확인하면 끝납니다.']], compare: ['두 파일이 맞는지 비교하기', 2, ['비교할 파일을 두 개 이상 엽니다.', '다른 칸, 한쪽에만 있는 자료, 중복을 찾아 줍니다.']], merge: ['여러 파일을 하나로 합치기', 2, ['합칠 파일을 모두 엽니다.', '열 순서가 달라도 이름이 같은 열끼리 맞춥니다.']], batch: ['모든 행에 한 번에 계산하기', 1, ['계산할 파일을 엽니다.', '할 계산을 고르면 미리 보고 적용할 수 있습니다.']], inspect: ['잘못된 자료 찾기', 1, ['점검할 파일을 엽니다.', '오류, 빈칸, 중복, 형식이 다른 값을 찾아 줍니다.']] }[kind];
    const [title, need, steps] = G, box = h('div');
    const ready = () => this.sheets().filter(x => x.s.used().rows > 1).length >= need;
    const next = c => { c(); this.app.show(this.app.books[0], this.app.books[0].sheets[0]); this[kind](); };
    const paint = () => { fill(box, h('ol.steps', steps.map(x => h('li', x))), h('div.filebox', this.app.books.length ? this.app.books.map((b, i) => h('p', h('b', b.name), h('span.hint', kind === 'lookup' ? [' 값을 채울 파일', ' 값을 찾아올 파일'][i] || '' : ''))) : h('p.hint', '아직 연 파일이 없습니다. 끌어다 놓아도 됩니다.'), h('button', { onclick: () => this.app.pick() }, this.app.books.length ? '파일 더 열기' : '파일 열기'))); d?.setActions([['취소', c => c()], [ready() ? '다음' : `파일을 ${need > 1 ? `${need}개 이상 ` : ''}열어 주세요`, next, 'primary', !ready()]]); };
    let d = null; this.app.onbooks = paint;
    d = dialog(title, box, [], { onclose: () => { this.app.onbooks = null; } }); paint();
  }
}

// 실행: node test/logic.test.mjs   (의존성 없음 — vendor 의 SheetJS 만 씀)
// 실제 ERP 재고 파일은 아직 받지 않았습니다(기획서 10장 ①). 여기서는 작은 가상 표와 가상 샘플(240품목)로 검사합니다.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
const require = createRequire(import.meta.url);
const L = require('../js/logic.js');
const Sample = require('../js/sample-data.js');
const XLSX = require('../vendor/xlsx.full.min.js');
const E = require('../js/ai-endpoint.js');

let passed = 0;
function test(name, fn) {
  try { fn(); passed++; console.log('  ok  ' + name); }
  catch (e) { console.error('  FAIL ' + name + '\n       ' + e.message); process.exitCode = 1; }
}
const near = (a, b, eps = 1e-6) => assert.ok(Math.abs(a - b) < eps, a + ' ≠ ' + b);

// ERP 에서 내려받은 모양: 제목 · 조회 조건 · 빈 줄 · 머리 · 자료 · 합계
const ERP = [
  ['재고 현황 조회'], ['조회 기준 2026-10-31 18:00'], [],
  ['재고번호', '창고', '저장위치', '자재코드', '자재내역', '단위', '자재유형', '자재타입', '재고수량(EA)', '단가', '재고금액'],
  ['S-001', '부품창고', 'A-01-1', 'M001', '유압 밸브', 'EA', '유압부품', '부자재', '100', '1,000', 100000],
  ['S-002', '부품창고', 'A-02-1', 'M002', 'O-링', 'EA', '실·패킹', '부자재', 50, null, 25000],          // 단가 빈칸 → 금액 ÷ 수량
  ['S-003', '부품창고', 'B-01-1', 'M003', '볼트', 'EA', '볼트·너트', '부자재', null, 10, null],           // 수량 빈칸 → 0
  ['S-004', '제품창고', 'A-01-1', 'M004', '유압 실린더', 'EA', '완제품', '제품', 10, 500000, 5000000],
  ['S-005', '제품창고', 'A-01-2', 'M005', '반제품', 'EA', '반제품', '반제품', '열개', 1000, 0],           // 수량 못 읽음 → 건너뜀
  [null, '제품창고', 'A-01-3', null, '번호 없음', 'EA', '완제품', '제품', 1, 1, 1],                       // 열쇠 없음 → 건너뜀
  [],
  ['합계', null, null, null, null, null, null, null, 160, null, 5125000]
];
const parsed = () => L.parseErp(ERP);
const session = (mode) => L.makeSession({ id: 'ST-TEST', title: '테스트 실사', baseAt: '2026-10-31T18:00', sourceFile: 'erp.xlsx', unitMode: mode || 'wh', now: '2026-10-31T18:10:00' });
function dbWith(records, extra) {
  const p = parsed();
  return Object.assign(L.restoreDb({ session: session(), items: p.items, assign: { 부품창고: '김', 제품창고: '이' }, records: records || [] }), extra || {});
}
const rec = (no, qty, by, at, reason, rid) => ({ rid: rid || (no + by + at), no, qty, by, at, reason: reason || '', note: '', src: '테스트' });

console.log('열 찾기 · ERP 읽기');
test('제목·조회 조건 아래 머리행을 찾고 12개 항목 중 있는 열을 모두 연결(단위 괄호 무시)', () => {
  const d = L.detectColumns(ERP);
  assert.equal(d.headerRow, 3);
  assert.deepEqual(d.missing, []);
  const want = { no: 0, wh: 1, loc: 2, code: 3, name: 4, unit: 5, mtype: 6, mkind: 7, sys: 8, price: 9, amt: 10 };
  Object.keys(want).forEach(k => assert.equal(d.map[k], want[k], k));
});
test('열 이름이 달라도 찾음 — 자재/자재설명/기본단위/현재고/이동평균단가/로케이션/창고코드', () => {
  assert.equal(L.matchField('자재'), 'code');
  assert.equal(L.matchField('자재 설명'), 'name');
  assert.equal(L.matchField('현재고'), 'sys');
  assert.equal(L.matchField('장부 수량(EA)'), 'sys');
  assert.equal(L.matchField('이동평균단가'), 'price');
  assert.equal(L.matchField('로케이션'), 'loc');
  assert.equal(L.matchField('창고 코드'), 'wh');
  assert.equal(L.matchField('실사 수량'), 'cnt');
  assert.equal(L.matchField('확인 일시'), 'at');
});
test('필수 열(재고번호·자재코드 / 창고 / 수량)이 없으면 알리고, 열 연결(덮어쓰기)로 고칠 수 있음', () => {
  const aoa = [['번호', '보관처', '재고수량'], ['A1', '창고1', 3]];
  const d = L.detectColumns(aoa);
  assert.ok(d.missing.length > 0);
  const d2 = L.detectColumns(aoa, { no: 0, wh: 1 });
  assert.deepEqual(d2.missing, []);
  const p = L.parseErp(aoa, { overrides: { no: 0, wh: 1 } });
  assert.equal(p.items.length, 1);
  assert.equal(p.items[0].wh, '창고1');
});
test('합계 줄·빈 줄 빼고, 수량 빈칸 0, 못 읽은 수량·열쇠 없는 줄은 건너뜀(이유 남김)', () => {
  const p = parsed();
  assert.equal(p.items.length, 4);
  assert.equal(p.summary, 1);
  assert.equal(p.blankQty, 1);
  assert.equal(p.skipped.length, 2);
  assert.ok(p.skipped.some(x => /숫자/.test(x.why)) && p.skipped.some(x => /빈칸/.test(x.why)));
});
test('단가가 없으면 금액 ÷ 수량, 금액이 없으면 수량 × 단가, 「1,000」 같은 쉼표 숫자', () => {
  const p = parsed();
  const by = Object.fromEntries(p.items.map(x => [x.no, x]));
  assert.equal(by['S-001'].price, 1000);
  assert.equal(by['S-002'].price, 500);
  assert.equal(by['S-003'].sys, 0);
  assert.equal(by['S-003'].amt, 0);
});
test('재고번호 열이 없으면 「자재코드@창고/위치」를 열쇠로, 같은 열쇠는 수량·금액을 합침', () => {
  const aoa = [['자재코드', '창고', '저장위치', '재고수량', '단가'], ['M1', 'W1', 'A', 10, 100], ['M1', 'W1', 'A', 5, 100], ['M1', 'W1', 'B', 1, 100]];
  const p = L.parseErp(aoa);
  assert.ok(p.generatedKey);
  assert.equal(p.items.length, 2);
  assert.equal(p.items[0].no, 'M1@W1/A');
  assert.equal(p.items[0].sys, 15);
  assert.equal(p.items[0].amt, 1500);
  assert.equal(p.merged, 1);
});

console.log('작업지시 · 배정');
test('기준 일자·시각이 없으면 작업지시를 만들지 않음(인벤토리 01 의 빠진 항목)', () => {
  assert.throws(() => L.makeSession({ baseAt: '' }), /기준 일자·시각/);
  assert.throws(() => L.makeSession({ baseAt: '2026-10-31' }), /기준 일자·시각/);
  const s = L.makeSession({ baseAt: '2026-10-31T18:00' });
  assert.equal(s.baseAt, '2026-10-31T18:00:00');
  assert.match(s.id, /^ST-202610311800-/);
  assert.equal(s.title, '2026-10 정기 재고실사');
});
test('배정 단위 — 창고별 / 창고·구역별(저장위치 앞자리)', () => {
  const p = parsed();
  assert.deepEqual(L.unitsOf(p.items, 'wh').map(u => u.key + ':' + u.items), ['부품창고:3', '제품창고:1']);
  assert.deepEqual(L.unitsOf(p.items, 'zone').map(u => u.key + ':' + u.items), ['부품창고 / A:2', '부품창고 / B:1', '제품창고 / A:1']);
  assert.equal(L.zoneOf('2F_R12'), '2F');
  assert.equal(L.zoneOf(''), '(위치 없음)');
});
test('자동 배정 — 모든 단위에 담당자, 품목 수가 고르게(가장 큰 단위 하나보다 더 벌어지지 않음)', () => {
  const b = Sample.build(), items = L.parseErp(b.erpAoa).items;
  const units = L.unitsOf(items, 'zone');
  const a = L.autoAssign(units, ['갑', '을', '병']);
  assert.equal(Object.keys(a).length, units.length);
  const load = {}; units.forEach(u => { load[a[u.key]] = (load[a[u.key]] || 0) + u.items; });
  const v = Object.values(load), maxUnit = Math.max(...units.map(u => u.items));
  assert.equal(v.length, 3);
  assert.ok(Math.max(...v) - Math.min(...v) <= maxUnit, JSON.stringify(load));
});
test('작업지시서 엑셀(지시정보 + 전체 + 담당자별)을 실제 xlsx 로 쓰고 다시 읽으면 회차·기준 시각·품목·배정이 같음', () => {
  const p = parsed(), s = session('zone');
  const assign = { '부품창고 / A': '김', '부품창고 / B': '박', '제품창고 / A': '이' };
  const sheets = L.orderSheets(s, p.items, assign);
  assert.deepEqual(sheets.map(x => x.name), ['지시정보', '작업지시서', '김', '박', '이']);
  const wb = XLSX.utils.book_new();
  sheets.forEach(x => XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(x.aoa), x.name));
  const back = XLSX.read(XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }), { type: 'buffer', cellDates: true });
  const sh = back.SheetNames.map(n => ({ name: n, aoa: XLSX.utils.sheet_to_json(back.Sheets[n], { header: 1, raw: true, defval: null }) }));
  const w = L.parseOrderWorkbook(sh, { fileName: '작업지시서.xlsx' });
  assert.equal(w.error, undefined);
  assert.equal(w.session.id, 'ST-TEST');
  assert.equal(w.session.baseAt, '2026-10-31T18:00:00');
  assert.equal(w.session.unitMode, 'zone');
  assert.deepEqual(w.items.map(x => x.no), ['S-001', 'S-002', 'S-003', 'S-004']);
  assert.deepEqual(w.assign, assign);
  assert.equal(w.records.length, 0, '아직 실사수량이 빈칸');
});
test('지시정보 시트가 없으면 작업지시서로 받지 않음', () => {
  assert.match(L.parseOrderWorkbook([{ name: 'Sheet1', aoa: ERP }]).error, /지시정보/);
});

console.log('현장 입력');
test('수량이 같으면 사유 없이 저장, 다르면 사유가 꼭 필요, 「기타」는 특이사항 필요', () => {
  const it = parsed().items[0]; // 시스템 100
  assert.ok(L.validateCount({ qty: '100', by: '김' }, it).ok);
  const v = L.validateCount({ qty: 97, by: '김' }, it);
  assert.ok(!v.ok); assert.match(v.errors.reason, /사유/);
  assert.ok(!L.validateCount({ qty: 97, by: '김', reason: '기타' }, it).ok);
  const ok = L.validateCount({ qty: 97, by: '김', reason: '입출고 누락', note: '불출 미처리', dev: 'd1' }, it, { sessionId: 'ST-TEST' });
  assert.ok(ok.ok); assert.equal(ok.diff, -3);
  assert.equal(ok.record.by, '김'); assert.equal(ok.record.sessionId, 'ST-TEST');
  assert.match(ok.record.at, /^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d$/, '확인 시각 자동');
  assert.match(ok.record.rid, /^d1-/);
});
test('수량 빈칸·음수·글자, 작성자 없음은 막음', () => {
  const it = parsed().items[0];
  assert.ok(L.validateCount({ qty: '', by: '김' }, it).errors.qty);
  assert.ok(L.validateCount({ qty: -1, by: '김' }, it).errors.qty);
  assert.ok(L.validateCount({ qty: '열', by: '김' }, it).errors.qty);
  assert.ok(L.validateCount({ qty: 100 }, it).errors.by);
});
test('목록에 없는 자재 — 창고·이름이 있어야 하고, 재고번호는 NEW-…, 시스템 0 으로 차이에 들어감', () => {
  assert.ok(!L.validateCount({ qty: 3, by: '김', reason: '기타', note: '잔재', extra: { name: '잔재' } }, null).ok);
  const v = L.validateCount({ qty: 3, by: '김', reason: '기타', note: '잔재', extra: { name: '절단 잔재', wh: '부품창고', loc: 'C-1' } }, null);
  assert.ok(v.ok); assert.match(v.record.no, /^NEW-/);
  const rows = L.varianceRows(dbWith([v.record]));
  const r = rows.find(x => x.extra);
  assert.equal(r.sys, 0); assert.equal(r.diff, 3); assert.ok(r.over, '목록에 없던 자재는 늘 확인 대상');
});
test('사유 글자 맞추기 — 별칭·부분 일치, 모르는 글은 「기타」', () => {
  assert.equal(L.matchReason('입고 누락'), '입출고 누락');
  assert.equal(L.matchReason('위치이동'), '위치 이동·분산');
  assert.equal(L.matchReason('라벨 오류'), '라벨·식별 오류');
  assert.equal(L.matchReason('파손'), '파손·폐기 미반영');
  assert.equal(L.matchReason('재실사'), '조사 오류');
  assert.equal(L.matchReason('모름'), '기타');
  assert.equal(L.matchReason(''), '');
});
test('종이 기록을 옮긴 엑셀 — 실사수량 빈 줄은 안 센 것, 확인자 없으면 담당자, 사유 빈 차이는 경고', () => {
  const p = parsed(), s = session();
  const sheets = L.orderSheets(s, p.items, { 부품창고: '김', 제품창고: '이' });
  const main = sheets[1].aoa; // [머리, S-001, S-002, S-003, S-004] (창고 → 위치 순)
  main[1][11] = 100;                       // S-001 일치
  main[2][11] = 48; main[2][12] = '위치이동'; main[2][14] = '박'; main[2][15] = '2026-11-01 09:30';
  main[4][11] = 9;                         // S-004 차이인데 사유 없음
  const r = L.parseCountSheet(main, { sessionId: s.id, fileName: '종이.xlsx', items: p.items });
  assert.equal(r.records.length, 3); assert.equal(r.blank, 1);
  const by = Object.fromEntries(r.records.map(x => [x.no, x]));
  assert.equal(by['S-001'].by, '김', '확인자 빈칸 → 배정 담당자');
  assert.equal(by['S-002'].reason, '위치 이동·분산');
  assert.equal(by['S-002'].at, '2026-11-01T09:30:00');
  assert.ok(r.warnings.some(w => /사유가 빈/.test(w)));
  const rows = L.varianceRows(dbWith(r.records));
  assert.equal(rows.find(x => x.no === 'S-004').reason, L.NO_REASON);
});

console.log('결과 파일 · 합치기 · 충돌');
test('같은 기록(rid)은 두 번 넣어도 한 번 — 사진 빠진 사본이 사진 있는 기록을 덮지 않음', () => {
  const a = [rec('S-001', 100, '김', '2026-11-01T09:00:00', '', 'r1')];
  const withPhoto = Object.assign({}, a[0], { photo: 'data:image/jpeg;base64,xx' });
  let m = L.mergeRecords([withPhoto], [Object.assign({}, a[0], { photo: 'omitted' })]);
  assert.equal(m.list.length, 1); assert.equal(m.dup, 1); assert.match(m.list[0].photo, /^data:/);
  m = L.mergeRecords(m.list, [rec('S-002', 50, '김', '2026-11-01T09:01:00', '', 'r2')]);
  assert.equal(m.added, 1); assert.equal(m.list.length, 2);
});
test('결과 파일 — 다른 실사 회차 파일은 거절, 지시서에 없는 재고번호는 건너뜀', () => {
  const s = session(), items = parsed().items;
  const f = L.resultFile(s, [rec('S-001', 100, '김', 't1'), rec('X-999', 1, '김', 't2')], { by: '김', dev: 'd1' });
  const c = L.checkResultFile(JSON.parse(JSON.stringify(f)), s, items);
  assert.equal(c.records.length, 1); assert.deepEqual(c.unknown, ['X-999']);
  assert.equal(L.checkResultFile(JSON.parse(JSON.stringify(f)), s, items, '실사결과_김.json').records[0].file, '실사결과_김.json', '받은 파일 이름을 기록에 붙임');
  const other = Object.assign({}, s, { id: 'ST-OTHER' });
  assert.match(L.checkResultFile(f, other, items).error, /다른 실사 회차/);
  assert.match(L.checkResultFile({ foo: 1 }, s, items).error, /결과 파일이 아닙니다/);
});
test('결과 파일 — 사진은 고를 때만 넣음(기본은 「omitted」 표시만)', () => {
  const r = Object.assign(rec('S-001', 100, '김', 't1'), { photo: 'data:image/jpeg;base64,xx' });
  assert.equal(L.resultFile(session(), [r]).records[0].photo, 'omitted');
  assert.match(L.resultFile(session(), [r], { withPhoto: true }).records[0].photo, /^data:/);
});
test('충돌 — 다른 두 사람의 수량이 다르면 충돌, 고르면 해결, 같은 사람이 다시 센 것은 정정', () => {
  const recs = [
    rec('S-001', 95, '김', '2026-11-01T09:00:00', '조사 오류', 'a'),
    rec('S-001', 100, '박', '2026-11-01T09:05:00', '', 'b'),
    rec('S-002', 40, '김', '2026-11-01T09:00:00', '위치 이동·분산', 'c'),
    rec('S-002', 50, '김', '2026-11-01T09:10:00', '', 'd'),
    rec('S-004', 10, '이', '2026-11-01T09:00:00', '', 'e'),
    rec('S-004', 10, '박', '2026-11-01T09:20:00', '', 'f')
  ];
  let r = L.resolveCounts(recs, {});
  assert.ok(r['S-001'].conflict); assert.equal(r['S-001'].current.rid, 'b', '고르기 전에는 늦은 기록');
  assert.ok(!r['S-002'].conflict); assert.ok(r['S-002'].corrected); assert.equal(r['S-002'].current.qty, 50);
  assert.ok(!r['S-004'].conflict, '두 사람이 같은 수량이면 충돌 아님');
  assert.equal(L.conflictList(r).length, 1);
  r = L.resolveCounts(recs, { 'S-001': 'a' });
  assert.ok(!r['S-001'].conflict); assert.ok(r['S-001'].resolved); assert.equal(r['S-001'].current.qty, 95);
});

console.log('차이대사');
test('수량 차이·금액 차이·차이율, 허용 기준(차이율 또는 금액) 판정', () => {
  const db = dbWith([
    rec('S-001', 99, '김', 't1', '조사 오류'),          // -1, -1,000원, -1%  → 허용 안
    rec('S-002', 40, '김', 't2', '위치 이동·분산'),     // -10, -5,000원, -20% → 초과(차이율)
    rec('S-004', 11, '이', 't3', '입출고 누락')         // +1, +500,000원, +10% → 초과
  ]);
  const rows = Object.fromEntries(L.varianceRows(db).map(r => [r.no, r]));
  assert.equal(rows['S-001'].diff, -1); assert.equal(rows['S-001'].diffAmt, -1000); near(rows['S-001'].rate, -0.01);
  assert.equal(rows['S-001'].status, '허용 안 차이');
  assert.equal(rows['S-002'].status, '허용 초과');
  assert.equal(rows['S-004'].diffAmt, 500000); assert.ok(rows['S-004'].over);
  assert.equal(rows['S-003'].status, '미실사');
  db.settings = L.cleanSettings({ tolPct: 25, tolAmt: 1000000 });
  const r2 = Object.fromEntries(L.varianceRows(db).map(r => [r.no, r]));
  assert.ok(!r2['S-002'].over && !r2['S-004'].over, '기준을 넓히면 허용 안');
});
test('시스템 0 인 품목에서 나온 수량은 차이율 대신 「신규」, 확인 대상', () => {
  const rows = Object.fromEntries(L.varianceRows(dbWith([rec('S-003', 5, '김', 't', '입출고 누락')])).map(r => [r.no, r]));
  assert.equal(rows['S-003'].rate, null); assert.ok(rows['S-003'].over);
});

console.log('집계 (BI)');
test('진행률·정확도·증가/감소/순차이/절대 차이 — 전체와 창고별·담당자별', () => {
  const db = dbWith([rec('S-001', 100, '김', 't1'), rec('S-002', 40, '김', 't2', '위치 이동·분산'), rec('S-004', 11, '이', 't3', '입출고 누락')]);
  const an = L.analyze(db), a = an.all;
  assert.equal(a.items, 4); assert.equal(a.counted, 3); near(a.progress, 0.75);
  assert.equal(a.matched, 1); near(a.accuracy, 1 / 3);
  assert.equal(a.plusAmt, 500000); assert.equal(a.minusAmt, -5000); assert.equal(a.netAmt, 495000); assert.equal(a.absAmt, 505000);
  const wh = Object.fromEntries(an.dims.wh.map(x => [x.key, x]));
  near(wh['부품창고'].progress, 2 / 3); assert.equal(wh['제품창고'].diffItems, 1);
  const as = Object.fromEntries(an.dims.assignee.map(x => [x.key, x]));
  assert.equal(as['김'].items, 3); assert.equal(as['김'].counted, 2);
});
test('사유별 — 차이 품목만, 비중 합 100%, 사유 없는 차이는 「사유 미입력」', () => {
  const db = dbWith([rec('S-001', 90, '김', 't1', '입출고 누락'), rec('S-002', 40, '김', 't2', ''), rec('S-004', 10, '이', 't3', '')]);
  const rs = Object.fromEntries(L.reasonStats(L.varianceRows(db)).map(x => [x.key, x]));
  assert.equal(rs['입출고 누락'].items, 1); assert.equal(rs[L.NO_REASON].items, 1);
  near(Object.values(rs).reduce((s, x) => s + x.share, 0), 1);
  near(Object.values(rs).reduce((s, x) => s + x.amtShare, 0), 1);
  assert.equal(Object.keys(rs).length, 7, '여섯 사유는 0 이어도 늘 보임 + 사유 미입력');
});
test('차이 금액 상위 — 절대 금액 큰 순', () => {
  const db = dbWith([rec('S-001', 90, '김', 't1', '입출고 누락'), rec('S-002', 40, '김', 't2', '위치 이동·분산'), rec('S-004', 11, '이', 't3', '입출고 누락')]);
  assert.deepEqual(L.topDiffs(L.varianceRows(db), 3).map(r => r.no), ['S-004', 'S-001', 'S-002']);
});

console.log('보고서');
test('발행할 때마다 버전이 오르고 기준 시각·기록 수가 남음', () => {
  const db = dbWith([rec('S-001', 100, '김', 't1')]);
  const m1 = L.nextReportMeta(db, { now: '2026-11-02T10:00:00', by: '이미란' });
  assert.equal(m1.ver, 1); assert.equal(m1.baseAt, '2026-10-31T18:00:00'); assert.equal(m1.records, 1);
  db.reports.push(m1);
  assert.equal(L.nextReportMeta(db).ver, 2);
  assert.equal(L.verText(m1), 'v1 (2026-11-02 10:00 발행)');
});
test('결과서 엑셀 시트 — 버전·기준 시각, 원천 기록 연결(기록 ID → 기록 이력), 이전 기록도 남김', () => {
  const recs = [rec('S-002', 40, '김', '2026-11-01T09:00:00', '위치 이동·분산', 'r-old'), rec('S-002', 45, '김', '2026-11-01T09:10:00', '위치 이동·분산', 'r-new'), rec('S-001', 100, '김', '2026-11-01T09:20:00', '', 'r-1')];
  const db = dbWith(recs);
  const meta = L.nextReportMeta(db, { now: '2026-11-02T10:00:00' });
  const sh = Object.fromEntries(L.reportSheets(db, null, meta).map(s => [s.name, s.aoa]));
  assert.deepEqual(Object.keys(sh), ['보고서 정보', '창고별', '자재유형별', '자재타입별', '담당자별', '사유별', '차이 상세', '전체 대사표', '기록 이력']);
  assert.equal(sh['보고서 정보'][1][1], 'v1 (2026-11-02 10:00 발행)');
  assert.ok(sh['보고서 정보'].some(r => r[0] === '기준 일자·시각(ERP 재고)' && r[1] === '2026-10-31 18:00'));
  const head = sh['차이 상세'][0], row = sh['차이 상세'][1];
  assert.equal(row[head.indexOf('기록 ID')], 'r-new');
  assert.equal(row[head.indexOf('충돌·정정')], '같은 사람이 다시 셈');
  const hist = sh['기록 이력'];
  assert.equal(hist.length, 4);
  assert.deepEqual(hist.slice(1).map(r => r[0] + ':' + r[10]), ['r-old:이전 기록', 'r-new:채택', 'r-1:채택']);
});
test('AI 프롬프트 — 담당자 이름은 별칭(되돌리기 가능), 자재명·자재코드는 기본으로 넣지 않음', () => {
  const b = Sample.build(), p = L.parseErp(b.erpAoa);
  const db = L.restoreDb({ session: L.makeSession({ id: b.sessionId, baseAt: b.baseAt, unitMode: 'zone' }), items: p.items, assign: b.assign, records: b.records });
  const an = L.analyze(db);
  const info = L.buildAiPromptInfo(an);
  b.names.slice(0, 4).forEach(n => assert.ok(!info.prompt.includes(n), n + ' 가 프롬프트에 있음'));
  assert.deepEqual(info.leaks, []);
  an.top.slice(0, 10).forEach(r => { assert.ok(!info.prompt.includes(r.name), r.name); assert.ok(!info.prompt.includes(r.code), r.code); });
  assert.ok(info.prompt.includes('담당1'));
  const back = L.unmaskText('담당1 과 담당2 확인', info.map);
  assert.ok(!back.includes('담당1') && b.names.some(n => back.includes(n)));
  const open = L.buildAiPromptInfo(an, { mask: false, withItem: true });
  assert.ok(open.prompt.includes(an.top[0].name));
});

console.log('가상 샘플 (심어 둔 것을 찾는지)');
const S = Sample.build();
const sp = L.parseErp(S.erpAoa);
const sdb = L.restoreDb({ session: L.makeSession({ id: S.sessionId, baseAt: S.baseAt, unitMode: 'zone' }), items: sp.items, assign: S.assign, records: S.records });
test('ERP 샘플 240품목을 별칭으로 모두 읽고 합계 줄을 뺌, 배정 단위 9개 모두 담당자 있음', () => {
  assert.equal(sp.items.length, 240); assert.equal(sp.summary, 1); assert.deepEqual(sp.warnings, []);
  const units = L.unitsOf(sp.items, 'zone');
  assert.equal(units.length, 9);
  units.forEach(u => assert.ok(S.assign[u.key], u.key));
});
test('충돌 2건(부품창고 C), 외주창고 진행률 가장 낮음, 담당자E 는 합치기 전 0%', () => {
  const an = L.analyze(sdb);
  assert.equal(an.conflicts.length, 2);
  an.conflicts.forEach(r => assert.equal(r.zone, '부품창고 / C'));
  const wh = an.dims.wh.filter(x => x.key !== '소모품창고').sort((a, b) => a.progress - b.progress);
  assert.equal(wh[0].key, '외주창고'); assert.ok(wh[0].progress < 0.6);
  assert.equal(an.dims.assignee.find(x => x.key === '담당자E').counted, 0);
});
test('담당자E 종이 기록 합치기 → 소모품창고 다 셈, 「입출고 누락」이 소모품창고·저장품에 몰림, 사유 미입력 1건', () => {
  const sheets = Sample.fillPaper(L.orderSheets(sdb.session, sdb.items, sdb.assign), S.heldOut);
  const w = L.parseOrderWorkbook(sheets, { fileName: S.eFile });
  assert.equal(w.error, undefined); assert.equal(w.records.length, 40);
  const db2 = L.restoreDb(JSON.parse(JSON.stringify(sdb)));
  db2.records = L.mergeRecords(db2.records, w.records).list;
  const again = L.mergeRecords(db2.records, w.records);
  assert.equal(again.added, 0, '같은 파일을 또 넣어도 늘지 않음');
  const an = L.analyze(db2);
  assert.equal(an.dims.wh.find(x => x.key === '소모품창고').progress, 1);
  const io = an.rows.filter(r => r.reason === '입출고 누락');
  const sp2 = io.filter(r => r.wh === '소모품창고').length;
  assert.ok(sp2 / io.length > 0.6, '입출고 누락 ' + sp2 + '/' + io.length);
  const mk = an.dims.mkind.find(x => x.key === '저장품');
  assert.ok(mk.diffItems >= 10 && mk.netAmt < 0);
  assert.equal(an.reasons.find(x => x.key === L.NO_REASON).items, 1);
});
test('부품창고 B 구역에 「위치 이동·분산」이 몰림, 제품창고 라벨 짝은 수량이 서로 맞물림', () => {
  const rows = L.varianceRows(sdb);
  const mv = rows.filter(r => r.reason === '위치 이동·분산');
  assert.ok(mv.length >= 6 && mv.every(r => r.zone === '부품창고 / B'), mv.map(r => r.zone).join(','));
  const lb = rows.filter(r => r.reason === '라벨·식별 오류');
  assert.equal(lb.length, 6); assert.equal(lb.reduce((s, r) => s + r.diff, 0), 0);
});
test('같은 사람이 다시 센 정정 2건은 충돌이 아니고 마지막 기록(일치)을 씀, 잔재 2건은 목록에 없는 자재로', () => {
  const rows = L.varianceRows(sdb);
  const cor = rows.filter(r => r.corrected && !r.conflict);
  assert.equal(cor.length, 2); cor.forEach(r => assert.equal(r.diff, 0));
  assert.equal(rows.filter(r => r.extra).length, 2);
});

console.log('저장 · AI 연결');
test('백업 되살리기 — 모르는 값은 버리고 빈 db 는 기본값', () => {
  const d = L.restoreDb(JSON.parse(JSON.stringify(sdb)));
  assert.equal(d.items.length, 240); assert.equal(d.records.length, S.records.length);
  const e = L.restoreDb({ records: [{ foo: 1 }], settings: { tolPct: -3 } });
  assert.equal(e.records.length, 0); assert.equal(e.settings.tolPct, 2);
});
test('AI 연결 설정 — data10-14 저장 칸, 키가 없으면 인증 머리글 없음', () => {
  assert.equal(E.STORE_KEY, 'data10-14.ai');
  const r = E.buildChatRequest({ baseUrl: 'https://llm.example.com/v1/', model: 'm' }, E.promptMessages('x'));
  assert.equal(r.url, 'https://llm.example.com/v1/chat/completions');
  assert.equal(r.init.headers.Authorization, undefined);
});

console.log('\n' + passed + '개 통과' + (process.exitCode ? ' — 실패가 있습니다' : ''));

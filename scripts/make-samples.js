// 가상 샘플 파일 만들기: node scripts/make-samples.js
// js/sample-data.js 의 값(전부 지어낸 값)으로 두 파일을 씁니다.
//   samples/ERP_재고현황_다운로드_샘플_2026-09.xlsx — ERP 에서 내려받은 모양(제목 줄 · 합계 줄 포함)
//   samples/작업지시서_결과기입_담당자E_샘플.xlsx   — 이 도구가 낸 작업지시서에 담당자E 가 종이에 적은 실사 수량을 옮긴 것(③ 취합에서 합치기 체험)
// 쓴 파일을 앱과 같은 방식으로 다시 읽어 품목 수·기록 수가 맞는지 확인합니다.
const fs = require('fs');
const path = require('path');
const XLSX = require('../vendor/xlsx.full.min.js');
const L = require('../js/logic.js');
const Sample = require('../js/sample-data.js');

const out = path.join(__dirname, '..', 'samples');
fs.mkdirSync(out, { recursive: true });
const b = Sample.build();
function readBack(file) {
  const wb = XLSX.read(fs.readFileSync(file), { type: 'buffer', cellDates: true });
  return wb.SheetNames.map(n => ({ name: n, aoa: XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null }) }));
}

// 1) ERP 재고 내려받기
const wb1 = XLSX.utils.book_new();
const ws1 = XLSX.utils.aoa_to_sheet(b.erpAoa);
ws1['!cols'] = [{ wch: 11 }, { wch: 6 }, { wch: 11 }, { wch: 9 }, { wch: 9 }, { wch: 22 }, { wch: 7 }, { wch: 5 }, { wch: 10 }, { wch: 8 }, { wch: 9 }, { wch: 10 }, { wch: 13 }];
XLSX.utils.book_append_sheet(wb1, ws1, '재고현황');
const f1 = path.join(out, b.erpFile);
fs.writeFileSync(f1, XLSX.write(wb1, { bookType: 'xlsx', type: 'buffer', compression: true }));
const p = L.parseErp(L.pickSheet(readBack(f1)).aoa);
if (p.det.missing.length || p.items.length !== b.items.length || p.summary !== 1) throw new Error('ERP 샘플 다시 읽기 실패: ' + p.items.length);
console.log(b.erpFile, '품목', p.items.length);

// 2) 담당자E 종이 기록을 옮긴 작업지시서
const session = L.makeSession({ id: b.sessionId, baseAt: b.baseAt, title: b.title, sourceFile: b.erpFile, unitMode: 'zone', now: '2026-09-30T18:20:00' });
const sheets = Sample.fillPaper(L.orderSheets(session, p.items, b.assign), b.heldOut);
const wb2 = XLSX.utils.book_new();
sheets.forEach((s, i) => {
  const ws = XLSX.utils.aoa_to_sheet(s.aoa);
  ws['!cols'] = i === 0 ? [{ wch: 18 }, { wch: 60 }] : [{ wch: 11 }, { wch: 10 }, { wch: 9 }, { wch: 9 }, { wch: 22 }, { wch: 7 }, { wch: 5 }, { wch: 10 }, { wch: 8 }, { wch: 10 }, { wch: 9 }, { wch: 10 }, { wch: 14 }, { wch: 24 }, { wch: 9 }, { wch: 16 }];
  XLSX.utils.book_append_sheet(wb2, ws, s.name);
});
const f2 = path.join(out, b.eFile);
fs.writeFileSync(f2, XLSX.write(wb2, { bookType: 'xlsx', type: 'buffer', compression: true }));
const w = L.parseOrderWorkbook(readBack(f2), { fileName: b.eFile });
if (w.error || w.records.length !== b.heldOut.length || w.session.id !== b.sessionId) throw new Error('담당자E 샘플 다시 읽기 실패: ' + (w.error || w.records.length));
console.log(b.eFile, '기록', w.records.length, '·', w.warnings.join(' / '));

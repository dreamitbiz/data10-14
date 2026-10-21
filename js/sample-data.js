/* 가상 샘플 — 실제 ERP 재고 파일은 아직 받지 않았습니다(기획서 10장 ①). 창고·자재·담당자·수량·단가 모두 지어낸 값입니다.
   브라우저에서는 window.STSample, node 에서는 require('./sample-data.js').

   ERP 재고 240품목(창고 5곳) · 기준 2026-09-30 18:00 · 실사 2026-10-01. 일부러 심어 둔 것:
   ① 소모품창고 저장품은 불출하고 출고 처리를 안 한 「입출고 누락」 감소가 몰림(담당자E 의 종이 기록 — 「합치기」로 들어옴)
   ② 부품창고 B 구역은 「위치 이동·분산」(다른 칸에서 나옴 · 없음)이 몰림
   ③ 제품창고는 라벨이 바뀐 짝 3쌍(+n / -n, 「라벨·식별 오류」) — 수량은 서로 맞물리지만 단가가 달라 금액이 크게 흔들림
   ④ 원자재창고는 「파손·폐기 미반영」 감소 3건 + 목록에 없는 잔재 2건 발견
   ⑤ 부품창고 C 구역 2품목은 두 사람이 따로 세어 수량이 다름(충돌) · 2품목은 같은 사람이 다시 세어 정정
   ⑥ 외주창고는 절반 조금 넘게만 셈(진행률 낮음) */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.STSample = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var SESSION_ID = 'ST-202609301800-SMPL';
  var BASE_AT = '2026-09-30T18:00';
  var ERP_FILE = 'ERP_재고현황_다운로드_샘플_2026-09.xlsx';
  var E_FILE = '작업지시서_결과기입_담당자E_샘플.xlsx';
  var ERP_HEAD = ['재고번호', '플랜트', '창고', '저장위치', '자재코드', '자재내역', '규격', '단위', '자재유형', '자재타입', '재고수량', '단가', '재고금액'];

  function rng(seed) { return function () { seed |= 0; seed = seed + 0x6D2B79F5 | 0; var t = Math.imul(seed ^ seed >>> 15, 1 | seed); t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t; return ((t ^ t >>> 14) >>> 0) / 4294967296; }; }

  var TYPES = {
    '강재': { kind: '원자재', unit: 'KG', q: [300, 3000], p: [1200, 2600], names: ['강판 SS400', '환봉 S45C', '각파이프 STKR', '후판 SM490'] },
    '주물': { kind: '원자재', unit: 'EA', q: [20, 300], p: [15000, 80000], names: ['하우징 주물', '커버 주물', '블록 주물'] },
    '봉재': { kind: '원자재', unit: 'EA', q: [50, 600], p: [3000, 25000], names: ['크롬도금봉', '피스톤봉 소재'] },
    '유압부품': { kind: '부자재', unit: 'EA', q: [10, 200], p: [20000, 350000], names: ['유압 밸브', '체크 밸브', '릴리프 밸브', '유압 호스', '피팅'] },
    '실·패킹': { kind: '부자재', unit: 'EA', q: [100, 800], p: [800, 15000], names: ['O-링', '더스트 실', '피스톤 실', '백업 링'] },
    '볼트·너트': { kind: '부자재', unit: 'EA', q: [200, 800], p: [50, 900], names: ['육각 볼트', '플랜지 너트', '스터드 볼트', '와셔'] },
    '베어링': { kind: '부자재', unit: 'EA', q: [10, 150], p: [8000, 60000], names: ['볼 베어링', '니들 베어링', '부싱'] },
    '완제품': { kind: '제품', unit: 'EA', q: [5, 60], p: [800000, 4000000], names: ['유압 실린더', '유압 펌프', '주행 모터'] },
    '반제품': { kind: '반제품', unit: 'EA', q: [10, 120], p: [120000, 900000], names: ['실린더 튜브 가공품', '로드 가공품', '헤드 조립품'] },
    '공구': { kind: '저장품', unit: 'EA', q: [20, 200], p: [5000, 90000], names: ['엔드밀', '드릴', '탭', '인서트 팁'] },
    '소모품': { kind: '저장품', unit: 'EA', q: [50, 500], p: [500, 20000], names: ['장갑', '연마지', '절삭유', '방청제', '용접봉'] },
    '포장재': { kind: '포장재', unit: 'BOX', q: [20, 300], p: [1500, 8000], names: ['포장 박스', '완충재', '팔레트 랩'] },
    '외주가공품': { kind: '반제품', unit: 'EA', q: [10, 300], p: [30000, 300000], names: ['열처리품', '도금품', '정밀 가공품'] }
  };
  var WH = [
    { name: '원자재창고', zones: ['A', 'B'], n: 50, types: ['강재', '주물', '봉재'] },
    { name: '부품창고', zones: ['A', 'B', 'C'], n: 70, types: ['유압부품', '실·패킹', '볼트·너트', '베어링'] },
    { name: '제품창고', zones: ['A', 'B'], n: 45, types: ['완제품', '반제품'] },
    { name: '소모품창고', zones: ['A'], n: 40, types: ['공구', '소모품', '포장재'] },
    { name: '외주창고', zones: ['A'], n: 35, types: ['외주가공품', '주물'] }
  ];
  /* 담당 배정(창고·구역 단위) */
  var ASSIGN = {
    '원자재창고 / A': '담당자A', '원자재창고 / B': '담당자A',
    '부품창고 / A': '담당자B', '부품창고 / B': '담당자B', '부품창고 / C': '담당자C',
    '제품창고 / A': '담당자D', '제품창고 / B': '담당자D',
    '소모품창고 / A': '담당자E', '외주창고 / A': '담당자C'
  };
  var NAMES = ['담당자A', '담당자B', '담당자C', '담당자D', '담당자E'];

  function between(r, a, b) { return a + (b - a) * r(); }
  function int(r, a, b) { return Math.round(between(r, a, b)); }
  function pad(n, w) { var s = String(n); while (s.length < w) s = '0' + s; return s; }

  function makeItems() {
    var r = rng(1410), items = [], seq = 1;
    WH.forEach(function (w, wi) {
      for (var i = 0; i < w.n; i++) {
        var mtype = w.types[i % w.types.length], T = TYPES[mtype];
        var zone = w.zones[i % w.zones.length];
        var nm = T.names[int(r, 0, T.names.length - 1)];
        var size = mtype === '강재' ? int(r, 3, 30) + 'T' : mtype === '볼트·너트' ? 'M' + [8, 10, 12, 16, 20][int(r, 0, 4)] : int(r, 20, 160) + 'A';
        var price = mtype === '볼트·너트' || mtype === '실·패킹' || mtype === '소모품' ? int(r, T.p[0], T.p[1]) : Math.round(between(r, T.p[0], T.p[1]) / 100) * 100;
        var qty = int(r, T.q[0], T.q[1]);
        if ((seq % 53) === 0) qty = 0; // 재고 0 인 품목도 내려받음
        items.push({
          no: 'INV-' + pad(seq, 5), plant: 'P100', wh: w.name, loc: zone + '-' + pad(int(r, 1, 12), 2) + '-' + int(r, 1, 4),
          code: 'M' + pad(100000 + wi * 20000 + i * 7 + int(r, 0, 6), 6), name: nm + ' ' + size, spec: size, unit: T.unit,
          mtype: mtype, mkind: T.kind, sys: qty, price: price
        });
        seq++;
      }
    });
    return items;
  }
  function erpAoa(items) {
    var aoa = [['재고 현황 조회 (ERP 내려받기)'], ['조회 기준: 2026-09-30 18:00 · 가상 샘플'], [], ERP_HEAD.slice()];
    var tq = 0, ta = 0;
    items.forEach(function (it) {
      var amt = it.sys * it.price; tq += it.sys; ta += amt;
      aoa.push([it.no, it.plant, it.wh, it.loc, it.code, it.name, it.spec, it.unit, it.mtype, it.mkind, it.sys, it.price, amt]);
    });
    aoa.push(['합계', null, null, null, null, null, null, null, null, null, tq, null, ta]);
    return aoa;
  }

  /* 현장 기록 만들기 */
  function build() {
    var items = makeItems(), r = rng(2026);
    function assigneeOf(it) { return ASSIGN[it.wh + ' / ' + it.loc.split('-')[0]]; }
    var clock = {};
    NAMES.forEach(function (n, i) { clock[n] = Date.UTC(2026, 9, 1, 8, 30 + i * 2, 0); });
    function tick(n) { clock[n] += int(r, 60, 230) * 1000; var d = new Date(clock[n]); return d.toISOString().slice(0, 19); }
    var seqs = {};
    function rid(n) { seqs[n] = (seqs[n] || 0) + 1; return 'smp' + n.slice(-1) + '-' + pad(seqs[n], 4); }
    function rec(n, it, qty, reason, note, at) {
      return { rid: rid(n), no: it ? it.no : null, qty: qty, reason: reason || '', note: note || '', by: n, at: at || tick(n), dev: 'dev' + n.slice(-1), src: '현장 입력(' + n + ' 휴대폰)', file: '실사결과_' + n + '.json', photo: null, sessionId: SESSION_ID };
    }
    var records = [], heldOut = [];
    var byWh = {}; items.forEach(function (it) { (byWh[it.wh] = byWh[it.wh] || []).push(it); });

    // 원자재창고 — 담당자A: 파손·폐기 3건, 다시 세어 정정 1건, 잔재 2건 발견
    byWh['원자재창고'].forEach(function (it, i) {
      if (i === 4 || i === 17 || i === 29) { records.push(rec('담당자A', it, Math.round(it.sys * 0.82), '파손·폐기 미반영', '녹 발생분 폐기 대기 구역에 따로 둠')); return; }
      if (i === 11) {
        records.push(rec('담당자A', it, it.sys - 40, '위치 이동·분산', ''));
        records.push(rec('담당자A', it, it.sys, '', '옆 랙에서 나머지 확인 — 다시 셈'));
        return;
      }
      records.push(rec('담당자A', it, it.sys, '', ''));
    });
    var a1 = rec('담당자A', null, 120, '기타', '미등록 잔재(강판 절단 잔재)'); a1.no = 'NEW-잔재SS40012T@원자재창고';
    a1.extra = { code: '', name: '강판 SS400 12T 절단 잔재', wh: '원자재창고', loc: 'B-12-1', unit: 'KG' };
    var a2 = rec('담당자A', null, 6, '기타', '미등록 반납품(현장 반납 후 입고 처리 안 됨)'); a2.no = 'NEW-하우징주물반납품@원자재창고';
    a2.extra = { code: '', name: '하우징 주물 반납품', wh: '원자재창고', loc: 'A-03-2', unit: 'EA' };
    records.push(a1, a2);

    // 부품창고 — A·B 구역 담당자B(B 구역 위치 이동·분산), C 구역 담당자C(충돌 2건은 담당자B 가 도와 따로 셈)
    var conflictsDone = 0;
    byWh['부품창고'].forEach(function (it, i) {
      var zone = it.loc.charAt(0);
      if (zone === 'C') {
        if (conflictsDone < 2 && i % 3 === 2 && i > 20) {
          conflictsDone++;
          records.push(rec('담당자C', it, it.sys - 5, '조사 오류', '박스 단위로 셈'));
          records.push(rec('담당자B', it, it.sys, '', '낱개로 다시 셈'));
          return;
        }
        records.push(rec('담당자C', it, it.sys, '', ''));
        return;
      }
      if (zone === 'B' && r() < 0.42) {
        var d = Math.max(1, Math.round(it.sys * between(r, 0.05, 0.25)));
        var plus = r() < 0.35;
        records.push(rec('담당자B', it, plus ? it.sys + d : it.sys - d, '위치 이동·분산', plus ? '다른 칸에 있던 물량 발견' : '일부가 다른 칸으로 옮겨진 것으로 보임'));
        return;
      }
      if (zone === 'A' && i % 12 === 3 && it.sys >= 100) { records.push(rec('담당자B', it, it.sys - 1, '입출고 누락', '소량 불출 출고 처리 전')); return; }
      if (i === 7) {
        records.push(rec('담당자B', it, it.sys + 12, '조사 오류', ''));
        records.push(rec('담당자B', it, it.sys, '', '다시 셈'));
        return;
      }
      records.push(rec('담당자B', it, it.sys, '', ''));
    });

    // 제품창고 — 담당자D: 라벨이 바뀐 짝 3쌍
    var fg = byWh['제품창고'], pairs = [[2, 5], [12, 21], [30, 33]], pairOf = {};
    pairs.forEach(function (p, k) { pairOf[p[0]] = { other: p[1], sign: 1, k: k }; pairOf[p[1]] = { other: p[0], sign: -1, k: k }; });
    fg.forEach(function (it, i) {
      var pr = pairOf[i];
      if (pr) {
        var n = [3, 2, 4][pr.k];
        records.push(rec('담당자D', it, Math.max(0, it.sys + pr.sign * n), '라벨·식별 오류', '재고번호 ' + fg[pr.other].no + ' 와 라벨이 바뀐 것으로 보임'));
        return;
      }
      if (i === 40) { records.push(rec('담당자D', it, it.sys - 1, '입출고 누락', '9/30 야간 출하분 출고 처리 전')); return; }
      records.push(rec('담당자D', it, it.sys, '', ''));
    });

    // 외주창고 — 담당자C: 절반 조금 넘게만 셈
    byWh['외주창고'].forEach(function (it, i) {
      if (i >= 19) return;
      if (i === 6) { records.push(rec('담당자C', it, it.sys - 8, '입출고 누락', '외주 입고 전표 미처리')); return; }
      records.push(rec('담당자C', it, it.sys, '', ''));
    });

    // 소모품창고 — 담당자E 는 종이에 적고 사무실에서 엑셀로 옮김(「합치기」로 들어옴)
    byWh['소모품창고'].forEach(function (it, i) {
      var at = tick('담당자E');
      var o = { no: it.no, qty: it.sys, reason: '', note: '', by: '담당자E', at: at };
      if (it.mkind === '저장품' && r() < 0.48 && it.sys > 0) {
        o.qty = it.sys - Math.max(1, Math.round(it.sys * between(r, 0.04, 0.2)));
        o.reason = '입출고 누락'; o.note = '현장 불출 후 출고 처리 안 됨';
      } else if (it.mtype === '포장재' && i % 9 === 2) {
        o.qty = Math.max(0, it.sys - int(r, 2, 6)); o.reason = '파손·폐기 미반영'; o.note = '젖은 박스 폐기';
      }
      if (i === 13 && o.qty === it.sys) { o.qty = it.sys - 3; o.reason = ''; o.note = ''; } // 종이에 사유를 안 적은 줄
      heldOut.push(o);
    });

    return {
      sessionId: SESSION_ID, baseAt: BASE_AT, erpFile: ERP_FILE, eFile: E_FILE, title: '2026년 9월 정기 재고실사 (가상 샘플)',
      items: items, erpAoa: erpAoa(items), assign: ASSIGN, names: NAMES, records: records, heldOut: heldOut,
      files: NAMES.slice(0, 4).map(function (n) { return { name: '실사결과_' + n + '.json', records: records.filter(function (x) { return x.by === n; }).length, at: '2026-10-01T16:' + pad(10 + NAMES.indexOf(n) * 5, 2) + ':00' }; })
    };
  }

  /* 작업지시서 시트(L.orderSheets 결과)의 「담당자E」 시트에 종이 기록을 옮겨 적습니다 — samples/ 파일과 「합치기 체험」 버튼이 같이 씀 */
  function fillPaper(sheets, heldOut) {
    var by = {}; heldOut.forEach(function (o) { by[o.no] = o; });
    sheets.forEach(function (s) {
      if (s.name !== '담당자E') return;
      s.aoa.forEach(function (row, i) {
        var o = i ? by[row[0]] : null; if (!o) return;
        row[11] = o.qty; row[12] = o.reason || null; row[13] = o.note || null; row[14] = o.by; row[15] = o.at.slice(0, 16).replace('T', ' ');
      });
    });
    return sheets;
  }

  return { build: build, fillPaper: fillPaper, SESSION_ID: SESSION_ID, BASE_AT: BASE_AT, ERP_FILE: ERP_FILE, E_FILE: E_FILE, ERP_HEAD: ERP_HEAD };
});

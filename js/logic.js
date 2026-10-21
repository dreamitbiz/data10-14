/* 재고실사 Start-End — 순수 로직 (화면·저장소와 무관)
   브라우저에서는 window.STLogic, node 에서는 require('./logic.js') 로 씁니다.
   기준 문서: docs/01_프로젝트_기획서.md (3장 데이터, 5장 기능, 8장 1단계)

   흐름(인벤토리 데이터 01~06):
     ERP 재고 엑셀 → detectColumns·parseErp(열 찾기 → 재고 품목)                       [01 작업지시서]
     → makeSession(기준 일자·시각) → unitsOf·autoAssign(창고·구역별 담당자 배정) → orderSheets(작업지시서 엑셀)
     → validateCount(현장 입력: 실사 수량·사유·특이사항·확인 시각·작성자)              [02 재고수량확인 · 04 차이기록]
     → resultFile·checkResultFile·mergeRecords(담당자별 결과 파일 합치기, 충돌 찾기) → resolveCounts
     → varianceRows(시스템 수량 vs 실사 수량, 수량·금액 차이, 차이율, 허용 기준)       [03 차이대사]
     → summarize·reasonStats·topDiffs(창고별·자재유형별·자재타입별·담당자별·사유별)    [05 작업결과]
     → nextReportMeta·reportSheets·buildReportText·buildAiPromptInfo(버전·원천 기록 연결)  [06 보고서] */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.STLogic = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var SCHEMA_VERSION = 1;
  var RESULT_KIND = 'data10-14.result';

  /* ── 1. 열 이름 ────────────────────────────────────────────────
     ERP 에서 내려받은 재고 엑셀의 실제 열은 아직 받지 않았습니다(기획서 10장 ①).
     흔한 이름을 별칭으로 두고, 못 찾으면 화면에서 골라 연결합니다.
     머리행 글자는 공백·괄호·가운데점·빗금을 빼고 소문자로 맞춘 뒤, 끝의 단위(개·EA·원 …)를 떼고 비교합니다. */
  var ERP_FIELDS = [
    { id: 'no', label: '재고번호', aliases: ['재고번호', '재고no', '재고id', '재고관리번호', '관리번호', 'stockno', 'stockid', 'inventoryno', '실사번호', '태그번호', 'tagno'] },
    { id: 'code', label: '자재코드', aliases: ['자재코드', '자재번호', '자재', '품번', '품목코드', '품목번호', '부품번호', 'material', 'materialno', 'materialcode', 'itemcode', 'itemno', 'partno'] },
    { id: 'name', label: '자재명', aliases: ['자재명', '자재내역', '자재설명', '품명', '품목명', '부품명', 'description', 'materialdescription', 'itemname'] },
    { id: 'spec', label: '규격', aliases: ['규격', '사양', '규격사양', 'spec', 'specification'] },
    { id: 'unit', label: '단위', aliases: ['단위', '기본단위', '재고단위', 'uom', 'unit', 'bun'] },
    { id: 'wh', label: '창고', aliases: ['창고', '창고명', '창고코드', '저장소', '저장장소', '창고구분', 'warehouse', 'wh', 'sloc', 'storagelocation'] },
    { id: 'loc', label: '저장위치', aliases: ['저장위치', '보관위치', '적치위치', '로케이션', '위치', '랙', '랙번호', '선반', 'bin', '빈', 'location', 'loc', 'storagebin'] },
    { id: 'mtype', label: '자재유형', aliases: ['자재유형', '자재구분', '자재분류', '자재그룹', '자재군', '품목유형', '품목군', '품목그룹', '분류', 'materialgroup', 'category'] },
    { id: 'mkind', label: '자재타입', aliases: ['자재타입', '자재유형코드', '품목타입', '자재계정', '계정구분', '계정', '타입', 'materialtype', 'mtart', 'type'] },
    { id: 'sys', label: '시스템 수량', aliases: ['시스템수량', '전산수량', '장부수량', '재고수량', '현재고', '현재고수량', '재고', '재고량', '기말재고', '가용재고', '수량', 'qty', 'quantity', 'stock', 'stockqty', 'unrestricted'] },
    { id: 'price', label: '단가', aliases: ['단가', '재고단가', '이동평균단가', '평균단가', '표준단가', '원가', 'unitprice', 'price', 'map'] },
    { id: 'amt', label: '금액', aliases: ['재고금액', '장부금액', '금액', '재고가액', '가액', 'amount', 'value', 'stockvalue'] }
  ];
  /* 현장 기록(종이에 적은 작업지시서를 엑셀로 옮긴 것)에서 더 읽는 열 */
  var COUNT_FIELDS = [
    { id: 'cnt', label: '실사 수량', aliases: ['실사수량', '실물수량', '현장수량', '실제수량', '확인수량', '실사', 'countqty', 'counted', 'physicalqty'] },
    { id: 'reason', label: '사유', aliases: ['사유', '차이사유', '사유구분', '사유카테고리', 'reason'] },
    { id: 'note', label: '특이사항', aliases: ['특이사항', '비고', '메모', 'note', 'remark', 'remarks'] },
    { id: 'by', label: '확인자', aliases: ['확인자', '작성자', '실사자', '확인자명', 'countedby'] },
    { id: 'at', label: '확인 시각', aliases: ['확인시각', '확인일시', '확인시간', '실사시각', '실사일시', 'countedat'] },
    { id: 'assignee', label: '담당자', aliases: ['담당자', '배정담당자', '배정', '담당', 'assignee'] }
  ];
  var ALL_FIELDS = ERP_FIELDS.concat(COUNT_FIELDS);
  var FIELD_BY_ID = {}; ALL_FIELDS.forEach(function (f) { FIELD_BY_ID[f.id] = f; });

  /* 차이 사유 — 수강생 인벤토리 [데이터 04] 의 예시 그대로 */
  var REASONS = ['입출고 누락', '위치 이동·분산', '라벨·식별 오류', '파손·폐기 미반영', '조사 오류', '기타'];
  var REASON_ALIASES = {
    '입출고 누락': ['입출고누락', '입고누락', '출고누락', '입출고미처리', '미출고', '미입고', '전표누락', '입출고'],
    '위치 이동·분산': ['위치이동분산', '위치이동', '분산', '분산보관', '이동', '위치'],
    '라벨·식별 오류': ['라벨식별오류', '라벨오류', '식별오류', '라벨', '품번혼동', '오식별'],
    '파손·폐기 미반영': ['파손폐기미반영', '파손', '폐기', '불량', '파손미반영', '폐기미반영'],
    '조사 오류': ['조사오류', '오기', '카운트오류', '실사오류', '재실사'],
    '기타': ['기타', 'etc']
  };
  var NO_REASON = '사유 미입력';

  var DIMS = {
    wh: { label: '창고' }, zone: { label: '창고·구역' }, mtype: { label: '자재유형' }, mkind: { label: '자재타입' }, assignee: { label: '담당자' }
  };
  var DEFAULT_SETTINGS = { tolPct: 2, tolAmt: 100000, topN: 15 };

  /* ── 2. 작은 도구 ──────────────────────────────────────────── */
  var UNIT_RE = /(ea|pcs|개|원|krw|kg|m)$/;
  function str(v) { return v == null ? '' : String(v).trim(); }
  function norm(s) {
    var n = String(s == null ? '' : s).replace(/[\s()（）\[\]·.:_\/\-~]/g, '').toLowerCase();
    var m = n.replace(UNIT_RE, '');
    return m || n;
  }
  function toNum(v) {
    if (v == null) return null;
    if (typeof v === 'number') return isFinite(v) ? v : NaN;
    if (typeof v === 'boolean') return NaN;
    var s = String(v).trim();
    if (!s || s === '-') return null;
    if (s.charAt(0) === '=') return null;
    s = s.replace(/,/g, '').replace(/\s*(ea|pcs|개|원|kg|m|box|set)$/i, '');
    if (/^\(\d+(\.\d+)?\)$/.test(s)) s = '-' + s.slice(1, -1); // 회계식 음수 (1,200)
    if (!/^-?\d+(\.\d+)?$/.test(s)) return NaN;
    return Number(s);
  }
  function round(n, d) { var p = Math.pow(10, d == null ? 2 : d); return Math.round(n * p) / p; }
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function colName(i) {
    var s = ''; i = Number(i);
    do { s = String.fromCharCode(65 + (i % 26)) + s; i = Math.floor(i / 26) - 1; } while (i >= 0);
    return s;
  }
  /* 지역 시각 'YYYY-MM-DDTHH:MM:SS' (확인 시각은 현장 기기의 시계 그대로) */
  function localIso(d) {
    d = d || new Date();
    return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()) + 'T' + pad(d.getHours()) + ':' + pad(d.getMinutes()) + ':' + pad(d.getSeconds());
  }
  /* 시각 읽기 — Date, 엑셀 일련번호, '2026-10-01 09:30', '2026.10.01 9:30' … → 'YYYY-MM-DDTHH:MM:SS' 또는 '' */
  function toDateTime(v) {
    if (v == null || v === '') return '';
    if (v instanceof Date && !isNaN(v)) {
      // SheetJS 가 날짜 칸을 UTC 자정 기준으로 줄 때가 있어 초 단위 반올림
      var t = new Date(Math.round(v.getTime() / 1000) * 1000);
      return localIso(t);
    }
    if (typeof v === 'number' && v > 20000 && v < 80000) {
      var ms = Math.round((v - 25569) * 86400) * 1000, u = new Date(ms);
      return u.getUTCFullYear() + '-' + pad(u.getUTCMonth() + 1) + '-' + pad(u.getUTCDate()) + 'T' + pad(u.getUTCHours()) + ':' + pad(u.getUTCMinutes()) + ':' + pad(u.getUTCSeconds());
    }
    var m = /^(\d{4})[-.\/](\d{1,2})[-.\/](\d{1,2})\.?(?:[ T]+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(str(v));
    if (!m) return '';
    return m[1] + '-' + pad(+m[2]) + '-' + pad(+m[3]) + 'T' + pad(+(m[4] || 0)) + ':' + (m[5] || '00') + ':' + (m[6] || '00');
  }
  function fmtTime(iso) { return iso ? iso.slice(0, 16).replace('T', ' ') : '-'; }
  function fmtNum(n) { return n == null || !isFinite(n) ? '-' : Number(round(n, 2)).toLocaleString('ko-KR'); }
  function fmtWon(n) { return n == null || !isFinite(n) ? '-' : Math.round(n).toLocaleString('ko-KR') + '원'; }
  function fmtSigned(n, won) { if (n == null || !isFinite(n)) return '-'; var s = won ? fmtWon(Math.abs(n)) : fmtNum(Math.abs(n)); return (n > 0 ? '+' : n < 0 ? '-' : '') + s; }
  function pctText(v, d) { return v == null || !isFinite(v) ? '-' : round(v * 100, d == null ? 1 : d) + '%'; }
  function cmp(a, b) { a = a == null ? '' : String(a); b = b == null ? '' : String(b); return a < b ? -1 : a > b ? 1 : 0; }
  function searchKey(s) { return String(s == null ? '' : s).replace(/[\s\-_.\/]/g, '').toLowerCase(); }

  /* ── 3. 머리행 · 열 찾기 ───────────────────────────────────── */
  function matchField(text, fields) {
    var n = norm(text);
    if (!n) return null;
    fields = fields || ALL_FIELDS;
    for (var i = 0; i < fields.length; i++) if (fields[i].aliases.indexOf(n) >= 0) return fields[i].id;
    // 비슷한 머리(예: 「재고 수량(EA)」「창고 코드」「자재 내역」)
    var ids = fields.map(function (f) { return f.id; });
    function has(id) { return ids.indexOf(id) >= 0; }
    if (has('cnt') && /실사|실물|현장/.test(n) && /수량|qty/.test(n)) return 'cnt';
    if (has('sys') && /(장부|전산|시스템|재고)/.test(n) && /수량|qty/.test(n)) return 'sys';
    if (has('amt') && /금액|가액/.test(n)) return 'amt';
    if (has('price') && /단가/.test(n)) return 'price';
    if (has('wh') && /창고/.test(n)) return 'wh';
    if (has('loc') && /(위치|로케이션|location|bin)/.test(n)) return 'loc';
    if (has('name') && /(자재명|품명|내역)/.test(n)) return 'name';
    if (has('at') && /(확인|실사)/.test(n) && /(시각|일시|시간)/.test(n)) return 'at';
    return null;
  }
  /* aoa: 시트를 행 배열로 읽은 것(SheetJS sheet_to_json header:1).
     반환: { headerRow, map:{field:col}, headers:[글자], missing:[], warnings:[] }
     꼭 필요한 것: (재고번호 또는 자재코드) + 창고 + 시스템 수량. mode:'count' 이면 (재고번호 또는 자재코드) + 실사 수량. */
  function detectColumns(aoa, overrides, mode) {
    aoa = aoa || [];
    var limit = Math.min(aoa.length, 30);
    var best = -1, bestScore = 0, bestMap = null, bestHeaders = null, bestDup = null;
    for (var r = 0; r < limit; r++) {
      var row = aoa[r] || [], map = {}, headers = [], dup = [];
      for (var c = 0; c < row.length; c++) {
        var t = str(row[c]); headers.push(t);
        var fid = matchField(t);
        if (!fid) continue;
        if (map[fid] == null) map[fid] = c; else dup.push({ label: t, fid: fid });
      }
      var key = map.no != null || map.code != null;
      var ok = mode === 'count' ? key && map.cnt != null : key && map.sys != null && map.wh != null;
      var score = Object.keys(map).length;
      if (ok && score > bestScore) { best = r; bestScore = score; bestMap = map; bestHeaders = headers; bestDup = dup; }
    }
    var out = { headerRow: best, map: {}, headers: [], missing: [], warnings: [] };
    if (best < 0) {
      out.warnings.push(mode === 'count'
        ? '머리행(재고번호·실사 수량 …)을 찾지 못했습니다. 작업지시서에 실사 수량을 적은 파일인지 확인해 주세요.'
        : '머리행(재고번호 또는 자재코드 · 창고 · 재고수량 …)을 찾지 못했습니다. ERP 재고 시트인지 확인하고, 열 연결에서 골라 주세요.');
      // 열 연결을 직접 하도록 가장 글자가 많은 줄을 머리행 후보로 둡니다
      var most = -1, cnt = 0;
      for (var k = 0; k < limit; k++) { var n = (aoa[k] || []).filter(function (x) { return str(x); }).length; if (n > cnt) { cnt = n; most = k; } }
      out.headerRow = most; out.headers = most >= 0 ? (aoa[most] || []).map(str) : [];
      out.headers.forEach(function (t, c) { var f = matchField(t); if (f && out.map[f] == null) out.map[f] = c; }); // 찾은 것만이라도 미리 연결
    } else {
      out.map = bestMap; out.headers = bestHeaders;
      bestDup.forEach(function (d) { out.warnings.push('「' + d.label + '」 열이 ' + FIELD_BY_ID[d.fid].label + '(으)로 한 번 더 보입니다. 앞의 것(' + colName(out.map[d.fid]) + ')을 씁니다.'); });
    }
    if (overrides) Object.keys(overrides).forEach(function (fid) {
      if (!FIELD_BY_ID[fid]) return;
      var v = overrides[fid];
      if (v === -1 || v === '' || v == null) delete out.map[fid]; else out.map[fid] = Number(v);
    });
    var m = out.map;
    if (m.no == null && m.code == null) out.missing.push('no');
    if (mode === 'count') { if (m.cnt == null) out.missing.push('cnt'); }
    else { if (m.wh == null) out.missing.push('wh'); if (m.sys == null) out.missing.push('sys'); }
    if (out.missing.length && best >= 0) out.warnings.push('꼭 필요한 열이 없습니다: ' + out.missing.map(function (id) { return id === 'no' ? '재고번호 또는 자재코드' : FIELD_BY_ID[id].label; }).join(', ') + ' — 열 연결에서 골라 주세요.');
    if (!out.missing.length && mode !== 'count') {
      var soft = ['mtype', 'mkind', 'price', 'loc'].filter(function (id) { return m[id] == null; });
      if (m.price == null && m.amt != null) soft = soft.filter(function (x) { return x !== 'price'; });
      if (soft.length) out.warnings.push('이 열이 없어 해당 분석이 비어 보입니다: ' + soft.map(function (id) { return FIELD_BY_ID[id].label; }).join(', ') + '. 있는데 못 찾았다면 열 연결에서 골라 주세요.');
    }
    return out;
  }
  function isSummaryRow(row) {
    for (var c = 0; c < Math.min(row.length, 8); c++) {
      if (/^(합계|소계|총계|계|누계|total|sum|subtotal|grandtotal)$/i.test(str(row[c]).replace(/\s/g, ''))) return true;
    }
    return false;
  }
  function isBlankRow(row) { return !row || !row.some(function (x) { return str(x) !== ''; }); }
  /* 재고번호가 없는 ERP 파일은 자재코드 @ 창고 / 위치 로 열쇠를 만듭니다 */
  function makeKey(code, wh, loc) { return code + '@' + wh + (loc ? '/' + loc : ''); }

  /* ERP 재고 시트 → 재고 품목. opts: { overrides, fileName } */
  function parseErp(aoa, opts) {
    opts = opts || {};
    var det = detectColumns(aoa, opts.overrides);
    var out = { det: det, items: [], skipped: [], warnings: [], summary: 0, blankQty: 0, noPrice: 0, merged: 0, generatedKey: false };
    if (det.missing.length) return out;
    var m = det.map, byNo = {};
    function cell(row, f) { return m[f] == null ? null : row[m[f]]; }
    out.generatedKey = m.no == null;
    for (var r = det.headerRow + 1; r < aoa.length; r++) {
      var row = aoa[r] || [];
      if (isBlankRow(row)) continue;
      if (isSummaryRow(row)) { out.summary++; continue; }
      var code = str(cell(row, 'code')), wh = str(cell(row, 'wh')), loc = str(cell(row, 'loc'));
      var no = m.no != null ? str(cell(row, 'no')) : (code ? makeKey(code, wh, loc) : '');
      if (!no) { out.skipped.push({ row: r + 1, why: '재고번호·자재코드 빈칸' }); continue; }
      if (!wh) { out.skipped.push({ row: r + 1, why: '창고 빈칸 (' + no + ')' }); continue; }
      var sys = toNum(cell(row, 'sys'));
      if (sys === null) { sys = 0; out.blankQty++; }
      if (isNaN(sys)) { out.skipped.push({ row: r + 1, why: '수량을 숫자로 못 읽음 (' + no + ': ' + str(cell(row, 'sys')) + ')' }); continue; }
      var price = toNum(cell(row, 'price')), amt = toNum(cell(row, 'amt'));
      if (isNaN(price)) price = null;
      if (isNaN(amt)) amt = null;
      if (price == null && amt != null && sys) price = amt / sys;
      if (price == null) { price = 0; out.noPrice++; }
      if (amt == null) amt = sys * price;
      var it = {
        no: no, code: code, name: str(cell(row, 'name')), spec: str(cell(row, 'spec')), unit: str(cell(row, 'unit')),
        wh: wh, loc: loc, mtype: str(cell(row, 'mtype')), mkind: str(cell(row, 'mkind')),
        sys: sys, price: price, amt: amt, row: r + 1
      };
      if (byNo[no]) {
        // 같은 열쇠가 또 나오면(같은 자재·같은 위치가 로트별로 나뉜 ERP 등) 수량·금액을 합칩니다
        var a = byNo[no];
        a.sys += sys; a.amt += amt; a.price = a.sys ? a.amt / a.sys : a.price;
        out.merged++;
        continue;
      }
      byNo[no] = it; out.items.push(it);
    }
    if (out.merged) out.warnings.push('같은 재고번호(또는 같은 자재·창고·위치)가 ' + out.merged + '번 더 나와 수량·금액을 합쳤습니다.');
    if (out.blankQty) out.warnings.push('수량 빈칸 ' + out.blankQty + '행은 0 으로 읽었습니다.');
    if (out.noPrice) out.warnings.push('단가·금액이 없는 ' + out.noPrice + '행은 금액 차이를 0 으로 셉니다.');
    if (out.generatedKey) out.warnings.push('재고번호 열이 없어 「자재코드@창고/위치」를 재고번호로 씁니다.');
    return out;
  }
  function pickSheet(sheets) {
    var best = null, bestScore = -1;
    (sheets || []).forEach(function (s) {
      var d = detectColumns(s.aoa);
      var sc = d.missing.length ? -1 : Object.keys(d.map).length * 1000 + (s.aoa.length - d.headerRow);
      if (sc > bestScore) { bestScore = sc; best = s; }
    });
    return bestScore >= 0 ? best : null;
  }
  function headerSignature(det) { return det && det.headers ? det.headers.map(norm).join('|') : ''; }

  /* ── 4. 실사 회차 · 작업 배정 ──────────────────────────────── */
  function validBaseAt(v) { return /^\d{4}-\d\d-\d\dT\d\d:\d\d(:\d\d)?$/.test(str(v)); }
  /* opts: { title, baseAt('YYYY-MM-DDTHH:MM'), sourceFile, unitMode('wh'|'zone'), id?, now? } */
  function makeSession(opts) {
    opts = opts || {};
    if (!validBaseAt(opts.baseAt)) throw new Error('기준 일자·시각을 넣어 주세요(ERP 에서 재고를 내려받은 시각).');
    var baseAt = opts.baseAt.length === 16 ? opts.baseAt + ':00' : opts.baseAt;
    var now = opts.now || localIso();
    var id = opts.id || ('ST-' + baseAt.slice(0, 16).replace(/[-:T]/g, '') + '-' + Math.random().toString(36).slice(2, 6).toUpperCase());
    return {
      id: id, title: str(opts.title) || (baseAt.slice(0, 7) + ' 정기 재고실사'), baseAt: baseAt,
      createdAt: now, sourceFile: str(opts.sourceFile), unitMode: opts.unitMode === 'zone' ? 'zone' : 'wh', orderVer: 1
    };
  }
  /* 저장위치 앞자리(「A-01-03」→「A」, 「2F_R12」→「2F」)를 구역으로 봅니다 */
  function zoneOf(loc) { var s = str(loc); if (!s) return '(위치 없음)'; return s.split(/[-_\s\/.]/)[0] || s; }
  function unitKey(item, mode) { return mode === 'zone' ? item.wh + ' / ' + zoneOf(item.loc) : item.wh; }
  function unitsOf(items, mode) {
    var by = {}, list = [];
    (items || []).forEach(function (it) {
      var k = unitKey(it, mode);
      if (!by[k]) { by[k] = { key: k, wh: it.wh, zone: mode === 'zone' ? zoneOf(it.loc) : '', items: 0, sysAmt: 0 }; list.push(by[k]); }
      by[k].items++; by[k].sysAmt += it.amt || 0;
    });
    return list.sort(function (a, b) { return cmp(a.key, b.key); });
  }
  /* 담당자 이름 목록으로 배정 단위를 나눕니다 — 품목 수가 많은 단위부터 가장 덜 맡은 사람에게(창고는 쪼개지 않음) */
  function autoAssign(units, names) {
    names = (names || []).map(str).filter(Boolean);
    var out = {};
    if (!names.length) return out;
    var load = names.map(function () { return 0; });
    units.slice().sort(function (a, b) { return b.items - a.items || cmp(a.key, b.key); }).forEach(function (u) {
      var k = 0; for (var i = 1; i < names.length; i++) if (load[i] < load[k]) k = i;
      out[u.key] = names[k]; load[k] += u.items;
    });
    return out;
  }
  function assigneeOf(item, session, assign) { return (assign || {})[unitKey(item, session ? session.unitMode : 'wh')] || ''; }
  function assignedNames(assign) {
    var s = {}; Object.keys(assign || {}).forEach(function (k) { if (assign[k]) s[assign[k]] = 1; });
    return Object.keys(s).sort(cmp);
  }

  /* 작업지시서 엑셀 — 「지시정보」 시트(기준 일자·시각·지시서 ID·버전) + 전체 + 담당자별 시트.
     현장에서는 실사 수량·사유·특이사항·확인자·확인 시각 칸을 채웁니다(종이로 인쇄해 적고 사무실에서 옮겨도 됨). */
  var ORDER_HEAD = ['재고번호', '창고', '저장위치', '자재코드', '자재명', '규격', '단위', '자재유형', '자재타입', '시스템수량', '담당자', '실사수량', '사유', '특이사항', '확인자', '확인시각'];
  function orderInfoAoa(session, items, assign) {
    var names = assignedNames(assign), per = {};
    items.forEach(function (it) { var a = assigneeOf(it, session, assign) || '(미배정)'; per[a] = (per[a] || 0) + 1; });
    var aoa = [
      ['재고실사 작업지시서'],
      ['실사명', session.title],
      ['지시서 ID', session.id],
      ['지시서 버전', session.orderVer || 1],
      ['기준 일자·시각', fmtTime(session.baseAt)],
      ['작성 시각', fmtTime(session.createdAt)],
      ['ERP 파일', session.sourceFile || ''],
      ['배정 단위', session.unitMode === 'zone' ? '창고·구역' : '창고'],
      ['품목 수', items.length],
      [],
      ['담당자', '품목 수']
    ];
    names.concat(per['(미배정)'] ? ['(미배정)'] : []).forEach(function (n) { aoa.push([n, per[n] || 0]); });
    aoa.push([]);
    aoa.push(['사유 구분', REASONS.join(' / ')]);
    aoa.push(['작성 방법', '실사수량을 적고, 시스템수량과 다르면 사유를 위 구분에서 골라 적습니다. 특이사항·확인자·확인시각도 함께 적어 주세요.']);
    return aoa;
  }
  function orderRow(it, session, assign) {
    return [it.no, it.wh, it.loc, it.code, it.name, it.spec, it.unit, it.mtype, it.mkind, it.sys, assigneeOf(it, session, assign), null, null, null, null, null];
  }
  function sortForWalk(items) {
    // 현장에서 걷는 순서: 창고 → 저장위치 → 재고번호
    return items.slice().sort(function (a, b) { return cmp(a.wh, b.wh) || cmp(a.loc, b.loc) || cmp(a.no, b.no); });
  }
  function orderSheets(session, items, assign) {
    var sorted = sortForWalk(items);
    var sheets = [{ name: '지시정보', aoa: orderInfoAoa(session, items, assign) },
      { name: '작업지시서', aoa: [ORDER_HEAD].concat(sorted.map(function (it) { return orderRow(it, session, assign); })) }];
    assignedNames(assign).forEach(function (n) {
      var mine = sorted.filter(function (it) { return assigneeOf(it, session, assign) === n; });
      sheets.push({ name: safeSheetName(n, sheets), aoa: [ORDER_HEAD].concat(mine.map(function (it) { return orderRow(it, session, assign); })) });
    });
    return sheets;
  }
  function safeSheetName(n, sheets) {
    var base = String(n).replace(/[\\\/?*\[\]:]/g, '').slice(0, 28) || '시트', name = base, i = 2;
    while (sheets.some(function (s) { return s.name === name; })) name = base.slice(0, 25) + '_' + (i++);
    return name;
  }
  /* 작업지시서 엑셀 다시 읽기(휴대폰에 지시서를 넣을 때, 종이 기록을 옮긴 파일을 합칠 때).
     sheets: [{name, aoa}] → { session, items, assign, records, warnings } 또는 { error } */
  function parseOrderWorkbook(sheets, opts) {
    opts = opts || {};
    var info = (sheets || []).filter(function (s) { return s.name === '지시정보'; })[0];
    if (!info) return { error: '「지시정보」 시트가 없습니다. 이 도구에서 내려받은 작업지시서 엑셀인지 확인해 주세요.' };
    var kv = {};
    info.aoa.forEach(function (r) { if (r && str(r[0])) kv[str(r[0])] = r[1]; });
    var baseAt = toDateTime(kv['기준 일자·시각']);
    if (!str(kv['지시서 ID']) || !baseAt) return { error: '지시정보에 지시서 ID·기준 일자·시각이 없습니다.' };
    var session = {
      id: str(kv['지시서 ID']), title: str(kv['실사명']), baseAt: baseAt, createdAt: toDateTime(kv['작성 시각']) || '',
      sourceFile: str(kv['ERP 파일']), unitMode: str(kv['배정 단위']) === '창고·구역' ? 'zone' : 'wh', orderVer: Number(kv['지시서 버전']) || 1
    };
    var main = sheets.filter(function (s) { return s.name === '작업지시서'; })[0];
    if (!main) return { error: '「작업지시서」 시트가 없습니다.' };
    var p = parseErp(main.aoa);
    if (p.det.missing.length) return { error: '작업지시서 시트의 열을 읽지 못했습니다.' };
    var assign = {}, aCol = p.det.map.assignee;
    p.items.forEach(function (it) {
      var row = main.aoa[it.row - 1] || [];
      var a = aCol == null ? '' : str(row[aCol]);
      if (a) assign[unitKey(it, session.unitMode)] = a;
    });
    var rec = parseCountSheet(main.aoa, { sessionId: session.id, fileName: opts.fileName, items: p.items });
    // 담당자별 시트에도 적었을 수 있어 함께 읽습니다(같은 기록은 mergeRecords 에서 한 번만)
    sheets.forEach(function (s) {
      if (s.name === '지시정보' || s.name === '작업지시서') return;
      var r2 = parseCountSheet(s.aoa, { sessionId: session.id, fileName: opts.fileName, items: p.items });
      rec.records = mergeRecords(rec.records, r2.records).list;
      rec.warnings = rec.warnings.concat(r2.warnings);
    });
    return { session: session, items: p.items.map(function (it) { var o = {}; Object.keys(it).forEach(function (k) { o[k] = it[k]; }); o.amt = it.sys * it.price; return o; }), assign: assign, records: rec.records, warnings: p.warnings.filter(function (w) { return !/단가·금액/.test(w); }).concat(rec.warnings) };
  }

  /* ── 5. 현장 기록 ───────────────────────────────────────────── */
  function matchReason(text) {
    var t = str(text);
    if (!t) return '';
    if (REASONS.indexOf(t) >= 0) return t;
    var n = norm(t);
    for (var i = 0; i < REASONS.length; i++) {
      var r = REASONS[i];
      if (norm(r) === n || REASON_ALIASES[r].indexOf(n) >= 0) return r;
    }
    for (var j = 0; j < REASONS.length; j++) {
      var rr = REASONS[j];
      if (REASON_ALIASES[rr].some(function (a) { return a.length >= 2 && n.indexOf(a) >= 0; })) return rr;
    }
    return '기타';
  }
  var seq = 0;
  function newRid(dev) { seq = (seq + 1) % 1679616; return (dev || 'dev') + '-' + Date.now().toString(36) + '-' + seq.toString(36) + Math.random().toString(36).slice(2, 5); }
  /* 현장 입력 하나 점검. input: { no, qty, reason, note, by, at?, dev?, photo?, extra? }, item: 재고 품목(없으면 목록에 없는 자재)
     반환: { ok, errors:{칸:문장}, warnings:[], record } */
  function validateCount(input, item, opts) {
    opts = opts || {};
    var errors = {}, warnings = [];
    var qty = toNum(input.qty);
    if (qty === null) errors.qty = '실사 수량을 넣어 주세요(없으면 0).';
    else if (isNaN(qty)) errors.qty = '숫자로 넣어 주세요.';
    else if (qty < 0) errors.qty = '0 이상으로 넣어 주세요.';
    var by = str(input.by);
    if (!by) errors.by = '작성자 이름을 넣어 주세요(처음 한 번만).';
    var extra = null;
    if (!item) {
      var x = input.extra || {};
      if (!str(x.code) && !str(x.name)) errors.extra = '목록에 없는 자재는 자재코드나 자재명을 적어 주세요.';
      if (!str(x.wh)) errors.wh = '창고를 골라 주세요.';
      extra = { code: str(x.code), name: str(x.name), wh: str(x.wh), loc: str(x.loc), unit: str(x.unit) };
    }
    var sys = item ? item.sys : 0;
    var reason = input.reason ? matchReason(input.reason) : '';
    var diff = qty != null && !isNaN(qty) ? round(qty - sys, 6) : null;
    if (diff != null && diff !== 0 && !reason) errors.reason = '시스템 수량과 ' + fmtSigned(diff) + ' 차이가 있습니다. 사유를 골라 주세요.';
    if (diff === 0 && reason) warnings.push('수량이 같아 사유는 참고로만 남깁니다.');
    if (reason === '기타' && !str(input.note)) errors.note = '「기타」는 특이사항에 내용을 적어 주세요.';
    if (item && qty != null && !isNaN(qty) && sys > 0 && Math.abs(diff) / sys >= 0.5 && Math.abs(diff) >= 10) warnings.push('차이가 시스템 수량의 ' + pctText(Math.abs(diff) / sys, 0) + ' 입니다. 단위(EA·BOX)를 한 번 더 확인해 주세요.');
    var ok = !Object.keys(errors).length;
    var no = item ? item.no : 'NEW-' + searchKey(extra && (extra.code || extra.name)).toUpperCase().slice(0, 20) + '@' + (extra ? extra.wh : '');
    var rec = ok ? {
      rid: input.rid || newRid(input.dev), no: no, qty: qty, reason: diff === 0 ? (reason || '') : reason, note: str(input.note),
      by: by, at: input.at || localIso(), dev: str(input.dev), src: str(input.src) || '현장 입력', photo: input.photo || null, sessionId: str(opts.sessionId)
    } : null;
    if (rec && extra) rec.extra = extra;
    return { ok: ok, errors: errors, warnings: warnings, record: rec, diff: diff };
  }
  /* 종이 기록을 옮긴 엑셀(작업지시서 + 실사 수량 칸) → 기록. 실사 수량이 빈 줄은 아직 안 센 것으로 둡니다. */
  function parseCountSheet(aoa, opts) {
    opts = opts || {};
    var det = detectColumns(aoa, opts.overrides, 'count');
    var out = { det: det, records: [], warnings: [], blank: 0, unknown: [] };
    if (det.missing.length) return out;
    var m = det.map, byNo = {};
    (opts.items || []).forEach(function (it) { byNo[it.no] = it; });
    function cell(row, f) { return m[f] == null ? null : row[m[f]]; }
    var noReason = 0, noBy = 0;
    for (var r = det.headerRow + 1; r < aoa.length; r++) {
      var row = aoa[r] || [];
      if (isBlankRow(row) || isSummaryRow(row)) continue;
      var no = str(cell(row, 'no'));
      if (!no && m.code != null) { var code = str(cell(row, 'code')); if (code) no = makeKey(code, str(cell(row, 'wh')), str(cell(row, 'loc'))); }
      if (!no) continue;
      var cnt = toNum(cell(row, 'cnt'));
      if (cnt === null) { out.blank++; continue; }
      if (isNaN(cnt) || cnt < 0) { out.warnings.push((r + 1) + '행 ' + no + ': 실사 수량을 읽지 못했습니다(' + str(cell(row, 'cnt')) + ').'); continue; }
      if (opts.items && !byNo[no]) { out.unknown.push(no); continue; }
      var by = str(cell(row, 'by')) || str(cell(row, 'assignee')) || '';
      if (!by) { noBy++; by = '(확인자 미기재)'; }
      var at = toDateTime(cell(row, 'at')) || '';
      var reason = matchReason(cell(row, 'reason'));
      var it = byNo[no];
      if (it && round(cnt - it.sys, 6) !== 0 && !reason) { noReason++; }
      var src = '엑셀: ' + (opts.fileName || '종이 기록');
      out.records.push({
        rid: 'xl:' + (opts.sessionId || '') + '|' + no + '|' + by + '|' + at + '|' + cnt, no: no, qty: cnt, reason: reason, note: str(cell(row, 'note')),
        by: by, at: at, dev: 'excel', src: src, photo: null, sessionId: str(opts.sessionId)
      });
    }
    if (noReason) out.warnings.push('차이가 있는데 사유가 빈 줄 ' + noReason + '개 — 「' + NO_REASON + '」으로 집계됩니다.');
    if (noBy) out.warnings.push('확인자가 빈 줄 ' + noBy + '개 — 「(확인자 미기재)」로 둡니다.');
    if (out.unknown.length) out.warnings.push('작업지시서에 없는 재고번호 ' + out.unknown.length + '개는 건너뜁니다: ' + out.unknown.slice(0, 5).join(', ') + (out.unknown.length > 5 ? ' …' : ''));
    return out;
  }

  /* ── 6. 결과 파일 · 합치기 · 충돌 ───────────────────────────── */
  /* 담당자 휴대폰에서 내보내는 결과 파일(JSON). 사진은 넣을지 고를 수 있습니다(파일이 커짐). */
  function resultFile(session, records, meta) {
    meta = meta || {};
    return {
      kind: RESULT_KIND, schema: SCHEMA_VERSION, sessionId: session.id, sessionTitle: session.title, baseAt: session.baseAt,
      by: str(meta.by), dev: str(meta.dev), exportedAt: meta.now || localIso(),
      records: (records || []).map(function (r) { var o = {}; Object.keys(r).forEach(function (k) { o[k] = r[k]; }); if (!meta.withPhoto) o.photo = r.photo ? 'omitted' : null; return o; })
    };
  }
  /* 가져온 결과 파일 점검 — 다른 실사 회차의 파일이면 합치지 않습니다 */
  function checkResultFile(obj, session, items, fileName) {
    if (!obj || obj.kind !== RESULT_KIND || !Array.isArray(obj.records)) return { error: '이 도구의 결과 파일이 아닙니다.' };
    if (!session) return { error: '먼저 작업지시(실사 회차)를 만들거나 작업지시서를 넣어 주세요.' };
    if (obj.sessionId !== session.id) return { error: '다른 실사 회차의 결과 파일입니다(파일: ' + (obj.sessionTitle || obj.sessionId) + ' / 지금: ' + session.title + ').' };
    var byNo = {}; (items || []).forEach(function (it) { byNo[it.no] = 1; });
    var ok = [], unknown = [];
    obj.records.forEach(function (r) {
      if (!r || !r.rid || !r.no || typeof r.qty !== 'number') return;
      if (!byNo[r.no] && !r.extra) { unknown.push(r.no); return; }
      var o = {}; Object.keys(r).forEach(function (k) { o[k] = r[k]; });
      if (fileName && !o.file) o.file = fileName; // 원천 기록 연결: 어느 결과 파일로 들어왔는지
      ok.push(o);
    });
    return { records: ok, unknown: unknown, by: obj.by, exportedAt: obj.exportedAt };
  }
  /* 기록 합치기 — 같은 기록(rid)은 한 번만. 사진이 빠진 사본('omitted')이 사진 있는 기록을 덮지 않게 합니다. */
  function mergeRecords(existing, incoming) {
    var list = (existing || []).slice(), at = {}, added = 0, dup = 0;
    list.forEach(function (r, i) { at[r.rid] = i; });
    (incoming || []).forEach(function (r) {
      if (at[r.rid] != null) {
        dup++;
        var cur = list[at[r.rid]];
        if ((!cur.photo || cur.photo === 'omitted') && r.photo && r.photo !== 'omitted') list[at[r.rid]] = r;
        return;
      }
      at[r.rid] = list.length; list.push(r); added++;
    });
    return { list: list, added: added, dup: dup };
  }
  function byAt(a, b) { return cmp(a.at, b.at) || cmp(a.rid, b.rid); }
  /* 품목마다 지금 채택한 기록을 정합니다.
     · 같은 사람이 다시 센 것은 정정 → 그 사람의 마지막 기록
     · 서로 다른 사람의 마지막 기록끼리 수량이 다르면 「충돌」 — picks[재고번호] = rid 로 고르기 전까지 표시
     · 충돌이 없으면 가장 늦은 기록 */
  function resolveCounts(records, picks) {
    var by = {};
    (records || []).forEach(function (r) { (by[r.no] = by[r.no] || []).push(r); });
    var out = {};
    Object.keys(by).forEach(function (no) {
      var recs = by[no].sort(byAt), last = {};
      recs.forEach(function (r) { last[r.by] = r; });
      var cands = Object.keys(last).map(function (k) { return last[k]; }).sort(byAt);
      var qtys = {}; cands.forEach(function (r) { qtys[String(r.qty)] = 1; });
      var differ = Object.keys(qtys).length > 1;
      var pick = picks && picks[no] ? recs.filter(function (r) { return r.rid === picks[no]; })[0] : null;
      out[no] = {
        no: no, recs: recs, candidates: cands, current: pick || recs[recs.length - 1],
        conflict: differ && !pick, resolved: differ && !!pick, corrected: recs.length > cands.length
      };
    });
    return out;
  }
  function conflictList(resolved) { return Object.keys(resolved).map(function (k) { return resolved[k]; }).filter(function (x) { return x.conflict; }); }

  /* ── 7. 차이 대사 ──────────────────────────────────────────── */
  function cleanSettings(p) {
    var s = {}; p = p || {};
    Object.keys(DEFAULT_SETTINGS).forEach(function (k) { var v = Number(p[k]); s[k] = p[k] != null && p[k] !== '' && isFinite(v) && v >= 0 ? v : DEFAULT_SETTINGS[k]; });
    return s;
  }
  /* 목록에 없는 자재(현장 발견)를 품목으로 만듭니다 — 시스템 수량 0, 단가 모름 */
  function extraItems(records, items) {
    var have = {}; (items || []).forEach(function (it) { have[it.no] = 1; });
    var out = {}, list = [];
    (records || []).forEach(function (r) {
      if (!r.extra || have[r.no] || out[r.no]) return;
      out[r.no] = { no: r.no, code: r.extra.code, name: r.extra.name, spec: '', unit: r.extra.unit, wh: r.extra.wh, loc: r.extra.loc, mtype: '(목록에 없음)', mkind: '(목록에 없음)', sys: 0, price: 0, amt: 0, extra: true };
      list.push(out[r.no]);
    });
    return list;
  }
  /* 품목마다 한 줄: 시스템 vs 실사, 수량·금액 차이, 차이율, 허용 기준 판정, 원천 기록 */
  function varianceRows(db) {
    var S = cleanSettings(db.settings), session = db.session;
    var items = (db.items || []).concat(extraItems(db.records, db.items));
    var res = resolveCounts(db.records, db.picks);
    return items.map(function (it) {
      var rs = res[it.no], c = rs ? rs.current : null;
      var row = {
        no: it.no, code: it.code, name: it.name, spec: it.spec, unit: it.unit, wh: it.wh, loc: it.loc, zone: it.wh + ' / ' + zoneOf(it.loc),
        mtype: it.mtype || '(빈칸)', mkind: it.mkind || '(빈칸)', sys: it.sys, price: it.price, sysAmt: it.sys * it.price,
        assignee: it.extra ? (c ? c.by : '') : (assigneeOf(it, session, db.assign) || '(미배정)'), extra: !!it.extra,
        counted: !!c, cnt: null, diff: null, diffAmt: null, rate: null, status: '미실사', over: false, reason: '', note: '', by: '', at: '', rid: '', src: '', photo: false,
        recCount: rs ? rs.recs.length : 0, conflict: !!(rs && rs.conflict), resolved: !!(rs && rs.resolved), corrected: !!(rs && rs.corrected)
      };
      if (!c) return row;
      row.cnt = c.qty; row.diff = round(c.qty - it.sys, 6); row.diffAmt = row.diff * it.price;
      row.rate = it.sys ? row.diff / it.sys : (row.diff ? null : 0);
      row.reason = row.diff !== 0 ? (c.reason || NO_REASON) : (c.reason || '');
      row.note = c.note || ''; row.by = c.by; row.at = c.at; row.rid = c.rid; row.src = (c.src || '') + (c.file ? ' · ' + c.file : ''); row.photo = !!(c.photo);
      if (row.diff === 0) row.status = '일치';
      else {
        row.over = it.extra || (row.rate == null) || Math.abs(row.rate) * 100 > S.tolPct || Math.abs(row.diffAmt) > S.tolAmt;
        row.status = row.over ? '허용 초과' : '허용 안 차이';
      }
      return row;
    });
  }

  /* ── 8. 집계 (BI) ───────────────────────────────────────────── */
  function emptyAgg(key) { return { key: key, items: 0, counted: 0, matched: 0, diffItems: 0, overItems: 0, sysAmt: 0, cntAmt: 0, plusAmt: 0, minusAmt: 0, netAmt: 0, absAmt: 0, plusQty: 0, minusQty: 0, conflicts: 0, noReason: 0 }; }
  function addRow(a, r) {
    a.items++; a.sysAmt += r.sysAmt; if (r.conflict) a.conflicts++;
    if (!r.counted) return;
    a.counted++; a.cntAmt += r.cnt * r.price;
    if (r.diff === 0) { a.matched++; return; }
    a.diffItems++; if (r.over) a.overItems++; if (r.reason === NO_REASON) a.noReason++;
    if (r.diffAmt > 0) a.plusAmt += r.diffAmt; else a.minusAmt += r.diffAmt;
    if (r.diff > 0) a.plusQty += r.diff; else a.minusQty += r.diff;
    a.netAmt += r.diffAmt; a.absAmt += Math.abs(r.diffAmt);
  }
  function finish(a) {
    a.progress = a.items ? a.counted / a.items : 0;
    a.accuracy = a.counted ? a.matched / a.counted : null;
    a.amtAccuracy = a.sysAmt ? 1 - a.absAmt / a.sysAmt : null;
    return a;
  }
  function overall(rows) { var a = emptyAgg('전체'); rows.forEach(function (r) { addRow(a, r); }); return finish(a); }
  /* dim: wh · zone · mtype · mkind · assignee */
  function summarize(rows, dim) {
    var by = {}, list = [];
    rows.forEach(function (r) { var k = r[dim] || '(빈칸)'; if (!by[k]) { by[k] = emptyAgg(k); list.push(by[k]); } addRow(by[k], r); });
    list.forEach(finish);
    return list.sort(function (a, b) { return b.absAmt - a.absAmt || b.items - a.items || cmp(a.key, b.key); });
  }
  /* 사유별 — 차이가 있는 품목만. 사유가 빈 차이는 「사유 미입력」 */
  function reasonStats(rows) {
    var by = {}, list = REASONS.concat([NO_REASON]).map(function (k) { by[k] = { key: k, items: 0, plusAmt: 0, minusAmt: 0, netAmt: 0, absAmt: 0 }; return by[k]; });
    var total = 0;
    rows.forEach(function (r) {
      if (!r.counted || r.diff === 0) return;
      var a = by[r.reason] || by['기타'];
      a.items++; total++;
      if (r.diffAmt > 0) a.plusAmt += r.diffAmt; else a.minusAmt += r.diffAmt;
      a.netAmt += r.diffAmt; a.absAmt += Math.abs(r.diffAmt);
    });
    var absAll = list.reduce(function (s, a) { return s + a.absAmt; }, 0);
    list.forEach(function (a) { a.share = total ? a.items / total : 0; a.amtShare = absAll ? a.absAmt / absAll : 0; });
    return list.filter(function (a) { return a.items || REASONS.indexOf(a.key) >= 0; });
  }
  function topDiffs(rows, n) {
    return rows.filter(function (r) { return r.counted && r.diff !== 0; })
      .sort(function (a, b) { return Math.abs(b.diffAmt) - Math.abs(a.diffAmt) || Math.abs(b.diff) - Math.abs(a.diff) || cmp(a.no, b.no); })
      .slice(0, n == null ? 15 : n);
  }
  /* 시간대별 진행(확인 시각 기준, 시 단위) — 실사 당일 진척 보기 */
  function progressByHour(rows) {
    var by = {};
    rows.forEach(function (r) { if (r.counted && r.at) { var k = r.at.slice(0, 13); by[k] = (by[k] || 0) + 1; } });
    var keys = Object.keys(by).sort(), cum = 0;
    return keys.map(function (k) { cum += by[k]; return { key: k, label: k.slice(5, 10).replace('-', '/') + ' ' + k.slice(11, 13) + '시', n: by[k], cum: cum }; });
  }
  function analyze(db) {
    var rows = varianceRows(db), S = cleanSettings(db.settings);
    return {
      rows: rows, S: S, session: db.session, all: overall(rows),
      dims: { wh: summarize(rows, 'wh'), mtype: summarize(rows, 'mtype'), mkind: summarize(rows, 'mkind'), assignee: summarize(rows, 'assignee') },
      reasons: reasonStats(rows), top: topDiffs(rows, S.topN), conflicts: rows.filter(function (r) { return r.conflict; }), hours: progressByHour(rows),
      records: (db.records || []).length, files: (db.files || []).slice()
    };
  }

  /* ── 9. 보고서 (버전 · 원천 기록 연결) ───────────────────────── */
  /* 보고서를 낼 때마다 버전을 하나 올리고, 그때의 기준 시각·기록 수·결과 파일을 함께 남깁니다 */
  function nextReportMeta(db, opts) {
    opts = opts || {};
    var prev = db.reports || [];
    var an = opts.an || analyze(db);
    return {
      ver: prev.length ? prev[prev.length - 1].ver + 1 : 1, issuedAt: opts.now || localIso(), by: str(opts.by),
      sessionId: db.session ? db.session.id : '', baseAt: db.session ? db.session.baseAt : '',
      records: an.records, counted: an.all.counted, items: an.all.items, netAmt: round(an.all.netAmt, 0), files: (db.files || []).map(function (f) { return f.name; })
    };
  }
  function verText(meta) { return meta ? 'v' + meta.ver + ' (' + fmtTime(meta.issuedAt) + ' 발행)' : '초안(아직 발행 안 함)'; }
  function aggHead(label) { return [label, '품목 수', '실사 완료', '진행률(%)', '일치', '정확도(%)', '차이 품목', '허용 초과', '장부금액', '증가 금액', '감소 금액', '순차이 금액', '절대 차이 금액']; }
  function aggRow(a) {
    return [a.key, a.items, a.counted, round(a.progress * 100, 1), a.matched, a.accuracy == null ? '' : round(a.accuracy * 100, 1), a.diffItems, a.overItems,
      Math.round(a.sysAmt), Math.round(a.plusAmt), Math.round(a.minusAmt), Math.round(a.netAmt), Math.round(a.absAmt)];
  }
  var DETAIL_HEAD = ['재고번호', '창고', '저장위치', '자재코드', '자재명', '규격', '단위', '자재유형', '자재타입', '담당자', '시스템수량', '실사수량', '수량 차이', '단가', '차이 금액', '차이율(%)', '판정', '사유', '특이사항',
    '확인자', '확인 시각', '기록 ID', '원천(입력 경로)', '사진', '같은 품목 기록 수', '충돌·정정'];
  function detailRow(r) {
    return [r.no, r.wh, r.loc, r.code, r.name, r.spec, r.unit, r.mtype, r.mkind, r.assignee, r.sys, r.cnt == null ? '' : r.cnt, r.diff == null ? '' : r.diff, round(r.price, 2),
      r.diffAmt == null ? '' : Math.round(r.diffAmt), r.rate == null ? (r.counted && r.diff ? '신규' : '') : round(r.rate * 100, 2), r.status, r.reason, r.note,
      r.by, r.at ? fmtTime(r.at) : '', r.rid, r.src, r.photo ? '있음' : '', r.recCount || '',
      r.conflict ? '충돌(미해결)' : r.resolved ? '충돌 → 선택함' : r.corrected ? '같은 사람이 다시 셈' : ''];
  }
  /* 엑셀 결과서 시트들 — [{name, aoa}] */
  function reportSheets(db, an, meta) {
    an = an || analyze(db);
    var s = db.session || {}, a = an.all;
    var info = [
      ['재고실사 작업결과서'],
      ['보고서 버전', verText(meta)],
      ['실사명', s.title || ''], ['지시서 ID', s.id || ''], ['기준 일자·시각(ERP 재고)', fmtTime(s.baseAt)], ['ERP 파일', s.sourceFile || ''],
      ['품목 수', a.items], ['실사 완료', a.counted], ['진행률(%)', round(a.progress * 100, 1)], ['일치 품목', a.matched], ['정확도(%)', a.accuracy == null ? '' : round(a.accuracy * 100, 1)],
      ['차이 품목', a.diffItems], ['허용 초과', a.overItems], ['장부금액', Math.round(a.sysAmt)], ['순차이 금액', Math.round(a.netAmt)], ['절대 차이 금액', Math.round(a.absAmt)],
      ['허용 기준', '차이율 ' + an.S.tolPct + '% 또는 차이 금액 ' + fmtWon(an.S.tolAmt) + ' 넘으면 「허용 초과」'],
      ['미해결 충돌', an.conflicts.length], ['현장 기록 수', an.records],
      [],
      ['원천 기록 연결', '「차이 상세」·「전체 대사표」의 기록 ID 로 「기록 이력」 시트의 원래 입력(누가·언제·어느 경로로)을 찾을 수 있습니다.'],
      ['합친 결과 파일', (db.files || []).map(function (f) { return f.name + '(' + f.records + '건, ' + fmtTime(f.at) + ')'; }).join(' / ') || '없음(이 기기에서 입력)']
    ];
    if ((db.reports || []).length) { info.push([]); info.push(['발행 이력', '발행 시각', '기록 수', '실사 완료', '순차이 금액']); db.reports.forEach(function (m) { info.push(['v' + m.ver, fmtTime(m.issuedAt), m.records, m.counted, m.netAmt]); }); }
    var sheets = [{ name: '보고서 정보', aoa: info }];
    [['wh', '창고별'], ['mtype', '자재유형별'], ['mkind', '자재타입별'], ['assignee', '담당자별']].forEach(function (d) {
      sheets.push({ name: d[1], aoa: [aggHead(DIMS[d[0]].label)].concat(an.dims[d[0]].map(aggRow)).concat([aggRow(a)]) });
    });
    sheets.push({ name: '사유별', aoa: [['사유', '차이 품목', '비중(%)', '증가 금액', '감소 금액', '순차이 금액', '절대 차이 금액', '금액 비중(%)']].concat(an.reasons.map(function (x) {
      return [x.key, x.items, round(x.share * 100, 1), Math.round(x.plusAmt), Math.round(x.minusAmt), Math.round(x.netAmt), Math.round(x.absAmt), round(x.amtShare * 100, 1)];
    })) });
    sheets.push({ name: '차이 상세', aoa: [DETAIL_HEAD].concat(an.rows.filter(function (r) { return r.counted && r.diff !== 0; }).sort(function (x, y) { return Math.abs(y.diffAmt) - Math.abs(x.diffAmt); }).map(detailRow)) });
    sheets.push({ name: '전체 대사표', aoa: [DETAIL_HEAD].concat(sortForWalk(an.rows).map(detailRow)) });
    var res = resolveCounts(db.records, db.picks);
    sheets.push({ name: '기록 이력', aoa: [['기록 ID', '재고번호', '실사수량', '사유', '특이사항', '확인자', '확인 시각', '원천(입력 경로)', '받은 파일', '사진', '채택']].concat((db.records || []).slice().sort(byAt).map(function (r) {
      var cur = res[r.no] && res[r.no].current;
      return [r.rid, r.no, r.qty, r.reason || '', r.note || '', r.by, fmtTime(r.at), r.src || '', r.file || '', r.photo ? '있음' : '', cur && cur.rid === r.rid ? '채택' : '이전 기록'];
    })) });
    return sheets;
  }
  /* 글자 보고서(복사·AI 요약 원문) */
  function buildReportText(db, an, meta, aiText) {
    an = an || analyze(db);
    var s = db.session || {}, a = an.all, L = [];
    L.push('재고실사 결과 보고 — ' + (s.title || ''));
    L.push('보고서 버전: ' + verText(meta) + ' · 기준 일자·시각(ERP 재고): ' + fmtTime(s.baseAt) + ' · 지시서 ID: ' + (s.id || ''));
    L.push('');
    L.push('1. 총괄');
    L.push('- 대상 ' + fmtNum(a.items) + '품목 중 ' + fmtNum(a.counted) + '품목 실사(진행률 ' + pctText(a.progress) + '), 일치 ' + fmtNum(a.matched) + '품목(정확도 ' + pctText(a.accuracy) + ')');
    L.push('- 차이 ' + fmtNum(a.diffItems) + '품목(허용 초과 ' + fmtNum(a.overItems) + '), 증가 ' + fmtWon(a.plusAmt) + ' · 감소 ' + fmtWon(Math.abs(a.minusAmt)) + ' · 순차이 ' + fmtSigned(a.netAmt, true) + ' (장부금액 ' + fmtWon(a.sysAmt) + ')');
    if (an.conflicts.length) L.push('- 미해결 충돌 ' + an.conflicts.length + '품목 — 취합 화면에서 채택할 기록을 골라야 확정됩니다.');
    L.push('');
    L.push('2. 창고별');
    an.dims.wh.forEach(function (x) { L.push('- ' + x.key + ': ' + x.counted + '/' + x.items + ' 실사(' + pctText(x.progress) + '), 차이 ' + x.diffItems + '품목, 순차이 ' + fmtSigned(x.netAmt, true)); });
    L.push('');
    L.push('3. 사유별 (차이 품목)');
    an.reasons.filter(function (x) { return x.items; }).sort(function (x, y) { return y.absAmt - x.absAmt; }).forEach(function (x) { L.push('- ' + x.key + ': ' + x.items + '품목(' + pctText(x.share) + '), 절대 차이 ' + fmtWon(x.absAmt)); });
    L.push('');
    L.push('4. 차이 금액 상위');
    an.top.slice(0, 10).forEach(function (r, i) { L.push((i + 1) + '. ' + r.no + ' ' + (r.name || r.code) + ' [' + r.wh + '] 시스템 ' + fmtNum(r.sys) + ' → 실사 ' + fmtNum(r.cnt) + ' (' + fmtSigned(r.diff) + ', ' + fmtSigned(r.diffAmt, true) + ') 사유: ' + r.reason + ' · 기록 ' + r.rid); });
    if (aiText) { L.push(''); L.push('5. 요약 의견 (AI 초안, 검토 후 사용)'); L.push(aiText); }
    return L.join('\n');
  }

  /* ── 10. AI 프롬프트 (반자동) ───────────────────────────────── */
  /* 담당자·확인자 이름은 「담당1」 같은 별칭으로 가립니다. 자재코드·자재명은 기본으로 넣지 않습니다(창고·유형·타입·숫자만). */
  function buildAiPromptInfo(an, opts) {
    opts = opts || {};
    var mask = opts.mask !== false, map = {}, n = 0;
    function who(name) { if (!mask || !name) return name; if (!map[name]) map[name] = '담당' + (++n); return map[name]; }
    an.dims.assignee.forEach(function (x) { who(x.key); });
    var a = an.all, s = an.session || {}, L = [];
    L.push('너는 제조업 자재관리·회계감사 보조야. 아래는 재고실사 결과를 도구가 계산한 사실이야. 주어진 숫자 밖의 값은 만들지 말고, 추정은 「추정」이라고 밝혀줘.');
    L.push('요청: ① 경영진 보고용 요약 5줄 ② 차이가 몰린 곳(창고·자재유형·자재타입·사유)과 그 근거 숫자 ③ 다음 실사 전에 할 개선 조치 3가지(입출고 처리·위치 관리·라벨 등) ④ 현장에 다시 확인할 항목. 한국어 존댓말로 써줘.');
    L.push('');
    L.push('[실사 개요] ' + (s.title || '') + ' · 기준 일자·시각 ' + fmtTime(s.baseAt) + ' · 허용 기준: 차이율 ' + an.S.tolPct + '% 또는 차이 금액 ' + fmtWon(an.S.tolAmt));
    L.push('[총괄] 대상 ' + a.items + '품목, 실사 ' + a.counted + '품목(진행률 ' + pctText(a.progress) + '), 일치 ' + a.matched + '(정확도 ' + pctText(a.accuracy) + '), 차이 ' + a.diffItems + '품목(허용 초과 ' + a.overItems + '), 장부금액 ' + fmtWon(a.sysAmt) +
      ', 증가 ' + fmtWon(a.plusAmt) + ', 감소 ' + fmtWon(Math.abs(a.minusAmt)) + ', 순차이 ' + fmtSigned(a.netAmt, true) + (an.conflicts.length ? ', 미해결 충돌 ' + an.conflicts.length + '품목' : ''));
    function block(title, list) {
      L.push('[' + title + ']');
      list.forEach(function (x) { L.push('- ' + (title === '담당자별' ? who(x.key) : x.key) + ': 품목 ' + x.items + ', 실사 ' + x.counted + '(' + pctText(x.progress) + '), 정확도 ' + pctText(x.accuracy) + ', 차이 ' + x.diffItems + '(허용 초과 ' + x.overItems + '), 순차이 ' + fmtSigned(x.netAmt, true) + ', 절대 차이 ' + fmtWon(x.absAmt)); });
    }
    block('창고별', an.dims.wh); block('자재유형별', an.dims.mtype); block('자재타입별', an.dims.mkind); block('담당자별', an.dims.assignee);
    L.push('[사유별]');
    an.reasons.filter(function (x) { return x.items; }).forEach(function (x) { L.push('- ' + x.key + ': ' + x.items + '품목(' + pctText(x.share) + '), 증가 ' + fmtWon(x.plusAmt) + ', 감소 ' + fmtWon(Math.abs(x.minusAmt)) + ', 절대 차이 ' + fmtWon(x.absAmt)); });
    L.push('[차이 금액 상위 ' + Math.min(10, an.top.length) + '품목]');
    an.top.slice(0, 10).forEach(function (r, i) {
      L.push((i + 1) + '. ' + (opts.withItem ? (r.code || r.no) + ' ' + r.name + ' · ' : '') + r.wh + ' · ' + r.mtype + ' · ' + r.mkind + ' · 시스템 ' + fmtNum(r.sys) + ' → 실사 ' + fmtNum(r.cnt) + ' (' + fmtSigned(r.diff) + ', ' + fmtSigned(r.diffAmt, true) + ') · 사유 ' + r.reason);
    });
    var prompt = L.join('\n');
    var leaks = mask ? Object.keys(map).filter(function (name) { return name.length >= 2 && prompt.indexOf(name) >= 0; }) : [];
    return { prompt: prompt, map: map, leaks: leaks };
  }
  function unmaskText(text, map) {
    var out = String(text || '');
    Object.keys(map || {}).sort(function (a, b) { return map[b].length - map[a].length; }).forEach(function (name) {
      out = out.split(map[name]).join(name);
    });
    return out;
  }

  /* ── 11. 찾기 (현장 입력) ───────────────────────────────────── */
  function searchItems(items, q) {
    var k = searchKey(q);
    if (!k) return items.slice();
    return items.filter(function (it) { return [it.no, it.code, it.name, it.loc, it.spec].some(function (v) { return searchKey(v).indexOf(k) >= 0; }); });
  }

  /* ── 12. 저장 ───────────────────────────────────────────────── */
  function emptyDb() { return { schema: SCHEMA_VERSION, session: null, items: [], assign: {}, records: [], picks: {}, files: [], reports: [], settings: cleanSettings({}), aiNotes: '', mask: true, sample: false }; }
  function restoreDb(o) {
    var db = emptyDb();
    if (!o || typeof o !== 'object') return db;
    if (o.session && o.session.id) db.session = o.session;
    if (Array.isArray(o.items)) db.items = o.items.filter(function (x) { return x && x.no; });
    if (o.assign && typeof o.assign === 'object') db.assign = o.assign;
    if (Array.isArray(o.records)) db.records = o.records.filter(function (r) { return r && r.rid && r.no; });
    if (o.picks && typeof o.picks === 'object') db.picks = o.picks;
    if (Array.isArray(o.files)) db.files = o.files;
    if (Array.isArray(o.reports)) db.reports = o.reports;
    db.settings = cleanSettings(o.settings);
    if (typeof o.aiNotes === 'string') db.aiNotes = o.aiNotes;
    db.mask = o.mask !== false;
    db.sample = !!o.sample;
    return db;
  }

  return {
    SCHEMA_VERSION: SCHEMA_VERSION, RESULT_KIND: RESULT_KIND, ERP_FIELDS: ERP_FIELDS, COUNT_FIELDS: COUNT_FIELDS, FIELD_BY_ID: FIELD_BY_ID, REASONS: REASONS, NO_REASON: NO_REASON, DIMS: DIMS, DEFAULT_SETTINGS: DEFAULT_SETTINGS, ORDER_HEAD: ORDER_HEAD, DETAIL_HEAD: DETAIL_HEAD,
    str: str, norm: norm, toNum: toNum, round: round, colName: colName, localIso: localIso, toDateTime: toDateTime, fmtTime: fmtTime, fmtNum: fmtNum, fmtWon: fmtWon, fmtSigned: fmtSigned, pctText: pctText,
    matchField: matchField, detectColumns: detectColumns, parseErp: parseErp, pickSheet: pickSheet, headerSignature: headerSignature, isSummaryRow: isSummaryRow,
    validBaseAt: validBaseAt, makeSession: makeSession, zoneOf: zoneOf, unitKey: unitKey, unitsOf: unitsOf, autoAssign: autoAssign, assigneeOf: assigneeOf, assignedNames: assignedNames,
    orderSheets: orderSheets, parseOrderWorkbook: parseOrderWorkbook, sortForWalk: sortForWalk,
    matchReason: matchReason, newRid: newRid, validateCount: validateCount, parseCountSheet: parseCountSheet,
    resultFile: resultFile, checkResultFile: checkResultFile, mergeRecords: mergeRecords, resolveCounts: resolveCounts, conflictList: conflictList,
    cleanSettings: cleanSettings, extraItems: extraItems, varianceRows: varianceRows, overall: overall, summarize: summarize, reasonStats: reasonStats, topDiffs: topDiffs, progressByHour: progressByHour, analyze: analyze,
    nextReportMeta: nextReportMeta, verText: verText, reportSheets: reportSheets, buildReportText: buildReportText, buildAiPromptInfo: buildAiPromptInfo, unmaskText: unmaskText,
    searchItems: searchItems, emptyDb: emptyDb, restoreDb: restoreDb
  };
});

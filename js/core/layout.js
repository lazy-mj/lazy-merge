// ============================================================
// layout.js
// 양식(템플릿)의 구조를 알아낸다: 헤더 줄(1줄 또는 병합된 2줄), 표 열 범위,
// 순번 열, 샘플·예시 줄, 데이터 시작 줄, 표 아래 안내문.
// 그리고 제출 파일에서 같은 헤더를 찾아 열을 짝짓는다(열 순서·위쪽 줄 추가·시트 이름이 달라도).
// sheet = { grid, merges } (MergeGrid.readBook 결과). 줄·열 번호는 0부터 센다(엑셀 1행 = 0).
// ============================================================
(function (g) {
  "use strict";
  const T = g.MergeText;

  const SAMPLE_MARK = /(샘플|예시|sample|example|작성\s*예|기재\s*예)/i;
  const PLACEHOLDER = /^(o{2,}|x{2,}|0{3,}|ㅇ{2,}|○{2,}|홍길동)$/i;
  // "[작성 방법 안내]", "작성 방법 안내 ▶", "Sample 작성 예시 ▶" 처럼 헤더 바로 아래에 붙는 안내 줄
  const GUIDE_MARK = /^[\s\[(<【※*▶►◀●■]*(?:(?:sample|샘플|예시)\s*)?(?:(?:작성|기재|입력)\s*(?:방법|요령|예시|예|안내)(?![가-힣])|(?:sample|샘플|예시)\s*[\])>】▶►:]*\s*$)/i;
  const FOOTER_MARK = /^(합계|소계|총계|계|total|sum)$/i;

  const isText = (cell) => cell && cell.t === "s" && String(cell.v).trim() !== "";
  const textAt = (grid, r, c) => T.cellText((grid[r] || [])[c]);

  // (r, c)를 덮는 병합 범위
  function mergeAt(merges, r, c) {
    return (merges || []).find((m) => m.s.r <= r && r <= m.e.r && m.s.c <= c && c <= m.e.c) || null;
  }

  // r줄을 헤더로 볼 때의 열 이름들. 아래 줄과 병합으로 묶인 2줄 헤더면 합쳐서 읽는다
  // ("활용부서" 아래 "직할부서/본부/실" → "활용부서 › 직할부서" ...)
  function headerAt(sheet, r) {
    const grid = sheet.grid, merges = sheet.merges || [];
    const row = grid[r] || [];
    const below = grid[r + 1] || [];
    // 2줄 헤더: 헤더 줄에서 시작해 아래 줄까지 내려오는 세로 병합이 있거나,
    // 가로 병합된 칸 아래에 글자 칸이 2개 이상 있음
    const vMerge = merges.some((m) => m.s.r === r && m.e.r >= r + 1 && isText(row[m.s.c]));
    const subUnderH = merges
      .filter((m) => m.s.r === r && m.e.r === r && m.e.c > m.s.c && isText(row[m.s.c]))
      .reduce((n, m) => n + below.slice(m.s.c, m.e.c + 1).filter(isText).length, 0);
    const twoRow = vMerge || subUnderH >= 2;
    const width = Math.max(row.length, twoRow ? below.length : 0);
    const labels = [];
    for (let c = 0; c < width; c++) {
      const own = T.cellText(row[c]);
      const hm = mergeAt(merges, r, c);
      const top = own || (hm && hm.s.r === r && hm.s.c < c ? textAt(grid, r, hm.s.c) : "");
      if (!twoRow) {
        if (own && isText(row[c])) labels.push({ col: c, label: own });
        continue;
      }
      const vm = mergeAt(merges, r + 1, c);
      const sub = vm && vm.s.r < r + 1 ? "" : isText(below[c]) ? T.cellText(below[c]) : "";
      if (sub && top && sub !== top) labels.push({ col: c, label: `${T.shortLabel(top)} › ${sub}`, parent: top, sub });
      else if (sub || top) labels.push({ col: c, label: sub || top });
    }
    return { rows: twoRow ? 2 : 1, labels: mainCluster(labels) };
  }

  // 헤더 칸 사이가 3칸 넘게 비면 다른 덩어리로 보고, 가장 큰 덩어리만 표로 친다
  // (헤더 줄 저 오른쪽에 흘린 글자 하나 때문에 표 너비가 1만 칸이 되지 않게)
  function mainCluster(labels) {
    if (labels.length < 2) return labels;
    const groups = [[labels[0]]];
    for (let i = 1; i < labels.length; i++) {
      if (labels[i].col - labels[i - 1].col > 4) groups.push([]);
      groups[groups.length - 1].push(labels[i]);
    }
    return groups.reduce((a, b) => (b.length > a.length ? b : a));
  }

  // 템플릿의 헤더 줄: 위쪽 40줄 중 열 이름이 가장 많은 줄(3칸 이상)
  function findTemplateHeader(sheet) {
    let best = null;
    for (let r = 0; r < Math.min(sheet.grid.length, 40); r++) {
      const row = sheet.grid[r] || [];
      const n = row.filter(isText).length;
      // 윗줄에 묶음 제목만 2개 있는 2줄 헤더("대여 상태", "반출 이력")도 헤더 후보
      const bands = n < 3 ? (sheet.merges || []).filter((m) => m.s.r === r && m.e.r === r && m.e.c > m.s.c && isText(row[m.s.c])).length : 0;
      if (n < 3 && bands < 2) continue;
      const h = headerAt(sheet, r);
      if (!best || h.labels.length > best.h.labels.length) best = { r, h };
    }
    return best;
  }

  // 칸마다 "예) 8000", "○ 예) 분산형 …"처럼 적어 둔 예시
  const EXAMPLE_PREFIX = /^[\s○ㅇ●•·*\-]*예\s*[)）]/;
  const isExampleCell = (c) => isText(c) && EXAMPLE_PREFIX.test(T.cellText(c));

  function isSampleRow(row, seqCol) {
    if (!row) return false;
    // "예)" 칸이 3개 이상이고 채운 칸의 40% 이상이면 손대지 않은 예시 줄. 한두 칸만 남은 것은 고쳐 쓰다 만 응답이다
    const ex = row.filter(isExampleCell).length;
    if (ex >= 3 && ex >= row.filter((c) => T.cellText(c)).length * 0.4) return true;
    const first = row.find((c) => c && T.cellText(c) !== "");
    const seq = seqCol >= 0 ? T.cellText(row[seqCol]) : "";
    if (SAMPLE_MARK.test(seq) || (first && SAMPLE_MARK.test(T.cellText(first)) && T.cellText(first).length <= 12)) return true;
    // oooo, OOOO, 홍길동 같은 자리채움 글자가 2칸 이상
    return row.filter((c) => PLACEHOLDER.test(T.cellText(c))).length >= 2;
  }

  // 헤더 바로 아래에 이어지는 줄에만 쓴다 (데이터 한가운데의 "샘플 …" 같은 값과 헷갈리지 않게)
  function isGuideRow(row, seqCol) {
    return isSampleRow(row, seqCol) || !!row && row.some((c) => isText(c) && GUIDE_MARK.test(T.cellText(c)));
  }

  // 같은 표인지: 열 이름을 공백·줄바꿈·괄호 설명은 무시하고 이어 붙인 것
  const tableKey = (tpl) => tpl.cols.map((c) => T.headerFirstLine(c.label)).join("\u0001");

  // 표 위에 적힌 제목. 제목 행이 똑같은 시트들이 서로 다른 양식인지 가를 때 쓴다
  function titleOf(sheet, headerRow) {
    for (let r = 0; r < headerRow; r++) {
      const t = (sheet.grid[r] || []).map(T.cellText).find(Boolean);
      if (t) return t.replace(/\s+/g, "");
    }
    return "";
  }

  // 표가 끝나는 줄: 첫 글자 칸이 "합계/소계/계" 이거나 "※"로 시작하는 안내문
  function isFooterRow(row) {
    const first = (row || []).map(T.cellText).find(Boolean);
    return !!first && (FOOTER_MARK.test(first.replace(/\s/g, "")) || /^※/.test(first));
  }

  // "활용 AI 1 | 요금제 | 용도 | 활용 AI 2 | 요금제 | 용도"처럼 되풀이되는 열 이름에 앞쪽 묶음 이름을 붙인다
  // (안내 문구에서 어느 "용도"인지 알 수 있게). c.lead = 묶음의 첫 열
  function nameRepeats(cols) {
    const count = new Map();
    for (const c of cols) count.set(c.short, (count.get(c.short) || 0) + 1);
    let lead = null;
    for (const c of cols) {
      if (count.get(c.short) === 1) { lead = c; continue; }
      if (lead && !c.short.includes("›")) { c.lead = lead.col; c.short = `${lead.short} › ${c.short}`; }
    }
  }

  function analyzeTemplate(sheet) {
    const grid = sheet.grid;
    const found = findTemplateHeader(sheet);
    if (!found) return null;
    const headerRow = found.r, headerRows = found.h.rows;
    const cols = found.h.labels.map((l) => ({
      col: l.col, label: l.label, short: T.shortLabel(l.sub ? l.label : l.label),
      seq: !l.parent && T.isSeqHeader(l.label), date: T.isDateHeader(l.sub || l.label),
    }));
    nameRepeats(cols);
    const firstCol = cols[0].col, lastCol = cols[cols.length - 1].col;
    const seqCol = (cols.find((x) => x.seq) || { col: -1 }).col;

    // 헤더 바로 아래 샘플·예시 줄(들)
    const sampleRows = [];
    let r = headerRow + headerRows;
    while (r < grid.length && isGuideRow(grid[r], seqCol)) { sampleRows.push(r); r++; }
    const dataStart = r;

    let footerRow = -1;
    for (let rr = dataStart; rr < grid.length; rr++) if (isFooterRow(grid[rr])) { footerRow = rr; break; }
    // 그중 예시 줄만 ("작성 방법 안내" 줄은 빼고). 예시가 남아 있는 파일을 양식으로 먼저 고를 때 쓴다
    const exampleRows = sampleRows.filter((i) => isSampleRow(grid[i], seqCol) || grid[i].some((c) => isText(c) && GUIDE_MARK.test(T.cellText(c)) && SAMPLE_MARK.test(T.cellText(c).slice(0, 20)) && !/안내/.test(T.cellText(c).slice(0, 20))));
    return { headerRow, headerRows, cols, firstCol, lastCol, seqCol, sampleRows, exampleRows, dataStart, footerRow };
  }

  // 제출 파일 한 시트에서 템플릿 헤더를 찾고 열을 짝짓는다
  // 반환: { headerRow, headerRows, map: {tplCol: srcCol}, score, missing:[label], extra:[{col,label}] }
  function matchSheet(sheet, tpl) {
    let best = null;
    for (let r = 0; r < Math.min(sheet.grid.length, 60); r++) {
      if ((sheet.grid[r] || []).filter(isText).length < 2) continue;
      const h = headerAt(sheet, r);
      if (h.labels.length < 2) continue;
      const m = assignColumns(tpl.cols, h.labels);
      if (!best || m.score > best.score) best = { headerRow: r, headerRows: h.rows, labels: h.labels, ...m };
    }
    if (!best) return null;
    const used = new Set(Object.values(best.map));
    best.missing = tpl.cols.filter((x) => !x.seq && best.map[x.col] == null).map((x) => x.short); // 순번은 다시 매기므로 없어도 됨
    best.extra = best.labels.filter((l) => !used.has(l.col) && !T.isSeqHeader(l.label));
    return best;
  }

  // 1:1 짝짓기 (점수 높은 쌍부터), 같은 점수면 같은 순서 위치를 우선
  function assignColumns(tplCols, labels) {
    const pairs = [];
    tplCols.forEach((tc, ti) => {
      labels.forEach((sl, si) => {
        const s = T.headerScore(tc.label, sl.label);
        if (s > 0) pairs.push({ tc: tc.col, sc: sl.col, s: s - Math.abs(ti - si) * 0.001 });
      });
    });
    pairs.sort((a, b) => b.s - a.s);
    const map = {}, usedT = new Set(), usedS = new Set();
    let score = 0;
    for (const p of pairs) {
      if (usedT.has(p.tc) || usedS.has(p.sc)) continue;
      map[p.tc] = p.sc; usedT.add(p.tc); usedS.add(p.sc); score += p.s;
    }
    return { map, score };
  }

  g.MergeLayout = { analyzeTemplate, matchSheet, tableKey, titleOf, isExampleCell, isSampleRow, isGuideRow, isFooterRow, headerAt };
})(typeof window !== "undefined" ? window : globalThis);

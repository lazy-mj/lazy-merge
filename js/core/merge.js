// ============================================================
// merge.js
// 전체 흐름: 파일들 → 틀(기준 양식) 고르기 → 파일마다 줄 뽑기 → 확인할 것 찾기.
// 틀은 사람이 고르지 않아도 된다: 다른 파일들과 헤더가 가장 많이 겹치는 파일,
// 그중에서도 데이터가 적은 파일(빈 양식)을 우선 고른다.
// ============================================================
(function (g) {
  "use strict";
  const L = g.MergeLayout, X = g.MergeExtract, C = g.MergeChecks;

  // 파일 하나에서 틀로 쓸 시트와 구조 (헤더 칸이 가장 많은 시트)
  function analyzeAsBase(book) {
    let best = null;
    for (const sh of book.sheets) {
      if (sh.hidden) continue;
      const tpl = L.analyzeTemplate(sh);
      if (tpl && (!best || tpl.cols.length > best.tpl.cols.length)) best = { sheet: sh, tpl };
    }
    return best;
  }

  // files: [{ name, book }] → 틀로 쓸 파일의 번호(없으면 -1)
  function pickBase(files) {
    const cands = files.map((f, i) => ({ i, base: analyzeAsBase(f.book) })).filter((c) => c.base);
    if (!cands.length) return -1;
    let best = null;
    for (const c of cands) {
      let score = 0;
      for (const other of files) {
        if (other === files[c.i]) continue;
        let m = null;
        for (const sh of other.book.sheets) {
          const mm = L.matchSheet(sh, c.base.tpl);
          if (mm && (!m || mm.score > m.score)) m = mm;
        }
        if (!m) continue;
        // 겹치는 열은 +, 다른 파일에만 있는 열·이 파일에만 있는 열은 -
        score += Object.keys(m.map).length - 0.5 * m.extra.length - 0.5 * m.missing.length;
      }
      // 데이터가 적을수록(빈 양식) 조금 우선
      const own = X.extractFile(files[c.i].name, { sheets: [c.base.sheet] }, c.base.tpl);
      const key = { score, rows: own.rows.length, i: c.i };
      if (!best || key.score > best.score + 1e-9 || (Math.abs(key.score - best.score) < 1e-9 && key.rows < best.rows)) best = key;
    }
    return best.i;
  }

  // files: [{ name, book }], baseIndex → { base, tpl, period, results, rows, issues }
  function run(files, baseIndex) {
    const baseFile = files[baseIndex];
    const base = analyzeAsBase(baseFile.book);
    if (!base) throw new Error(`"${baseFile.name}"에서 헤더 줄을 찾지 못해 틀로 쓸 수 없어요.`);
    const tpl = base.tpl;
    const period = C.findPeriod(base.sheet.grid, tpl.headerRow);
    const results = files.map((f) => X.extractFile(f.name, f === baseFile ? { sheets: [base.sheet] } : f.book, tpl));
    const rows = [].concat(...results.map((r) => r.rows));
    const issues = [].concat(...results.map((r) => r.issues), C.run(rows, tpl, period));
    return { baseIndex, sheetName: base.sheet.name, tpl, period, results, rows, issues };
  }

  g.MergeCore = { pickBase, run, analyzeAsBase };
})(typeof window !== "undefined" ? window : globalThis);

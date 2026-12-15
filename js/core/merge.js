// ============================================================
// merge.js
// 전체 흐름: 파일들 → 틀(기준 양식) 고르기 → 파일마다 줄 뽑기 → 확인할 것 찾기.
// 틀은 사람이 고르지 않아도 된다: 다른 파일들과 헤더가 가장 많이 겹치는 파일,
// 그중에서도 데이터가 적은 파일(빈 양식)을 우선 고른다.
// ============================================================
(function (g) {
  "use strict";
  const L = g.MergeLayout, X = g.MergeExtract, C = g.MergeChecks, O = g.MergeOverlay;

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
    // 헤더가 똑같은 파일끼리는 점수도 같으니 묶음마다 한 번만 견준다 (파일이 많을 때 느려지지 않게)
    const sigOf = (c) => c.base.tpl.cols.map((x) => x.label).join("\u0001");
    const groupScore = new Map();
    // 견줄 상대는 파일이 많으면 고르게 8개만
    const step = Math.max(1, Math.ceil(files.length / 8));
    const sample = files.filter((_, i) => i % step === 0);
    let best = null;
    for (const c of cands) {
      const sig = sigOf(c);
      if (groupScore.has(sig)) {
        const own = X.extractFile(files[c.i].name, { sheets: [c.base.sheet] }, c.base.tpl);
        const key = { score: groupScore.get(sig), rows: own.rows.length, i: c.i };
        if (Math.abs(key.score - best.score) < 1e-9 && key.rows < best.rows) best = key;
        continue;
      }
      let score = 0;
      for (const other of sample) {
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
      groupScore.set(sig, score);
      // 데이터가 적을수록(빈 양식) 조금 우선
      const own = X.extractFile(files[c.i].name, { sheets: [c.base.sheet] }, c.base.tpl);
      const key = { score, rows: own.rows.length, i: c.i };
      if (!best || key.score > best.score + 1e-9 || (Math.abs(key.score - best.score) < 1e-9 && key.rows < best.rows)) best = key;
    }
    return best.rows ? fullListBase(files, cands, best.i, sigOf) : best.i;
  }

  // 같은 목록을 나눠 채운 파일들이면, 전체 목록이 다 있는 파일(그중 가장 덜 채운 것 = 원본에 가까운 것)을 틀로
  function fullListBase(files, cands, i, sigOf) {
    const me = cands.find((c) => c.i === i);
    const groups = files.map((f) => X.extractFile(f.name, f.book, me.base.tpl).rows);
    if (!O.detect(groups, me.base.tpl)) return i;
    const filled = (rows) => rows.reduce((n, r) => n + Object.keys(r.cells).length, 0);
    let best = { i, n: groups[i].length, f: filled(groups[i]) };
    for (const c of cands) {
      if (sigOf(c) !== sigOf(me)) continue;
      const n = groups[c.i].length, f = filled(groups[c.i]);
      if (n > best.n || (n === best.n && f < best.f)) best = { i: c.i, n, f };
    }
    return best.i;
  }

  // 표시 글자가 없는 예시 줄: 헤더 바로 아래에 모든 파일이 똑같은 내용으로 갖고 있는 줄.
  // 데이터에서 빼고, 틀에서는 예시 줄로 그대로 남긴다 (서식도 예시 줄이 아니라 실제 데이터 줄을 따르게)
  function dropExamples(results, baseIndex, tpl) {
    const cols = tpl.cols.filter((c) => !c.seq);
    const textOf = (c) => (c ? String(c.text != null ? c.text : c.v).replace(/\s+/g, " ").trim() : "");
    const sig = (row) => cols.map((c) => textOf(row.cells[c.col])).join("\u0001");
    const filesWith = results.filter((r) => r.rows.length);
    for (let n = 0; n < 3; n++) {
      const count = new Map();
      for (const r of filesWith) if (r.rows.length && Object.keys(r.rows[0].cells).length >= 3) count.set(sig(r.rows[0]), (count.get(sig(r.rows[0])) || 0) + 1);
      const top = [...count.entries()].sort((a, b) => b[1] - a[1])[0];
      // 파일 3개 이상, 그중 80% 이상이 똑같고, 다른 내용도 있는 파일이 있어야 예시로 본다
      if (!top || top[1] < 3 || top[1] < filesWith.length * 0.8 || !filesWith.some((r) => r.rows.length > 1)) return;
      results.forEach((r, i) => {
        if (!r.rows.length || sig(r.rows[0]) !== top[0]) return;
        const row = r.rows.shift();
        r.skipped.sample++;
        if (i === baseIndex && row.srcRow - 1 === tpl.dataStart) { tpl.sampleRows.push(tpl.dataStart); tpl.dataStart++; }
        if (n === 0 && i === baseIndex) r.issues.push({ level: "info", kind: "example", file: r.fileName, srcRow: row.srcRow, rowIndex: -1, count: top[1], detail: top[0].split("\u0001").filter(Boolean).join(" · "), msg: `파일 ${top[1]}개에 똑같이 들어 있는 줄이라 작성 예시로 보고 뺐어요` });
      });
    }
  }

  // files: [{ name, book }], baseIndex → { base, tpl, period, results, rows, issues }
  // opts.mode: "auto"(같은 목록이면 포개기) | "append"(무조건 이어 붙이기)
  // opts.checks === false 면 확인 검사는 건너뛴다 (파일 목록의 줄 수 미리보기용)
  function run(files, baseIndex, opts) {
    const baseFile = files[baseIndex];
    const base = analyzeAsBase(baseFile.book);
    if (!base) throw new Error(`"${baseFile.name}"에서 헤더 줄을 찾지 못해 양식으로 쓸 수 없어요.`);
    const tpl = base.tpl;
    const period = C.findPeriod(base.sheet.grid, tpl.headerRow);
    const results = files.map((f) => X.extractFile(f.name, f === baseFile ? { sheets: [base.sheet] } : f.book, tpl));
    let key = O.detect(results.map((r) => r.rows), tpl);
    if (!key) dropExamples(results, baseIndex, tpl);
    const ov = key && !(opts && opts.mode === "append") ? O.merge(results, baseIndex, tpl, key) : null;
    const rows = ov ? ov.rows : [].concat(...results.map((r) => r.rows));
    // 포갠 목록은 원래 있던 빈 칸·비슷한 줄이 많아 "빈 칸"·"중복 줄" 검사는 뺀다
    const checks = opts && opts.checks === false ? [] : C.run(rows, tpl, period).filter((i) => !ov || (i.kind !== "blank" && i.kind !== "duplicate"));
    const issues = [].concat(...results.map((r) => r.issues), ov ? ov.issues : [], checks);
    return {
      baseIndex, sheetName: base.sheet.name, tpl, period, results, rows, issues,
      key: key && key.cols.map((c) => tpl.cols.find((x) => x.col === c).short), overlay: ov,
    };
  }

  g.MergeCore = { pickBase, run, analyzeAsBase };
})(typeof window !== "undefined" ? window : globalThis);

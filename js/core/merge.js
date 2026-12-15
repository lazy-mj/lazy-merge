// ============================================================
// merge.js
// 전체 흐름: 파일들 → 틀(기준 양식) 고르기 → 파일마다 줄 뽑기 → 확인할 것 찾기.
// 틀은 사람이 고르지 않아도 된다: 다른 파일들과 헤더가 가장 많이 겹치는 파일,
// 그중에서도 데이터가 적은 파일(빈 양식)을 우선 고른다.
// ============================================================
(function (g) {
  "use strict";
  const L = g.MergeLayout, X = g.MergeExtract, C = g.MergeChecks, O = g.MergeOverlay, S = g.MergeSheets;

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
    const cands = files.map((f, i) => ({ i, base: f.legacy ? null : analyzeAsBase(f.book) })).filter((c) => c.base); // .xls 는 양식으로 못 쓴다
    if (!cands.length) return -1;
    // 헤더가 똑같은 파일끼리는 점수도 같으니 묶음마다 한 번만 견준다 (파일이 많을 때 느려지지 않게)
    const sigOf = (c) => c.base.tpl.cols.map((x) => x.label).join("\u0001");
    const groupScore = new Map();
    // 견줄 상대는 파일이 많으면 고르게 8개만
    const step = Math.max(1, Math.ceil(files.length / 8));
    const sample = files.filter((_, i) => i % step === 0);
    // 시트가 여러 개인 양식: 다른 파일에도 있는 표를 가장 많이 갖춘 파일이 먼저다 (한 시트를 빼고 낸 파일을 고르면 그 시트를 채울 자리가 없다)
    const sheetSigs = files.map((f) => new Set(f.book.sheets.filter((s) => !s.hidden).map((s) => L.analyzeTemplate(s)).filter((t) => t && t.cols.length >= 3).map(L.tableKey)));
    const freq = new Map();
    for (const set of sheetSigs) for (const s of set) freq.set(s, (freq.get(s) || 0) + 1);
    // 표는 같아도 제목이 다르거나(정규직/계약직 신청서) 여러 파일이 같은 이름을 쓰는 시트(1월/2월)는 따로 센다
    const names = new Map();
    for (const f of files) for (const n of new Set(f.book.sheets.filter((s) => !s.hidden).map((s) => s.name))) names.set(n, (names.get(n) || 0) + 1);
    for (const c of cands) {
      const kinds = new Map();
      for (const s of files[c.i].book.sheets) {
        const t = s.hidden ? null : L.analyzeTemplate(s);
        const sig = t && L.tableKey(t);
        if (!t || !(freq.get(sig) > 1)) continue;
        const k = sig + "\u0002" + L.titleOf(s, t.headerRow);
        kinds.set(k, (kinds.get(k) || 0) + (names.get(s.name) > 1 ? 1 : 0));
      }
      c.cover = Math.max(1, [...kinds.values()].reduce((n, v) => n + Math.max(1, v), 0));
    }
    const most = Math.max(...cands.map((c) => c.cover));
    const pool = cands.filter((c) => c.cover === most);

    let best = null;
    const all = [];
    const keyOf = (c, score) => {
      const own = X.extractFile(files[c.i].name, { sheets: [c.base.sheet] }, c.base.tpl);
      const top = own.rows[0] && Object.keys(own.rows[0].cells).length >= 3 ? JSON.stringify(Object.values(own.rows[0].cells).map((x) => x.v)) : "";
      const key = { score, rows: own.rows.length, i: c.i, ex: c.base.tpl.exampleRows.length > 0, top };
      all.push(key);
      return key;
    };
    for (const c of pool) {
      const sig = sigOf(c);
      if (groupScore.has(sig)) {
        const key = keyOf(c, groupScore.get(sig));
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
      const key = keyOf(c, score);
      if (!best || key.score > best.score + 1e-9 || (Math.abs(key.score - best.score) < 1e-9 && key.rows < best.rows)) best = key;
    }
    // 점수가 같으면 예시 줄이 남아 있는 파일을 먼저 (예시를 지우고 낸 파일을 고르면 취합본에도 예시가 없다)
    // 표시 없는 예시는 "파일 3개 이상의 첫 줄이 똑같다"로 알아본다
    const tops = new Map();
    for (const k of all) if (k.top) tops.set(k.top, (tops.get(k.top) || 0) + 1);
    const withEx = all.filter((k) => Math.abs(k.score - best.score) < 1e-9 && (k.ex || tops.get(k.top) >= Math.max(3, all.length / 2)));
    if (withEx.length && !withEx.includes(best)) best = withEx.reduce((a, b) => (b.rows < a.rows ? b : a));
    return best.rows ? fullListBase(files, pool, best.i, sigOf) : best.i;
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

  // 표시 글자가 없는 예시 줄: 제목 행 바로 아래에 모든 파일이 똑같은 내용으로 갖고 있는 줄.
  // 데이터에서 빼고, 양식에서는 예시 줄로 그대로 남긴다 (서식도 예시 줄이 아니라 실제 데이터 줄을 따르게)
  // units: [{ fi, sheet, res }] — 시트 하나에서 뽑은 줄들
  function dropExamples(units, baseIndex, tpl) {
    const cols = tpl.cols.filter((c) => !c.seq);
    const textOf = (c) => (c ? String(c.text != null ? c.text : c.v).replace(/\s+/g, " ").trim() : "");
    const sig = (row) => cols.map((c) => textOf(row.cells[c.col])).join("\u0001");
    const filled = units.filter((u) => u.res.rows.length);
    // 파일이 통째로 똑같으면(같은 파일을 여러 번 넣음) 예시가 아니라 중복이다
    if (new Set(filled.map((u) => u.res.rows.map(sig).join("\u0002"))).size < 2) return;
    for (let n = 0; n < 3; n++) {
      const count = new Map();
      for (const { res } of filled) if (res.rows.length && Object.keys(res.rows[0].cells).length >= 3) count.set(sig(res.rows[0]), (count.get(sig(res.rows[0])) || 0) + 1);
      const top = [...count.entries()].sort((a, b) => b[1] - a[1])[0];
      // 파일 3개 이상, 그중 80% 이상이 똑같고, 다른 내용도 있는 파일이 있어야 예시로 본다
      if (!top || top[1] < 3 || top[1] < filled.length * 0.8 || !filled.some((u) => u.res.rows.length > 1)) return;
      for (const u of filled) {
        const r = u.res;
        if (!r.rows.length || sig(r.rows[0]) !== top[0]) continue;
        const row = r.rows.shift();
        r.skipped.sample++;
        const own = u.fi === baseIndex && row.sheet === tpl.sheetName;
        if (own && row.srcRow - 1 === tpl.dataStart) { tpl.sampleRows.push(tpl.dataStart); tpl.exampleRows.push(tpl.dataStart); tpl.dataStart++; }
        if (n === 0 && own) r.issues.push({ level: "info", kind: "example", file: r.fileName, srcRow: row.srcRow, rowIndex: -1, count: top[1], detail: top[0].split("\u0001").filter(Boolean).join(" · "), msg: `파일 ${top[1]}개에 똑같이 들어 있는 줄이라 작성 예시로 보고 뺐어요` });
      }
    }
  }

  // 시트별 결과를 파일마다 하나로
  function joinByFile(files, units) {
    return files.map((f, fi) => {
      const mine = units.filter((u) => u.fi === fi).map((u) => u.res);
      const skipped = { sample: 0, empty: 0, footer: 0 };
      for (const r of mine) for (const k in skipped) skipped[k] += r.skipped[k];
      return {
        fileName: f.name, sheet: mine.map((r) => r.sheet).filter(Boolean).join(", ") || null,
        rows: [].concat(...mine.map((r) => r.rows)), issues: [].concat(...mine.map((r) => r.issues)), skipped,
      };
    });
  }

  // files: [{ name, book }], baseIndex → { parts: 시트별 결과, results: 파일별 결과, issues, total, … }
  // (시트가 하나면 parts[0]의 내용이 맨 위에도 그대로 있다)
  // opts.mode: "auto"(같은 목록이면 포개기) | "append"(무조건 이어 붙이기)
  // opts.skip: 취합하지 않을 시트 이름들
  // opts.checks === false 면 확인 검사는 건너뛴다 (파일 목록의 줄 수 미리보기용)
  function run(files, baseIndex, opts) {
    opts = opts || {};
    const baseFile = files[baseIndex];
    const base = analyzeAsBase(baseFile.book);
    if (!base) throw new Error(`"${baseFile.name}"에서 제목 행(열 이름이 적힌 줄)을 찾지 못해 양식으로 쓸 수 없어요.`);
    const plan = S.plan(files, baseIndex, base);
    const skip = new Set(opts.skip || []);
    const found = plan.targets.map((t) => t.sheet.name);
    let targets = plan.targets.filter((t) => !skip.has(t.sheet.name));
    if (!targets.length) targets = plan.targets;
    const parts = targets.map((t) => runSheet(files, baseIndex, t, opts));

    // 어느 시트에도 짝이 없는 파일, 일부 시트가 없는 파일
    const extra = [...plan.issues];
    files.forEach((f, fi) => {
      const has = plan.targets.filter((t) => t.units.some((u) => u.fi === fi && u.res.sheet));
      if (!has.length) extra.push({ level: "error", file: f.name, msg: "양식과 같은 제목 행(열 이름이 적힌 줄)을 찾지 못해 이 파일은 취합하지 않았어요. 다른 양식이거나 열 이름을 크게 바꾼 파일일 수 있어요." });
      // 몇 사람만 내는 시트(해당자만)는 없는 게 보통이라, 절반 넘게 낸 시트만 알린다
      else for (const t of targets) if (!has.includes(t) && new Set(t.units.map((u) => u.fi)).size > files.length / 2) extra.push({ level: "warn", kind: "missing-sheet", file: f.name, msg: `"${t.sheet.name}" 시트를 찾지 못했어요` });
    });
    const multi = parts.length > 1 || parts.some((p) => p.units.length > new Set(p.units.map((u) => u.fi)).size);
    if (multi) for (const p of parts) for (const i of p.issues) if (!i.sheet) i.sheet = i.rowIndex >= 0 && p.rows[i.rowIndex] ? p.rows[i.rowIndex].sheet : p.sheetName;

    else for (const p of parts) for (const i of p.issues) if (i.items) i.items.forEach((x) => delete x.sheet); // 시트가 하나뿐이면 시트 이름은 군더더기

    // 시트 하나만 비었고 다른 시트는 채운 파일은 "빈 파일"이 아니다
    const wrote = new Set([].concat(...parts.map((p) => p.units.filter((u) => u.res.rows.length).map((u) => files[u.fi].name))));
    for (const p of parts) for (const o of [p, ...p.results]) o.issues = o.issues.filter((i) => i.kind !== "no-rows" || !wrote.has(i.file));

    const results = files.map((f, fi) => {
      const rs = parts.map((p) => p.results[fi]);
      const own = extra.filter((i) => i.file === f.name);
      const names = rs.map((r) => r.sheet).filter(Boolean);
      return {
        fileName: f.name, sheet: names.length ? [...new Set(names)].join(", ") : null,
        rows: [].concat(...rs.map((r) => r.rows)), issues: [].concat(own, ...rs.map((r) => r.issues)),
        skipped: rs.reduce((a, r) => ({ sample: a.sample + r.skipped.sample, empty: a.empty + r.skipped.empty, footer: a.footer + r.skipped.footer }), { sample: 0, empty: 0, footer: 0 }),
        filled: parts.reduce((n, p) => n + (p.overlay ? p.overlay.filled[fi] : 0), 0),
      };
    });
    return {
      ...parts[0], baseIndex, parts, results, multi, found,
      issues: [].concat(extra, ...parts.map((p) => p.issues)),
      total: parts.reduce((n, p) => n + p.rows.length, 0),
      folded: plan.folded.filter((t) => !skip.has(t.sheet.name)).map((t) => ({ sheetName: t.sheet.name, tpl: t.tpl, into: t.into.sheet.name })),
      same: plan.same,
    };
  }

  // 양식의 시트 하나에 모으기
  function runSheet(files, baseIndex, target, opts) {
    const { tpl, units } = target;
    tpl.sheetName = target.sheet.name;
    const period = C.findPeriod(target.sheet.grid, tpl.headerRow);
    let results = joinByFile(files, units);
    const key = O.detect(results.map((r) => r.rows), tpl);
    if (!key) { dropExamples(units, baseIndex, tpl); results = joinByFile(files, units); }
    const ov = key && opts.mode !== "append" ? O.merge(results, baseIndex, tpl, key) : null;
    const rows = ov ? ov.rows : [].concat(...results.map((r) => r.rows));
    // 포갠 목록은 원래 있던 빈 칸·비슷한 줄이 많아 "빈 칸"·"중복 줄" 검사는 뺀다
    const checks = opts.checks === false ? [] : C.run(rows, tpl, period).filter((i) => !ov || (i.kind !== "blank" && i.kind !== "duplicate"));
    return {
      sheetName: target.sheet.name, tpl, period, units, results, rows,
      issues: [].concat(...results.map((r) => r.issues), ov ? ov.issues : [], checks),
      key: key && key.cols.map((c) => tpl.cols.find((x) => x.col === c).short), overlay: ov,
    };
  }

  // 결과 → xlsx. 시트마다 차례로 채우고, 한 시트로 모은 나머지 시트는 비운다
  async function write(data, R) {
    let out = data;
    const steps = [...R.parts, ...R.folded.map((f) => ({ ...f, rows: [] }))];
    for (let i = 0; i < steps.length; i++) out = await g.MergeWriter.fillTemplate(out, steps[i].sheetName, steps[i].tpl, steps[i].rows, i < steps.length - 1);
    return out;
  }

  g.MergeCore = { pickBase, run, write, analyzeAsBase };
})(typeof window !== "undefined" ? window : globalThis);

// ============================================================
// overlay.js
// "같은 목록을 나눠 채운 파일들" 합치기.
// 모두에게 똑같은 전체 목록을 보내고 각자 자기 줄만 채워 낸 양식은, 이어 붙이면 같은 줄이
// 파일 수만큼 쌓인다. 이런 파일들인지 알아보고, 같은 줄끼리 포개서 채워진 칸을 모은다.
//  1) detect: 줄을 구분하는 기준 열(관리번호처럼 줄마다 다른 열, 없으면 여러 열의 조합) 찾기
//  2) merge : 기준이 같은 줄을 한 줄로. 칸마다 채워진 값을 쓰고, 서로 다르면 알려준다
// ============================================================
(function (g) {
  "use strict";

  const textOf = (cell) => (cell ? String(cell.text != null ? cell.text : cell.v).replace(/\s+/g, " ").trim() : "");
  const keyOf = (cell) => textOf(cell).replace(/\s/g, "").toLowerCase(); // 번호의 하이픈은 지우지 않는다(1-23 ≠ 12-3)
  const isWeak = (t) => /^[-–—.·]*$/.test(t); // 빈 칸이나 "-" 는 채운 값으로 치지 않는다
  const SEP = "\u0001";

  // 줄마다 기준 열 값을 이은 열쇠. 같은 파일 안에서 또 나오면 #2, #3 … (기준 칸이 모두 비면 null)
  function keysOf(rows, cols) {
    const seen = new Map();
    return rows.map((row) => {
      const parts = cols.map((c) => keyOf(row.cells[c]));
      if (!parts.some(Boolean)) return null;
      const k = parts.join(SEP);
      const n = (seen.get(k) || 0) + 1;
      seen.set(k, n);
      return n === 1 ? k : `${k}${SEP}#${n}`;
    });
  }

  // groups: 파일별 줄 묶음 [[row…], …] → { cols, dup } 또는 null(이어 붙일 파일들)
  function detect(groups, tpl) {
    // 잘못 포개면 남의 응답을 지우게 되므로(설문처럼 비슷한 답이 많은 양식), 확실할 때만 포갠다
    // 모든 파일에 똑같이 든 첫 줄(예시)은 "겹치는 줄"로 세지 않는다
    const allCols = tpl.cols.filter((c) => !c.seq).map((c) => c.col);
    const full = (row) => allCols.map((c) => textOf(row.cells[c])).join(SEP);
    const firsts = new Map();
    for (const rows of groups) if (rows.length) firsts.set(full(rows[0]), (firsts.get(full(rows[0])) || 0) + 1);
    const files = groups.map((rows) => (rows.length && firsts.get(full(rows[0])) > 1 ? rows.slice(1) : rows)).filter((rows) => rows.length);
    if (files.length < 2) return null;
    const ref = files.reduce((a, b) => (b.length > a.length ? b : a)); // 줄이 가장 많은 파일 = 전체 목록
    if (ref.length < 8) return null; // 줄이 몇 개 안 되면 우연히 겹친 것과 구별할 수 없다
    const others = files.filter((f) => f !== ref);
    const otherTotal = others.reduce((n, f) => n + f.length, 0);
    const cols = allCols;
    // 기준 열은 어느 파일에서도 값이 되풀이되지 않아야 한다 (관리번호)
    const uniqueEverywhere = (c) => files.every((f) => { const ks = f.map((r) => keyOf(r.cells[c])).filter(Boolean); return new Set(ks).size === ks.length; });

    // 열마다: 채워진 정도, 서로 다른 값의 수, 다른 파일의 값이 목록에도 있는 비율
    const stat = new Map();
    for (const c of cols) {
      const set = new Set();
      let filled = 0;
      for (const r of ref) { const k = keyOf(r.cells[c]); if (k) { filled++; set.add(k); } }
      let have = 0, hit = 0;
      for (const f of others) for (const r of f) { const k = keyOf(r.cells[c]); if (k) { have++; if (set.has(k)) hit++; } }
      stat.set(c, { fill: filled / ref.length, distinct: set.size, uniq: filled ? set.size / filled : 0, overlap: have ? hit / have : 0, set });
    }

    // 기준 열로 짝지었을 때: 짝이 맞는 줄 비율, 짝지은 줄끼리 값이 같은 비율
    const evaluate = (keyCols) => {
      const byKey = new Map();
      keysOf(ref, keyCols).forEach((k, i) => k && byKey.set(k, ref[i]));
      const inKey = new Set(keyCols);
      const hitKeys = new Set();
      let matched = 0, same = 0, both = 0;
      const per = new Map(); // 열 → [둘 다 채운 줄, 그중 같은 줄]
      for (const f of others) {
        keysOf(f, keyCols).forEach((k, i) => {
          const a = k && byKey.get(k);
          if (!a) return;
          matched++;
          hitKeys.add(k);
          for (const c of cols) {
            if (inKey.has(c)) continue;
            const x = textOf(a.cells[c]), y = textOf(f[i].cells[c]);
            if (isWeak(x) || isWeak(y)) continue;
            both++;
            if (!per.has(c)) per.set(c, [0, 0]);
            per.get(c)[0]++;
            if (x === y) { same++; per.get(c)[1]++; }
          }
        });
      }
      return { hits: hitKeys.size, matched, share: matched / otherTotal, agree: both ? same / both : 1, split: [...per.values()].some(([n, eq]) => n >= 3 && eq / n < 0.3) };
    };
    // split: 파일마다 통째로 다른 열이 있으면(같은 사람들의 1월·2월 실적처럼) 포개면 값을 잃는다 → 이어 붙인다
    // hits: 서로 다른 줄이 3개 이상 겹쳐야 한다 (모든 파일에 똑같이 든 예시 한 줄만으로 같은 목록이라고 보지 않게)
    const good = (e) => !e.split && e.hits >= 3 && e.share >= 0.5 && e.agree >= 0.85;

    // 1) 줄마다 다른 값을 가진 열 하나 (관리번호)
    const singles = cols
      .filter((c) => { const s = stat.get(c); return s.fill >= 0.95 && s.uniq >= 0.98 && s.overlap >= 0.5 && uniqueEverywhere(c); })
      .sort((a, b) => stat.get(b).overlap - stat.get(a).overlap || a - b);
    for (const c of singles) if (good(evaluate([c]))) return { cols: [c], dup: stat.get(c).uniq < 1 };

    // 2) 여러 열의 조합: 줄을 가장 많이 나누는 열부터 더한다. 더해서 짝이 깨지는 열(각자 고친 열)은 뺀다
    const pool = cols.filter((c) => { const s = stat.get(c); return s.fill >= 0.9 && s.overlap >= 0.9 && s.distinct > 1; });
    const distinctOf = (cs) => new Set(ref.map((r) => cs.map((c) => keyOf(r.cells[c])).join(SEP))).size;
    const picked = [];
    let cur = 1, share = 0;
    while (picked.length < 6) {
      let best = null;
      for (const c of pool) {
        if (picked.includes(c)) continue;
        const n = distinctOf([...picked, c]);
        if (n > cur && (!best || n > best.n)) best = { c, n };
      }
      if (!best) break;
      const e = evaluate([...picked, best.c]);
      if (e.share < 0.5 || (picked.length && e.share < share - 0.02)) { pool.splice(pool.indexOf(best.c), 1); continue; }
      picked.push(best.c); cur = best.n; share = e.share;
      if (cur >= ref.length * 0.999) break;
    }
    if (!picked.length || cur < ref.length * 0.5 || cur < 8) return null; // 줄을 구분하지 못하면 포개지 않는다
    return good(evaluate(picked)) ? { cols: picked.sort((a, b) => a - b), dup: cur < ref.length } : null;
  }

  // results: 파일별 extractFile 결과, baseIndex: 틀로 쓰는 파일
  // → { rows, issues, filled: 파일별로 채운 칸 수, shared }
  function merge(results, baseIndex, tpl, key) {
    const cols = tpl.cols.filter((c) => !c.seq);
    const inKey = new Set(key.cols);
    const slots = new Map(); // 열쇠 → [{ fi, row }]
    const lost = []; // 기준 칸이 비어 어느 줄인지 알 수 없는 줄
    // 줄 순서는 줄이 가장 많은 파일(전체 목록)을 따른다. 같으면 틀 우선
    let lead = baseIndex;
    results.forEach((r, i) => { if (r.rows.length > results[lead].rows.length) lead = i; });
    const order = results.map((_, i) => i).sort((a, b) => (b === lead) - (a === lead) || a - b);
    for (const fi of order) {
      const rows = results[fi].rows;
      keysOf(rows, key.cols).forEach((k, i) => {
        if (k == null) return void lost.push(rows[i]);
        if (!slots.has(k)) slots.set(k, []);
        slots.get(k).push({ fi, row: rows[i] });
      });
    }

    const issues = [], out = [], filled = results.map(() => 0);
    let shared = 0;
    for (const list of slots.values()) {
      const rowIndex = out.length;
      if (list.length > 1) shared++;
      const home = list[0]; // 순서상 첫 파일(대개 틀)의 줄
      const cells = {};
      const from = new Set();
      let height = home.row.height || 0;
      for (const c of cols) {
        // 값 → 그 값을 쓴 파일들
        const vals = new Map();
        let blanks = 0;
        for (const it of list) {
          const t = textOf(it.row.cells[c.col]);
          if (isWeak(t)) { blanks++; continue; }
          if (!vals.has(t)) vals.set(t, []);
          vals.get(t).push(it);
        }
        if (!vals.size) { const any = list.find((it) => it.row.cells[c.col]); if (any) cells[c.col] = any.row.cells[c.col]; continue; }
        const ranked = [...vals.entries()].sort((a, b) => b[1].length - a[1].length);
        let pick = ranked[0];
        const label = (e) => `"${e[0]}" (${e[1].length > 3 ? `${e[1].length}개 파일` : e[1].map((it) => it.row.file).join(", ")})`;
        // 거의 모든 파일에 있는 값 = 처음 나눠 준 목록에 이미 있던 값
        const given = list.length >= 4 && ranked[0][1].length >= list.length * 0.75;
        if (vals.size === 1 && given && blanks) {
          const wiped = list.filter((it) => !textOf(it.row.cells[c.col])).map((it) => it.row.file);
          if (wiped.length) issues.push({ level: "info", kind: "changed", msg: `${c.short}: 원래 값 "${ranked[0][0]}"을 지운 파일이 있어요 (${wiped.join(", ")}). 값은 남겨 뒀어요`, file: home.row.file, srcRow: home.row.srcRow, rowIndex, col: c.col });
        }
        if (vals.size > 1) {
          // 과반이 같은 값이면 그게 처음 나눠 준 값, 한 가지로만 다르게 쓴 파일이 고친 값
          const original = ranked[0][1].length > list.length / 2 ? ranked[0] : null;
          const changed = original ? ranked.slice(1) : ranked;
          const at = { file: home.row.file, srcRow: home.row.srcRow, rowIndex, col: c.col };
          if (original && changed.length === 1) {
            pick = changed[0];
            issues.push({ level: "info", kind: "changed", msg: `${c.short}: "${original[0]}" → ${label(pick)}`, ...at });
          } else {
            // 둘 중 하나가 틀(원본에 가장 가까운 파일)의 값이면 고친 쪽을 넣되, 원본인지 확실하지 않으니 알린다
            const isBase = (e) => e[1].some((it) => it.fi === baseIndex);
            pick = changed.length === 2 && isBase(changed[0]) ? changed[1] : changed[0];
            issues.push({ level: "warn", kind: "conflict", msg: `${c.short}에 서로 다른 값이 있어요. 넣은 값: ${label(pick)}, 다른 값: ${changed.filter((e) => e !== pick).map(label).join(", ")}`, ...at });
          }
        }
        cells[c.col] = pick[1][0].row.cells[c.col];
        // 누가 채웠나: 나머지는 비웠거나 다르게 쓴 칸 (모두 같은 칸은 원래 있던 값)
        if (!inKey.has(c.col) && pick[1].length < list.length && !(given && pick === ranked[0])) {
          for (const it of pick[1]) { filled[it.fi]++; from.add(it.row.file); height = Math.max(height, it.row.height || 0); }
        }
      }
      if (home.fi !== lead) {
        issues.push({ level: "warn", kind: "new-row", msg: "다른 파일의 목록에는 없는 줄이라 맨 아래에 넣었어요", file: home.row.file, srcRow: home.row.srcRow, rowIndex });
      }
      out.push({
        file: from.size ? [...from].join(", ") : home.row.file, srcRow: home.row.srcRow, cells, height: height || null,
        seq: home.row.seq, baseRow: (list.find((it) => it.fi === baseIndex && (!tpl.sheetName || it.row.sheet === tpl.sheetName)) || { row: {} }).row.srcRow || null, shared: list.length,
      });
    }
    for (const row of lost) {
      issues.push({ level: "warn", kind: "no-key", file: row.file, srcRow: row.srcRow, rowIndex: -1, msg: `어느 줄인지 알 수 없어 넣지 않았어요: ${cols.map((c) => textOf(row.cells[c.col])).filter(Boolean).slice(0, 4).join(" / ")}` });
    }
    if (key.dup) issues.push({ level: "info", kind: "same-key", rowIndex: -1, msg: "기준 열만으로 구분되지 않는 줄이 있어, 그런 줄은 파일에 나온 순서대로 짝지었어요." });
    return { rows: out, issues, filled, shared };
  }

  g.MergeOverlay = { detect, merge };
})(typeof window !== "undefined" ? window : globalThis);

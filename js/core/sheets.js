// ============================================================
// sheets.js
// 시트가 여러 개인 파일: 양식의 어느 시트에 제출 파일의 어느 시트를 모을지 정한다.
//  - 시트마다 표가 다르면(인력 / 장비) 열 이름이 맞는 시트끼리
//  - 표는 같은데 시트 이름이 파일마다 되풀이되면(1월 / 2월) 이름이 같은 시트끼리
//  - 제목 행은 같아도 표 위의 제목이 다르면(정규직 신청서 / 계약직 신청서) 다른 양식이니 따로
//  - 표가 같고 이름이 제각각이면(1팀 / 2팀 / 제출) 모두 한 시트로
//  - 작성안내처럼 모든 파일이 똑같은 시트는 건드리지 않는다
// ============================================================
(function (g) {
  "use strict";
  const L = g.MergeLayout, X = g.MergeExtract;
  const nameKey = (s) => String(s || "").replace(/\s+/g, "").toLowerCase();

  // → { targets: [{ sheet, tpl, units: [{ fi, sheet, res }] }], folded: [비울 시트], same: [그대로 둔 시트], issues }
  function plan(files, baseIndex, main) {
    const baseBook = files[baseIndex].book;
    const targets = [];
    for (const sh of baseBook.sheets) {
      if (sh === main.sheet) { targets.push({ sheet: sh, tpl: main.tpl, units: [] }); continue; }
      if (sh.hidden) continue;
      const tpl = L.analyzeTemplate(sh);
      if (tpl && tpl.cols.length >= 3) targets.push({ sheet: sh, tpl, units: [] });
    }

    // 표가 똑같은 시트들: 다른 파일들도 같은 시트 이름을 쓰면 따로, 아니면 한 시트로 모은다
    const others = files.filter((_, i) => i !== baseIndex);
    const groups = new Map();
    for (const t of targets) {
      t.sig = L.tableKey(t.tpl);
      if (!groups.has(t.sig)) groups.set(t.sig, []);
      groups.get(t.sig).push(t);
    }
    const folded = [];
    for (const list of groups.values()) {
      if (list.length < 2) continue;
      const uses = (f, t) => f.book.sheets.some((s) => !s.hidden && nameKey(s.name) === nameKey(t.sheet.name));
      for (const t of list) {
        t.title = L.titleOf(t.sheet, t.tpl.headerRow);
        t.shared = others.some((f) => uses(f, t));
      }
      // 다른 파일의 절반 이상이 이 중 어떤 시트 이름을 그대로 쓰면, 시트 이름은 양식이 정해 준 것이다
      const named = others.filter((f) => list.some((t) => uses(f, t))).length >= Math.max(1, others.length / 2);
      const keeps = [];
      for (const t of [...list].sort((a, b) => b.shared - a.shared || (b.sheet === main.sheet) - (a.sheet === main.sheet))) {
        // 남길 시트: 이름을 같이 쓰거나, 제목이 다르거나, 사본("수요조사(추가)")이 아닌 것
        const home = keeps.find((k) => !named || (!t.shared && k.title === t.title && nameKey(t.sheet.name).startsWith(nameKey(k.sheet.name))));
        if (home) { t.into = home; folded.push(t); targets.splice(targets.indexOf(t), 1); } else keeps.push(t);
      }
      if (keeps.length > 1) keeps.forEach((t) => (t.byName = true));
    }

    // 파일마다 시트를 짝짓는다
    const issues = [];
    files.forEach((f, fi) => {
      const pairs = [], orphans = [];
      const look = (sheets) => {
        for (const sh of sheets) {
          let best = null;
          for (const t of targets) {
            const own = fi === baseIndex && t.sheet === sh;
            const m = L.matchSheet(sh, t.tpl);
            if (!m) continue;
            if (t.byName && folded.some((x) => x.sheet === sh && x.into !== t)) continue;
            const n = Object.keys(m.map).length, all = t.tpl.cols.length;
            if (n < Math.max(2, Math.ceil(all * 0.5))) continue;
            const sameName = nameKey(sh.name) === nameKey(t.sheet.name);
            const v = (own ? 10 : 0) + n / all - (0.3 * m.extra.length) / Math.max(1, m.labels.length) + (sameName ? 0.4 : 0);
            if (!best || v > best.v) best = { sh, t, v, ratio: n / all, sameName: sameName || own, title: L.titleOf(sh, m.headerRow) };
          }
          if (best) pairs.push(best);
          else if (!sh.hidden) orphans.push(sh);
        }
      };
      look(f.book.sheets.filter((s) => !s.hidden));
      if (!pairs.length) look(f.book.sheets.filter((s) => s.hidden)); // 숨긴 시트는 다른 게 없을 때만

      const take = (p, t) => t.units.push({ fi, sheet: p.sh, res: X.extractFile(f.name, { sheets: [p.sh] }, t.tpl) });
      const leave = (p) => {
        const n = X.extractFile(f.name, { sheets: [p.sh] }, p.t.tpl).rows.length;
        if (n) issues.push({ level: "warn", kind: "other-sheet", file: f.name, msg: `"${p.sh.name}" 시트의 ${n}줄은 어느 시트에 모을지 알 수 없어 가져오지 않았어요` });
      };
      // 양식 파일에 없는 표: 채울 자리가 없으니 빠졌다고 알린다
      if (pairs.length) {
        for (const sh of orphans) {
          const tpl = L.analyzeTemplate(sh);
          const n = tpl && tpl.cols.length >= 3 ? X.extractFile(f.name, { sheets: [sh] }, tpl).rows.length : 0;
          if (n) issues.push({ level: "warn", kind: "other-sheet", file: f.name, msg: `"${sh.name}" 시트(${n}줄)는 양식 파일에 없는 표라서 가져오지 않았어요` });
        }
      }
      for (const t of targets) {
        const mine = pairs.filter((p) => p.t === t).sort((a, b) => b.v - a.v);
        if (t.byName) { mine.filter((p) => p.sameName).forEach((p) => take(p, t)); continue; }
        // 이름이 같은 시트가 따로 있는데 제목까지 다르면, 양식 파일에 없는 다른 양식이다
        const home = mine.find((p) => p.sameName);
        mine.forEach((p, i) => (i === 0 || (p.ratio >= 0.8 && !(home && !p.sameName && p.title && home.title && p.title !== home.title)) ? take(p, t) : leave(p)));
      }
      // 이름으로 나눈 시트에서 이름이 안 맞은 것: 남은 시트와 남은 자리가 하나씩이면 이름만 바꾼 것으로 본다
      for (const list of groups.values()) {
        if (!list.some((t) => t.byName)) continue;
        let rest = pairs.filter((p) => list.includes(p.t) && !p.sameName);
        // 제목이 같은 시트가 하나뿐이거나, 어느 시트의 사본이면 그 시트로
        rest = rest.filter((p) => {
          const same = list.filter((t) => t.byName && t.title === p.title);
          const own = folded.find((t) => t.sheet === p.sh && list.includes(t));
          const to = own ? own.into : p.title && same.length === 1 ? same[0] : same.find((t) => nameKey(p.sh.name).startsWith(nameKey(t.sheet.name)) && t.units.some((u) => u.fi === fi));
          if (to) take(p, to);
          return !to;
        });
        const empty = list.filter((t) => t.byName && !t.units.some((u) => u.fi === fi));
        if (rest.length === 1 && empty.length === 1) take(rest[0], empty[0]);
        else rest.forEach(leave);
      }
    });

    // 모든 파일이 똑같은 시트(작성안내, 코드표)와 양식 파일에만 있는 시트는 취합하지 않고 그대로 둔다
    const sigOf = (u) => u.res.rows.map((r) => Object.keys(r.cells).map((c) => `${c}=${r.cells[c].v}`).join("\u0002")).join("\u0001");
    const isSame = (t) => new Set(t.units.map((u) => u.fi)).size >= 2 && new Set(t.units.map(sigOf)).size === 1;
    const alive = targets.filter((t) => t.units.some((u) => u.fi !== baseIndex) && t.units.some((u) => u.res.rows.length) && !isSame(t));
    // 제목 행이 같은 형제 시트를 취합하면, 양식 파일에만 있는 시트도 같이 (한 사람만 낸 시트가 빠지지 않게)
    let used = targets.filter((t) => alive.includes(t) || (t.byName && !isSame(t) && alive.some((a) => a.sig === t.sig)));
    if (!alive.some((t) => t.sheet === main.sheet)) {
      const mt = targets.find((t) => t.sheet === main.sheet);
      if (!alive.length) used = [mt]; // 모을 시트를 못 찾으면 예전처럼 가장 큰 표 하나
    }
    const same = targets.filter((t) => !used.includes(t) && isSame(t)).map((t) => t.sheet.name);
    return { targets: used, folded: folded.filter((t) => used.some((u) => u.sig === t.sig)), same, issues };
  }

  g.MergeSheets = { plan };
})(typeof window !== "undefined" ? window : globalThis);

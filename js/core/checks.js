// ============================================================
// checks.js
// 취합한 줄 전체를 보고 사람이 확인해야 할 것을 찾는다.
//  - 집계 기간 밖 날짜, 읽을 수 없는 날짜
//  - 같은 열 안의 서로 다른 표기 ("가나·다라" vs "가나다라")
//  - 완전히 같은 줄(중복)
//  - 다른 줄은 다 채웠는데 비어 있는 칸
// 값은 고치지 않고 알려주기만 한다.
// ============================================================
(function (g) {
  "use strict";
  const T = g.MergeText;

  const pad = (n) => String(n).padStart(2, "0");
  const ymd = (y, m, d) => y * 10000 + m * 100 + d;
  const fmt = (n) => `${Math.floor(n / 10000)}.${pad(Math.floor(n / 100) % 100)}.${pad(n % 100)}`;
  const fullYear = (y) => (y < 100 ? 2000 + y : y);

  const DATE_RE = /(\d{4}|\d{2})\s*[.\-/년]\s*(\d{1,2})\s*[.\-/월]\s*(\d{1,2})\s*[.일]?/g;

  // "2025.10.12~15", "2025.10.12 ~ 2025.10.15", "2025.10.12~10.15", "2025-10-12" ...
  function parseDateRange(text) {
    const s = String(text || "");
    const all = [...s.matchAll(DATE_RE)];
    if (!all.length) return null;
    const a = all[0];
    const start = ymd(fullYear(+a[1]), +a[2], +a[3]);
    if (+a[2] < 1 || +a[2] > 12 || +a[3] < 1 || +a[3] > 31) return null;
    let end = start;
    if (all.length > 1) {
      const b = all[1];
      end = ymd(fullYear(+b[1]), +b[2], +b[3]);
    } else {
      const rest = s.slice(a.index + a[0].length);
      const md = rest.match(/^\s*[~∼〜\-–]\s*(\d{1,2})\s*[.\-/월]\s*(\d{1,2})/); // ~10.15
      const dOnly = rest.match(/^\s*[~∼〜\-–]\s*(\d{1,2})(?!\d)/); // ~15
      if (md) end = ymd(Math.floor(start / 10000), +md[1], +md[2]);
      else if (dOnly) end = Math.floor(start / 100) * 100 + +dOnly[1];
    }
    return { start, end };
  }

  // 템플릿 위쪽 안내문에서 "※ 2025. 12. 16. ~ 2026. 12. 15." 같은 집계 기간 찾기
  function findPeriod(grid, headerRow) {
    for (let r = 0; r < headerRow; r++) {
      for (const cell of grid[r] || []) {
        const t = T.cellText(cell);
        if (!/[~∼〜]/.test(t)) continue;
        const range = parseDateRange(t);
        if (range && range.end > range.start) return { ...range, text: `${fmt(range.start)} ~ ${fmt(range.end)}` };
      }
    }
    return null;
  }

  function run(rows, tpl, period) {
    const issues = [];
    const idx = new Map(rows.map((r, i) => [r, i])); // indexOf 대신 (줄이 많을 때 느려지지 않게)
    const add = (level, kind, msg, row, col) =>
      issues.push({ level, kind, msg, file: row && row.file, srcRow: row && row.srcRow, rowIndex: row ? idx.get(row) : -1, col });
    const dataCols = tpl.cols.filter((c) => !c.seq);
    const val = (row, c) => (row.cells[c] ? String(row.cells[c].text != null ? row.cells[c].text : row.cells[c].v) : "");

    // 1) 날짜
    for (const dc of dataCols.filter((c) => c.date)) {
      for (const row of rows) {
        const v = val(row, dc.col);
        if (!v) continue;
        const range = parseDateRange(v);
        if (!range) { add("warn", "date-format", `날짜를 읽지 못했어요: "${v}"`, row, dc.col); continue; }
        // 시작일·종료일 같은 열은 다른 일(과제 기간 등)의 날짜라 집계 기간과 비교하지 않는다
        if (period && !/(시작|종료|만료)/.test(dc.short) && (range.end < period.start || range.start > period.end)) {
          add("warn", "out-of-period", `집계 기간(${period.text}) 밖이에요: ${v}`, row, dc.col);
        }
      }
    }

    // 2) 서로 다른 표기 (짧은 값 열만: 이름·부서·국가 같은 것)
    for (const dc of dataCols) {
      const vals = rows.map((r) => val(r, dc.col)).filter(Boolean);
      if (!vals.length) continue;
      const avg = vals.reduce((a, v) => a + v.length, 0) / vals.length;
      if (avg > 30) continue;
      const groups = new Map();
      for (const v of vals) {
        const k = T.looseKey(v);
        if (!k) continue;
        if (!groups.has(k)) groups.set(k, new Map());
        const m = groups.get(k);
        m.set(v, (m.get(v) || 0) + 1);
      }
      for (const m of groups.values()) {
        if (m.size < 2) continue;
        const parts = [...m.entries()].sort((a, b) => b[1] - a[1]).map(([v, n]) => `"${v}" ${n}건`);
        const variants = [...m.keys()];
        // "2025.04.01"과 "2025-04-01"은 같은 날짜를 다르게 보여 줄 뿐이다
        if (dc.date) {
          const days = variants.map(parseDateRange);
          if (days.every((d) => d && d.start === days[0].start && d.end === days[0].end)) continue;
        }
        const vset = new Set(variants);
        const affected = rows.filter((r) => vset.has(val(r, dc.col)));
        issues.push({
          level: "warn", kind: "variant", col: dc.col,
          msg: `${dc.short} 표기가 섞여 있어요: ${parts.join(", ")}`,
          rowIndexes: affected.map((r) => idx.get(r)), variants,
        });
      }
    }

    // 3) 중복 줄 (순번 빼고 모든 칸이 같음)
    const seen = new Map();
    rows.forEach((row) => {
      const key = dataCols.map((c) => T.looseKey(val(row, c.col))).join("\u0001");
      if (!seen.has(key)) seen.set(key, []);
      seen.get(key).push(row);
    });
    for (const list of seen.values()) {
      if (list.length < 2) continue;
      const what = dataCols.map((c) => val(list[0], c.col).replace(/\s+/g, " ").trim()).filter(Boolean).join(" · ");
      issues.push({
        level: "warn", kind: "duplicate", msg: `완전히 같은 줄이 ${list.length}개 있어요`,
        detail: what.length > 120 ? what.slice(0, 120) + "…" : what, // 어떤 내용의 줄인지
        items: list.map((r) => ({ file: r.file, sheet: r.sheet, srcRow: r.srcRow })), rowIndexes: list.map((r) => idx.get(r)),
      });
    }

    // "사용 안함"·"없음"을 골랐거나 묶음의 첫 칸부터 비었으면, 거기 딸린 칸은 비어 있는 게 맞다
    const NONE = /(사용|이용|활용|해당)[\s_]*(안\s*함|없음|무)|^(없음|미사용|해당\s*없음|안\s*함|무|n\/?a|x|-)$/i;
    const notNeeded = (row, dc) => {
      const i = dataCols.indexOf(dc);
      if (i > 0 && NONE.test(val(row, dataCols[i - 1].col).trim())) return true;
      if (dc.lead == null) return false;
      const lead = val(row, dc.lead).trim();
      return !lead || NONE.test(lead);
    };

    // "활용 AI 2", "분야 3"처럼 번호가 2 이상인 열은 있으면 쓰는 칸이라 비어 있어도 된다
    const optional = (dc) => dc.lead == null && /(^|[^\d.])([2-9]|1\d)$/.test(dc.short.trim()) && dataCols.some((c) => c !== dc && c.short.trim() === dc.short.trim().replace(/\d+$/, "1"));
    // 원본 파일에서의 열 글자 (같은 이름의 열이 여럿일 때 찾기 쉽게)
    const where = (row, dc) => (row.map && row.map[dc.col] != null ? ` (${g.MergeWriter.idxToCol(row.map[dc.col])}열)` : "");

    // 4) 빈 칸 (채워야 하는 줄의 80% 이상이 채운 열인데 비어 있음)
    if (rows.length >= 3) {
      for (const dc of dataCols) {
        if (optional(dc)) continue;
        const need = rows.filter((r) => val(r, dc.col) || !notNeeded(r, dc));
        const empty = need.filter((r) => !val(r, dc.col));
        if (need.length < 3 || !empty.length || empty.length / need.length > 0.2) continue;
        for (const row of empty) {
          add("info", "blank", `"${dc.short}" 칸이 비어 있어요${where(row, dc)}`, row, dc.col);
          issues[issues.length - 1].head = `${dc.short}${where(row, dc)}`; // 화면에서 같은 열끼리 묶는 소제목
        }
      }
    }
    return issues;
  }

  g.MergeChecks = { run, parseDateRange, findPeriod, fmt };
})(typeof window !== "undefined" ? window : globalThis);

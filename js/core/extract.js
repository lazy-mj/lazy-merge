// ============================================================
// extract.js
// 제출 파일 하나에서 데이터 줄을 뽑아 템플릿 열 순서로 맞춘다.
// 샘플 줄, 순번만 있는 빈 줄, 합계·안내 줄은 건너뛴다.
// ============================================================
(function (g) {
  "use strict";
  const T = g.MergeText, L = g.MergeLayout;

  const pad = (n) => String(n).padStart(2, "0");

  // 엑셀 날짜 숫자(45988 등) → "2025.11.27"
  function serialToText(v) {
    const d = XLSX.SSF.parse_date_code(v);
    if (!d || !d.y) return null;
    return `${d.y}.${pad(d.m)}.${pad(d.d)}`;
  }

  function isDateFormat(z) {
    if (!z || typeof z !== "string" || z === "General") return false;
    try { return XLSX.SSF.is_date(z); } catch (e) { return false; }
  }

  // 원본 셀 → 취합본에 쓸 값 { v, t: "s"|"n", date?, text? }
  // 날짜는 숫자(엑셀 날짜)로 두고 글자(text)도 같이 들고 간다. 양식 칸이 날짜 서식이면
  // 숫자 그대로, 아니면 "2025.11.27" 글자로 쓴다(writer.js)
  function convertCell(cell, colInfo) {
    if (!cell || cell.v == null || cell.v === "") return { out: null };
    if (cell.t === "n") {
      const looksSerial = Number.isInteger(cell.v) && cell.v >= 36526 && cell.v <= 73050; // 2000~2099년
      if (isDateFormat(cell.z) || (colInfo && colInfo.date && looksSerial)) {
        const text = serialToText(cell.v);
        if (text) return { out: { v: cell.v, t: "n", date: true, text } };
      }
      return { out: { v: cell.v, t: "n" } };
    }
    if (cell.t === "b") return { out: { v: cell.v ? "TRUE" : "FALSE", t: "s" } };
    if (cell.t === "e") return { out: { v: cell.w || "#ERROR", t: "s" }, note: `오류 값 ${cell.w || ""}` };
    const s = String(cell.v).replace(/\r\n?/g, "\n");
    return s.trim() === "" ? { out: null } : { out: { v: s, t: "s" } };
  }

  // book: MergeGrid.readBook 결과, tpl: analyzeTemplate 결과
  function extractFile(fileName, book, tpl) {
    const res = { fileName, sheet: null, rows: [], issues: [], skipped: { sample: 0, empty: 0, footer: 0 } };
    const issue = (level, msg, extra) => res.issues.push({ level, file: fileName, msg, ...extra });

    // 헤더가 가장 잘 맞는 시트 (숨긴 시트는 다른 게 없을 때만)
    let best = null;
    for (const sh of book.sheets) {
      const m = L.matchSheet(sh, tpl);
      if (!m) continue;
      const s = m.score - (sh.hidden ? 0.5 : 0);
      if (!best || s > best.s) best = { s, sh, m };
    }
    const need = Math.max(2, Math.ceil(tpl.cols.length * 0.5));
    if (!best || Object.keys(best.m.map).length < need) {
      issue("error", "양식과 같은 제목 행(열 이름이 적힌 줄)을 찾지 못해 이 파일은 취합하지 않았어요. 다른 양식이거나 열 이름을 크게 바꾼 파일일 수 있어요.");
      return res;
    }
    const { sh, m } = best;
    res.sheet = sh.name;
    res.headerRow = m.headerRow;
    res.map = m.map;
    res.headerRows = m.headerRows;
    if (m.missing.length) issue("warn", `양식의 열을 찾지 못했어요: ${m.missing.join(", ")} (이 열은 비워서 넣어요)`, { kind: "missing-col" });

    // 원본 열 이름 → 템플릿 열 이름이 다르게 짝지어진 경우 알려주기
    const renamed = [];
    for (const tc of tpl.cols) {
      const sc = m.map[tc.col];
      if (sc == null) continue;
      const sl = (m.labels.find((l) => l.col === sc) || {}).label || "";
      if (T.normHeader(sl) !== T.normHeader(tc.label) && T.headerFirstLine(sl) !== T.headerFirstLine(tc.label)) {
        renamed.push(`"${T.shortLabel(sl)}" → "${tc.short}"`);
      }
    }
    if (renamed.length) issue("info", `열 이름이 달라서 이렇게 짝지었어요: ${renamed.join(", ")}`, { kind: "renamed-col" });

    const srcSeq = tpl.seqCol >= 0 ? m.map[tpl.seqCol] : -1;
    const dataCols = tpl.cols.filter((c) => !c.seq);
    const extraFilled = new Map(); // 양식에 없는 열에 값이 있으면 빠진다는 경고

    let top = true; // 아직 헤더 바로 아래(안내·샘플 줄이 이어지는 곳)인지
    let gap = 0; // 연달아 나온 빈 줄 수
    for (let r = m.headerRow + m.headerRows; r < sh.grid.length; r++) {
      const row = sh.grid[r];
      if (!row || !row.some((c) => T.cellText(c))) {
        // 빈 줄이 30줄 넘게 이어지면 표는 끝났다고 본다 (멀리 떨어진 메모·흘린 값은 데이터가 아님)
        if (++gap > 30 && res.rows.length) break;
        continue;
      }
      gap = 0;
      if (L.isFooterRow(row)) { res.skipped.footer++; break; } // 표 아래 합계·안내문부터는 읽지 않음
      const seqAt = srcSeq == null ? -1 : srcSeq;
      if (top && L.isGuideRow(row, seqAt)) { res.skipped.sample++; continue; }
      top = false;
      if (L.isSampleRow(row, seqAt)) { res.skipped.sample++; continue; }
      const cells = {};
      let filled = 0;
      for (const tc of dataCols) {
        const sc = m.map[tc.col];
        if (sc == null) continue;
        const { out, note } = convertCell(row[sc], tc);
        if (out) { cells[tc.col] = out; filled++; }
        if (out && L.isExampleCell(row[sc])) res.issues.push({ level: "warn", kind: "leftover", file: fileName, srcRow: r + 1, col: tc.col, msg: `${tc.short}: "${T.cellText(row[sc]).replace(/\s+/g, " ").slice(0, 40)}"` });
        if (note) res.issues.push({ level: "warn", kind: "error-value", file: fileName, srcRow: r + 1, col: tc.col, msg: `${tc.short}: ${note}` });
      }
      if (!filled) { if (row.some((c) => T.cellText(c))) res.skipped.empty++; continue; }
      for (const ex of m.extra) {
        if (T.cellText(row[ex.col])) extraFilled.set(ex.label, (extraFilled.get(ex.label) || 0) + 1);
      }
      res.rows.push({ file: fileName, sheet: sh.name, srcRow: r + 1, cells, map: m.map, seq: seqAt >= 0 ? convertCell(row[seqAt]).out : null, height: (sh.heights && sh.heights[r]) || null });
    }

    for (const [label, n] of extraFilled) {
      issue("warn", `양식에 없는 열 "${T.shortLabel(label)}"에 값 ${n}개 있어요. 취합본에는 들어가지 않아요.`, { kind: "extra-col" });
    }
    if (!res.rows.length) issue("info", "채워진 줄이 없어요(빈 양식).", { kind: "no-rows" });
    return res;
  }

  g.MergeExtract = { extractFile, convertCell, serialToText };
})(typeof window !== "undefined" ? window : globalThis);

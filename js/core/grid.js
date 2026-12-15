// ============================================================
// grid.js
// 엑셀 파일 → 시트별 2차원 표(grid). 읽기 전용으로 SheetJS를 쓴다.
// 셀은 { v: 값, t: 형식(s/n/b/e), w: 엑셀에 보이던 글자, z: 표시형식 } 그대로 둔다.
// (쓰기는 서식 보존을 위해 writer.js가 원본 XML을 직접 고친다)
// ============================================================
(function (g) {
  "use strict";

  function sheetToGrid(ws) {
    const grid = [];
    if (!ws || !ws["!ref"]) return grid;
    for (const addr of Object.keys(ws)) {
      if (addr[0] === "!") continue;
      const cell = ws[addr];
      if (cell == null || cell.v == null || cell.v === "") continue;
      const { r, c } = XLSX.utils.decode_cell(addr);
      (grid[r] || (grid[r] = []))[c] = { v: cell.v, t: cell.t, w: cell.w, z: cell.z };
    }
    // 빈 줄은 만들지 않는다(grid[r]가 undefined). 맨 아래 100만 번째 줄 근처에 값 하나만 있어도
    // 빈 줄 100만 개를 만들면 메모리가 터지므로, 쓰는 쪽에서 (grid[r] || []) 로 읽는다
    return grid;
  }

  // ArrayBuffer/Uint8Array → { sheets: [{ name, grid, merges }] }
  function readBook(data) {
    const wb = XLSX.read(data instanceof Uint8Array ? data : new Uint8Array(data), {
      type: "array",
      cellNF: true,
      cellText: true,
      cellDates: false,
      cellStyles: true, // 줄 높이(!rows)를 읽으려고
    });
    const hidden = new Set(
      ((wb.Workbook && wb.Workbook.Sheets) || []).filter((s) => s.Hidden).map((s) => s.name)
    );
    return {
      sheets: wb.SheetNames.map((name) => ({
        name,
        hidden: hidden.has(name),
        missing: !wb.Sheets[name],
        grid: sheetToGrid(wb.Sheets[name]),
        merges: (wb.Sheets[name] && wb.Sheets[name]["!merges"]) || [],
        // 줄 높이(pt). 원본에서 높이를 따로 정한 줄만 값이 있다
        heights: ((wb.Sheets[name] && wb.Sheets[name]["!rows"]) || []).map((x) => (x && x.hpt ? x.hpt : null)),
      })),
    };
  }

  // 한컴 셀(HCell)·두레이 공용편집에서 저장한 파일은 목록 XML이 `PartName = "..."`처럼
  // = 앞뒤에 공백이 있어 SheetJS가 시트를 못 찾는다. 그럴 때만 XML 속성 표기를 고쳐서 다시 읽는다.
  async function normalizePackage(data) {
    const zip = await JSZip.loadAsync(data);
    const names = Object.keys(zip.files).filter((n) => /\.(xml|rels)$/i.test(n) && !zip.files[n].dir);
    for (const n of names) {
      const s = await zip.file(n).async("string");
      const fixed = s
        // 호환용 묶음(mc:AlternateContent)은 표준 쪽(mc:Fallback)만 남기고
        .replace(/<mc:AlternateContent\b[^>]*>[\s\S]*?<\/mc:AlternateContent>/g, (m) => {
          const fb = /<mc:Fallback\b[^>]*>([\s\S]*?)<\/mc:Fallback>/.exec(m);
          return fb ? fb[1] : "";
        })
        // 한컴 전용 태그(hs:size, hs:spacing ...)는 지운다
        .replace(/<hs:[\w]+\b[^>]*\/>/g, "")
        .replace(/<hs:([\w]+)\b[^>]*>[\s\S]*?<\/hs:\1>/g, "")
        .replace(/(<[^>]*?)(?=\s[\w:]+\s*=\s*")[^>]*>/g, (tag) => tag.replace(/(\s[\w:]+)\s*=\s*"/g, '$1="'));
      if (fixed !== s) zip.file(n, fixed);
    }
    return zip.generateAsync({ type: "uint8array" });
  }

  async function readBookSafe(data) {
    const book = readBook(data);
    if (!book.sheets.some((s) => s.missing)) return book;
    return readBook(await normalizePackage(data));
  }

  // 옛날 엑셀(.xls)인지: 읽을 수는 있지만 서식을 살려 다시 쓸 수 없어 양식으로는 못 쓴다
  function isLegacy(data) {
    const b = data instanceof Uint8Array ? data : new Uint8Array(data, 0, Math.min(8, data.byteLength));
    return b[0] === 0xd0 && b[1] === 0xcf && b[2] === 0x11 && b[3] === 0xe0;
  }

  g.MergeGrid = { isLegacy, readBook, readBookSafe, sheetToGrid, normalizePackage };
})(typeof window !== "undefined" ? window : globalThis);

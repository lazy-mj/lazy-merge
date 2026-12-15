// ============================================================
// writer.js
// 양식 파일(xlsx)을 그대로 열어서 데이터 칸의 값만 바꿔 넣는다.
// 엑셀 파일은 XML 묶음(zip)이라, 시트 XML에서 데이터 줄만 다시 쓰고
// 나머지(서식·열 너비·인쇄 설정·병합·안내문)는 손대지 않는다.
// 양식의 빈 줄보다 데이터가 많으면 줄을 늘리고, 그 아래 줄·병합·수식·
// 인쇄 영역 같은 참조를 같은 만큼 내린다.
// ============================================================
(function (g) {
  "use strict";

  // ---------- 주소 ----------
  function colToIdx(letters) {
    let n = 0;
    for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n - 1;
  }
  function idxToCol(i) {
    let s = "";
    for (i++; i > 0; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + ((i - 1) % 26)) + s;
    return s;
  }
  function parseAddr(a) {
    const m = /^\$?([A-Z]{1,3})\$?(\d+)$/.exec(a);
    return m ? { c: colToIdx(m[1]), r: +m[2] } : null;
  }

  // ---------- XML ----------
  const xmlEsc = (s) =>
    String(s)
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, "")
      .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  const xmlUnesc = (s) =>
    String(s).replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'")
      .replace(/&#x([0-9a-f]+);/gi, (m, h) => String.fromCodePoint(parseInt(h, 16))).replace(/&#(\d+);/g, (m, d) => String.fromCodePoint(+d)).replace(/&amp;/g, "&");
  const attr = (tag, name) => {
    const m = new RegExp(`\\s${name}="([^"]*)"`).exec(tag);
    return m ? m[1] : null;
  };
  const setAttr = (tag, name, value) =>
    new RegExp(`\\s${name}="[^"]*"`).test(tag)
      ? tag.replace(new RegExp(`(\\s${name}=")[^"]*(")`), `$1${value}$2`)
      : tag.replace(/^<([\w:]+)/, `<$1 ${name}="${value}"`);
  const dropAttr = (tag, name) => tag.replace(new RegExp(`\\s${name}="[^"]*"`), "");

  // ---------- 참조 밀기 ----------
  // D: 데이터 첫 줄, E: 원래 데이터 영역의 마지막 줄(1부터), delta: 늘어난 줄 수, newEnd: 새 데이터 마지막 줄
  //  - E보다 아래 줄은 delta만큼 내린다
  //  - 데이터 영역을 위아래로 덮는 범위(드롭다운 C9:C16, 합계 SUM(B6:B10), 필터)는 끝을 newEnd까지 넓힌다
  //    (한 줄짜리 범위, 예: 줄마다 걸린 병합 L9:M9 는 넓히지 않음)
  function makeShifter(D, E, delta, newEnd) {
    // 시트 끝(1,048,576행)까지 잡힌 드롭다운 범위를 한계 밖으로 밀면 엑셀이 파일을 못 연다
    const MAX_ROW = 1048576;
    const row = (r) => (r > E ? Math.min(r + delta, MAX_ROW) : r);
    const parse = (ref) => /^(\$?[A-Z]{1,3}\$?)(\d+)$/.exec(ref);
    const one = (ref) => {
      const m = parse(ref);
      return m ? m[1] + row(+m[2]) : ref;
    };
    function pair(a, b) {
      const ma = parse(a), mb = parse(b);
      if (!ma || !mb) return `${a}:${b}`;
      const s = +ma[2], e = +mb[2];
      let e2 = row(e);
      if (e > s && s <= D && e >= D - 1) e2 = Math.max(e2, newEnd);
      return `${ma[1]}${row(s)}:${mb[1]}${e2}`;
    }
    // 병합: 자리만 옮기고 넓히지 않는다 (2줄 헤더의 세로 병합 A7:A8 이 데이터 끝까지 늘어나지 않게)
    function merge(ref) {
      return ref.split(":").map(one).join(":");
    }
    function range(ref) {
      return ref
        .split(/\s+/)
        .map((part) => {
          const [a, b] = part.split(":");
          return b == null ? one(a) : pair(a, b);
        })
        .join(" ");
    }
    // 수식 안의 A1 참조 (다른 시트 참조 X!A1, X!A1:B9의 뒤쪽, 함수 이름 LOG10( , 따옴표 안 글자는 그대로)
    const REF = /(^|[^A-Za-z0-9_!$.'\]:])(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?(?![\w(!])/g;
    function formula(f) {
      return f
        .split('"')
        .map((seg, i) => (i % 2 ? seg : seg.replace(REF, (m, pre, a, b) => pre + (b ? pair(a, b) : one(a)))))
        .join('"');
    }
    // XML 안의 수식: 바뀌는 참조가 없으면 원래 글자 그대로 둔다
    const formulaXml = (f) => {
      const a = xmlUnesc(f), b = formula(a);
      return a === b ? f : xmlEsc(b);
    };
    return { row, range, merge, formula, formulaXml };
  }

  // ---------- 날짜 서식 ----------
  // styles.xml의 cellXfs 순서대로 "날짜 서식인가"
  const BUILTIN_DATE = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 45, 46, 47, 50, 51, 52, 53, 54, 55, 56, 57, 58]);
  function dateStyles(stylesXml) {
    // 한컴 파일은 항목마다 한컴용(mc:Choice)과 표준(mc:Fallback) 두 벌이 있다. 엑셀은 표준 쪽을 쓴다
    stylesXml = stylesXml.replace(/<mc:AlternateContent\b[^>]*>[\s\S]*?<\/mc:AlternateContent>/g, (m) => {
      const fb = /<mc:Fallback\b[^>]*>([\s\S]*?)<\/mc:Fallback>/.exec(m);
      return fb ? fb[1] : "";
    });
    const custom = {};
    for (const m of stylesXml.matchAll(/<(?:\w+:)?numFmt\b[^>]*>/g)) {
      const id = attr(m[0], "numFmtId"), code = xmlUnesc(attr(m[0], "formatCode") || "");
      let isDate = false;
      try { isDate = typeof XLSX !== "undefined" && XLSX.SSF.is_date(code); } catch (e) { isDate = /[ymd]/i.test(code.replace(/"[^"]*"|\[[^\]]*\]/g, "")); }
      custom[id] = isDate;
    }
    const cellXfs = /<(\w+:)?cellXfs\b[^>]*>([\s\S]*?)<\/(\w+:)?cellXfs>/.exec(stylesXml);
    if (!cellXfs) return [];
    return (cellXfs[2].match(/<(?:\w+:)?xf\b[^>]*>/g) || []).map((xf) => {
      const id = +(attr(xf, "numFmtId") || 0);
      return BUILTIN_DATE.has(id) || !!custom[id];
    });
  }

  // ---------- 시트 XML 다루기 ----------
  function splitRows(sheetData, P) {
    const re = new RegExp(`<${P}row\\b[^>]*?(?:\\/>|>[\\s\\S]*?<\\/${P}row>)`, "g");
    const rows = [];
    let m;
    while ((m = re.exec(sheetData))) {
      const xml = m[0];
      const open = /^<[^>]*>/.exec(xml)[0];
      rows.push({ r: +attr(open, "r"), xml, open });
    }
    return rows;
  }
  function splitCells(rowXml, P) {
    const re = new RegExp(`<${P}c\\b[^>]*?(?:\\/>|>[\\s\\S]*?<\\/${P}c>)`, "g");
    const cells = [];
    let m;
    while ((m = re.exec(rowXml))) {
      const open = /^<[^>]*>/.exec(m[0])[0];
      const a = parseAddr(attr(open, "r") || "");
      cells.push({ xml: m[0], c: a ? a.c : -1, s: attr(open, "s"), hasValue: /<(\w+:)?(v|is)\b/.test(m[0]) });
    }
    return cells;
  }

  function cellXml(P, ref, s, value) {
    const sAttr = s != null ? ` s="${s}"` : "";
    if (!value || value.v == null || value.v === "") return s != null ? `<${P}c r="${ref}"${sAttr}/>` : "";
    if (value.t === "n" && Number.isFinite(+value.v)) return `<${P}c r="${ref}"${sAttr}><${P}v>${+value.v}</${P}v></${P}c>`;
    const text = xmlEsc(String(value.v).replace(/\r\n?/g, "\n"));
    return `<${P}c r="${ref}"${sAttr} t="inlineStr"><${P}is><${P}t xml:space="preserve">${text}</${P}t></${P}is></${P}c>`;
  }

  // 수식이 있는 셀의 <f> 안만 밀기
  const shiftFormulasIn = (xml, P, sh) =>
    !xml.includes(`<${P}f`) ? xml : xml
      .replace(new RegExp(`(<${P}f(?:\\s[^>]*[^>/])?>)([\\s\\S]*?)(<\\/${P}f>)`, "g"), (m, a, f, b) => a + sh.formulaXml(f) + b) // <f …/> 처럼 스스로 닫힌 태그는 제외
      .replace(new RegExp(`(<${P}f\\b[^>]*\\sref=")([^"]+)(")`, "g"), (m, a, ref, b) => a + sh.range(ref) + b);

  // 줄 하나를 통째로 아래로 옮기기 (줄 번호, 셀 주소, 수식)
  function moveRow(row, newR, P, sh) {
    let xml = row.xml.replace(/^<[^>]*>/, (open) => setAttr(open, "r", newR));
    xml = xml.replace(new RegExp(`(<${P}c\\b[^>]*?\\sr=")([A-Z]{1,3})(\\d+)(")`, "g"), (m, a, col, r, b) => a + col + newR + b);
    return sh ? shiftFormulasIn(xml, P, sh) : xml;
  }

  // 시트 이름 → 파일 경로와 순서
  function findSheet(wbXml, relsXml, sheetName) {
    let rid = null, sheetIndex = -1;
    const sheetTags = wbXml.match(/<(\w+:)?sheet\b[^>]*\/?>/g) || [];
    sheetTags.forEach((t, i) => {
      if (xmlUnesc(attr(t, "name") || "") === sheetName) { rid = attr(t, "r:id"); sheetIndex = i; }
    });
    if (!rid) throw new Error(`양식에서 시트 "${sheetName}"를 찾지 못했어요.`);
    const relTag = (relsXml.match(/<(\w+:)?Relationship\b[^>]*>/g) || []).find((t) => attr(t, "Id") === rid);
    const target = attr(relTag, "Target");
    return { target: target.startsWith("/") ? target.slice(1) : "xl/" + target.replace(/^\.\//, ""), sheetIndex };
  }

  // 인쇄 영역·필터 같은 이름 정의 속 참조 밀기
  function shiftNames(wbXml, sheetName, sheetIndex, sh) {
    const sheetNameEsc = xmlEsc(sheetName);
    return wbXml.replace(/(<(\w+:)?definedName\b([^>]*)>)([\s\S]*?)(<\/(\w+:)?definedName>)/g, (m, open, p, attrs, body, close) => {
      const local = attr(open, "localSheetId");
      const mine = local != null ? +local === sheetIndex : body.includes(sheetNameEsc + "!") || body.includes(`'${sheetNameEsc}'!`);
      if (!mine) return m;
      const fixed = xmlUnesc(body).replace(/((?:'[^']+'|[^\s!,()=]+)!)((?:\$?[A-Z]{1,3}\$?\d+)(?::\$?[A-Z]{1,3}\$?\d+)?)/g, (mm, sn, ref) => sn + (sh.range(ref) || "#REF!"));
      return open + xmlEsc(fixed) + close;
    });
  }
  const recalcOnLoad = (wbXml) => wbXml.replace(/<(\w+:)?calcPr\b([^>]*)\/>/, (m, p, a) => `<${p || ""}calcPr${dropAttr(a, "fullCalcOnLoad")} fullCalcOnLoad="1"/>`);

  // 시트에 딸린 표(table)·메모 파일 [{ type, path, file }]
  async function sheetParts(zip, target) {
    const rels = zip.file(target.replace(/([^/]+)$/, "_rels/$1.rels"));
    const out = [];
    for (const t of rels ? (await rels.async("string")).match(/<(?:\w+:)?Relationship\b[^>]*>/g) || [] : []) {
      if (attr(t, "TargetMode") === "External") continue;
      const tgt = attr(t, "Target") || "";
      const path = tgt.startsWith("/") ? tgt.slice(1) : "xl/" + tgt.replace(/^(\.\.\/)+/, "");
      if (zip.file(path)) out.push({ type: (attr(t, "Type") || "").replace(/^.*\//, ""), path, file: zip.file(path) });
    }
    return out;
  }

  // 계산 체인은 지우고 엑셀이 다시 만들게 한다
  async function dropCalcChain(zip) {
    if (!zip.file("xl/calcChain.xml")) return;
    zip.remove("xl/calcChain.xml");
    const rels = "xl/_rels/workbook.xml.rels", types = "[Content_Types].xml";
    zip.file(rels, (await zip.file(rels).async("string")).replace(/<(\w+:)?Relationship\b[^>]*calcChain[^>]*\/>/g, ""));
    zip.file(types, (await zip.file(types).async("string")).replace(/<(\w+:)?Override\b[^>]*calcChain[^>]*\/>/g, ""));
  }

  // 함께 쓰는 수식(shared)의 본체가 지워졌으면, 그걸 가리키던 칸은 값만 남긴다
  function dropOrphanShared(body, P) {
    const masters = new Set([...body.matchAll(new RegExp(`<${P}f\\s[^>]*[^>/]>`, "g"))].map((m) => attr(m[0], "si")).filter((x) => x != null));
    return body.replace(new RegExp(`<${P}f\\s[^>]*\\/>`, "g"), (t) => (attr(t, "t") === "shared" && !masters.has(attr(t, "si")) ? "" : t));
  }

  // ---------- 본체 ----------
  // templateData: ArrayBuffer, layout: analyzeTemplate 결과(0부터 센 번호), sheetName,
  // rows: [{ cells: { [tplCol]: {v,t} } }]
  async function fillTemplate(templateData, sheetName, layout, rows, interim) { // interim: 뒤에 또 손볼 거라 압축하지 않음
    const zip = await JSZip.loadAsync(templateData);
    const wbXml = await zip.file("xl/workbook.xml").async("string");
    const relsXml = await zip.file("xl/_rels/workbook.xml.rels").async("string");

    const { target, sheetIndex } = findSheet(wbXml, relsXml, sheetName);
    let xml = await zip.file(target).async("string");

    const P = (/<(\w+:)?sheetData\b/.exec(xml)[1] || "");
    const sdOpen = new RegExp(`<${P}sheetData\\b[^>]*?(\\/>|>)`).exec(xml);
    const sdStart = sdOpen.index + sdOpen[0].length;
    const sdEnd = sdOpen[1] === "/>" ? sdStart : xml.indexOf(`</${P}sheetData>`, sdStart);
    const head = sdOpen[1] === "/>" ? xml.slice(0, sdOpen.index) + `<${P}sheetData>` : xml.slice(0, sdStart);
    const tail = sdOpen[1] === "/>" ? `</${P}sheetData>` + xml.slice(sdStart) : xml.slice(sdEnd);
    const allRows = splitRows(xml.slice(sdStart, sdEnd), P);
    const byR = new Map(allRows.map((r) => [r.r, r]));

    const first = layout.firstCol, last = layout.lastCol, seqCol = layout.seqCol;
    const D = layout.dataStart + 1; // 데이터 첫 줄 (1부터)
    const footer = layout.footerRow >= 0 ? layout.footerRow + 1 : Infinity;
    const stylesFile = zip.file("xl/styles.xml");
    let stylesXml = stylesFile ? await stylesFile.async("string") : "";
    const isDateStyle = dateStyles(stylesXml);

    const tableCells = (row) => splitCells(row.xml, P).filter((c) => c.c >= first && c.c <= last);
    const sig = (row) => tableCells(row).map((c) => c.c + ":" + c.s).join(",");

    // 양식이 마련해 둔 데이터 영역 D..E:
    // 표 열에 값이 있는 마지막 줄까지 + 그 뒤로 서식이 같은 빈 줄(빈 칸 슬롯)이 이어지면 거기까지.
    // 서식이 다른 빈 줄(표와 안내문 사이 띄운 줄)은 영역 밖으로 보고 그대로 둔다.
    // 위에서부터 이어지는 줄만 본다: 값 있는 줄 사이에 빈 줄이 10줄 넘게 끼면 거기서 표가 끝난 것
    // (맨 아래 100만 번째 줄 근처에 흘린 값 하나 때문에 100만 줄을 새로 쓰지 않게)
    let E = D - 1;
    for (const row of allRows) {
      if (row.r < D) continue;
      if (row.r >= footer || row.r - Math.max(E, D - 1) > 11) break;
      if (tableCells(row).some((c) => c.hasValue)) E = row.r;
    }
    const refRow = byR.get(E >= D ? E : D);
    if (refRow && refRow.r < footer && tableCells(refRow).length) {
      const s0 = sig(refRow);
      for (let r = E >= D ? E + 1 : D; r < footer && byR.get(r) && sig(byR.get(r)) === s0; r++) E = r;
    }
    const slots = E - D + 1;
    const N = rows.length;
    // 예시 줄만 있는 양식에 응답이 없으면 빈 줄 하나는 남긴다 (드롭다운이 예시 줄과 함께 사라지지 않게)
    const total = Math.max(N, slots, layout.sampleRows.length ? 1 : 0);
    const delta = total - slots;
    const newEnd = D + (slots ? N : total) - 1; // 범위를 넓힐 끝줄. 양식의 빈 줄이 남으면 필터·인쇄 범위를 빈 줄까지 늘리지 않는다
    const sh = makeShifter(D, E, delta, newEnd);

    // 서식 본보기 줄: 데이터 첫 줄 → 없으면 마지막 샘플 줄. 모든 데이터 줄을 이 서식으로 맞춘다
    // (부서마다 복사해 붙인 서식이 섞이지 않게)
    const lastSample = layout.sampleRows.length ? byR.get(layout.sampleRows[layout.sampleRows.length - 1] + 1) : null;
    // 데이터 첫 줄 자리가 비었으면(제출자가 한 줄 띄우고 씀) 그 아래 값이 있는 줄을 본보기로
    const okRow = (row) => row && tableCells(row).length;
    let dataRow = okRow(byR.get(D)) ? byR.get(D) : null;
    for (let r = D; r <= E && !(dataRow && tableCells(dataRow).some((c) => c.hasValue)); r++) {
      const row = byR.get(r);
      if (okRow(row) && tableCells(row).some((c) => c.hasValue)) dataRow = row;
    }
    const baseRow = dataRow || lastSample;
    const styleOf = (row) => {
      const m = {};
      if (row) for (const c of splitCells(row.xml, P)) if (c.s != null) m[c.c] = c.s;
      return m;
    };
    // 열마다: 데이터 첫 줄 → 데이터 영역의 다른 줄 → 샘플 줄 순으로 서식이 있는 것을 쓴다
    // (빈 칸 줄에 순번 칸만 있고 나머지 칸이 비어 있는 양식 대비)
    // 글꼴 번호 → 예시라고 칠한 글자색·기울임만 뺀 같은 글꼴 번호
    const fontMemo = new Map();
    const plainFont = (id) => {
      if (fontMemo.has(id)) return fontMemo.get(id);
      let out = id;
      const block = /<((?:\w+:)?)fonts\b[^>]*>([\s\S]*?)<\/(?:\w+:)?fonts>/.exec(stylesXml);
      if (block && !/AlternateContent/.test(block[2])) {
        const p = block[1], fonts = block[2].match(new RegExp(`<${p}font\\b(?:[^>]*\\/>|[^>]*>[\\s\\S]*?<\\/${p}font>)`, "g")) || [];
        const black = (t) => /\stheme="1"/.test(t) || /\srgb="FF000000"/i.test(t) || /\sindexed="(8|64)"/.test(t) || /\sauto="1"/.test(t);
        const made = (fonts[id] || "").replace(new RegExp(`<${p}color\\b[^>]*\\/>`, "g"), (t) => (black(t) ? t : "")).replace(new RegExp(`<${p}i\\s*\\/>`, "g"), "");
        if (fonts[id] && made !== fonts[id]) {
          const at = block.index + block[0].lastIndexOf("</");
          stylesXml = stylesXml.slice(0, at) + made + stylesXml.slice(at);
          stylesXml = stylesXml.replace(/(<(?:\w+:)?fonts\b[^>]*?\scount=")\d+(")/, `$1${fonts.length + 1}$2`);
          out = fonts.length;
        }
      }
      fontMemo.set(id, out);
      return out;
    };
    // 서식 번호 → 바탕색·글자색만 뺀 같은 서식 번호 (styles.xml에 새로 추가)
    let stylesChanged = false;
    const plainMemo = new Map();
    const plain = (s) => {
      if (plainMemo.has(s)) return plainMemo.get(s);
      let out = s;
      const block = /<((?:\w+:)?)cellXfs\b[^>]*>([\s\S]*?)<\/(?:\w+:)?cellXfs>/.exec(stylesXml);
      if (block && !/AlternateContent/.test(block[2])) { // 한컴식 두 벌 서식은 번호가 어긋날 수 있어 건드리지 않는다
        const xfs = block[2].match(new RegExp(`<${block[1]}xf\\b[^>]*?(?:\\/>|>[\\s\\S]*?<\\/${block[1]}xf>)`, "g")) || [];
        const xf = xfs[+s];
        const head = xf && /^<[^>]*>/.exec(xf)[0];
        if (xf && (+(attr(head, "fillId") || 0) > 1 || plainFont(+(attr(head, "fontId") || 0)) !== +(attr(head, "fontId") || 0))) {
          const font = plainFont(+(attr(/^<[^>]*>/.exec(xf)[0], "fontId") || 0));
          const made = xf.replace(/^<[^>]*>/, (t) => setAttr(setAttr(setAttr(t, "fillId", 0), "applyFill", 0), "fontId", font));
          const now = /<((?:\w+:)?)cellXfs\b[^>]*>[\s\S]*?<\/(?:\w+:)?cellXfs>/.exec(stylesXml); // 글꼴을 더하면 자리가 밀리므로 다시 찾는다
          const at = now.index + now[0].lastIndexOf("</");
          stylesXml = stylesXml.slice(0, at) + made + stylesXml.slice(at);
          stylesXml = stylesXml.replace(/(<(?:\w+:)?cellXfs\b[^>]*?\scount=")\d+(")/, `$1${xfs.length + 1}$2`);
          out = String(xfs.length);
          isDateStyle.push(isDateStyle[+s]);
          stylesChanged = true;
        }
      }
      plainMemo.set(s, out);
      return out;
    };
    const baseStyle = {};
    const fillFrom = (row) => { const m = styleOf(row); for (const c in m) if (baseStyle[c] == null) baseStyle[c] = m[c]; };
    fillFrom(dataRow);
    for (let r = D; r <= E; r++) fillFrom(byR.get(r));
    // 예시 줄 서식을 빌리되, 예시라고 칠해 둔 바탕색·글자색은 빼고 쓴다
    const borrow = () => {
      const borrowed = styleOf(lastSample);
      for (const c in borrowed) if (baseStyle[c] == null) baseStyle[c] = plain(borrowed[c]);
    };
    // 데이터 줄이 하나도 없는 양식은 예시 줄이 곧 채워 넣을 줄이다: 테두리·표시 형식을 예시 줄에서
    if (!dataRow) borrow();
    // 데이터 줄에 칸 자체가 없는 열은 열의 기본 서식(<col style>)을 따른다
    for (const m of head.matchAll(new RegExp(`<${P}col\\b[^>]*>`, "g"))) {
      const cs = attr(m[0], "style");
      if (cs == null) continue;
      for (let c = Math.max(first, +attr(m[0], "min") - 1); c <= Math.min(last, +attr(m[0], "max") - 1); c++) if (baseStyle[c] == null) baseStyle[c] = cs;
    }
    borrow(); // 그래도 없으면
    if (stylesChanged) zip.file("xl/styles.xml", stylesXml);

    const out = [];
    // 1) 데이터 위쪽 줄: 수식만 밀기
    for (const row of allRows) if (row.r < D) out.push(shiftFormulasIn(row.xml, P, sh));

    // 2) 데이터 줄 다시 쓰기
    for (let i = 0; i < total; i++) {
      const rn = D + i;
      // 포갠 목록(overlay.js)은 틀에 있던 그 줄의 서식을 그대로 쓴다
      const own = i < N && rows[i].baseRow ? byR.get(rows[i].baseRow) : null;
      const orig = own || (rn <= E ? byR.get(rn) : null);
      const model = own || baseRow || orig;
      const st = own ? { ...baseStyle, ...styleOf(own) } : { ...styleOf(orig), ...baseStyle };
      const keep = orig ? splitCells(orig.xml, P).filter((c) => c.c < first || c.c > last) : [];
      const origSeqHasValue = orig ? splitCells(orig.xml, P).some((c) => c.c === seqCol && c.hasValue) : false;
      const cells = [];
      for (let c = first; c <= last; c++) {
        const ref = idxToCol(c) + rn;
        let value = null;
        if (c === seqCol) {
          if (i < N && rows[i].seq && rows[i].shared) value = rows[i].seq; // 포갠 목록은 원래 번호 그대로
          else if (i < N || origSeqHasValue) value = { v: i + 1, t: "n" };
        } else if (i < N) {
          value = rows[i].cells[c] || null;
          // 날짜: 양식 칸이 날짜 서식이면 숫자 그대로, 아니면 "2025.11.27" 글자로
          if (value && value.date && !isDateStyle[+st[c]]) value = { v: value.text, t: "s" };
        }
        const x = cellXml(P, ref, st[c], value);
        if (x) cells.push({ c, xml: x });
      }
      for (const k of keep) cells.push({ c: k.c, xml: k.xml.replace(/(\sr=")([A-Z]{1,3})\d+(")/, `$1$2${rn}$3`) });
      cells.sort((a, b) => a.c - b.c);
      let open = model ? model.open.replace(/\/>$/, ">") : `<${P}row>`;
      // 틀을 필터 걸린 채 저장했으면 숨은 줄이 있다. 취합본은 모든 줄을 보이게
      open = dropAttr(dropAttr(setAttr(open, "r", rn), "spans"), "hidden");
      if (model === lastSample) open = dropAttr(dropAttr(open, "s"), "customFormat"); // 줄 전체에 칠한 예시 바탕색
      if (i < N) {
        // 줄 높이: 제출 파일에서 그 줄에 정해 둔 높이를 그대로. 없으면 고정하지 않아 엑셀이 내용에 맞춘다
        // (틀 첫 줄 높이 하나로 모든 줄을 고정하면 긴 내용은 잘리고 짧은 줄은 휑해진다)
        open = dropAttr(dropAttr(open, "ht"), "customHeight");
        if (rows[i].height) open = setAttr(setAttr(open, "ht", rows[i].height), "customHeight", "1");
      }
      out.push(`${open}${cells.map((x) => x.xml).join("")}</${P}row>`);
    }

    // 3) 아래쪽 줄: 통째로 내리기
    for (const row of allRows) if (row.r > E) out.push(moveRow(row, row.r + delta, P, sh));

    // 4) 시트 나머지
    const inData = (ref) => {
      const m = /^[A-Z]{1,3}(\d+)/.exec(ref);
      return m && +m[1] >= D && +m[1] <= E;
    };
    let before = head, rest = tail;
    // 다시 쓴 데이터 줄에 걸려 있던 옛 하이퍼링크(예전 사람 메일 주소 등)는 지운다
    rest = rest.replace(new RegExp(`<${P}hyperlink\\b[^>]*?(?:\\/>|>[\\s\\S]*?<\\/${P}hyperlink>)`, "g"), (m) => (inData(attr(m, "ref") || "") ? "" : m));
    rest = rest.replace(new RegExp(`<${P}hyperlinks>\\s*<\\/${P}hyperlinks>`), "");
    // 병합·드롭다운·조건부 서식·필터 범위와 그 안의 수식
    const fix = (s) =>
      s.replace(/<(?:\w+:)?selection\b[^>]*>|(\s(?:ref|sqref)=")([^"]+)(")/g, (m, a, ref, b) => (a ? a + sh.range(ref) + b : m)) // 커서 위치(selection)는 그대로
        .replace(/(<(?:\w+:)?sqref>)([^<]+)(<\/(?:\w+:)?sqref>)/g, (m, a, ref, b) => a + sh.range(ref) + b)
        .replace(/(<(?:\w+:)?(?:formula\d?|f)>)([\s\S]*?)(<\/(?:\w+:)?(?:formula\d?|f)>)/g, (m, a, f, b) => a + sh.formulaXml(f) + b);
    // 틀에 걸려 있던 필터 조건은 풀고(필터 단추는 남김) 전체를 보여준다
    const clearFilter = (s) => s.replace(new RegExp(`(<${P}autoFilter\\b[^>]*?)(?<!\\/)>[\\s\\S]*?<\\/${P}autoFilter>`, "g"), "$1/>");
    before = before.replace(/\sfilterMode="[^"]*"/, "");
    rest = clearFilter(rest);
    before = fix(before);
    // 병합은 따로: 데이터 줄을 여러 줄 묶은 병합은 지우고(줄을 새로 썼으므로), 나머지는 자리만 옮긴다
    const MC = new RegExp(`<${P}mergeCell\\b[^>]*?\\/>`, "g");
    const mergesXml = new RegExp(`<${P}mergeCells\\b[^>]*>[\\s\\S]*?<\\/${P}mergeCells>`);
    const mergeBlock = mergesXml.exec(rest);
    const keptMerges = (mergeBlock ? mergeBlock[0].match(MC) || [] : []).filter((t) => {
      const [a, b] = (attr(t, "ref") || "").split(":").map(parseAddr);
      return a && b && !(b.r > a.r && a.r <= E && b.r >= D);
    });
    rest = fix(rest.replace(mergesXml, "\u0002")).replace("\u0002", () =>
      keptMerges.length ? `<${P}mergeCells count="${keptMerges.length}">${keptMerges.map((t) => setAttr(t, "ref", sh.merge(attr(t, "ref")))).join("")}</${P}mergeCells>` : "");
    // 데이터 첫 줄 안의 병합(예: 한 줄에서 L:M 병합)은 늘어난 줄에도 똑같이
    if (delta) {
      const mergeRe = new RegExp(`<${P}mergeCell\\b[^>]*\\sref="([A-Z]+)${D}:([A-Z]+)${D}"[^>]*\\/>`, "g");
      const rowMerges = [...tail.matchAll(mergeRe)].map((m) => [m[1], m[2]]);
      if (rowMerges.length) {
        const add = [];
        for (let rn = E + 1; rn <= E + delta; rn++) for (const [a, b] of rowMerges) add.push(`<${P}mergeCell ref="${a}${rn}:${b}${rn}"/>`);
        rest = rest.replace(new RegExp(`(<${P}mergeCells\\b[^>]*?)\\scount="(\\d+)"([^>]*>)`), (m, a, n, b) => `${a} count="${+n + add.length}"${b}`);
        rest = rest.replace(`</${P}mergeCells>`, add.join("") + `</${P}mergeCells>`);
      }
    }
    // 함께 쓰는 수식(shared)의 본체가 데이터 줄에 있다가 지워졌으면, 그걸 가리키던 칸은 값만 남긴다
    xml = before + dropOrphanShared(out.join(""), P) + rest;
    zip.file(target, xml);

    // 5) 통합문서 수준: 인쇄 영역·필터 같은 이름 정의, 표(table)·메모 위치
    const newWb = shiftNames(wbXml, sheetName, sheetIndex, sh);
    zip.file("xl/workbook.xml", delta ? recalcOnLoad(newWb) : newWb);
    for (const { type, path, file } of await sheetParts(zip, target)) {
      if (/^(table|comments|threadedComment)$/.test(type)) {
        zip.file(path, (await file.async("string")).replace(/(\sref=")([^"]+)(")/g, (m, a, ref, b) => a + sh.range(ref) + b));
      } else if (type === "vmlDrawing" && delta) {
        // 메모 상자 위치(0부터 센 줄 번호)
        zip.file(path, (await file.async("string")).replace(/(<x:Row>)(\d+)(<\/x:Row>)/g, (m, a, n, b) => a + (sh.row(+n + 1) - 1) + b));
      }
    }
    await dropCalcChain(zip);

    // 6) 두레이(한컴) 공용편집 파일의 빈 글꼴 이름 → 엑셀이 서식을 버리지 않게
    if (stylesFile) {
      const fixed = stylesXml.replace(/<((?:\w+:)?)name val=""\s*\/>/g, '<$1name val="맑은 고딕"/>');
      if (fixed !== stylesXml) zip.file("xl/styles.xml", fixed);
    }

    return zip.generateAsync({ type: "uint8array", compression: interim ? "STORE" : "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  }

  // ---------- 줄 지우기 ----------
  // makeShifter와 같은 모양. 지운 줄만 가리키던 참조는 range가 빈 글자, 수식은 #REF!
  function makeDropper(dead) {
    const MAX_ROW = 1048576;
    const gone = new Set(dead), list = [...gone].sort((a, b) => a - b);
    const row = (r) => (r >= MAX_ROW ? r : r - list.filter((d) => d < r).length); // 지운 줄이면 그 자리에 올라올 줄 번호
    const parse = (ref) => /^(\$?[A-Z]{1,3}\$?)(\d+)$/.exec(ref);
    function part(ref) {
      const [a, b] = ref.split(":");
      const ma = parse(a), mb = b == null ? ma : parse(b);
      if (!ma || !mb) return ref;
      const s = row(+ma[2]), e = row(+mb[2]) - (gone.has(+mb[2]) ? 1 : 0);
      if (e < s) return "";
      return b == null ? ma[1] + s : `${ma[1]}${s}:${mb[1]}${e}`;
    }
    const range = (ref) => ref.split(/\s+/).map(part).filter(Boolean).join(" ");
    const REF = /(^|[^A-Za-z0-9_!$.'\]:])(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)(?![\w(!])/g;
    const formulaXml = (f, fn) => {
      const a = xmlUnesc(f);
      const b = a.split('"').map((seg, i) => (i % 2 ? seg : seg.replace(REF, (m, pre, ref) => pre + (fn || ((x) => part(x) || "#REF!"))(ref)))).join('"');
      return a === b ? f : xmlEsc(b);
    };
    // 드롭다운·조건부 서식의 수식: $ 없는 줄 번호는 범위 첫 칸에서의 거리라서, 첫 칸이 옮겨 간 만큼만 옮긴다
    const relative = (f, top) => formulaXml(f, (ref) => {
      const abs = (x) => /\$\d+$/.test(x);
      if (ref.split(":").every(abs)) return part(ref) || "#REF!";
      return ref.split(":").map((x) => { const m = parse(x); return m ? m[1] + (abs(x) ? row(+m[2]) : Math.max(1, +m[2] + row(top) - top)) : x; }).join(":");
    });
    return { row, gone, range, formulaXml, relative };
  }

  // 여러 시트에서 줄을 통째로 지우고 아래를 올린다. drops: [{ sheetName, rows: [1부터 센 줄 번호] }]
  async function removeRows(data, drops) {
    const zip = await JSZip.loadAsync(data);
    for (const { sheetName, rows } of drops) {
      const sh = makeDropper(rows);
      const wbXml = await zip.file("xl/workbook.xml").async("string");
      const relsXml = await zip.file("xl/_rels/workbook.xml.rels").async("string");
      const { target, sheetIndex } = findSheet(wbXml, relsXml, sheetName);
      const xml = await zip.file(target).async("string");
      const P = /<(\w+:)?sheetData\b/.exec(xml)[1] || "";
      const from = xml.indexOf(">", xml.search(new RegExp(`<${P}sheetData\\b`))) + 1, to = xml.indexOf(`</${P}sheetData>`, from);
      const body = splitRows(xml.slice(from, to), P).filter((r) => !sh.gone.has(r.r)).map((r) => (r.r > rows[0] ? moveRow(r, sh.row(r.r), P, sh) : shiftFormulasIn(r.xml, P, sh))).join("");

      // 앞부분: 표 크기, 화면 위치, 틀 고정 줄 수
      const head = xml.slice(0, from)
        .replace(/(<(?:\w+:)?dimension\b[^>]*\sref=")([^"]+)(")/, (m, a, ref, b) => a + (sh.range(ref) || "A1") + b)
        .replace(/(\stopLeftCell=")(\$?[A-Z]+)(\d+)(")/g, (m, a, c, r, b) => a + c + sh.row(+r) + b)
        .replace(/<(?:\w+:)?pane\b[^>]*>/g, (t) => {
          const n = +(attr(t, "ySplit") || 0);
          return n && /^frozen/.test(attr(t, "state") || "") ? setAttr(t, "ySplit", Math.max(1, n - rows.filter((r) => r <= n).length)) : t;
        });

      // 뒷부분: 범위가 통째로 사라진 드롭다운·링크·병합은 지우고 개수를 맞춘다
      let tail = xml.slice(to);
      const item = (name) => new RegExp(`<((?:\\w+:)?)${name}\\b(?:[^>]*?\\/>|[^>]*>[\\s\\S]*?<\\/\\1${name}>)`, "g");
      for (const name of ["dataValidation", "conditionalFormatting", "hyperlink", "mergeCell", "ignoredError", "protectedRange"]) {
        tail = tail.replace(item(name), (m) => {
          const open = /^<[^>]*>/.exec(m)[0];
          const inner = /<(?:\w+:)?sqref>([^<]+)</.exec(m);
          const old = attr(open, "sqref") || attr(open, "ref") || (inner && inner[1]);
          if (!old) return m;
          const now = sh.range(old);
          if (!now) return "";
          if (name === "mergeCell" && (now.split(":")[0] === now.split(":")[1])) return "";
          const top = Math.min(...old.split(/\s+/).map((x) => +/\d+/.exec(x)));
          return m.replace(open, () => open.replace(/(\s(?:sqref|ref)=")[^"]+(")/, `$1${now}$2`))
            .replace(/(<(?:\w+:)?sqref>)[^<]+(<)/, (x, a, b) => a + now + b)
            .replace(/(<(?:\w+:)?(?:formula\d?|f)>)([\s\S]*?)(<\/(?:\w+:)?(?:formula\d?|f)>)/g, (x, a, f, b) => a + sh.relative(f, top) + b);
        });
      }
      for (const name of ["dataValidation", "conditionalFormatting", "hyperlink", "mergeCell", "ignoredError", "protectedRange"]) {
        tail = tail.replace(new RegExp(`(<((?:\\w+:)?)${name}s\\b[^>]*>)([\\s\\S]*?)(<\\/\\2${name}s>)`, "g"), (m, open, p, inside, close) => {
          const n = (inside.match(new RegExp(`<${p}${name}\\b`, "g")) || []).length;
          return n ? (/\scount="/.test(open) ? setAttr(open, "count", n) : open) + inside + close : "";
        });
      }
      tail = tail.replace(/<((?:\w+:)?)ext\b[^>]*>\s*<\/\1ext>/g, "").replace(/<((?:\w+:)?)extLst\b[^>]*>\s*<\/\1extLst>/g, "");
      tail = tail.replace(/(<(?:\w+:)?autoFilter\b[^>]*\sref=")([^"]+)(")/g, (m, a, ref, b) => a + (sh.range(ref) || ref) + b);
      zip.file(target, head + dropOrphanShared(body, P) + tail);
      zip.file("xl/workbook.xml", recalcOnLoad(shiftNames(wbXml, sheetName, sheetIndex, sh)));

      for (const { type, path, file } of await sheetParts(zip, target)) {
        if (type === "table") {
          zip.file(path, (await file.async("string")).replace(/(\sref=")([^"]+)(")/g, (m, a, ref, b) => a + (sh.range(ref) || ref) + b));
        } else if (/^(comments|threadedComment)$/.test(type)) {
          zip.file(path, (await file.async("string")).replace(/<((?:\w+:)?(?:comment|threadedComment))\b[^>]*?(?:\/>|>[\s\S]*?<\/\1>)/g, (m) => {
            const now = sh.range(attr(/^<[^>]*>/.exec(m)[0], "ref") || "");
            return now && m.replace(/(\sref=")[^"]+(")/, `$1${now}$2`);
          }));
        } else if (type === "vmlDrawing") {
          zip.file(path, (await file.async("string")).replace(/<v:shape\b[\s\S]*?<\/v:shape>/g, (m) => {
            const r = /<x:Row>(\d+)<\/x:Row>/.exec(m);
            if (!r) return m;
            return sh.gone.has(+r[1] + 1) ? "" : m.replace(r[0], `<x:Row>${sh.row(+r[1] + 1) - 1}</x:Row>`);
          }));
        }
      }
    }
    await dropCalcChain(zip);
    return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  }

  g.MergeWriter = { fillTemplate, removeRows, makeShifter, idxToCol, colToIdx };
})(typeof window !== "undefined" ? window : globalThis);

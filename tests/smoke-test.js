// 스모크 테스트 (Node 환경, 실제 앱에는 포함되지 않음)
// 실행: node tests/smoke-test.js   (lazy-merge 폴더에서)
// 실제 양식과 같은 모양의 가짜 파일(가짜 이름)을 만들어, 양식을 조금씩 바꿔 낸 제출 파일도
// 제대로 맞춰 합치는지, 결과 파일이 양식 서식을 유지하는지 확인한다.
global.window = global;
const fs = require("fs");
const path = require("path");
const root = path.join(__dirname, "..");
global.XLSX = require(path.join(root, "js/vendor/xlsx.full.min.js"));
global.JSZip = require(path.join(root, "js/vendor/jszip.min.js"));
const load = (p) => (0, eval)(fs.readFileSync(path.join(root, p), "utf8"));
["text", "grid", "layout", "extract", "checks", "writer", "overlay", "sheets", "merge"].forEach((m) => load(`js/core/${m}.js`));

let fails = 0;
const ok = (cond, msg) => { console.log((cond ? "  ✓ " : "  ✗ ") + msg); if (!cond) fails++; };

// ---------- 가짜 양식 만들기 (서식 있는 xlsx를 XML로 직접) ----------
const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const col = (i) => MergeWriter.idxToCol(i);
function cellX(r, c, v, s) {
  const ref = col(c) + r;
  if (v == null || v === "") return `<c r="${ref}" s="${s}"/>`;
  if (typeof v === "number") return `<c r="${ref}" s="${s}"><v>${v}</v></c>`;
  return `<c r="${ref}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
}
// rows: [[값...]], styleOf(r) → 스타일 번호, extra: 시트 XML 꼬리
async function makeXlsx({ sheetName = "Sheet1", rows, styleOf, merges = [], definedName, totalRow }) {
  const zip = new JSZip();
  zip.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`);
  zip.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`);
  zip.file("xl/workbook.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="${esc(sheetName)}" sheetId="1" r:id="rId1"/></sheets>${definedName ? `<definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">${esc(definedName)}</definedName></definedNames>` : ""}</workbook>`);
  // 0: 기본, 1: 제목(굵게), 2: 헤더(테두리+채우기), 3: 데이터(테두리), 4: 날짜(yyyy-mm-dd)
  // 글꼴 하나는 두레이(한컴) 공용편집처럼 이름이 비어 있음
  zip.file("xl/styles.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy\\-mm\\-dd"/></numFmts><fonts count="2"><font><sz val="11"/><name val="맑은 고딕"/></font><font><b/><sz val="14"/><name val=""/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFDDEBF7"/></patternFill></fill></fills><borders count="2"><border/><border><left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/></border></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="5"><xf/><xf fontId="1" applyFont="1"/><xf fillId="2" borderId="1" applyFill="1" applyBorder="1"/><xf borderId="1" applyBorder="1"/><xf numFmtId="164" borderId="1" applyNumberFormat="1" applyBorder="1"/></cellXfs></styleSheet>`);
  let maxC = 0;
  const rowsX = rows
    .map((row, i) => {
      const r = i + 1;
      maxC = Math.max(maxC, row.length);
      return `<row r="${r}">${row.map((v, c) => cellX(r, c, v, styleOf(r, c, v))).join("")}</row>`;
    })
    .join("");
  const total = totalRow ? `<row r="${rows.length + 1}"><c r="A${rows.length + 1}" s="3" t="inlineStr"><is><t>합계</t></is></c><c r="B${rows.length + 1}" s="3"><f>${totalRow}</f></c></row>` : "";
  const lastR = rows.length + (totalRow ? 1 : 0);
  zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><dimension ref="A1:${col(maxC - 1)}${lastR}"/><cols><col min="1" max="1" width="6" customWidth="1"/><col min="2" max="6" width="18" customWidth="1"/></cols><sheetData>${rowsX}${total}</sheetData>${merges.length ? `<mergeCells count="${merges.length}">${merges.map((m) => `<mergeCell ref="${m}"/>`).join("")}</mergeCells>` : ""}<pageSetup orientation="landscape"/></worksheet>`);
  return zip.generateAsync({ type: "uint8array" });
}

const HEAD = ["순번", "성명", "소속", "국가\n*복수 가능", "참여일자", "내용"];
const SAMPLE = ["1(샘플)", "oooo", "OOOO연구실", "캐나다", "2025.11.18", "학회 참석"];
const blankSlots = (n) => Array.from({ length: n }, (_, i) => [i + 1]);
const tplRows = [["◈ 해외기관 교류 현황"], ["  - 참석자 1명당 한 줄"], ["※ 2025. 12. 16. ~ 2026. 12. 15."], HEAD, SAMPLE, ...blankSlots(5)];
const tplStyle = (r, c) => (r === 1 ? 1 : r === 4 ? 2 : r >= 5 ? 3 : 0);

(async () => {
  console.log("가짜 파일 만들기");
  const files = [];
  const add = async (name, opts) => files.push({ name, data: await makeXlsx(opts) });

  // 0) 빈 양식 (틀로 골라져야 함). 합계 줄과 인쇄 영역이 표 아래를 가리킨다
  await add("0_빈양식.xlsx", { rows: tplRows, styleOf: tplStyle, merges: ["A1:F1"], definedName: "Sheet1!$A$1:$F$11", totalRow: "COUNTA(B6:B10)" });
  // 1) 양식 그대로 2줄 + 순번만 있는 빈 줄
  await add("가부서.xlsx", {
    rows: [...tplRows.slice(0, 5), [1, "가나다", "가연구실", "미국", "2026.03.04", "회의"], [2, "라마바", "가연구실", "미국", "2026.03.04", "회의"], [3], [4]],
    styleOf: tplStyle,
  });
  // 2) 열 순서 바뀜 + 위에 줄 추가 + 시트 이름 바뀜 + 헤더 이름 살짝 바뀜 + 날짜가 엑셀 날짜 숫자
  await add("나부서.xlsx", {
    sheetName: "나부서 제출",
    rows: [
      ["◈ 해외기관 교류 현황"], ["(나부서 작성)"], ["  - 참석자 1명당 한 줄"], ["※ 2025. 12. 16. ~ 2026. 12. 15."],
      ["번호", "소속", "성명", "국가", "참여 일자", "내용"],
      [1, "가나·다라연구실", "사아자", "스페인", 46085, "전시 참가"],
      [2, "가나다라연구실", "차카타", "스페인", 46085, "전시 참가"],
    ],
    styleOf: (r, c) => (r === 5 ? 2 : r >= 6 ? (c === 4 ? 4 : 3) : 0),
  });
  // 3) 열을 하나 더 붙임(비고) + 기간 밖 날짜 + 중복 줄
  await add("다부서.xlsx", {
    rows: [
      ...tplRows.slice(0, 3), [...HEAD, "비고"], SAMPLE,
      [1, "파하가", "다연구실", "대만", "2025.10.12~15", "학회", "출장비 별도"],
      [2, "파하가", "다연구실", "대만", "2025.10.12~15", "학회", ""],
    ],
    styleOf: tplStyle,
  });
  // 4) 전혀 다른 파일
  await add("엉뚱한파일.xlsx", { rows: [["월", "매출"], ["1월", 100]], styleOf: () => 0 });

  // 화면 확인용으로 가짜 파일을 저장하려면: DUMP=폴더 node tests/smoke-test.js
  if (process.env.DUMP) {
    fs.mkdirSync(process.env.DUMP, { recursive: true });
    for (const f of files) fs.writeFileSync(path.join(process.env.DUMP, f.name), f.data);
  }
  const books = files.map((f) => ({ name: f.name, data: f.data, book: MergeGrid.readBook(f.data) }));

  console.log("틀 고르기");
  const baseIndex = MergeCore.pickBase(books);
  ok(books[baseIndex].name === "0_빈양식.xlsx", `빈 양식을 틀로 고름 (${books[baseIndex].name})`);
  const noTpl = books.filter((b) => b.name !== "0_빈양식.xlsx");
  ok(MergeCore.pickBase(noTpl) >= 0 && noTpl[MergeCore.pickBase(noTpl)].name !== "엉뚱한파일.xlsx", "빈 양식이 없어도 제출 파일 하나를 틀로 고름");

  console.log("취합");
  const R = MergeCore.run(books, baseIndex);
  const byFile = Object.fromEntries(R.results.map((r) => [r.fileName, r]));
  ok(R.tpl.headerRow === 3 && R.tpl.seqCol === 0 && R.tpl.dataStart === 5, "양식 구조: 헤더 4행, 순번 열, 샘플 다음 6행부터 데이터");
  ok(R.period && R.period.text === "2025.12.16 ~ 2026.12.15", "집계 기간 읽음");
  ok(byFile["가부서.xlsx"].rows.length === 2 && byFile["가부서.xlsx"].skipped.sample === 1, "가부서: 2줄, 샘플 건너뜀, 순번만 있는 줄 건너뜀");
  const na = byFile["나부서.xlsx"];
  ok(na.rows.length === 2 && na.sheet === "나부서 제출", "나부서: 시트 이름·열 순서·위쪽 줄이 달라도 2줄");
  ok(na.rows[0].cells[1].v === "사아자" && na.rows[0].cells[2].v === "가나·다라연구실", "나부서: 열 순서를 헤더 이름으로 맞춤");
  ok(na.rows[0].cells[4].date && na.rows[0].cells[4].text === "2026.03.04", `나부서: 엑셀 날짜를 날짜로 알아봄 (${na.rows[0].cells[4].text})`);
  ok(!na.issues.some((i) => i.kind === "missing-col" || i.kind === "extra-col"), "나부서: \"번호\" 열을 순번으로 봄(없는 열·남는 열 경고 없음)");
  ok(byFile["다부서.xlsx"].issues.some((i) => i.kind === "extra-col" && /비고/.test(i.msg)), "다부서: 양식에 없는 열(비고)에 값 있음 경고");
  ok(byFile["엉뚱한파일.xlsx"].issues.some((i) => i.level === "error") && !byFile["엉뚱한파일.xlsx"].rows.length, "다른 양식 파일은 빼고 알려줌");
  ok(R.rows.length === 6, `합계 6줄 (${R.rows.length})`);
  const kinds = (k) => R.issues.filter((i) => i.kind === k);
  ok(kinds("out-of-period").length === 2, "기간 밖 날짜 2건");
  ok(kinds("variant").some((i) => /가나·다라연구실/.test(i.msg)), "서로 다른 표기: 가나·다라 / 가나다라");
  ok(kinds("duplicate").length === 1, "중복 줄 1묶음");

  console.log("기간 읽기");
  const P = MergeChecks.parseDateRange;
  ok(P("2025.10.12~15").end === 20251015, "2025.10.12~15");
  ok(P("2025.10.30~11.02").end === 20251102, "2025.10.30~11.02");
  ok(P("2026. 3. 4.").start === 20260304, "2026. 3. 4.");
  ok(P("미정") === null, "날짜 아님");

  console.log("양식에 채워 쓰기 (빈 줄 5칸보다 많은 6줄)");
  const out = await MergeWriter.fillTemplate(books[baseIndex].data, R.sheetName, R.tpl, R.rows);
  const z = await JSZip.loadAsync(out);
  const sx = await z.file("xl/worksheets/sheet1.xml").async("string");
  const wx = await z.file("xl/workbook.xml").async("string");
  const stx = await z.file("xl/styles.xml").async("string");
  const ws = XLSX.read(out, { type: "array" }).Sheets["Sheet1"];
  const v = (a) => (ws[a] ? ws[a].v : undefined);
  ok(v("A1") === "◈ 해외기관 교류 현황" && v("A5") === "1(샘플)", "제목·샘플 줄 그대로");
  ok(v("A6") === 1 && v("B6") === "가나다" && v("A11") === 6 && v("B11") === "파하가", "데이터 6줄, 순번 1~6");
  ok(v("D8") === "스페인" && v("E8") === "2026.03.04", `나부서 값이 제자리에, 날짜는 양식 칸(글자)에 맞춰 글자로 (${v("E8")})`);
  ok(v("A12") === "합계" && /COUNTA\(B6:B11\)/.test(sx), `합계 줄이 한 줄 내려가고 수식 범위도 늘어남`);
  ok(/<mergeCell ref="A1:F1"\/>/.test(sx), "제목 병합 유지");
  ok(/Sheet1!\$A\$1:\$F\$12/.test(wx), "인쇄 영역이 한 줄 늘어남");
  ok(/<c r="B11" s="3"/.test(sx) && /<c r="F11" s="3"/.test(sx), "늘어난 줄에도 데이터 서식(테두리)");
  ok(/<cols>.*width="18"/.test(sx) && /<pageSetup orientation="landscape"\/>/.test(sx), "열 너비·인쇄 설정 유지");
  ok(!/name val=""/.test(stx), "빈 글꼴 이름(두레이) 고침");

  console.log("빈 줄이 남는 경우 (2줄만)");
  const out2 = await MergeWriter.fillTemplate(books[baseIndex].data, R.sheetName, R.tpl, R.rows.slice(0, 2));
  const ws2 = XLSX.read(out2, { type: "array" }).Sheets["Sheet1"];
  ok(ws2["B7"].v === "라마바" && !ws2["B8"] && ws2["A8"].v === 3 && ws2["A11"].v === "합계", "남은 칸은 순번만, 합계 줄 자리 그대로");

  console.log("제출 파일을 틀로 쓰면 그 파일의 기존 값은 지움");
  const nb = books.findIndex((b) => b.name === "나부서.xlsx");
  const R3 = MergeCore.run(books, nb);
  const out3 = await MergeWriter.fillTemplate(books[nb].data, R3.sheetName, R3.tpl, R3.rows.slice(0, 1));
  const ws3 = XLSX.read(out3, { type: "array" }).Sheets["나부서 제출"];
  ok(ws3["C6"].v === "가나다" && !ws3["C7"], `1줄만 남고 원래 둘째 줄은 비워짐 (C6=${ws3["C6"] && ws3["C6"].v})`);

  console.log("같은 목록을 나눠 채운 파일들");
  {
    const band = [null, null, null, null, null, null, "(해당시) 대여 상태", null, "(해당시) 반출 이력", null];
    const head = ["관리번호", "담당자명", "결과물명", "상태", "유형", "관리유형", "대여/양여", "내용", "반출 여부", "내용"];
    const guide = [null, null, null, "등록완료 외 상태값에 대해 점검", "작성 방법 안내 ▶", "[작성 방법 안내]\n\n관리유형 입력", "[작성 방법 안내]", "- 대여한 경우: 기간", "[작성 방법 안내]", "- 반출일"];
    const sample = [null, null, null, null, "Sample 작성 예시 ▶", "관리유형1", "대여", "홍길동/ 2026-11-01", "O", "2026-11-30"];
    const list = Array.from({ length: 40 }, (_, i) => [`P-${1000 + i}`, `담당${i % 4}`, i % 2 ? "최종 보고서" : "프로그램", "등록완료", i % 2 ? "문서" : "프로그램", i % 2 ? "관리유형3" : "-", null, null, null, null]);
    // 담당자 k만 자기 줄을 채운 파일
    const fill = (k) => list.map((r, i) => (i % 4 === k ? [...r.slice(0, 5), "관리유형3", "해당 없음", `메모${i}`, "X", `반출${i}`] : r.slice()));
    const sty = (r) => (r === 2 ? 1 : r === 3 ? 2 : r === 4 || r === 5 ? 1 : r >= 6 ? 3 : 0);
    const mk = async (name, data) => { const d = await makeXlsx({ rows: [["물품 점검"], band, head, guide, sample, ...data], styleOf: sty, merges: ["G2:H2", "I2:J2"] }); return { name, data: d, book: MergeGrid.readBook(d) }; };
    const f1 = fill(1); f1[2][5] = "관리유형9"; // 남의 줄을 다르게 고침
    const f2 = fill(2); f2[2][5] = "관리유형2";
    const fs4 = [await mk("a.xlsx", fill(0)), await mk("b.xlsx", f1), await mk("c.xlsx", f2), await mk("d.xlsx", fill(3).filter((_, i) => i % 4 === 3)), await mk("e.xlsx", list)];
    // d는 자기 줄만 남겨서 냄, e는 손대지 않은 원본
    const bi = MergeCore.pickBase(fs4);
    const O = MergeCore.run(fs4, bi);
    ok(O.tpl.headerRows === 2 && O.tpl.sampleRows.length === 2 && O.tpl.dataStart === 5, "묶음 제목 2줄 헤더, 안내·예시 줄은 데이터로 보지 않음");
    ok(O.overlay && O.key.join() === "관리번호", `관리번호로 같은 줄을 알아봄 (${O.key})`);
    ok(O.rows.length === 40, `파일 5개를 포개도 40줄 (${O.rows.length})`);
    const at = (i) => O.rows.find((r) => r.cells[0].v === `P-${1000 + i}`).cells;
    ok([0, 1, 3, 5, 7, 39].every((i) => at(i)[5].v === "관리유형3" && at(i)[7].v === `메모${i}` && at(i)[9].v === `반출${i}`), "각자 채운 칸이 모두 모임 (이름이 같은 \"내용\" 열 둘도 안 섞임)");
    ok(O.issues.some((i) => i.kind === "conflict" && /관리유형9/.test(i.msg) && /관리유형2/.test(i.msg)), "서로 다르게 쓴 칸은 알려줌");
    ok(!O.issues.some((i) => i.kind === "duplicate" || i.kind === "new-row" || i.kind === "no-key"), "중복·새 줄 경고 없음");
    const ap = MergeCore.run(fs4, bi, { mode: "append" });
    ok(!ap.overlay && ap.rows.length === 170, `이어 붙이기를 고르면 170줄 그대로 (${ap.rows.length})`);

    // 필터가 걸린 채 저장한 틀: 숨은 줄과 조건을 풀어야 한다
    const tz = await JSZip.loadAsync(fs4[bi].data);
    let tx = await tz.file("xl/worksheets/sheet1.xml").async("string");
    tx = tx.replace(/<row r="(6|8)"/g, '<row r="$1" hidden="1"').replace("</sheetData>", '</sheetData><autoFilter ref="A5:J45"><filterColumn colId="1"><filters><filter val="담당1"/></filters></filterColumn></autoFilter>');
    tz.file("xl/worksheets/sheet1.xml", tx);
    const outO = await MergeWriter.fillTemplate(await tz.generateAsync({ type: "uint8array" }), O.sheetName, O.tpl, O.rows);
    const ox = await (await JSZip.loadAsync(outO)).file("xl/worksheets/sheet1.xml").async("string");
    ok(!/hidden="1"/.test(ox) && !/filterColumn/.test(ox) && /<autoFilter ref="A5:J45"\/>/.test(ox), "필터로 숨은 줄을 다시 보이게, 필터 단추는 유지");
    ok(/<c r="E6" s="3"/.test(ox) && /<c r="E4" s="1"/.test(ox), "데이터 줄에 안내 줄 서식이 묻지 않음");
    const os = XLSX.read(outO, { type: "array" }).Sheets.Sheet1;
    const ws5 = XLSX.read(await MergeCore.write(fs4[bi].data, O), { type: "array" }).Sheets.Sheet1;
    ok(ws5.E4.v === "작성 방법 안내 ▶" && ws5.A5.v === "P-1000" && ws5.A44.v === "P-1039" && !ws5.A45, "작성 방법 안내 줄은 남기고 예시 줄만 뺌");
    ok(os.E4.v === "작성 방법 안내 ▶" && os.A6.v === "P-1000" && os.A45.v === "P-1039" && !os.A46, "안내 줄 그대로, 목록 40줄");

    // 관리번호 열이 없으면 여러 열의 조합으로
    const mk2 = async (name, data) => { const d = await makeXlsx({ rows: [["점검"], head.slice(1, 7), ...data.map((r, i) => r.slice(1, 7))], styleOf: () => 3 }); return { name, data: d, book: MergeGrid.readBook(d) }; };
    const uniqName = (rows) => rows.map((r, i) => { const x = r.slice(); x[2] = `결과물${Math.floor(i / 4)}`; return x; });
    const two = [await mk2("x.xlsx", uniqName(fill(0))), await mk2("y.xlsx", uniqName(fill(1))), await mk2("z.xlsx", uniqName(fill(2)))];
    const T2 = MergeCore.run(two, MergeCore.pickBase(two));
    const month = async (m) => { const d = await makeXlsx({ rows: [head.slice(0, 5).concat("기관", "팀", "직급", "실적"), ...Array.from({ length: 20 }, (_, i) => [`S${i}`, `이름${i}`, "결과", "등록", "문서", "기관", "팀", "직급", `${m}월 실적 ${i}`])], styleOf: () => 3 }); return { name: m + ".xlsx", data: d, book: MergeGrid.readBook(d) }; };
    const ms = [await month(1), await month(2)];
    const M = MergeCore.run(ms, MergeCore.pickBase(ms));
    ok(!M.overlay && M.rows.length === 40, "같은 사람들의 월별 실적은 포개지 않고 이어 붙임");
    ok(T2.overlay && T2.rows.length === 40, `번호 열이 없어도 담당자+결과물명으로 알아봄 (${T2.key}, ${T2.rows.length}줄)`);
  }

  console.log("시트가 여러 개인 파일");
  {
    const H = ["성명", "부서", "국가", "내용"];
    const mk = (name, sheets) => {
      const wb = XLSX.utils.book_new();
      for (const [n, rows] of sheets) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), n);
      wb.Workbook = { Sheets: sheets.map((x) => ({ Hidden: x[2] ? 1 : 0 })) };
      const d = XLSX.write(wb, { type: "array", bookType: "xlsx" });
      return { name, data: d, book: MergeGrid.readBook(d) };
    };
    const guide = ["작성안내", [["작성 안내"], ["한 사람당 한 줄"]]];
    const set = [
      mk("a.xlsx", [guide, ["1팀", [H, ["가", "1팀", "미국", "회의"]]], ["2팀", [H, ["나", "2팀", "일본", "회의"], ["다", "2팀", "일본", "전시"]]]]),
      mk("b.xlsx", [guide, ["제출", [H, ["라", "3팀", "독일", "회의"]]], ["목록", [H, ["숨김", "x", "x", "x"]], true]]),
      mk("c.xlsx", [["제출", [H, ["마", "4팀", "독일", "회의"]]], ["빈 시트", [H]]]),
    ];
    const names = (p) => p.rows.map((r) => r.cells[0].v).join("");
    for (const bi of [0, 1]) {
      const R = MergeCore.run(set, bi);
      ok(R.parts.length === 1 && names(R) === "가나다라마", `팀마다 시트를 나눠 낸 파일도 한 시트에 모두 모음 (양식 ${set[bi].name}: ${names(R)})`);
      const o = XLSX.read(await MergeCore.write(set[bi].data, R), { type: "array" }).Sheets;
      if (bi === 0) ok(o["1팀"].A6.v === "마" && !o["2팀"].A2 && o["2팀"].A1.v === "성명", "모은 뒤 양식의 둘째 시트는 비워서 두 번 세지 않게");
    }

    const G = ["품명", "수량", "보관 장소"];
    const form = (n, who, items) => mk(n, [["작성안내", [["구분", "설명", "비고"], ["인력", "한 사람당 한 줄", "필수"], ["장비", "장비마다 한 줄", "선택"]]], ["인력", [H, ...who]], ["장비", [G, ...items]]]);
    const two = [form("양식.xlsx", [], []), form("x.xlsx", [["가", "1팀", "미국", "회의"]], [["서버", 2, "1층"], ["모니터", 5, "2층"]]), form("y.xlsx", [["나", "2팀", "일본", "전시"], ["다", "2팀", "일본", "전시"]], [["노트북", 3, "3층"]]), mk("z.xlsx", [["인력 명단", [H, ["라", "3팀", "독일", "회의"]]]])];
    const bi = MergeCore.pickBase(two), T = MergeCore.run(two, bi);
    ok(two[bi].name === "양식.xlsx" && T.parts.map((p) => p.sheetName).join() === "인력,장비" && T.parts.map(names).join() === "가나다라,서버모니터노트북", `시트마다 다른 표는 각각 모음 (${T.parts.map((p) => p.sheetName + ":" + names(p))})`);
    ok(T.same.join() === "작성안내", "모든 파일이 똑같은 작성안내 시트는 그대로");
    ok(T.issues.filter((i) => i.kind === "missing-sheet").map((i) => i.file + i.msg).join() === 'z.xlsx"장비" 시트를 찾지 못했어요', "장비 시트가 없는 파일은 알려줌");
    const w = XLSX.read(await MergeCore.write(two[bi].data, T), { type: "array" }).Sheets;
    ok(w["인력"].A5.v === "라" && w["장비"].A4.v === "노트북" && w["장비"].B4.v === 3 && w["작성안내"].B3.v === "장비마다 한 줄", "취합본의 시트마다 제자리에");
    ok(MergeCore.run(two, bi, { skip: ["장비"] }).parts.length === 1, "시트를 골라 뺄 수 있음");

    // 장비 시트를 빼고 낸 파일만 줄이 적어도 그 파일을 양식으로 고르지 않는다
    const noBlank = [two[1], two[2], two[3]];
    const nb2 = MergeCore.pickBase(noBlank), N = MergeCore.run(noBlank, nb2);
    ok(noBlank[nb2].name !== "z.xlsx" && N.parts.length === 2 && N.total === 7, `시트를 다 갖춘 파일을 양식으로 고름 (${noBlank[nb2].name}, ${N.total}줄)`);
    const forced = MergeCore.run(noBlank, 2);
    ok(forced.issues.filter((i) => i.kind === "other-sheet" && /"장비" 시트/.test(i.msg)).length === 2, "시트가 모자란 파일을 양식으로 골라도, 빠진 시트를 알려줌");

    // 제목 행은 같고 제목만 다른 신청서들: 시트마다 따로, 시트를 다 갖춘 파일을 양식으로, "예)" 줄은 빼고
    {
      const F = ["구분", "부서", "성명", "시작일", "근무\n시간", "비고"];
      const ex = (k) => [k, "예) ○○부", "예) 홍길동", "예) 2026-01-01", "예) 8", null];
      const page = (k, rows, f) => [`${k} 신청서`, [[`2026년 ${k} 채용 신청서`], ["※ 유의사항"], [], f || F, ...rows]];
      const code = ["(참고)코드", [["대분류", "중분류", "소분류"], ["1", "1-1", "1-1-1"], ["2", "2-1", "2-1-1"]]];
      const fsF = [
        mk("가.xlsx", [page("정규직", [["정규직", "1팀", "가", "2026-02-01", 8, null]]), code]),
        mk("나.xlsx", [page("계약직", [["계약직", "2팀", "나", "예) 2026-03-01", 8, null], ["계약직", "2팀", "다", "2026-03-01", 8, null]]), page("정규직", [ex("정규직"), ex("정규직"), ex("정규직")]), page("인턴", [ex("인턴"), ex("인턴")], F.map((x) => x.replace("\n", ""))), code]),
        mk("다.xlsx", [page("정규직", [["정규직", "3팀", "라", "2026-02-01", 8, null]])]),
      ];
      const fb = MergeCore.pickBase(fsF), Q = MergeCore.run(fsF, fb);
      ok(fsF[fb].name === "나.xlsx" && Q.parts.map((p) => p.sheetName + p.rows.length).join() === "계약직 신청서2,정규직 신청서2,인턴 신청서0", `제목만 다른 신청서 시트는 섞지 않고 따로 (${fsF[fb].name}: ${Q.parts.map((p) => p.sheetName + p.rows.length)})`);
      ok(Q.issues.map((i) => i.kind).join() === "leftover" && Q.issues[0].srcRow === 5, `"예)"가 남은 칸만 알리고 없는 시트·빈 파일 알림은 없음 (${Q.issues.map((i) => i.kind)})`);
      const q = XLSX.read(await MergeCore.write(fsF[fb].data, Q), { type: "array" }).Sheets;
      ok(q["정규직 신청서"].C5.v === "가" && q["정규직 신청서"].C6.v === "라" && !q["정규직 신청서"].C7 && !q["인턴 신청서"].C5 && q["(참고)코드"].C3.v === "2-1-1", "취합본에 예시 줄이 남지 않고 시트마다 제자리에");
      const alone = MergeCore.run(fsF, 0);
      ok(alone.total === 2 && alone.issues.some((i) => i.kind === "other-sheet" && /계약직 신청서/.test(i.msg)), "정규직만 있는 파일을 양식으로 골라도 계약직을 섞지 않고 알려줌");
      const sh = MergeWriter.makeShifter(5, 6, 3, 10);
      ok(sh.formula("'(참고)코드'!$A$4:$A$29") === "'(참고)코드'!$A$4:$A$29" && sh.formula("SUM(A5:A6)+A9") === "SUM(A5:A10)+A12", "다른 시트를 가리키는 드롭다운 범위는 밀지 않음");
    }

    const mon = (n, a, b) => mk(n, [["1월", [H, a]], ["2월", [H, b]]]);
    const ms = [mon("가.xlsx", ["가", "1팀", "미국", "1월"], ["가", "1팀", "미국", "2월"]), mon("나.xlsx", ["나", "2팀", "일본", "1월"], ["나", "2팀", "일본", "2월"]), mk("다.xlsx", [["1월", [H, ["다", "3팀", "독일", "1월"]]], ["2월(수정)", [H, ["다", "3팀", "독일", "2월"]]]])];
    const M = MergeCore.run(ms, 0);
    ok(M.parts.map((p) => p.rows.map((r) => r.cells[3].v).join("")).join() === "1월1월1월,2월2월2월", `시트 이름이 파일마다 같으면 이름끼리 모음 (${M.parts.map((p) => p.sheetName + p.rows.length)})`);
  }

  console.log("엑셀이 복구 창을 띄우지 않게 (XML이 깨지지 않는지)");
  {
    const h1 = ["성명", "부서", "도구", null, "합계"], h2 = [null, null, "이름", "요금제", null];
    const mk = async (name, n, tail) => {
      const z = await JSZip.loadAsync(await makeXlsx({ rows: [["조사"], h1, h2, ...Array.from({ length: n }, (_, i) => [`${name}${i}`, "부서", "도구", "유료", i]), [], ["※ 안내"]], styleOf: () => 3, merges: ["A2:A3", "B2:B3", "C2:D2", "E2:E3", "B4:B5"] }));
      let x = await z.file("xl/worksheets/sheet1.xml").async("string");
      // 헤더 위 줄에 함께 쓰는 수식(본체 + 스스로 닫힌 태그), 표 아래에는 본체가 데이터 줄에 있던 수식
      x = x.replace("</row>", '<c r="G1"><f t="shared" ref="G1:I1" si="0">SUM(E4:E5)</f><v>1</v></c><c r="H1"><f t="shared" si="0"/><v>2</v></c><c r="I1"><f>IF(E4&lt;3,"&lt;a&gt;",1)</f><v>1</v></c></row>');
      x = x.replace(/<\/row><\/sheetData>/, `<c r="G${n + 5}"><f t="shared" si="9"/><v>7</v></c></row></sheetData>`);
      z.file("xl/worksheets/sheet1.xml", x);
      const d = await z.generateAsync({ type: "uint8array" });
      return { name: name + ".xlsx", data: d, book: MergeGrid.readBook(d) };
    };
    const fs2 = [await mk("가", 2), await mk("나", 5)];
    const S = MergeCore.run(fs2, 0);
    const bytes = await MergeWriter.fillTemplate(fs2[0].data, S.sheetName, S.tpl, S.rows);
    const x = await (await JSZip.loadAsync(bytes)).file("xl/worksheets/sheet1.xml").async("string");
    // 여닫는 태그 짝이 맞는지
    const stack = [];
    let bad = "";
    for (const m of x.matchAll(/<(\/?)([\w:]+)(?:\s[^<>]*?)?(\/?)>/g)) {
      if (m[1]) { if (stack.pop() !== m[2]) { bad = m[2]; break; } } else if (!m[3]) stack.push(m[2]);
    }
    ok(S.rows.length === 7 && !bad && !stack.length, `태그 짝이 맞음 ${bad}`);
    ok(/<f t="shared" si="0"\/><v>2<\/v>/.test(x) && /SUM\(E4:E10\)/.test(x), "스스로 닫힌 수식 태그는 그대로, 합계 범위는 늘어남");
    ok(!/si="9"/.test(x), "본체가 사라진 함께 쓰는 수식은 값만 남김");
    ok(/ref="A2:A3"/.test(x) && /ref="E2:E3"/.test(x) && !/ref="B4:B\d+"/.test(x) && /<mergeCells count="4">/.test(x), "헤더 세로 병합은 안 늘어나고, 데이터 줄을 묶은 병합은 풀림");
  }

  console.log("드롭다운 설문 양식 (되풀이되는 열 이름, 표시 없는 예시 줄)");
  {
    const head = ["소속", "직급", "업무", "도구 1", "요금제", "용도", "도구 2", "요금제", "용도"];
    const ex = ["가연구소", "원급", "연구", "알파", "알파 프로", "공용", "베타", "베타 프로", "개인용"];
    const mk = async (k) => {
      const mine = [`부서${k}`, "책임급", k % 2 ? "연구" : "행정", "알파", "알파 프로", "개인용", ...(k === 5 ? ["사용_안함", "사용 안함", null] : k === 6 ? ["베타", "베타 프로", null] : ["베타", "베타 프로", "개인용"])];
      const z = await JSZip.loadAsync(await makeXlsx({ rows: [head, ex, mine], styleOf: (r) => (r === 1 ? 2 : r === 2 ? 1 : 3) }));
      const p = "xl/worksheets/sheet1.xml";
      let x = await z.file(p).async("string");
      x = x.replace("<sheetData>", '<sheetViews><sheetView workbookViewId="0"><pane ySplit="2" topLeftCell="A3" state="frozen"/><selection pane="bottomLeft" activeCell="E7" sqref="E7"/></sheetView></sheetViews><sheetData>').replace(/(<dimension[^>]*>)(<cols>.*<\/cols>)(<sheetViews>.*<\/sheetViews>)/, "$1$3$2")
        .replace("<pageSetup", '<dataValidations count="2"><dataValidation type="list" allowBlank="1" sqref="F2:F1048576 I2:I1048576"><formula1>"공용,개인용"</formula1></dataValidation><dataValidation type="list" sqref="B2:B9"><formula1>"원급,책임급"</formula1></dataValidation></dataValidations><pageSetup');
      z.file(p, x);
      const d = await z.generateAsync({ type: "uint8array" });
      return { name: `응답${k}.xlsx`, data: d, book: MergeGrid.readBook(d) };
    };
    const fs3 = [];
    for (let k = 1; k <= 12; k++) fs3.push(await mk(k));
    const V = MergeCore.run(fs3, MergeCore.pickBase(fs3));
    ok(!V.overlay && V.rows.length === 12, `모든 파일에 똑같은 첫 줄은 예시로 빼고 12줄 (${V.rows.length})`);
    const blanks = V.issues.filter((i) => i.kind === "blank");
    ok(blanks.length === 1 && /응답6/.test(blanks[0].file) && /도구 2 › 용도/.test(blanks[0].msg), `"사용 안함"에 딸린 빈 칸은 세지 않고, 어느 "용도"인지 알려줌 (${blanks.map((i) => i.msg)})`);
    const bytes = await MergeWriter.fillTemplate(fs3[V.baseIndex].data, V.sheetName, V.tpl, V.rows);
    const x = await (await JSZip.loadAsync(bytes)).file("xl/worksheets/sheet1.xml").async("string");
    ok(/sqref="F2:F1048576 I2:I1048576"/.test(x), "시트 끝까지 잡힌 드롭다운 범위가 한계(1,048,576행)를 넘지 않음");
    ok(/activeCell="E7" sqref="E7"/.test(x), "커서 위치는 그대로");
    ok(/<c r="A2" s="1"/.test(x) && /<c r="A3" s="3"/.test(x) && /<c r="A14" s="3"/.test(x), "예시 줄은 그대로 남고, 데이터 줄은 예시 줄 서식을 따르지 않음");
    if (process.env.DUMP) fs.writeFileSync(path.join(process.env.DUMP, "설문_취합.xlsx"), bytes);

    // 취합본에서는 예시 줄을 지운다: 아래 줄·드롭다운·틀 고정·링크·이름 정의가 같이 올라와야 한다
    {
      const z0 = await JSZip.loadAsync(fs3[V.baseIndex].data), p = "xl/worksheets/sheet1.xml";
      let y = await z0.file(p).async("string");
      y = y.replace(/<dataValidations[\s\S]*?<\/dataValidations>/, '<mergeCells count="1"><mergeCell ref="A2:A3"/></mergeCells><conditionalFormatting sqref="D2:D9"><cfRule type="expression" priority="1"><formula>AND($D2="알파",$A$1&lt;&gt;"")</formula></cfRule></conditionalFormatting><dataValidations count="3"><dataValidation type="list" sqref="F2:F1048576"><formula1>"공용,개인용"</formula1></dataValidation><dataValidation type="list" sqref="C2"><formula1>"연구"</formula1></dataValidation><dataValidation type="list" sqref="B3"><formula1>"원급,책임급"</formula1></dataValidation></dataValidations><hyperlinks><hyperlink ref="A2" location="x"/></hyperlinks>');
      z0.file(p, y);
      const gone = await MergeCore.write(await z0.generateAsync({ type: "uint8array" }), V);
      const w = await (await JSZip.loadAsync(gone)).file(p).async("string");
      const sh = XLSX.read(gone, { type: "array" }).Sheets.Sheet1;
      ok(sh.A1.v === "소속" && V.rows.every((r, i) => sh["A" + (i + 2)].v === r.cells[0].v) && !sh.A14, "취합본에는 예시 줄 없이 응답 12줄만");
      ok(/ySplit="1" topLeftCell="A2"/.test(w), "틀 고정 줄도 예시 줄만큼 줄어듦");
      ok(/sqref="F2:F1048576"/.test(w) && !/sqref="C2"/.test(w) && /sqref="B2"/.test(w) && /<dataValidations count="2"/.test(w), "드롭다운은 응답 줄을 따라가고, 예시 줄에만 있던 것은 지움");
      ok(/\$D2="알파",\$A\$1/.test(w) && /conditionalFormatting sqref="D2:D/.test(w), "조건부 서식 수식이 깨지지 않음");
      ok(!/hyperlink|mergeCell|#REF/.test(w), "예시 줄의 링크·병합을 지우고 빈 묶음도 남기지 않음");
    }

    // 양식으로 뽑힌 파일의 첫 응답 자리가 비었거나(3행 없음), 예시 줄만 있는 빈 양식이어도 예시 줄의 바탕색·글꼴이 번지지 않게
    for (const [label, change] of [
      ["첫 응답 줄이 빈 파일", (x) => x.replace(/<row r="3">[\s\S]*?<\/row>/, (m) => m.replace(/r="([A-Z]*)3"/g, 'r="$14"'))],
      ["예시 줄만 있는 빈 양식", (x) => x.replace(/<row r="3">[\s\S]*?<\/row>/, "")],
    ]) {
      const z = await JSZip.loadAsync(fs3[0].data);
      const p = "xl/worksheets/sheet1.xml";
      z.file(p, change((await z.file(p).async("string")).replace(/<row r="2">[\s\S]*?<\/row>/, (m) => m.replace('<row r="2"', '<row r="2" s="2" customFormat="1"').replace(/ s="1"/g, ' s="2"'))));
      const d = await z.generateAsync({ type: "uint8array" });
      const set = [{ name: "양식.xlsx", data: d, book: MergeGrid.readBook(d) }, ...fs3.slice(1)];
      const G = MergeCore.run(set, 0);
      const gz = await JSZip.loadAsync(await MergeCore.write(d, G));
      const gx = await gz.file(p).async("string"), gs = await gz.file("xl/styles.xml").async("string");
      const xfs = /<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/.exec(gs)[1].match(/<xf\b[^>]*>/g);
      const rowsOut = [...gx.matchAll(/<row\b([^>]*)>([\s\S]*?)<\/row>/g)].filter((m) => +/\br="(\d+)"/.exec(m[1])[1] >= 2);
      const gray = rowsOut.filter((m) => [m[1], ...(m[2].match(/<c\b[^>]*>/g) || [])].some((t) => { const s = /\ss="(\d+)"/.exec(t); return s && /fillId="2"/.test(xfs[+s[1]]); }));
      ok(rowsOut.length >= 10 && !gray.length && /borderId="1"/.test(xfs[+/\ss="(\d+)"/.exec(rowsOut[5][2])[1]]), `${label}: 응답 줄이 예시 줄 바탕색을 따르지 않고 테두리는 유지 (색 번진 줄 ${gray.length})`);
    }

    {
      // 데이터 줄에 칸이 없는 열은 예시 줄이 아니라 열 기본 서식을
      const z = await JSZip.loadAsync(fs3[0].data), p = "xl/worksheets/sheet1.xml";
      z.file(p, (await z.file(p).async("string")).replace(/<cols>.*<\/cols>/, '<cols><col min="1" max="9" width="10" style="3"/></cols>').replace(/<c r="[F-I]3"[^>]*?(\/>|>.*?<\/c>)/g, ""));
      const d = await z.generateAsync({ type: "uint8array" });
      const set = [{ name: "양식.xlsx", data: d, book: MergeGrid.readBook(d) }, ...fs3.slice(1)];
      const gx = await (await JSZip.loadAsync(await MergeCore.write(d, MergeCore.run(set, 0)))).file(p).async("string");
      ok(/<c r="I5" s="3"/.test(gx) && /<c r="F3" s="3"/.test(gx), "데이터 줄에 칸이 없는 열은 열 기본 서식을 따름");
    }

    {
      // 예시 줄만 있는 양식: 예시 줄에만 걸린 드롭다운이 응답 줄로 이어지고, 응답이 없어도 빈 줄 하나와 함께 남는다
      const d = await makeXlsx({ rows: [["구분", "부서", "성명", "인원"], ["신청", "예) 가부", "예) 홍길동", "예) 1"], ["신청", "예) 가부", "예) 홍길동", "예) 1"]], styleOf: (r) => (r === 1 ? 2 : 1) });
      const z = await JSZip.loadAsync(d), p = "xl/worksheets/sheet1.xml";
      z.file(p, (await z.file(p).async("string")).replace("<pageSetup", '<dataValidations count="1"><dataValidation type="list" sqref="B2:B3"><formula1>"가부,나부"</formula1></dataValidation></dataValidations><pageSetup'));
      const form = await z.generateAsync({ type: "uint8array" });
      const tpl = MergeLayout.analyzeTemplate(MergeGrid.readBook(form).sheets[0]);
      ok(tpl.exampleRows.join() === "1,2", "칸마다 \"예)\"가 붙은 줄은 예시로 봄");
      for (const n of [0, 4]) {
        const rows = Array.from({ length: n }, (_, i) => ({ cells: { 0: { v: "신청", t: "s" }, 2: { v: "이름" + i, t: "s" } } }));
        const x = await (await JSZip.loadAsync(await MergeCore.write(form, { parts: [{ sheetName: "Sheet1", tpl, rows }], folded: [] }))).file(p).async("string");
        ok(x.includes(n ? 'sqref="B2:B5"' : 'sqref="B2:B2"') && !/예\)/.test(x), `예시 줄만 있는 양식에 ${n}줄: 드롭다운 유지`);
      }
    }

    // 이름도 번호도 없는 설문: 여러 사람이 똑같이 답해도 한 사람으로 합치면 안 된다
    const ans = (i) => (i % 3 ? ["가연구소", "책임급", "행정", "사용_안함", "사용 안함", null, "사용_안함", "사용 안함", null] : [`부서${i % 5}`, i % 2 ? "원급" : "책임급", "연구", "알파", "알파 프로", "개인용", "베타", `요금${i % 4}`, "공용"]);
    for (const [label, sizes] of [["작은 파일 여럿", Array.from({ length: 20 }, (_, i) => 1 + (i % 2))], ["큰 파일 하나와 작은 파일들", [25, 2, 2, 2, 3, 3]], ["큰 파일 둘", [20, 20]]]) {
      let k = 0;
      const set = [];
      for (const n of sizes) {
        const d = await makeXlsx({ rows: [head, ex, ...Array.from({ length: n }, () => ans(k++))], styleOf: () => 3 });
        set.push({ name: `설문${set.length}.xlsx`, data: d, book: MergeGrid.readBook(d) });
      }
      const Q = MergeCore.run(set, MergeCore.pickBase(set));
      const want = k + (sizes.length < 3 ? sizes.length : 0); // 파일이 2개뿐이면 예시 줄인지 확신할 수 없어 남긴다
      ok(!Q.overlay && Q.rows.length === want, `${label}: 똑같은 응답도 모두 남김 (${Q.rows.length}/${want})`);
    }
  }

  console.log(fails ? `\n실패 ${fails}개` : "\n모두 통과");
  process.exit(fails ? 1 : 0);
})().catch((e) => { console.error(e); process.exit(1); });

// 큰 파일 성능 확인 (Node). 실행: node tests/bench.js [파일 수] [파일당 줄 수]
global.window = global;
const fs = require("fs"), path = require("path");
const root = path.join(__dirname, "..");
global.XLSX = require(path.join(root, "js/vendor/xlsx.full.min.js"));
global.JSZip = require(path.join(root, "js/vendor/jszip.min.js"));
const load = (p) => (0, eval)(fs.readFileSync(path.join(root, p), "utf8"));
["text", "grid", "layout", "extract", "checks", "writer", "overlay", "sheets", "merge"].forEach((m) => load(`js/core/${m}.js`));
const nFiles = +(process.argv[2] || 10), nRows = +(process.argv[3] || 1000);
const t = (label, f) => { const s = Date.now(); const r = f(); console.log(label.padEnd(12), Date.now() - s, "ms"); return r; };
const ta = async (label, f) => { const s = Date.now(); const r = await f(); console.log(label.padEnd(12), Date.now() - s, "ms"); return r; };
const head = ["순번", "성명", "소속", "본부", "실", "국가", "기관", "행사명", "참여일자", "내용"];
const mk = (rows) => { const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), "Sheet1"); return XLSX.write(wb, { type: "buffer", bookType: "xlsx" }); };
(async () => {
  const top = [["◈ 테스트"], ["※ 2026. 1. 1. ~ 2026. 12. 31."], head, ["1(샘플)", "oooo", "OOOO"]];
  const datas = [mk([...top, ...Array.from({ length: 30 }, (_, i) => [i + 1])])];
  for (let f = 0; f < nFiles; f++)
    datas.push(mk([...top, ...Array.from({ length: nRows }, (_, i) => [i + 1, "이름" + (i % 300), "부서" + (i % 7) + (i % 2 ? " " : ""), "본부" + f, "실" + (i % 13), "국가" + (i % 5), "기관" + (i % 40), "행사" + (i % 90), `2026.${1 + (i % 12)}.${1 + (i % 28)}`, "내용 ".repeat(5) + (i % 50)])]));
  console.log(`파일 ${nFiles}개 x ${nRows}줄 = ${nFiles * nRows}줄`);
  const files = [];
  await ta("read", async () => { for (let i = 0; i < datas.length; i++) files.push({ name: `f${i}.xlsx`, data: datas[i], book: await MergeGrid.readBookSafe(datas[i]) }); });
  const bi = t("pickBase", () => MergeCore.pickBase(files));
  const R = t("run", () => MergeCore.run(files, bi));
  console.log("rows", R.rows.length, "issues", R.issues.length);
  await ta("write", () => MergeWriter.fillTemplate(files[bi].data, R.sheetName, R.tpl, R.rows));
  console.log("heap MB", Math.round(process.memoryUsage().heapUsed / 1e6));
})();

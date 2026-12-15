// ============================================================
// main.js
// 화면: 파일 넣기 → 틀 고르기(자동, 바꿀 수 있음) → 취합 → 확인 → 다운로드.
// 모든 처리는 브라우저 안에서만 이루어지며 어떤 파일도 서버로 전송되지 않는다.
// ============================================================
(function () {
  "use strict";
  const $ = (s) => document.querySelector(s);
  const esc = (s) => String(s == null ? "" : s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]);

  const state = {
    files: [], // { id, name, data:ArrayBuffer, book, error }
    baseId: null,
    baseManual: false,
    result: null,
    mode: "auto", // auto: 같은 목록을 나눠 채운 파일이면 줄끼리 포개기, append: 무조건 이어 붙이기
  };
  let nextId = 1;

  const readFile = (file) =>
    new Promise((resolve, reject) => {
      const fr = new FileReader();
      fr.onload = () => resolve(fr.result);
      fr.onerror = () => reject(fr.error);
      fr.readAsArrayBuffer(file);
    });

  const goodFiles = () => state.files.filter((f) => f.book);

  async function addFiles(list) {
    resetResult();
    const sorter = new Intl.Collator("ko", { numeric: true });
    const all = Array.from(list);
    const runBtn = $("#runBtn");
    runBtn.disabled = true;
    let n = 0;
    for (const file of all) {
      // 진행 상황을 보여주고 화면이 멈추지 않게 파일 사이마다 한 번씩 숨을 돌린다
      n++;
      $("#runBtn .btn-label").textContent = `파일 읽는 중 ${n}/${all.length}`;
      await new Promise((r) => setTimeout(r, 0));
      if (!/\.(xlsx|xlsm)$/i.test(file.name)) {
        AppCore.toast.show(`${file.name}: xlsx 파일만 넣을 수 있어요` + (/\.xls$/i.test(file.name) ? " (xls는 엑셀에서 xlsx로 다시 저장해 주세요)" : ""), "error");
        continue;
      }
      if (state.files.some((f) => f.name === file.name && f.size === file.size)) continue;
      const entry = { id: nextId++, name: file.name, size: file.size, data: null, book: null, error: null };
      state.files.push(entry);
      try {
        entry.data = await readFile(file);
        entry.book = await MergeGrid.readBookSafe(entry.data);
      } catch (e) {
        console.error(e);
        entry.error = "파일을 읽지 못했어요 (암호가 걸려 있거나 손상된 파일일 수 있어요)";
      }
    }
    state.files.sort((a, b) => sorter.compare(a.name, b.name));
    $("#runBtn .btn-label").textContent = "틀 고르는 중…";
    await new Promise((r) => setTimeout(r, 0));
    autoPickBase();
    renderFiles();
  }

  function autoPickBase() {
    const goods = goodFiles();
    if (state.baseManual && goods.some((f) => f.id === state.baseId)) return;
    state.baseManual = false;
    const i = goods.length ? MergeCore.pickBase(goods) : -1;
    state.baseId = i >= 0 ? goods[i].id : null;
  }

  // 파일 목록 + 파일마다 몇 줄 읽혔는지 미리보기
  function renderFiles() {
    const goods = goodFiles();
    let preview = null;
    if (state.baseId != null) {
      try {
        preview = MergeCore.run(goods, goods.findIndex((f) => f.id === state.baseId), { checks: false, mode: state.mode }); // 줄 수만 (검사는 취합할 때)
      } catch (e) { console.error(e); }
    }
    const byName = new Map((preview ? preview.results : []).map((r) => [r.fileName, r]));
    $("#fileList").innerHTML = state.files.length
      ? `<div class="fl-head"><span>파일 ${state.files.length}개</span><span class="fl-hint">틀: 결과 파일의 서식·안내문을 가져올 파일</span></div>` +
        state.files
          .map((f) => {
            const r = byName.get(f.name);
            let status;
            if (f.error) status = `<span class="st st-err">${esc(f.error)}</span>`;
            else if (!r) status = `<span class="st">-</span>`;
            else if (!r.sheet) status = `<span class="st st-err">헤더를 찾지 못함 · 제외</span>`;
            else {
              const warn = r.issues.filter((i) => i.level !== "info").length;
              status = `<span class="st st-ok">${r.rows.length}줄</span>` + (warn ? `<span class="st st-warn">확인 ${warn}</span>` : "");
            }
            const isBase = f.id === state.baseId;
            return `<div class="fl-row${isBase ? " is-base" : ""}">
              <label class="fl-base" title="이 파일을 틀로 쓰기"><input type="radio" name="base" value="${f.id}" ${isBase ? "checked" : ""} ${f.book ? "" : "disabled"}><span>${isBase ? "틀" : "틀로"}</span></label>
              <span class="fl-name" title="${esc(f.name)}">${esc(f.name)}</span>
              <span class="fl-status">${status}</span>
              <button class="fl-remove" data-id="${f.id}" aria-label="${esc(f.name)} 빼기">✕</button>
            </div>`;
          })
          .join("")
      : "";
    const total = preview ? preview.rows.length : 0;
    $("#runBtn").disabled = !preview || !total;
    $("#runBtn .btn-label").textContent = total ? `${total}줄 취합하기` : "취합하기";
    AppCore.stepper.set(1);
  }

  function resetResult() {
    if (!state.result) return;
    state.result = null;
    $("#resultCard").style.display = "none";
    $("#uploadCard").style.display = "block";
  }

  // ---------- 결과 ----------
  async function runMerge() {
    const goods = goodFiles();
    $("#runBtn").disabled = true;
    $("#runBtn .btn-label").textContent = "취합하는 중…";
    await new Promise((r) => setTimeout(r, 30));
    try {
      state.result = MergeCore.run(goods, goods.findIndex((f) => f.id === state.baseId), { mode: state.mode });
    } catch (e) {
      AppCore.error.show(e.message, "errorArea");
      renderFiles();
      return;
    }
    renderResult();
    renderFiles(); // 버튼 글자 되돌리기 (처음으로 돌아왔을 때 대비)
    $("#uploadCard").style.display = "none";
    $("#resultCard").style.display = "block";
    AppCore.stepper.set(2);
    window.scrollTo({ top: 0, behavior: "smooth" });
  }

  const KIND_LABEL = {
    "out-of-period": "집계 기간 밖",
    "date-format": "날짜 형식",
    variant: "표기 흔들림",
    duplicate: "중복 줄",
    blank: "빈 칸",
    "missing-col": "없는 열",
    "extra-col": "양식에 없는 열",
    "renamed-col": "헤더 이름 다름",
    "no-rows": "빈 파일",
    conflict: "파일끼리 값이 다름",
    changed: "원래 값을 고친 칸",
    "new-row": "목록에 없던 줄",
    "no-key": "넣지 못한 줄",
    "same-key": "구분이 안 되는 줄",
  };

  function renderResult() {
    const R = state.result;
    const base = goodFiles()[R.baseIndex];
    const used = R.results.filter((r) => r.rows.length);
    const excluded = R.results.filter((r) => !r.sheet);
    $("#resultDesc").innerHTML =
      `파일 <b>${used.length}</b>개에서 <b>${R.rows.length}</b>줄을 모았어요. 틀: <b>${esc(base.name)}</b> (${esc(R.sheetName)} 시트, 헤더 ${R.tpl.headerRow + 1}행)` +
      (R.period ? ` · 집계 기간 ${esc(R.period.text)}` : "");

    // 같은 목록을 나눠 채운 파일들이면 어떻게 합쳤는지 알리고, 바꿀 수 있게
    const keyText = R.key ? R.key.map((k) => `"${k}"`).join(" + ") : "";
    $("#modeArea").innerHTML = !R.key ? "" : R.overlay
      ? `<div class="mode-note"><p><b>같은 목록을 나눠 채운 파일들로 보여서, 같은 줄끼리 한 줄로 합쳤어요.</b><br>같은 줄인지는 ${esc(keyText)}(으)로 구분했어요.</p><button type="button" class="mode-btn" data-mode="append">합치지 않고 이어 붙이기</button></div>`
      : `<div class="mode-note"><p><b>모든 줄을 그대로 이어 붙였어요.</b><br>같은 목록을 나눠 채운 파일들로 보여요. 같은 줄이 여러 번 나올 수 있어요.</p><button type="button" class="mode-btn" data-mode="auto">같은 줄끼리 합치기</button></div>`;

    // 파일별 요약
    $("#summaryArea").innerHTML = `<table class="sum-table"><thead><tr><th>파일</th><th>시트</th><th>${R.overlay ? "읽은 줄" : "가져온 줄"}</th>${R.overlay ? "<th>채운 칸</th>" : ""}<th>건너뛴 줄</th></tr></thead><tbody>${R.results
      .map((r, ri) => {
        const sk = r.skipped;
        const skipped = [sk.sample && `샘플 ${sk.sample}`, sk.empty && `빈 줄 ${sk.empty}`, sk.footer && `합계·안내 ${sk.footer}`].filter(Boolean).join(", ");
        return `<tr class="${r.sheet ? "" : "row-err"}"><td>${esc(r.fileName)}</td><td>${esc(r.sheet || "헤더 못 찾음 · 제외")}</td><td class="num">${r.rows.length}</td>${R.overlay ? `<td class="num">${R.overlay.filled[ri]}</td>` : ""}<td>${esc(skipped || "-")}</td></tr>`;
      })
      .join("")}</tbody></table>`;

    // 확인할 것
    const issues = R.issues.filter((i) => i.level !== "info" || i.kind === "renamed-col" || ["blank", "changed", "same-key"].includes(i.kind));
    const groups = new Map();
    for (const i of issues) {
      const k = i.kind || i.level;
      if (!groups.has(k)) groups.set(k, []);
      groups.get(k).push(i);
    }
    const order = ["error", "conflict", "no-key", "new-row", "missing-col", "extra-col", "out-of-period", "date-format", "variant", "duplicate", "changed", "same-key", "blank", "renamed-col", "no-rows"];
    const keys = [...groups.keys()].sort((a, b) => order.indexOf(a) - order.indexOf(b));
    $("#issueArea").innerHTML = issues.length
      ? `<h3 class="sec-title">확인해 보세요 <span class="cnt">${issues.length}</span></h3><p class="sec-desc">값은 바꾸지 않았어요. 필요하면 원본을 고쳐서 다시 넣거나, 받은 취합본에서 직접 고치세요.</p>` +
        keys
          .map((k, n) => {
            const list = groups.get(k);
            const lv = list.some((i) => i.level === "error") ? "err" : list.some((i) => i.level === "warn") ? "warn" : "info";
            // 처음엔 전부 접어 둔다. 대신 첫 항목을 한 줄 미리 보여주고, 맨 위 줄은 "펼쳐 보기"를 살짝 흔들어 눈에 띄게
            const first = list[0];
            const peek = `${first.file ? `${first.file}${first.srcRow ? ` ${first.srcRow}행` : ""} · ` : ""}${first.msg}`;
            return `<details class="iss iss-${lv}${n === 0 ? " iss-nudge" : ""}"><summary><span class="iss-cnt">${list.length}</span><span class="iss-head"><span class="iss-kind">${esc(KIND_LABEL[k] || (k === "error" ? "제외된 파일" : k))}</span><span class="iss-peek">${esc(peek)}${list.length > 1 ? ` 외 ${list.length - 1}건` : ""}</span></span><span class="iss-open">펼쳐 보기</span></summary><ul>${list
              .slice(0, 200)
              .map((i) => `<li>${i.file ? `<span class="iss-where">${esc(i.file)}${i.srcRow ? ` ${i.srcRow}행` : ""}</span>` : ""}${esc(i.msg)}</li>`)
              .join("")}${list.length > 200 ? `<li>… 외 ${list.length - 200}건</li>` : ""}</ul></details>`;
          })
          .join("")
      : `<div class="all-good">확인할 것이 없어요.</div>`;

    // 미리보기 표 (문제 있는 칸 표시). 줄이 많으면 화면이 멈추지 않게 앞부분만 그린다
    const LIMIT = 300;
    const shown = R.rows.slice(0, LIMIT);
    const mark = new Map(); // "rowIndex:col" → 메시지
    const rowMark = new Map();
    for (const i of R.issues) {
      const idx = i.rowIndexes || (i.rowIndex >= 0 ? [i.rowIndex] : []);
      for (const ri of idx) {
        if (ri >= LIMIT) continue;
        if (i.col != null) mark.set(`${ri}:${i.col}`, (mark.get(`${ri}:${i.col}`) ? mark.get(`${ri}:${i.col}`) + "\n" : "") + i.msg);
        else rowMark.set(ri, (rowMark.get(ri) ? rowMark.get(ri) + "\n" : "") + i.msg);
      }
    }
    const cols = R.tpl.cols;
    const more = R.rows.length > LIMIT ? `<span class="sec-note">앞 ${LIMIT}줄만 보여요. 취합본에는 ${R.rows.length}줄 모두 들어가요.</span>` : "";
    $("#previewArea").innerHTML = `<h3 class="sec-title">미리보기 ${more}</h3><div class="pv-wrap"><table class="pv-table"><thead><tr><th class="pv-src">가져온 곳</th>${cols
      .map((c) => `<th>${esc(c.short)}</th>`)
      .join("")}</tr></thead><tbody>${shown
      .map((row, ri) => {
        const rm = rowMark.get(ri);
        return `<tr${rm ? ` class="pv-flag" title="${esc(rm)}"` : ""}><td class="pv-src">${esc(row.file)}<small>${row.srcRow}행</small></td>${cols
          .map((c) => {
            const cell = row.cells[c.col];
            const v = c.seq ? (row.shared && row.seq ? row.seq.v : ri + 1) : cell ? (cell.text != null ? cell.text : cell.v) : "";
            const m = mark.get(`${ri}:${c.col}`);
            return `<td${m ? ` class="pv-mark" title="${esc(m)}"` : ""}>${esc(v)}</td>`;
          })
          .join("")}</tr>`;
      })
      .join("")}</tbody></table></div>`;
  }

  async function download() {
    const R = state.result;
    const base = goodFiles()[R.baseIndex];
    const btn = $("#downloadBtn");
    const label = btn.innerHTML;
    btn.disabled = true;
    btn.textContent = "취합본 만드는 중…";
    await new Promise((r) => setTimeout(r, 30));
    try {
      const bytes = await MergeWriter.fillTemplate(base.data, R.sheetName, R.tpl, R.rows);
      const blob = new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      const stem = base.name.replace(/\.(xlsx|xlsm)$/i, "");
      a.download = `${stem}_취합${R.rows.length}건.xlsx`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(a.href), 4000);
      AppCore.stepper.set(3);
      AppCore.toast.show("취합본을 내려받았어요", "success");
    } catch (e) {
      console.error(e);
      AppCore.error.show("취합본을 만들지 못했어요: " + e.message, "errorArea");
    } finally {
      btn.innerHTML = label;
      btn.disabled = false;
    }
  }

  function resetAll() {
    state.files = [];
    state.baseId = null;
    state.baseManual = false;
    state.mode = "auto";
    state.result = null;
    $("#resultCard").style.display = "none";
    $("#uploadCard").style.display = "block";
    $("#errorArea").innerHTML = "";
    renderFiles();
  }

  // ---------- 이벤트 ----------
  function init() {
    const zone = $("#dropzone"), input = $("#fileInput");
    zone.addEventListener("click", () => input.click());
    zone.addEventListener("keydown", (e) => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); input.click(); } });
    input.addEventListener("change", () => { addFiles(input.files); input.value = ""; });
    ["dragenter", "dragover"].forEach((ev) => zone.addEventListener(ev, (e) => { e.preventDefault(); zone.classList.add("drag-over"); }));
    ["dragleave", "drop"].forEach((ev) => zone.addEventListener(ev, (e) => { e.preventDefault(); zone.classList.remove("drag-over"); }));
    zone.addEventListener("drop", (e) => e.dataTransfer && addFiles(e.dataTransfer.files));

    $("#fileList").addEventListener("change", (e) => {
      if (e.target.name !== "base") return;
      state.baseId = +e.target.value;
      state.baseManual = true;
      renderFiles();
    });
    $("#fileList").addEventListener("click", (e) => {
      const b = e.target.closest(".fl-remove");
      if (!b) return;
      state.files = state.files.filter((f) => f.id !== +b.dataset.id);
      autoPickBase();
      renderFiles();
    });
    $("#runBtn").addEventListener("click", runMerge);
    $("#modeArea").addEventListener("click", (e) => {
      const b = e.target.closest(".mode-btn");
      if (!b) return;
      state.mode = b.dataset.mode;
      runMerge();
    });
    $("#downloadBtn").addEventListener("click", download);
    $("#resetBtn").addEventListener("click", resetAll);
    AppCore.stepper.set(1);
  }

  document.addEventListener("DOMContentLoaded", init);
})();

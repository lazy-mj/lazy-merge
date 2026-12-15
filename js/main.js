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
    skip: [], // 취합하지 않기로 한 시트 이름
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
      if (!/\.(xlsx|xlsm|xls)$/i.test(file.name)) {
        AppCore.toast.show(`${file.name}: 엑셀 파일(xlsx, xls)만 넣을 수 있어요`, "error");
        continue;
      }
      if (state.files.some((f) => f.name === file.name && f.size === file.size)) continue;
      const entry = { id: nextId++, name: file.name, size: file.size, data: null, book: null, error: null };
      state.files.push(entry);
      try {
        entry.data = await readFile(file);
        entry.book = await MergeGrid.readBookSafe(entry.data);
        entry.legacy = MergeGrid.isLegacy(entry.data);
      } catch (e) {
        console.error(e);
        entry.error = "파일을 읽지 못했어요 (암호가 걸려 있거나 손상된 파일일 수 있어요)";
      }
    }
    state.files.sort((a, b) => sorter.compare(a.name, b.name));
    $("#runBtn .btn-label").textContent = "양식 고르는 중…";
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
        preview = MergeCore.run(goods, goods.findIndex((f) => f.id === state.baseId), { checks: false, mode: state.mode, skip: state.skip }); // 줄 수만 (검사는 취합할 때)
      } catch (e) { console.error(e); }
    }
    const byName = new Map((preview ? preview.results : []).map((r) => [r.fileName, r]));
    $("#fileList").innerHTML = state.files.length
      ? `<div class="fl-head"><span>파일 ${state.files.length}개</span><span class="fl-hint">양식: 취합본의 서식·안내문으로 쓸 파일</span></div>` +
        state.files
          .map((f) => {
            const r = byName.get(f.name);
            let status;
            if (f.error) status = `<span class="st st-err">${esc(f.error)}</span>`;
            else if (!r) status = `<span class="st">-</span>`;
            else if (!r.sheet) status = `<span class="st st-err">제목 행을 찾지 못함 · 제외</span>`;
            else {
              const warn = r.issues.filter((i) => i.level !== "info").length;
              status = `<span class="st st-ok">${r.rows.length}줄</span>` + (warn ? `<span class="st st-warn">확인 ${warn}</span>` : "");
            }
            const isBase = f.id === state.baseId;
            return `<div class="fl-row${isBase ? " is-base" : ""}">
              <label class="fl-base" title="${f.legacy ? "옛날 형식(.xls)은 내용만 가져올 수 있어요. 양식으로 쓰려면 xlsx로 저장해 주세요" : "이 파일을 양식으로 쓰기"}"><input type="radio" name="base" value="${f.id}" ${isBase ? "checked" : ""} ${f.book && !f.legacy ? "" : "disabled"}><span>${isBase ? "양식" : "양식으로"}</span></label>
              <span class="fl-name" title="${esc(f.name)}">${esc(f.name)}</span>
              <span class="fl-status">${status}</span>
              <button class="fl-remove" data-id="${f.id}" aria-label="${esc(f.name)} 빼기">✕</button>
            </div>`;
          })
          .join("")
      : "";
    if (goods.length && goods.every((f) => f.legacy)) $("#fileList").innerHTML += `<div class="fl-note">옛날 형식(.xls)만 있으면 서식을 살려 취합할 수 없어요. 그중 하나를 엑셀에서 <b>xlsx로 저장</b>해 같이 넣어 주세요.</div>`;
    const total = preview ? preview.total : 0;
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
      state.result = MergeCore.run(goods, goods.findIndex((f) => f.id === state.baseId), { mode: state.mode, skip: state.skip });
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
    variant: "서로 다른 표기",
    duplicate: "중복 줄",
    blank: "빈 칸",
    "missing-col": "없는 열",
    "extra-col": "양식에 없는 열",
    "other-sheet": "가져오지 않은 시트",
    "missing-sheet": "없는 시트",
    "renamed-col": "열 이름 다름",
    "no-rows": "빈 파일",
    conflict: "파일끼리 값이 다름",
    changed: "원래 값을 고친 칸",
    "new-row": "목록에 없던 줄",
    "no-key": "넣지 못한 줄",
    "same-key": "구분이 안 되는 줄",
    "error-value": "엑셀 오류 값",
    leftover: "예시 글자가 남은 칸",
  };

  const KIND_DESC = {
    leftover: "\"예)\"로 시작하는 칸이에요. 예시를 지우지 않았거나 고쳐 쓰면서 \"예)\"만 남은 것일 수 있어요.",
    duplicate: "서로 다른 사람이 똑같이 적은 것이면 그대로 두세요. 취합본에는 모두 들어가 있어요.",
  };

  // 줄 목록: 한 줄에 하나씩 [행 | 파일 | 설명]. 길면 10개만 보이고 나머지는 접어 둔다
  const SHOW = 10;
  function issueRows(items) {
    const li = (i) => `<li>${i.srcRow ? `<span class="iss-row">${i.srcRow}행</span>` : ""}<span class="iss-text">${i.file ? `<span class="iss-file">${esc(i.file)}${i.sheet ? ` <em>${esc(i.sheet)} 시트</em>` : ""}</span>` : ""}${i.msg ? `<span class="iss-msg">${esc(i.msg)}</span>` : ""}</span></li>`;
    const rest = items.slice(SHOW);
    return `<ul class="iss-list">${items.slice(0, SHOW).map(li).join("")}</ul>` +
      (rest.length ? `<details class="iss-more"><summary>${rest.length}개 더 보기</summary><ul class="iss-list">${rest.slice(0, 500).map(li).join("")}</ul>${rest.length > 500 ? `<p class="iss-desc">… 외 ${rest.length - 500}개</p>` : ""}</details>` : "");
  }
  // 앞에 숫자만 두면 순서처럼 보여서, 이름 뒤에 단위까지 붙인다: "중복 줄 12줄", "빈 칸 3칸"
  function countText(k, list) {
    if (k === "duplicate") return `${list.reduce((n, i) => n + i.items.length, 0)}줄`;
    const unit = { error: "개", "other-sheet": "개", "missing-sheet": "개", blank: "칸", conflict: "칸", changed: "칸", "error-value": "칸", leftover: "칸", "no-key": "줄", "new-row": "줄" }[k] || "건";
    return `${list.length}${unit}`;
  }
  // 소제목이 있는 것(중복 묶음, 같은 열의 빈 칸)은 소제목 아래에 나열한다
  function issueBody(list) {
    const groups = new Map();
    const plain = [];
    for (const i of list) {
      if (i.items) groups.set(i, { title: i.msg, detail: i.detail, items: i.items });
      else if (i.head) {
        if (!groups.has(i.head)) groups.set(i.head, { title: i.head, items: [], count: true });
        groups.get(i.head).items.push({ file: i.file, sheet: i.sheet, srcRow: i.srcRow });
      } else plain.push(i);
    }
    return [...groups.values()]
      .map((b) => `<section class="iss-group"><h4>${esc(b.title)}${b.count ? ` <span>${b.items.length}칸</span>` : ""}</h4>${b.detail ? `<p class="iss-detail">${esc(b.detail)}</p>` : ""}${issueRows(b.items)}</section>`)
      .join("") + (plain.length ? issueRows(plain) : "");
  }

  function renderResult() {
    const R = state.result;
    const base = goodFiles()[R.baseIndex];
    const multi = R.parts.length > 1;
    const used = R.results.filter((r) => r.rows.length);
    const excluded = R.results.filter((r) => !r.sheet);
    $("#resultDesc").innerHTML =
      `파일 <b>${used.length}</b>개에서 <b>${R.total}</b>줄을 모았어요. 양식: <b>${esc(base.name)}</b>` + (multi ? "" : ` (${esc(R.sheetName)} 시트, 제목 행 ${R.tpl.headerRow + 1}행)`) +
      (R.period && !multi ? ` · 집계 기간 ${esc(R.period.text)}` : "");

    // 같은 목록을 나눠 채운 파일들이면 어떻게 합쳤는지 알리고, 바꿀 수 있게
    const keyed = R.parts.find((p) => p.key);
    const keyText = keyed ? keyed.key.map((k) => `"${k}"`).join(" + ") : "";
    const overlaid = R.parts.some((p) => p.overlay);
    $("#modeArea").innerHTML = !keyed ? "" : overlaid
      ? `<div class="mode-note"><p><b>같은 목록을 나눠 채운 파일들로 보여서, 같은 줄끼리 한 줄로 합쳤어요.</b><br>같은 줄인지는 ${esc(keyText)}(으)로 구분했어요.</p><button type="button" class="mode-btn" data-mode="append">합치지 않고 이어 붙이기</button></div>`
      : `<div class="mode-note"><p><b>모든 줄을 그대로 이어 붙였어요.</b><br>같은 목록을 나눠 채운 파일들로 보여요. 같은 줄이 여러 번 나올 수 있어요.</p><button type="button" class="mode-btn" data-mode="auto">같은 줄끼리 합치기</button></div>`;

    // 모든 파일에 똑같이 든 작성 예시 줄을 뺐으면 무엇을 뺐는지 보여준다
    const exs = R.issues.filter((i) => i.kind === "example");
    // 시트가 여러 개면 시트마다 몇 줄인지, 취합할 시트를 고를 수 있게
    if (R.found.length > 1) {
      const on = new Map(R.parts.map((p) => [p.sheetName, p]));
      $("#modeArea").innerHTML += `<div class="mode-note"><p><b>시트마다 따로 모았어요.</b> 취합하지 않을 시트는 눌러서 끄세요.<span class="sheet-chips">${R.found
        .map((n) => `<button type="button" class="sheet-chip${on.has(n) ? " is-on" : ""}" data-sheet="${esc(n)}" aria-pressed="${on.has(n)}">${esc(n)} <b>${on.has(n) ? `${on.get(n).rows.length}줄` : "안 함"}</b></button>`)
        .join("")}</span>${R.same.length ? `<span class="mode-sub">모든 파일이 똑같아서 그대로 둔 시트: ${esc(R.same.join(", "))}</span>` : ""}</p></div>`;
    }
    if (R.folded.length) $("#modeArea").innerHTML += `<div class="mode-note"><p><b>같은 표가 여러 시트에 나뉘어 있어 "${esc(R.folded[0].into)}" 시트에 모두 모았어요.</b><br><span class="mode-sub">취합본에서 비워 둔 시트: ${esc(R.folded.map((f) => f.sheetName).join(", "))}</span></p></div>`;
    if (exs.length) $("#modeArea").innerHTML += `<div class="mode-note"><p><b>작성 예시 줄은 빼고 모았어요.</b> 파일 ${exs[0].count}개에 똑같이 들어 있는 줄이에요. 취합본에는 양식에 있던 예시로 한 번만 남아요.<br>${exs
      .map((x) => `<span class="mode-sub">뺀 줄(${multi && x.sheet ? `${esc(x.sheet)} ` : ""}${x.srcRow}행): ${esc(x.detail.length > 110 ? x.detail.slice(0, 110) + "…" : x.detail)}</span>`)
      .join("<br>")}</p></div>`;

    // 파일별 요약: 제외된 파일을 맨 위로, 10개까지만 보이고 나머지는 "더 보기"
    const TOP = 10;
    const order0 = R.results.map((r, ri) => [r, ri]).sort((a, b) => !!a[0].sheet - !!b[0].sheet || a[1] - b[1]);
    $("#summaryArea").classList.remove("is-open");
    $("#summaryArea").innerHTML = `<table class="sum-table"><thead><tr><th>파일</th><th>시트</th><th>${overlaid ? "읽은 줄" : "가져온 줄"}</th>${overlaid ? "<th>채운 칸</th>" : ""}<th>건너뛴 줄</th></tr></thead><tbody>${order0
      .map(([r, ri], n) => {
        const sk = r.skipped;
        const skipped = [sk.sample && `작성 예시·안내 ${sk.sample}`, sk.empty && `빈 줄 ${sk.empty}`, sk.footer && `합계·안내 ${sk.footer}`].filter(Boolean).join(", ");
        return `<tr class="${r.sheet ? "" : "row-err"}${n >= TOP ? " sum-extra" : ""}"><td>${esc(r.fileName)}</td><td>${esc(r.sheet || "제목 행 못 찾음 · 제외")}</td><td class="num">${r.rows.length}</td>${overlaid ? `<td class="num">${r.filled}</td>` : ""}<td>${esc(skipped || "-")}</td></tr>`;
      })
      .join("")}</tbody></table>${order0.length > TOP ? `<button type="button" class="sum-more" aria-expanded="false">나머지 파일 ${order0.length - TOP}개 더 보기</button>` : ""}`;

    // 확인할 것
    const issues = R.issues.filter((i) => i.level !== "info" || i.kind === "renamed-col" || ["blank", "changed", "same-key", "error-value"].includes(i.kind));
    const groups = new Map();
    for (const i of issues) {
      const k = i.kind || i.level;
      if (!groups.has(k)) groups.set(k, []);
      groups.get(k).push(i);
    }
    const order = ["error", "other-sheet", "missing-sheet", "conflict", "no-key", "new-row", "missing-col", "extra-col", "error-value", "leftover", "out-of-period", "date-format", "variant", "duplicate", "changed", "same-key", "blank", "renamed-col", "no-rows"];
    const keys = [...groups.keys()].sort((a, b) => order.indexOf(a) - order.indexOf(b));
    $("#issueArea").innerHTML = issues.length
      ? `<div class="card-head check-head"><h2><span class="step-badge"><svg class="icon-svg" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="11" cy="11" r="8"/><path d="m21 21-4.3-4.3"/><path d="M11 8v4"/><path d="M11 15h.01"/></svg></span>확인해 보세요</h2><p class="desc">중복되거나 비어 있는 칸처럼 잘못 적었을 수 있는 항목이에요. 맞는지 확인하고, 틀린 곳은 취합본에서 고치거나 원본을 고쳐 다시 넣어 주세요.</p></div><div class="iss-box">` +
        keys
          .map((k, n) => {
            const list = groups.get(k);
            const lv = list.some((i) => i.level === "error") ? "err" : list.some((i) => i.level === "warn") ? "warn" : "info";
            // 처음엔 전부 접어 둔다. 대신 첫 항목을 한 줄 미리 보여주고, 맨 위 줄은 "펼쳐 보기"를 살짝 흔들어 눈에 띄게
            const first = list[0];
            const peek = `${first.file ? `${first.file}${first.srcRow ? ` ${first.srcRow}행` : ""} · ` : ""}${first.msg}`;
            return `<details class="iss iss-${lv}${n === 0 ? " iss-nudge" : ""}"><summary><span class="iss-dot" aria-hidden="true"></span><span class="iss-head"><span class="iss-kind">${esc(KIND_LABEL[k] || (k === "error" ? "제외된 파일" : k))} <b class="iss-cnt">${countText(k, list)}</b></span><span class="iss-peek">${esc(peek)}${list.length > 1 ? ` 외 ${list.length - 1}건` : ""}</span></span><span class="iss-open">펼쳐 보기</span></summary><div class="iss-body">${KIND_DESC[k] ? `<p class="iss-desc">${esc(KIND_DESC[k])}</p>` : ""}${issueBody(list)}</div></details>`;
          })
          .join("") + `</div>`
      : `<div class="all-good">확인할 것이 없어요.</div>`;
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
      const bytes = await MergeCore.write(base.data, R);
      const blob = new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      const stem = base.name.replace(/\.(xlsx|xlsm)$/i, "");
      a.download = `${stem}_취합${R.total}건.xlsx`;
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
    state.skip = [];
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
    $("#summaryArea").addEventListener("click", (e) => {
      const b = e.target.closest(".sum-more");
      if (!b) return;
      const open = $("#summaryArea").classList.toggle("is-open");
      b.setAttribute("aria-expanded", open);
      b.textContent = open ? "접기" : `나머지 파일 ${$("#summaryArea").querySelectorAll(".sum-extra").length}개 더 보기`;
    });
    $("#modeArea").addEventListener("click", (e) => {
      const chip = e.target.closest(".sheet-chip");
      if (chip) {
        const n = chip.dataset.sheet, R = state.result;
        if (state.skip.includes(n)) state.skip = state.skip.filter((x) => x !== n);
        else if (R.parts.length > 1) state.skip = [...state.skip, n];
        else return void AppCore.toast.show("시트를 하나는 남겨 두세요", "error");
        return void runMerge();
      }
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

// ============================================================
// text.js
// 글자 비교용 정규화와 유사도. 헤더 이름 맞추기, 서로 다른 표기 찾기에 쓴다.
// ============================================================
(function (g) {
  "use strict";

  // 셀 값을 화면·비교용 글자로
  function cellText(cell) {
    if (cell == null) return "";
    if (typeof cell !== "object") return String(cell).trim();
    if (cell.v == null) return "";
    return String(cell.v).trim();
  }

  // 헤더 비교용: 공백·줄바꿈·괄호·기호를 모두 지우고 소문자로
  function normHeader(s) {
    return String(s || "")
      .toLowerCase()
      .replace(/[\s ]+/g, "")
      .replace(/[()[\]{}<>〈〉「」『』【】"'`.,·ㆍ・∙•‧:;!?~*\-_/\\|※◈■□●○◆◇▶▷›>#@&+=]/g, "");
  }

  // 헤더의 본 이름만. 줄바꿈 뒤 설명("국가\n*복수 가능", "부서번호\n(4자리)")과
  // 괄호 설명("Activity 종류(번호 기입)")은 떼고, 이름이 줄바꿈으로 나뉜 것("협약\n사업번호")은 잇는다
  function headerFirstLine(s) {
    const lines = String(s || "").split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
    const kept = lines.filter((l, i) => i === 0 || !/^([*※(\[\-①-⑳ㅇ·]|예\s*[:)])/.test(l));
    const joined = kept.join("");
    return normHeader(joined.replace(/\(.*?\)|\[.*?\]/g, "")) || normHeader(joined);
  }

  // 화면·안내 문구용 짧은 이름: "국가\n*복수 가능" → "국가", "협약\n사업번호" → "협약 사업번호"
  function shortLabel(s) {
    const lines = String(s || "").split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
    return lines.filter((l, i) => i === 0 || !/^([*※(\[\-①-⑳ㅇ·]|예\s*[:)])/.test(l)).join(" ");
  }

  // 값 비교용(서로 다른 표기 찾기): 공백·가운뎃점·마침표·하이픈 등을 지운다
  function looseKey(s) {
    return String(s || "")
      .toLowerCase()
      .replace(/[\s\u00a0·ㆍ・∙•‧.,\-_/()[\]]+/g, "");
  }

  // 글자 2개씩 묶어 겹치는 정도 (Dice 계수, 0~1)
  function similarity(a, b) {
    if (!a || !b) return 0;
    if (a === b) return 1;
    if (a.length < 2 || b.length < 2) return 0;
    const grams = (s) => {
      const m = new Map();
      for (let i = 0; i < s.length - 1; i++) {
        const k = s.slice(i, i + 2);
        m.set(k, (m.get(k) || 0) + 1);
      }
      return m;
    };
    const ga = grams(a), gb = grams(b);
    let hit = 0;
    for (const [k, n] of ga) hit += Math.min(n, gb.get(k) || 0);
    return (2 * hit) / (a.length - 1 + b.length - 1);
  }

  // 템플릿 헤더 한 칸과 제출 파일 헤더 한 칸이 얼마나 같은지 (0~1)
  // 같은 이름 쌍이 수없이 반복되므로 결과를 기억해 둔다
  const scoreMemo = new Map();
  function headerScore(tpl, src) {
    const key = tpl + "\u0001" + src;
    let s = scoreMemo.get(key);
    if (s === undefined) {
      if (scoreMemo.size > 200000) scoreMemo.clear();
      s = headerScoreRaw(tpl, src);
      scoreMemo.set(key, s);
    }
    return s;
  }
  function headerScoreRaw(tpl, src) {
    const tn = normHeader(tpl), sn = normHeader(src);
    if (!tn || !sn) return 0;
    if (tn === sn) return 1;
    if (isSeqHeader(tpl) && isSeqHeader(src)) return 0.9; // 순번 / 번호 / 연번 / No
    const tf = headerFirstLine(tpl), sf = headerFirstLine(src);
    if (tf && tf === sf) return 0.95;
    if (tf && sf && tf.length >= 2 && sf.length >= 2 && (sf.includes(tf) || tf.includes(sf))) return 0.85;
    const sim = Math.max(similarity(tn, sn), similarity(tf, sf));
    return sim >= 0.6 ? sim * 0.8 : 0;
  }

  const SEQ_HEADER = /^(순번|번호|연번|일련번호|순서|no|num|번)$/;
  function isSeqHeader(s) {
    return SEQ_HEADER.test(headerFirstLine(s));
  }

  // 날짜성 열 이름
  function isDateHeader(s) {
    return /(일자|날짜|일시|기간|시작일|종료일|date)/.test(headerFirstLine(s));
  }

  g.MergeText = { cellText, normHeader, headerFirstLine, shortLabel, looseKey, similarity, headerScore, isSeqHeader, isDateHeader };
})(typeof window !== "undefined" ? window : globalThis);

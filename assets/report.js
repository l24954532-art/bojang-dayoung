/* 보장분석 리포트 — 4쪽 A4 가로 보고서 렌더러
 * _work/bojang_v2/excel_to_pdf.py (build_html) 를 브라우저용으로 1:1 이식한 것.
 * 디자인(report.css)과 문구를 그대로 계승한다.
 */
window.BJReport = (function () {
  const D = window.BJ_DATA;
  const short = D.short;

  function esc(s) {
    return String(s == null ? "" : s)
      .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function fmt(n) {
    if (typeof n === "string") return n;
    if (n === null || n === undefined || n === "") return "0";
    const v = Number(n);
    if (!isFinite(v)) return "0";
    /* 소수점(1.5·3.5)은 반올림하지 않는다 — 최대 두 자리까지만 남기고 정수는 그대로 */
    return (Math.round(v * 100) / 100).toLocaleString("en-US", { maximumFractionDigits: 2 });
  }

  const num = (v) => {
    if (typeof v === "number" && isFinite(v)) return v;
    if (typeof v === "string" && v.trim() !== "" && isFinite(Number(v))) return Number(v);
    return 0;
  };

  const isNum = (v) => typeof v === "number" && isFinite(v);

  /* 승환표처럼 숫자·글자가 섞인 칸: 숫자로 읽히면 자릿수 콤마를 넣는다 */
  function cell(v) {
    if (v === "" || v === null || v === undefined) return "–";
    if (isNum(v)) return fmt(v);
    const s = String(v).trim();
    if (/^-?[\d,]+(\.\d+)?$/.test(s)) return fmt(Number(s.replace(/,/g, "")));
    return esc(s);
  }

  function badge(b, a) {
    if (b === null || b === undefined || a === null || a === undefined) {
      return '<span class="badge zero">–</span>';
    }
    const d = a - b;
    if (Math.abs(d) < 1e-9) return '<span class="badge zero">변동 없음</span>';
    const cls = d > 0 ? "up" : "down";
    const arrow = d > 0 ? "▲" : "▼";
    return '<span class="badge ' + cls + '">' + arrow + " " + fmt(Math.abs(d)) + "</span>";
  }

  /* KPI 큰 숫자가 카드 폭을 넘어 «원»만 다음 줄로 내려가지 않게 글자 수에 따라 크기를 줄인다 */
  function kpiFs(txt) {
    const n = String(txt).length;
    if (n <= 8) return "";
    if (n === 9) return ' style="font-size:28px"';
    if (n === 10) return ' style="font-size:24px"';
    if (n === 11) return ' style="font-size:22px"';
    return ' style="font-size:18px"';
  }

  /* ---------------------------------------------------------------- 표 */
  /* 중겸 주력 비급여 플랜(플래티넘 건강 리셋 월렛) 11개 담보 —
     Before·AFTER가 0원이어도 리포트 2·3쪽 표에서 빠지지 않게 항상 보여 준다. */
  const WALLET = [
    "상해사망(선택가능)",
    "비급여 암수술(기/갑 포함)",
    "비급여 항암방사선(기/갑 포함)",
    "비급여 항암약물 1~3기(기/갑 포함)",
    "비급여 항암약물 4기(기/갑 포함)",
    "암 중환자실 치료(연 1회)",
    "2대질병 중환자실 치료(연 1회)",
    "비급여 2대질병 수술(회당)",
    "상급종합병원 질병수술비",
    "특정순환계질환 수술비(관혈/비관혈)",
    "질병 1~5종 수술 동반입원비",
  ];
  const isWallet = (item) => WALLET.indexOf(item) >= 0;

  function picked(rows, groups) {
    const out = [];
    groups.forEach(function (g) {
      const items = rows.filter((r) => r.group === g);
      const sel = [];
      items.forEach(function (r) {
        const b = num(r.before), a = num(r.after);
        const tB = String(r.textB == null ? "" : r.textB).trim();
        const tA = String(r.textA == null ? "" : r.textA).trim();
        const wl = isWallet(r.item);
        if (b || a || tB || tA || wl) sel.push({ r: r, b: b, a: a, tB: tB, tA: tA, wl: wl });
      });
      if (!sel.length) return;
      out.push({ grp: g });
      sel.forEach((x) => out.push({ row: x.r, b: x.b, a: x.a, tB: x.tB, tA: x.tA, wl: x.wl }));
    });
    return out;
  }

  /* picked() 결과에서 실제 담보 줄 수 (구역 라벨 줄 제외) */
  function countPicked(items) {
    return items.filter((x) => x.row).length;
  }

  /* 담보가 많은 표를 두 열로 나눈다 — 담보 줄 수를 절반으로 맞추고,
     첫 열에 이어지는 구역은 둘째 열에 «(계속)» 라벨을 다시 붙인다. */
  function splitPicked(items, contLabel) {
    const rowsOnly = items.filter((x) => x.row);
    const target = Math.ceil(rowsOnly.length / 2);
    if (!rowsOnly.length || target >= rowsOnly.length) return null;
    const outA = [], outB = [];
    let n = 0, prevGrp = null;
    rowsOnly.forEach(function (x) {
      const into = n < target ? outA : outB;
      if (x.row.group !== prevGrp) into.push({ grp: x.row.group });
      into.push(x);
      prevGrp = x.row.group;
      n += 1;
    });
    const lastA = outA.length ? outA[outA.length - 1].grp : null;
    if (outB.length && contLabel && outB[0].grp === lastA) outB[0] = { grp: contLabel };
    return [outA, outB];
  }

  /* 한 칸 표시 — 숫자와 슬래시 값이 같이 있으면 둘 다 보여 준다 (3,000 · 2/1) */
  function cellVal(n, txt) {
    if (txt && n) return fmt(n) + " · " + txt;
    if (txt) return txt;
    return fmt(n);
  }

  /* rows: picked() 결과 · mode "new"(무보험 신규)면 Before·증감 없이 «담보 · 보장 금액» 두 칸만 */
  function table(rows, groups, compact, dense, mode) {
    const isNewMode = mode === "new";
    const span = isNewMode ? 2 : 4;
    let html = '<table class="cmp' + (compact ? " compact" : "") + (dense ? " dense" : "") +
      (isNewMode ? " newmode" : "") + '"><thead><tr>' +
      '<th class="c-item">담보</th>' +
      (isNewMode ? '<th class="c-num">보장 금액</th>'
        : '<th class="c-num">Before</th><th class="c-num">AFTER</th><th class="c-badge">증감</th>') +
      "</tr></thead><tbody>";
    let pending = [];

    function flush() {
      if (!pending.length) return;
      const labels = [], vals = [];
      let changed = false;
      pending.forEach(function (p) {
        labels.push(esc(short(p.row.item)));
        const bt = p.tB || "–";
        const at = p.tA || "–";
        if (isNewMode) { if (bt !== "–") changed = true; vals.push(esc(at === "–" ? bt : at)); return; }
        if (bt === "–") { changed = true; vals.push(esc(at)); }
        else if (at === "–") { changed = true; vals.push(esc(bt)); }
        else if (bt !== at) { changed = true; vals.push(esc(bt) + " → " + esc(at)); }
        else { vals.push(esc(bt)); }
      });
      html += '<tr class="meta"><td class="c-item">' + labels.join(" · ") +
        '</td><td colspan="' + (span - 1) + '" class="mtxt">' + vals.join(" · ") +
        (changed || isNewMode ? "" : " (변동 없음)") + "</td></tr>";
      pending = [];
    }

    rows.forEach(function (item) {
      if (item.grp) {
        flush();
        html += '<tr class="grp"><td colspan="' + span + '">' + esc(item.grp) + "</td></tr>";
        return;
      }
      if (!item.b && !item.a && (item.tB || item.tA)) { pending.push(item); return; }
      flush();
      html += '<tr><td class="c-item">' + esc(short(item.row.item)) +
        (item.wl ? ' <span class="wtag">월렛</span>' : "") + "</td>";
      if (isNewMode) {
        html += '<td class="c-num strong">' + esc(cellVal(item.a, item.tA)) + "</td>";
      } else {
        html += '<td class="c-num">' + esc(cellVal(item.b, item.tB)) + "</td>" +
          '<td class="c-num strong">' + esc(cellVal(item.a, item.tA)) + "</td>" +
          '<td class="c-badge">' +
          ((item.tB || item.tA)
            ? '<span class="badge zero">–</span>'
            : (item.b || item.a ? badge(item.b, item.a) : '<span class="badge zero">–</span>')) +
          "</td>";
      }
      html += "</tr>";
    });
    flush();
    return html + "</tbody></table>";
  }

  /* ---------------------------------------------------------------- 페이지 틀 */
  let CUR_MANAGER = D.MANAGER;

  function page(idx, total, title, subtitle, inner, date, logo, cls) {
    return '\n<section class="page ' + (cls || "") + '">' +
      '<header class="ph"><div class="brand">' + logo + "<span>" + esc(D.BRAND) + "</span></div>" +
      '<div class="ph-right">보장분석 리포트 <b>' + esc(date) + "</b>" +
      '<span class="pgno">' + idx + " / " + total + "</span></div></header>" +
      '<div class="phead"><h1>' + title + "</h1>" +
      (subtitle ? '<p class="psub">' + subtitle + "</p>" : "") + "</div>" +
      '<div class="pbody">' + inner + "</div>" +
      '<footer class="pf"><span>' + esc(CUR_MANAGER || D.MANAGER) + "</span>" +
      "<span>본 자료는 상담 참고용이며, 실제 보장은 약관이 우선합니다.</span></footer>" +
      "</section>";
  }

  /* ---------------------------------------------------------------- 본문 */
  function build(data, opts) {
    opts = opts || {};
    const sample = !!opts.sample;
    CUR_MANAGER = (data.manager || "").trim() || D.MANAGER;
    const logo = D.LOGO_SVG.replace("<svg ", '<svg class="mark" ', 1);
    const total = 4;
    const date = data.date || "";
    const name = data.name || "고객";

    const premRow = data.rows.find((r) => r.item === "월 납입료") || { before: 0, after: 0 };
    const pb = num(premRow.before), pa = num(premRow.after);
    const pDiff = pa - pb;
    const pRate = pb ? ((pa - pb) / pb) * 100 : 0;
    const yearly = Math.abs(pDiff) * 12;

    /* 무보험자(신규 가입): 월 납입료 Before 0 · 기존 가입 상품 0건 · 모든 담보 Before 0 */
    const isNew = pb === 0 && (data.productsBefore || []).length === 0 &&
      !data.rows.some((r) => num(r.before) > 0);

    /* --- 1쪽 KPI */
    const kpi = isNew
      ? '<div class="kpi">' +
        '<div class="kcard"><div class="klabel">현재 월 보험료</div>' +
        '<div class="kval">' + fmt(pb) + '<span class="unit">원</span></div>' +
        '<div class="knote">기존 가입 없음 (무보험)</div></div>' +
        '<div class="karrow">→</div>' +
        '<div class="kcard"><div class="klabel">신규 설계 후</div>' +
        '<div class="kval"' + kpiFs(fmt(pa)) + '>' + fmt(pa) + '<span class="unit">원</span></div>' +
        '<div class="knote">꼭 필요한 보장 중심 구성</div></div>' +
        '<div class="kcard accent"><div class="klabel">예상 연 보험료</div>' +
        '<div class="kval"' + kpiFs(fmt(pa * 12)) + '>' + fmt(pa * 12) + '<span class="unit">원</span></div>' +
        '<div class="knote">월 ' + fmt(pa) + '원 × 12개월</div></div>' +
        "</div>"
      : '<div class="kpi">' +
        '<div class="kcard"><div class="klabel">현재 월 보험료</div>' +
        '<div class="kval">' + fmt(pb) + '<span class="unit">원</span></div>' +
        '<div class="knote">기존 가입 그대로</div></div>' +
        '<div class="karrow">→</div>' +
        '<div class="kcard"><div class="klabel">리모델링 후</div>' +
        '<div class="kval">' + fmt(pa) + '<span class="unit">원</span></div>' +
        '<div class="knote">보장은 늘리고 보험료는 낮춤</div></div>' +
        '<div class="kcard accent"><div class="klabel">월 절감액</div>' +
        '<div class="kval ' + (pDiff < 0 ? "down" : pDiff > 0 ? "up" : "") + '">' +
        (pDiff > 0 ? "+" : pDiff < 0 ? "−" : "") + fmt(Math.abs(pDiff)) +
        '<span class="unit">원</span></div>' +
        '<div class="knote">연 ' + fmt(yearly) + "원 · " + (pRate >= 0 ? "+" : "") +
        pRate.toFixed(1) + "%</div></div>" +
        "</div>";

    /* --- 1쪽 주요 변화 */
    const cand = [
      ["고액암", "고액암 진단비"], ["일반암(악성종양)", "일반암 진단비"],
      ["뇌혈관(i60~69)", "뇌혈관 진단비"],
      ["심혈관 합계(심부전·부정맥·심근)", "심혈관 진단비"],
      ["질병 3% 이상", "질병 후유장해"], ["암 수술비", "암 수술비"],
      ["질병 입원일당", "질병 입원일당"], ["상해 입원일당", "상해 입원일당"],
      ["표적항암치료비", "표적항암 치료비"],
      ["항암 약물·방사선 치료비", "항암 치료비"],
    ];
    const changes = [];
    cand.forEach(function (pair) {
      const row = data.rows.find((r) => r.item === pair[0]);
      const b = row ? num(row.before) : 0;
      const a = row ? num(row.after) : 0;
      if (a - b > 0) changes.push({ d: a - b, label: pair[1], b: b, a: a });
    });
    changes.sort((x, y) => y.d - x.d);
    const bullets = [];
    changes.slice(0, 2).forEach(function (c) {
      if (!c.b) bullets.push("<b>" + c.label + "</b> " + fmt(c.a) + "만원 <em>신설</em>");
      else bullets.push("<b>" + c.label + "</b> " + fmt(c.b) + "만원 → <em>" + fmt(c.a) + "만원</em>");
    });
    if (isNew) {
      bullets.push("<b>신규 월 보험료</b> " + fmt(pa) + "원 (연 " + fmt(pa * 12) + "원)");
    } else if (pDiff < 0) {
      bullets.push("<b>월 보험료</b> " + fmt(pb) + "원 → <em>" + fmt(pa) + "원</em> (월 " +
        fmt(Math.abs(pDiff)) + "원 절감)");
    } else {
      bullets.push("<b>월 보험료</b> " + fmt(pb) + "원 → <em>" + fmt(pa) + "원</em>");
    }
    const norm = (x) => String(x).replace(/\s*\((유지|신규|해지|정리)\)\s*$/, "").trim();
    const beforeNames = new Set((data.productsBefore || []).map(norm));
    const kept = (data.productsAfter || []).filter((x) => beforeNames.has(norm(x)));
    const newCnt = (data.productsAfter || []).length - kept.length;
    const dropCnt = (data.productsBefore || []).length - kept.length;
    if (newCnt > 0) {
      bullets.push(isNew
        ? "<b>신규 계약 " + newCnt + "건</b>은 면책기간(질병 90일·상해 30일)과 알릴의무가 <em>적용</em>됩니다"
        : "<b>신규 계약 " + newCnt + "건</b>은 면책기간(질병 90일·상해 30일)과 알릴의무가 <em>다시 적용</em>됩니다");
    }
    const bulletsHtml = bullets.map(function (b, i) {
      return '<li><span class="num">' + (i + 1) + "</span><div>" + b + "</div></li>";
    }).join("");

    /* --- 1쪽 핵심 담보 미니 표 */
    const miniKeys = [
      ["일반암(악성종양)", "일반암"], ["고액암", "고액암"],
      ["뇌혈관(i60~69)", "뇌혈관"],
      ["심혈관 합계(심부전·부정맥·심근)", "심혈관"],
      ["질병 3% 이상", "후유장해(질병)"],
      ["질병 입원일당", "질병 입원일당"], ["상해 입원일당", "상해 입원일당"],
      ["암 수술비", "암 수술비"], ["입원의료비(연간 한도)", "실손 입원한도"],
    ];
    const mini = [];
    miniKeys.forEach(function (pair) {
      const row = data.rows.find((r) => r.item === pair[0]);
      const b = row ? num(row.before) : 0;
      const a = row ? num(row.after) : 0;
      if (!b && !a) return;
      mini.push('<tr><td>' + esc(pair[1]) + '</td><td class="r">' + fmt(b) +
        '</td><td class="r strong">' + fmt(a) + '</td><td class="r">' + badge(b, a) + "</td></tr>");
    });
    const miniHtml = mini.length
      ? '<table class="mini"><thead><tr><th>핵심 담보</th><th class="r">Before</th>' +
        '<th class="r">AFTER</th><th class="r">증감</th></tr></thead><tbody>' + mini.join("") + "</tbody></table>"
      : '<p class="mini-empty">엑셀을 올리거나 Before·AFTER 금액을 채우면 핵심 담보가 여기에 자동으로 정리됩니다.</p>';

    const guide = isNew ? [
      ["2쪽", "3대 질병 · 사망 · 후유장해", "암·뇌·심장 핵심 보장 구성"],
      ["3쪽", "실손 · 입원 · 수술 특약", "실손·입원일당·수술비 상세 내역"],
      ["4쪽", "신규 가입 · 알릴의무", "면책기간과 고지 의무를 최종 점검"],
    ] : [
      ["2쪽", "3대 질병 · 사망 · 후유장해", "암·뇌·심장 보장이 얼마나 늘었는지"],
      ["3쪽", "실손 · 입원 · 수술 특약", "실손·입원일당·수술비를 한 표에서 확인"],
      ["4쪽", "승환 계약 · 알릴의무", "옮길 때 생길 손실과 고지 의무를 점검"],
    ];
    const guideHtml = guide.map(function (g) {
      return '<div class="fcard"><span class="fp">' + g[0] + "</span><div><b>" + g[1] +
        "</b><span>" + g[2] + "</span></div></div>";
    }).join("");

    const p1 =
      '<div class="p1-wrap"><div class="p1-grid">' +
      '<div class="p1-left">' + kpi +
      '<div class="box grow"><div class="box-t">보장이 달라진 핵심 포인트</div>' +
      '<ul class="changes">' + bulletsHtml + "</ul></div></div>" +
      '<div class="p1-right">' +
      '<div class="box tight"><div class="box-t">핵심 담보 한눈에 <span class="tn">단위: 만원</span></div>' +
      miniHtml + "</div>" +
      (isNew
        ? '<div class="note-strip"><b>가입 상품</b> 신규 ' + (data.productsAfter || []).length +
          "건 제안 (기존 가입 없음)</div>"
        : '<div class="note-strip"><b>가입 상품</b> 기존 ' + (data.productsBefore || []).length +
          "건 → 리모델링 후 " + (data.productsAfter || []).length + "건 (유지 " + kept.length +
          "건 · 신규 " + Math.max(0, newCnt) + "건" +
          (dropCnt > 0 ? " · 정리 " + dropCnt + "건" : "") + ")</div>") +
      "</div></div>" +
      '<div class="p1-foot">' + guideHtml + "</div></div>";

    const payRow = (item) => data.rows.find((r) => r.item === item) || {};
    const totRow = payRow("총 납입금액(다 낸 금액)");
    const renRow = payRow("갱신/비갱신");
    const perRow = payRow("보험가입기간(납입/만기)");
    const payPair = function (b, a, fmtv, unit) {
      const bt = fmtv(b), at = fmtv(a);
      const body = bt === at ? "<b>" + esc(at) + "</b>"
        : esc(bt) + '<span class="u">→</span><b>' + esc(at) + "</b>";
      return body + (unit ? "<em>" + unit + "</em>" : "");
    };
    const stripCells = [];
    if (num(totRow.before) || num(totRow.after)) {
      stripCells.push('<div class="ps"><span class="psl">총 납입금액</span><span class="psv">' +
        payPair(num(totRow.before), num(totRow.after), fmt, "만원") + "</span></div>");
    }
    [["갱신/비갱신", renRow], ["가입기간(납입/만기)", perRow]].forEach(function (x) {
      const bt = String(x[1].textB || "").trim(), at = String(x[1].textA || "").trim();
      if (!bt && !at) return;
      stripCells.push('<div class="ps"><span class="psl">' + esc(x[0]) + '</span><span class="psv sm">' +
        payPair(bt || "–", at || "–", (v) => v) + "</span></div>");
    });
    const payStrip = stripCells.length ? '<div class="pay-strip">' + stripCells.join("") + "</div>" : "";

    /* --- 2쪽 (행이 많아 3단: 사망·후유장해 / 암 / 뇌·심장)
       암 담보가 많으면(15줄 이상) 암 표를 두 열로 나누고, 왼쪽 열에 뇌·심장을 내린다. */
    const tmode = isNew ? "new" : null;
    const tipCancer = '<div class="tip"><b>3대 질병 보장 점검</b>암·뇌·심장은 <em>진단비</em>와 <em>수술비</em>가 따로 있습니다. ' +
      "진단비가 0원이면 치료 시작 시점에 목돈이 나오지 않으니, " +
      (isNew ? "이번 신규 설계" : "이번 리모델링") + "에서 가장 먼저 채운 부분입니다.</div>";
    const lifeItems = picked(data.rows, ["사망", "후유장해"]);
    const hbItems = picked(data.rows, ["뇌", "심장"]);
    const cancerItems = picked(data.rows, ["암"]);
    const cancerSplit = countPicked(cancerItems) > 14 ? splitPicked(cancerItems, "암 (계속)") : null;
    const p2 = cancerSplit
      ? payStrip +
        '<div class="three-col wide-left">' +
        '<div class="col">' + table(lifeItems, null, true, true, tmode) +
        (countPicked(hbItems) ? table(hbItems, null, true, true, tmode) : "") + "</div>" +
        '<div class="col">' + table(cancerSplit[0], null, true, true, tmode) + "</div>" +
        '<div class="col">' + table(cancerSplit[1], null, true, true, tmode) + tipCancer + "</div>" +
        "</div>"
      : payStrip +
        '<div class="three-col">' +
        '<div class="col">' + table(lifeItems, null, true, true, tmode) + "</div>" +
        '<div class="col">' + table(cancerItems, null, true, true, tmode) + "</div>" +
        '<div class="col">' + table(hbItems, null, true, true, tmode) + tipCancer + "</div>" +
        "</div>";

    /* --- 3쪽 */
    const p3LeftItems = picked(data.rows, ["실손", "입원", "골절·깁스·화상"]);
    const othersItems = picked(data.rows, ["화재", "운전자", "배상", "기타"]);
    const surgAll = picked(data.rows, ["수술"]);
    const jong = {}, surgRest = [];
    surgAll.forEach(function (x) {
      if (!x.row) return;
      const m = String(x.row.item).match(/^종수술 (\d)종 — (질병|상해)$/);
      if (m) {
        jong[m[1]] = jong[m[1]] || {};
        jong[m[1]][m[2]] = [x.b, x.a];
      } else surgRest.push(x);
    });
    const chips = Object.keys(jong).sort((a, b) => Number(a) - Number(b)).map(function (k) {
      const v = jong[k];
      const bq = (v["질병"] || [0, 0])[0], aq = (v["질병"] || [0, 0])[1];
      const bs = (v["상해"] || [0, 0])[0], as = (v["상해"] || [0, 0])[1];
      let left, right;
      if (bq === bs && aq === as) { left = fmt(bq); right = fmt(aq); }
      else { left = fmt(bq) + "/" + fmt(bs); right = fmt(aq) + "/" + fmt(as); }
      return '<div class="chip"><span class="cn">' + k + '종</span><span class="cb">' +
        left + "→<b>" + right + "</b></span></div>";
    }).join("");

    const others = picked(data.rows, ["화재", "운전자", "배상", "기타"]);
    const sameItems = [], chgOthers = [];
    others.forEach(function (x) {
      if (!x.row) return;
      if (Math.abs(x.a - x.b) < 1e-9 && x.b) sameItems.push(short(x.row.item) + " " + fmt(x.b));
      else if (Math.abs(x.a - x.b) > 1e-9) chgOthers.push(x);
    });
    const commentList = (data.comments || []).slice(0, 3);
    const commentHtml = commentList.length
      ? commentList.map((c) => "<li>" + esc(c) + "</li>").join("")
      : "<li>핵심 코멘트를 [기본정보·보험료] 탭에 적으면 이 자리에 그대로 인쇄됩니다.</li>";
    const sameStrip = isNew
      ? '<div class="same-strip"><b>신규 가입 안내</b><span>모든 특약이 이번 신규 설계로 새로 시작됩니다.</span>' +
        '<div class="same-note">갱신형 특약은 갱신 시점에 보험료가 오를 수 있습니다.</div></div>'
      : '<div class="same-strip"><b>그대로 유지되는 보장</b><span>' +
        (sameItems.length ? sameItems.join(" · ") : "변동 없음 (단위: 만원)") + "</span>" +
        chgOthers.map((x) => '<em>변경: ' + esc(short(x.row.item)) + " " + fmt(x.b) + " → " + fmt(x.a) + "</em>").join("") +
        '<div class="same-note">위 특약은 기존 계약을 그대로 유지합니다. 갱신형은 갱신 시점에 보험료가 오를 수 있습니다.</div>' +
        "</div>";

    /* 수술 특약이 많으면 두 열로 나누고, 배상·기타·화재·운전자 담보가 값으로 있으면 표로 같이 보여 준다 */
    const surgParts = countPicked(surgRest) > 12 ? splitPicked(surgRest, "수술 (계속)") : null;
    const othersTable = countPicked(othersItems)
      ? '<div class="sub-t">배상 · 기타 · 화재 · 운전자 <span class="tn">단위: 만원</span></div>' +
        table(othersItems, null, true, true, tmode)
      : "";
    /* 신규(무보험) 모드에서는 «그대로 유지되는 보장» 띠가 없어 배상·기타가 인쇄되지 않았다 */
    const othersInCol1 = isNew ? othersTable : "";
    const surgChips =
      '<div class="surg"><div class="surg-t">종수술 1~5종 <span class="tn">단위: 만원 · 질병/상해</span></div>' +
      '<div class="chips">' + chips + "</div>" +
      '<p class="surg-note">수술비는 같은 질병 기준 1년에 1회 지급됩니다. 종수술 1종이 가장 가벼운 수술, 5종이 가장 큰 수술입니다.</p>' +
      "</div>";

    const p3Bottom =
      '<div class="p3-bottom"><div class="box tight"><div class="box-t">상담 코멘트</div>' +
      '<ul class="cmt">' + commentHtml + "</ul></div>" +
      sameStrip + "</div>";

    const p3 = surgParts
      ? '<div class="p3-grid split">' +
        '<div class="col">' + table(p3LeftItems, null, true, true, tmode) + othersInCol1 + "</div>" +
        '<div class="col">' + table(surgParts[0], null, true, true, tmode) + "</div>" +
        '<div class="col">' + table(surgParts[1], null, true, true, tmode) + surgChips + "</div>" +
        "</div>" + p3Bottom
      : '<div class="p3-grid">' +
        '<div class="col">' + table(p3LeftItems, null, true, true, tmode) + othersInCol1 + "</div>" +
        '<div class="col"><div class="box-t">수술 특약</div>' + table(surgRest, null, true, true, tmode) +
        surgChips + "</div>" +
        "</div>" + p3Bottom;

    /* --- 4쪽 */
    const swhRows = (data.swh || []).filter((s) => s.item || s.before || s.after).map(function (s) {
      const bRaw = s.before, aRaw = s.after;
      const b = cell(bRaw), a = cell(aRaw);
      let dcell = esc(s.note || "");
      const bn = Number(String(s.before == null ? "" : s.before).replace(/,/g, ""));
      const an = Number(String(s.after == null ? "" : s.after).replace(/,/g, ""));
      const bothNum = String(s.before || "").trim() !== "" && String(s.after || "").trim() !== "" &&
        isFinite(bn) && isFinite(an) && !/[^\d,.\-]/.test(String(s.before) + String(s.after));
      if (bothNum && an - bn !== 0) {
        const d = an - bn;
        dcell = '<span class="badge ' + (d > 0 ? "up" : "down") + '">' +
          (d > 0 ? "▲" : "▼") + " " + fmt(Math.abs(d)) + "</span>";
      }
      return '<tr><td class="it">' + esc(s.item) + "</td><td>" + b +
        '</td><td class="strong">' + a + '</td><td class="r">' + dcell + "</td></tr>";
    }).join("");

    let lastSec = null;
    const histRows = (data.history || []).map(function (h) {
      let out = "";
      if (h.section !== lastSec) {
        lastSec = h.section;
        out += '<tr class="sec"><td colspan="4">' + esc(h.section) + "</td></tr>";
      }
      const chk = String(h.check || "–");
      const cls = chk === "해당있음" ? "yes" : (chk === "해당없음" ? "no" : "zero");
      const q = String(h.q || "").split("\n")[0];
      const qq = q.length > 46 ? q.slice(0, 46) + "…" : q;
      out += '<tr><td class="no">' + h.no + '</td><td class="q">' + esc(qq) +
        '</td><td><span class="chk ' + cls + '">' + esc(chk) + '</span></td>' +
        '<td class="dt">' + esc(h.detail || "") + "</td></tr>";
      return out;
    }).join("");

    /* swh 배열에 실제 입력값(before/after/note)이 하나도 없으면 빈 승환 비교표 대신 신규 가입 확인 표 */
    const hasSwhInput = (data.swh || []).some(function (s) {
      return String(s.before == null ? "" : s.before).trim() !== "" ||
        String(s.after == null ? "" : s.after).trim() !== "" ||
        String(s.note == null ? "" : s.note).trim() !== "";
    });
    const swhTable =
      '<table class="swh"><thead><tr><th>항목</th><th>기존</th><th>신규</th><th>차이</th></tr></thead>' +
      "<tbody>" + swhRows + "</tbody></table>";
    const newCheckTable =
      '<table class="swh"><thead><tr><th>확인 항목</th><th>안내 내용</th><th>기준</th><th>확인</th></tr></thead><tbody>' +
      '<tr><td class="it">납입기간 · 만기</td><td>납입기간과 만기(보험기간)를 청약서와 같게 확인</td><td>청약서 일치</td><td class="r">☐ 확인</td></tr>' +
      '<tr><td class="it">면책기간</td><td>질병 90일 · 상해 30일 면책 적용</td><td>90일 / 30일</td><td class="r">☐ 확인</td></tr>' +
      '<tr><td class="it">알릴의무</td><td>청약서 알릴의무 사항을 사실대로 고지</td><td>고지 의무 준수</td><td class="r">☐ 확인</td></tr>' +
      "</tbody></table>";

    const signOld =
      '<div class="sign"><div class="sign-t">승환 전 고객 확인</div>' +
      "<p>위 내용(해지환급금 손실 · 면책기간 재적용 · 알릴의무 재적용)을 충분히 설명하고\n고객님의 확인을 받았습니다.</p>" +
      '<div class="sign-row"><span>확인일자</span><i></i><span>고객 서명</span><i></i></div></div>';
    const signNew =
      '<div class="sign"><div class="sign-t">가입 전 고객 확인</div>' +
      "<p>위 내용(면책기간 적용 · 알릴의무 준수)을 충분히 설명하고\n고객님의 확인을 받았습니다.</p>" +
      '<div class="sign-row"><span>확인일자</span><i></i><span>고객 서명</span><i></i></div></div>';

    const warnOld =
      '<div class="warn"><div class="warn-t">승환 전 반드시 확인하세요</div>' +
      '<div class="warn-3 side">' +
      "<div><b>해지환급금 손실</b><p>기존 계약을 해지하면 낸 보험료보다 환급금이 적을 수 있습니다. 두 계약의 환급금을 숫자로 비교해 설명합니다.</p></div>" +
      "<div><b>면책기간 재적용</b><p>신규 계약은 질병 90일·상해 30일 면책이 처음부터 다시 적용되고, 이 기간에는 보장이 되지 않습니다.</p></div>" +
      "<div><b>알릴의무 재적용</b><p>병력 고지를 다시 해야 하며, 고지 위반 시 보장이 부인되거나 계약이 해지될 수 있습니다.</p></div>" +
      "</div></div>";
    const warnNew =
      '<div class="warn"><div class="warn-t">가입 전 반드시 확인하세요</div>' +
      '<div class="warn-3 side">' +
      "<div><b>보장 개시와 청약 철회</b><p>첫 회 보험료를 납입한 후 보장이 개시되며, 증권 수령일부터 15일·청약일부터 30일 이내에 청약을 철회할 수 있습니다.</p></div>" +
      "<div><b>면책기간 적용</b><p>신규 계약은 질병 90일·상해 30일 면책이 적용되며, 이 기간에는 보장이 되지 않습니다.</p></div>" +
      "<div><b>알릴의무 준수</b><p>병력 고지를 정확히 해야 하며, 고지 위반 시 보장이 부인되거나 계약이 해지될 수 있습니다.</p></div>" +
      "</div></div>";

    const p4Left = isNew
      ? '<div class="box-t">① 신규 가입 핵심 안내</div>' +
        (hasSwhInput ? swhTable : newCheckTable) + signNew
      : '<div class="box-t">① 승환(대체) 계약 비교</div>' + swhTable + signOld;

    const p4 =
      '<div class="p4-grid"><div>' + p4Left +
      "</div><div>" +
      '<div class="box-t">② 알릴의무(고지) 체크</div>' +
      '<table class="hist"><thead><tr><th>No</th><th>질문</th><th>체크</th><th>상세</th></tr></thead>' +
      "<tbody>" + histRows + "</tbody></table>" +
      (isNew ? warnNew : warnOld) + "</div></div>";

    const who = (data.name || "").trim() ? esc(data.name) + " 님" : "고객";
    const sub1 = who + " · 상담일 " + esc(date) + (sample ? " · 가상 샘플 리포트" : "");
    return [
      page(1, total, isNew ? "한눈에 보는 신규 보장 설계" : "한눈에 보는 보장 리모델링", sub1, p1, date, logo, "p1"),
      page(2, total, "3대 질병 · 사망 · 후유장해",
        isNew ? "신규 설계 담보와 보장 금액을 정리했습니다 (단위: 만원)"
          : "같은 담보를 나란히 놓고 전·후를 비교했습니다 (단위: 만원 · ▲ 증가 ▼ 감소)", p2, date, logo, "p2"),
      page(3, total, "실손 · 입원 · 수술 특약",
        isNew ? "매일 쓰는 보장부터 확인합니다 (단위: 만원)"
          : "매일 쓰는 보장부터 확인합니다 (단위: 만원 · ▲ 증가 ▼ 감소)", p3, date, logo, "p3"),
      page(4, total, isNew ? "신규 가입 · 알릴의무" : "승환 계약 · 알릴의무",
        isNew ? "새 계약 가입 전 면책기간과 알릴의무를 마지막으로 확인합니다"
          : "새 계약으로 옮길 때 손해가 없는지 마지막으로 확인합니다", p4, date, logo, "p4"),
    ].join("");
  }

  /* ---------------------------------------------------------------- 넘침 자동 보정
   * 담보가 유난히 많은 엑셀이 와도 쪽이 넘치지 않게, 넘친 쪽만 행 간격·글씨를 한 단계씩 줄인다.
   * (fit1 → fit2) 구조를 바꾸지 않고 몇 px만 모자라는 경우를 안전하게 메운다. */
  function fit(root) {
    if (!root) return;
    const pages = Array.prototype.slice.call(root.querySelectorAll(".page"));
    if (!pages.length) return;
    /* 인쇄본(#printRoot)은 평소 display:none 이라 그대로는 높이를 잴 수 없다 —
       보이지 않는 자리로 옮겨 잠시 재고 바로 되돌린다. */
    const hidden = window.getComputedStyle(root).display === "none";
    const saved = hidden ? root.getAttribute("style") : null;
    if (hidden) {
      root.style.cssText = "display:block;position:absolute;left:-99999px;top:0;width:297mm;height:auto;";
    }
    pages.forEach(function (p) {
      p.classList.remove("fit1", "fit2");
      const body = p.querySelector(".pbody");
      if (!body) return;
      if (body.scrollHeight - body.clientHeight > 1) p.classList.add("fit1");
      if (body.scrollHeight - body.clientHeight > 1) p.classList.add("fit2");
    });
    if (hidden) {
      if (saved === null) root.removeAttribute("style"); else root.setAttribute("style", saved);
    }
  }

  return { build: build, esc: esc, fmt: fmt, fit: fit };
})();

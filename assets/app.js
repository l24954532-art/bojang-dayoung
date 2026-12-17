/* 보장분석 리포트 웹앱 — 화면(편집기) 로직
 *  · 엑셀(보장분석표_리뉴얼_v2.xlsx) 업로드 → 브라우저 안에서만 파싱 (서버 전송 없음)
 *  · 탭 편집 → 오른쪽 미리보기 실시간 반영 → PDF 저장/인쇄(window.print)
 */
(function () {
  const D = window.BJ_DATA;
  const R = window.BJReport;
  const STORE_KEY = "bj_report_web_v1";

  let data = null;
  let sampleMode = false;

  const $ = (s, root) => (root || document).querySelector(s);
  const $$ = (s, root) => Array.from((root || document).querySelectorAll(s));

  const TABS = [
    { id: "basic", label: "기본정보·보험료" },
    { id: "life", label: "사망·후유장해", groups: ["사망", "후유장해"] },
    { id: "dae", label: "암·심장·뇌", groups: ["암", "심장", "뇌"] },
    { id: "silson", label: "실손·입원·수술", groups: ["실손", "입원", "수술", "골절·깁스·화상", "화재", "운전자", "배상", "기타"] },
    { id: "swh", label: "승환·알릴의무" },
  ];

  /* ------------------------------------------------------------ util */
  function fmtNum(v) {
    const n = Number(v) || 0;
    /* 소수점(1.5·3.5)은 반올림하지 않는다 */
    return n.toLocaleString("en-US", { maximumFractionDigits: 2 });
  }
  function toast(msg, kind) {
    const t = $("#toast");
    t.textContent = msg;
    t.className = "toast show " + (kind || "");
    clearTimeout(toast._t);
    toast._t = setTimeout(() => { t.className = "toast"; }, 3600);
  }
  function debounce(fn, ms) {
    let h;
    return function () {
      clearTimeout(h);
      h = setTimeout(fn, ms);
    };
  }

  /* ------------------------------------------------------------ 저장/복원 */
  const persist = debounce(function () {
    try { localStorage.setItem(STORE_KEY, JSON.stringify({ data: data, sample: sampleMode })); } catch (e) {}
  }, 500);

  function restore() {
    try {
      const raw = localStorage.getItem(STORE_KEY);
      if (!raw) return false;
      const o = JSON.parse(raw);
      if (!o || !o.data || !Array.isArray(o.data.rows)) return false;
      data = syncTemplateRows(o.data);
      sampleMode = !!o.sample;
      return true;
    } catch (e) { return false; }
  }

  /* 양식에 새로 추가된 담보 행을 기존 작업(저장본·옛 엑셀)에 끼워 넣는다.
     입력해 둔 값은 그대로 두고, 없는 행만 0으로 채워 템플릿 순서를 맞춘다. */
  function syncTemplateRows(d) {
    if (!d || !Array.isArray(d.rows) || !D.TEMPLATE_ROWS.length) return d;
    const byItem = new Map(d.rows.map((r) => [r.item, r]));
    const template = new Set(D.TEMPLATE_ROWS.map((t) => t.item));
    let added = 0;
    const out = D.TEMPLATE_ROWS.map(function (t) {
      const hit = byItem.get(t.item);
      if (hit) return hit;
      added += 1;
      return { group: t.group, item: t.item, unit: t.unit, before: 0, after: 0, textB: "", textA: "" };
    });
    d.rows.forEach(function (r) { if (!template.has(r.item)) out.push(r); });
    // 옛 한 줄('질병/상해 입원일당')은 새 두 줄이 생긴 뒤에 옮긴다
    const moved = splitLegacyIhd(out);
    if (added || moved) d.rows = out;
    return d;
  }

  /* 옛 양식의 '질병/상해 입원일당' 한 줄 → '질병 입원일당' · '상해 입원일당' 두 줄로 옮긴다.
     '1.5/2'처럼 적힌 값은 왼쪽=질병, 오른쪽=상해로 나눠 담고, 새 두 줄에 이미 값이 있으면 건드리지 않는다. */
  const LEGACY_IHD = "질병/상해 입원일당";
  const IHD_D = "질병 입원일당";
  const IHD_S = "상해 입원일당";

  function splitLegacyIhd(arr) {
    const old = arr.find((r) => r.item === LEGACY_IHD);
    if (!old) return false;
    const hasVal = (r) => !!(Number(r.before) || Number(r.after) ||
      String(r.textB || "").trim() || String(r.textA || "").trim());
    const dRow = arr.find((r) => r.item === IHD_D);
    const sRow = arr.find((r) => r.item === IHD_S);
    if (!dRow || !sRow) return false;               // 새 두 줄이 아직 없으면 그대로 둔다
    if (hasVal(dRow) || hasVal(sRow)) return false; // 이미 새 줄에 값이 있으면 건드리지 않는다
    ["before", "after"].forEach(function (f) {
      const tk = f === "before" ? "textB" : "textA";
      const raw = String(old[tk] || "").trim() || (Number(old[f]) ? String(old[f]) : "");
      if (!raw) return;
      const parts = raw.split("/");
      const put = function (row, val) {
        const s = String(val == null ? "" : val).trim();
        if (!s) return;
        if (isPlainNum(s)) { row[f] = plainNum(s); row[tk] = ""; }
        else { row[f] = 0; row[tk] = s; }
      };
      put(dRow, parts[0]);
      if (parts.length > 1) put(sRow, parts[1]);
    });
    const at = arr.indexOf(old);
    if (at >= 0) arr.splice(at, 1);
    return true;
  }

  /* ------------------------------------------------------------ 요약 */
  function premium() {
    const row = data.rows.find((r) => r.item === "월 납입료");
    return { b: row ? Number(row.before) || 0 : 0, a: row ? Number(row.after) || 0 : 0 };
  }

  /* ------------------------------------------- 총 납입금액 = 기납입 + 납입예정 */
  const PAID_NOW = "현재까지 낸 금액(기납입)";
  const PAID_LATER = "앞으로 낼 금액(납입예정)";
  const TOTAL_PAID = "총 납입금액(다 낸 금액)";

  function recalcTotalPaid() {
    const g = data.rows.find((r) => r.item === PAID_NOW);
    const p = data.rows.find((r) => r.item === PAID_LATER);
    const t = data.rows.find((r) => r.item === TOTAL_PAID);
    if (!g || !p || !t) return false;
    t.before = (Number(g.before) || 0) + (Number(p.before) || 0);
    t.after = (Number(g.after) || 0) + (Number(p.after) || 0);
    return true;
  }

  /* 엑셀에서 읽었을 때 총 납입금액이 비어 있으면(수식만 있거나 캐시 없음) 계산해 채운다 */
  function ensureTotalPaid() {
    const t = data.rows.find((r) => r.item === TOTAL_PAID);
    if (!t) return;
    if (!Number(t.before) && !Number(t.after)) recalcTotalPaid();
  }

  function syncTotalPaidDom() {
    const t = data.rows.find((r) => r.item === TOTAL_PAID);
    if (!t) return;
    const idx = data.rows.indexOf(t);
    ["before", "after"].forEach(function (f) {
      const inp = document.querySelector('input.num[data-idx="' + idx + '"][data-f="' + f + '"]');
      if (inp) inp.value = Number(t[f]) ? fmtNum(t[f]) : "";
    });
    const wrap = document.querySelector('.frow[data-row="' + idx + '"] .fdelta');
    if (wrap) wrap.innerHTML = rowDelta(t);
  }

  function renderSummary() {
    const p = premium();
    const d = p.a - p.b;
    $("#sumBefore").textContent = fmtNum(p.b) + "원";
    $("#sumAfter").textContent = fmtNum(p.a) + "원";
    const el = $("#sumDiff");
    el.textContent = (d > 0 ? "+" : d < 0 ? "−" : "") + fmtNum(Math.abs(d)) + "원";
    el.className = "sum-val " + (d < 0 ? "down" : d > 0 ? "up" : "");
    $("#sumNote").textContent = d
      ? "월 " + fmtNum(Math.abs(d)) + "원 " + (d < 0 ? "절감" : "증가") + " · 연 " + fmtNum(Math.abs(d) * 12) + "원"
      : "변동 없음";
  }

  /* ------------------------------------------------------------ 미리보기 / 인쇄본 */
  const renderOutput = debounce(function () {
    const html = R.build(data, { sample: sampleMode });
    $("#printRoot").innerHTML = html;
    R.fit($("#printRoot"));
    buildPreview(html);
    renderSummary();
  }, 120);

  const PAGE_W = 1122.52; /* 297mm @96dpi */
  const PAGE_H = 793.7;   /* 210mm @96dpi */

  function buildPreview(html) {
    const stage = $("#previewRoot");
    stage.innerHTML = html;
    R.fit(stage);
    /* 각 쪽을 축소용 래퍼로 감싼다 (인쇄본 #printRoot 는 감싸지 않음) */
    const pages = $$(".page", stage);
    pages.forEach(function (pg, i) {
      const wrap = document.createElement("div");
      wrap.className = "pv-page";
      const cap = document.createElement("div");
      cap.className = "pv-cap";
      cap.textContent = i + 1 + "쪽";
      pg.parentNode.insertBefore(wrap, pg);
      wrap.appendChild(cap);
      wrap.appendChild(pg);
    });
    layoutPreview();
  }

  function layoutPreview() {
    const stage = $("#previewRoot");
    const pane = $("#previewPane");
    const avail = Math.max(200, pane.clientWidth - 28);
    const s = Math.min(0.62, avail / PAGE_W);
    $$(".pv-page", stage).forEach(function (w) {
      w.style.width = PAGE_W * s + "px";
      w.style.height = PAGE_H * s + "px";
      const pg = $(".page", w);
      if (pg) { pg.style.transform = "scale(" + s + ")"; }
    });
    stage.style.setProperty("--pv-scale", s);
  }

  /* ------------------------------------------------------------ 값 처리 */
  // 담보 칸은 모두 글자를 받는다: 숫자(3,000) · 소수점(1.5) · 슬래시(20/10, 3,000/1,000) · 글자(4세대)
  const NUM_RE = /^\d[\d,]*(?:\.\d*)?$/;              // 3,000 · 1.5 · 1.(입력 중) — 소수점을 깎지 않는다
  const isPlainNum = (v) => NUM_RE.test(String(v == null ? "" : v).trim());
  function plainNum(v) {
    const t = String(v == null ? "" : v).trim().replace(/[,\s]/g, "");
    const n = Number(t);
    return isFinite(n) ? n : 0;
  }

  function applyValue(row, field, raw) {
    const txtKey = field === "before" ? "textB" : "textA";
    const v = String(raw == null ? "" : raw).trim();
    if (v === "") { row[field] = 0; row[txtKey] = ""; return; }
    if (isPlainNum(v)) {
      row[field] = plainNum(v);          // 1.5 → 1.5 (예전엔 소수점을 지워 15가 되거나 반올림됐다)
      row[txtKey] = "";
      return;
    }
    // 슬래시·글자는 그대로 보관 (합계·PDF에 적힌 그대로)
    row[field] = 0;
    row[txtKey] = v;
  }

  /* ------------------------------------------------------------ 폼 */
  function rowDelta(r) {
    if ((r.textB || "").trim() || (r.textA || "").trim()) {
      return '<span class="fdiff zero" title="슬래시·글자 입력은 증감을 계산하지 않습니다">–</span>';
    }
    const d = (Number(r.after) || 0) - (Number(r.before) || 0);
    if (!d) return '<span class="fdiff zero">변동 없음</span>';
    return '<span class="fdiff ' + (d > 0 ? "up" : "down") + '">' +
      (d > 0 ? "▲" : "▼") + " " + fmtNum(Math.abs(d)) + "</span>";
  }

  function valField(idx, field, r) {
    const txt = (r[field === "before" ? "textB" : "textA"] || "").trim();
    const shown = txt ? txt : (Number(r[field]) ? fmtNum(r[field]) : "");
    return '<input class="num" data-idx="' + idx + '" data-f="' + field + '" inputmode="text" ' +
      'value="' + R.esc(shown) + '" placeholder="0 또는 20/10" aria-label="' + field + '">';
  }

  function rowHtml(r, idx) {
    return '<div class="frow" data-row="' + idx + '">' +
      '<div class="fname">' + R.esc(D.short(r.item)) + ' <i>' + R.esc(r.unit || "만원") + "</i></div>" +
      valField(idx, "before", r) + valField(idx, "after", r) +
      '<div class="fdelta">' + rowDelta(r) + "</div></div>";
  }

  function groupSection(group, rows) {
    const body = rows.map((x) => rowHtml(x.r, x.i)).join("");
    return '<div class="fsec"><div class="fsec-t">' + R.esc(group) + "</div>" +
      '<div class="fhead"><span>담보</span><span>Before</span><span>AFTER</span><span>증감</span></div>' +
      body + "</div>";
  }

  function renderGroupPane(pane, groups) {
    const buckets = new Map();
    data.rows.forEach(function (r, i) {
      if (!groups.includes(r.group)) return;
      if (!buckets.has(r.group)) buckets.set(r.group, []);
      buckets.get(r.group).push({ r: r, i: i });
    });
    const used = Array.from(buckets.keys());
    const missing = groups.filter((g) => !used.includes(g));
    let html = used.map((g) => groupSection(g, buckets.get(g))).join("");
    if (!html) {
      html = '<p class="empty">이 탭에 해당하는 담보가 없습니다. 엑셀의 «구분» 열 값을 확인해 주세요. ' +
        '(필요한 구분: ' + groups.join(", ") + ")</p>";
    } else if (missing.length) {
      html += '<p class="hint">엑셀에 없는 구분: ' + missing.join(", ") + "</p>";
    }
    pane.innerHTML = html;
  }

  function renderBasicPane(pane) {
    const rows = data.rows;
    let premIdx = rows.findIndex((r) => r.item === "월 납입료");
    if (premIdx < 0) {
      rows.unshift({ group: "보험료", item: "월 납입료", unit: "원", before: 0, after: 0, textB: "", textA: "" });
      premIdx = 0;
    }
    // 납입 정보(갱신/비갱신 · 가입기간 · 월 납입료 · 기납입 · 납입예정 · 총 납입금액)를 템플릿 순서대로
    const payRows = rows.map((r, i) => ({ r: r, i: i })).filter((x) => x.r.group === "보험료");
    pane.innerHTML =
      '<div class="grid3">' +
      '<label class="field"><span>고객명</span><input id="fName" value="' + R.esc(data.name) + '" placeholder="고객 이름"></label>' +
      '<label class="field"><span>상담일</span><input id="fDate" value="' + R.esc(data.date) + '" placeholder="2026.12.10"></label>' +
      '<label class="field"><span>담당자 <i>인쇄 하단에 표시</i></span><input id="fManager" value="' + R.esc(data.manager) + '" placeholder="소속 · 이름"></label>' +
      "</div>" +
      '<div class="fsec"><div class="fsec-t">납입 정보 <i class="tn">갱신/비갱신·가입기간은 글자, 기납입·납입예정은 만원</i></div>' +
      '<div class="fhead"><span>항목</span><span>Before</span><span>AFTER</span><span>증감</span></div>' +
      payRows.map((x) => rowHtml(x.r, x.i)).join("") +
      '<p class="hint">기납입·납입예정을 적으면 총 납입금액이 저절로 더해집니다(직접 고쳐도 됩니다). 총 납입금액은 2쪽 위에 Before → AFTER로 인쇄됩니다.</p></div>' +
      '<div class="grid2">' +
      '<label class="field col"><span>기존 가입 상품 <i>한 줄에 하나씩</i></span>' +
      '<textarea id="fProdB" rows="6" placeholder="한빛생명 / 무배당 종신보험">' +
      R.esc((data.productsBefore || []).join("\n")) + "</textarea></label>" +
      '<label class="field col"><span>리모델링 후 상품 <i>유지·신규 표시는 괄호로</i></span>' +
      '<textarea id="fProdA" rows="6" placeholder="새길생명 / 3대질병 진단비보험 (신규)">' +
      R.esc((data.productsAfter || []).join("\n")) + "</textarea></label>" +
      "</div>" +
      '<label class="field col"><span>핵심 코멘트 <i>3쪽 [상담 코멘트]에 그대로 인쇄 · 한 줄에 하나</i></span>' +
      '<textarea id="fCmt" rows="4" placeholder="① 3대질병 진단비를 새로 넣어 …">' +
      R.esc((data.comments || []).join("\n")) + "</textarea></label>" +
      '<p class="hint">금액 단위는 만원, 보험료는 원입니다. 요청한 담보 칸 모두 「20/10」·「3,000/1,000」처럼 「/」를 그대로 적을 수 있고, 1.5·3.5 같은 소수점도 반올림하지 않고 그대로 계산합니다. 엑셀의 합계(N열)는 숫자만 적은 행은 자동 합산하고, 「/」를 쓴 행은 적은 값을 그대로 보여 줍니다.</p>';

    bind("fName", function (v) { data.name = v; persist(); renderOutput(); });
    bind("fDate", function (v) { data.date = v; persist(); renderOutput(); });
    bind("fManager", function (v) { data.manager = v; persist(); });
    bind("fProdB", function (v) { data.productsBefore = lines(v); persist(); renderOutput(); });
    bind("fProdA", function (v) { data.productsAfter = lines(v); persist(); renderOutput(); });
    bind("fCmt", function (v) { data.comments = lines(v); persist(); renderOutput(); });
  }

  function bind(id, fn) {
    const el = document.getElementById(id);
    if (!el) return;
    el.addEventListener("input", () => fn(el.value));
  }
  function lines(v) {
    return v.split("\n").map((s) => s.trim()).filter(Boolean);
  }

  function renderSwhPane(pane) {
    // 숫자·숫자글자는 자릿수 콤마로, '20/10'·'2015.03.02' 같은 글자는 그대로
    const swhVal = (v) => {
      if (typeof v === "number") return fmtNum(v);
      const s = String(v == null ? "" : v).trim();
      if (/^-?\d[\d,]*$/.test(s)) return Number(s.replace(/,/g, "")).toLocaleString("en-US");
      return s;
    };
    const swhRows = data.swh.map(function (s, i) {
      const judge = /판정|확인서/.test(s.item);
      return '<div class="frow swh" data-swh="' + i + '">' +
        '<div class="fname">' + R.esc(s.item) + "</div>" +
        '<input class="txt" data-swh-i="' + i + '" data-f="before" value="' + R.esc(swhVal(s.before)) +
        '" title="' + R.esc(swhVal(s.before)) + '" placeholder="기존">' +
        '<input class="txt" data-swh-i="' + i + '" data-f="after" value="' + R.esc(swhVal(s.after)) +
        '" title="' + R.esc(swhVal(s.after)) + '" placeholder="신규">' +
        (judge
          ? '<input class="txt" data-swh-i="' + i + '" data-f="note" value="' + R.esc(s.note) + '" placeholder="적합 / 재검토">'
          : '<div class="fdelta" data-swh-d="' + i + '">' + swhDelta(s) + "</div>") +
        "</div>";
    }).join("");

    let lastSec = null;
    const hist = data.history.map(function (h, i) {
      let head = "";
      if (h.section !== lastSec) {
        lastSec = h.section;
        head = '<div class="fsec-t alt">' + R.esc(h.section) + "</div>";
      }
      const q = String(h.q || "").split("\n")[0];
      return head + '<div class="hist-row"><div class="hq"><b>' + h.no + "</b> " + R.esc(q) + "</div>" +
        '<div class="hctrl">' +
        '<select data-hist="' + i + '" data-f="check">' +
        ["", "해당있음", "해당없음"].map((o) =>
          '<option value="' + o + '"' + (h.check === o ? " selected" : "") + ">" + (o || "미체크") + "</option>").join("") +
        "</select>" +
        '<input class="txt wide" data-hist="' + i + '" data-f="detail" value="' + R.esc(h.detail) +
        '" placeholder="상세 (진단명 · 시기 · 병원 · 치료)">' +
        "</div></div>";
    }).join("");

    pane.innerHTML =
      '<div class="fsec"><div class="fsec-t">① 승환(대체) 계약 비교</div>' +
      '<div class="fhead swh"><span>항목</span><span>기존</span><span>신규</span><span>차이 / 판정</span></div>' +
      swhRows +
      '<p class="hint">기존·신규를 모두 숫자로 적으면 차이가 자동 계산됩니다. 글자(예: 20년납)는 그대로 인쇄됩니다.</p></div>' +
      '<div class="fsec"><div class="fsec-t">② 알릴의무(고지) 체크</div>' + hist +
      '<p class="hint">체크는 해당있음 / 해당없음만 인쇄 색으로 구분됩니다. 상세는 4쪽 표의 «상세» 칸입니다.</p></div>';
  }

  function swhDelta(s) {
    const raw = (v) => (v === "" || v === null || v === undefined) ? NaN : Number(String(v).replace(/,/g, ""));
    const b = raw(s.before), a = raw(s.after);
    if (!isFinite(b) || !isFinite(a)) return '<span class="fdiff zero">–</span>';
    const d = a - b;
    if (!d) return '<span class="fdiff zero">변동 없음</span>';
    return '<span class="fdiff ' + (d > 0 ? "up" : "down") + '">' +
      (d > 0 ? "▲" : "▼") + " " + fmtNum(Math.abs(d)) + "</span>";
  }

  /* ------------------------------------------------------------ 폼 이벤트 */
  function onEditorInput(e) {
    const t = e.target;
    if (!t || !t.dataset) return;

    if (t.dataset.idx !== undefined && t.dataset.f) {
      const idx = Number(t.dataset.idx);
      const f = t.dataset.f;
      const row = data.rows[idx];
      if (!row) return;
      if (f === "before" || f === "after") {
        applyValue(row, f, t.value);
        if (row.item === PAID_NOW || row.item === PAID_LATER) {
          recalcTotalPaid();
          syncTotalPaidDom();
        }
        const wrap = t.closest(".frow");
        const dEl = wrap && wrap.querySelector(".fdelta");
        if (dEl) dEl.innerHTML = rowDelta(row);
        if (row.item === "월 납입료") {
          const pd = document.getElementById("premDelta");
          if (pd) pd.innerHTML = rowDelta(row);
        }
      } else {
        row[f] = t.value;
      }
      persist();
      renderOutput();
      return;
    }

    if (t.dataset.swhI !== undefined) {
      const i = Number(t.dataset.swhI);
      const s = data.swh[i];
      if (!s) return;
      s[t.dataset.f] = t.value;
      const dEl = document.querySelector('[data-swh-d="' + i + '"]');
      if (dEl) dEl.innerHTML = swhDelta(s);
      persist();
      renderOutput();
      return;
    }

    if (t.dataset.hist !== undefined) {
      const i = Number(t.dataset.hist);
      const h = data.history[i];
      if (!h) return;
      h[t.dataset.f] = t.value;
      persist();
      renderOutput();
    }
  }

  function onFocusFormat(e) {
    const t = e.target;
    if (t.classList && t.classList.contains("num")) {
      const v = t.value.trim();
      if (isPlainNum(v)) t.value = v.replace(/[,\s]/g, "");   // 3,000 → 3000 (슬래시·소수점은 그대로)
    }
  }
  function onBlurFormat(e) {
    const t = e.target;
    if (!t.classList) return;
    if (t.classList.contains("num")) {
      const v = t.value.trim();
      if (isPlainNum(v)) {
        t.value = v.replace(/[,\s]/g, "") === "" ? "" : fmtNum(plainNum(v));   // 1.5 그대로
      } else {
        t.value = v;                                           // 20/10 · 3,000/1,000 그대로
      }
      return;
    }
    if (t.classList.contains("txt")) {
      const v = t.value.trim();
      if (/^-?[\d,]+(\.\d+)?$/.test(v)) {
        t.value = Number(v.replace(/,/g, "")).toLocaleString("en-US");
        if (t.dataset.swhI !== undefined) {
          const s = data.swh[Number(t.dataset.swhI)];
          if (s) s[t.dataset.f] = t.value;
          persist();
          renderOutput();
        }
      }
    }
  }

  /* ------------------------------------------------------------ 탭 */
  function activateTab(id) {
    $$(".tab").forEach((b) => b.classList.toggle("on", b.dataset.tab === id));
    $$(".pane").forEach((p) => { p.hidden = p.dataset.pane !== id; });
  }

  function renderForm() {
    ensureTotalPaid();
    activateTab("basic");
    renderBasicPane($('[data-pane="basic"]'));
    TABS.slice(1, 4).forEach(function (t) {
      renderGroupPane($('[data-pane="' + t.id + '"]'), t.groups);
    });
    renderSwhPane($('[data-pane="swh"]'));
    renderOutput();
    renderSummary();
  }

  /* ------------------------------------------------------------ 엑셀 파싱 */
  function normName(s) {
    return String(s || "").replace(/[\s_\-·]/g, "").toLowerCase();
  }

  function findSheet(wb, name) {
    const want = normName(name);
    return wb.SheetNames.find((n) => normName(n) === want) ||
      wb.SheetNames.find((n) => normName(n).includes(want));
  }

  function cellGetter(ws) {
    return function (r, c) {
      const addr = XLSX.utils.encode_cell({ r: r - 1, c: c - 1 });
      const v = ws[addr];
      if (!v) return "";
      if (v.t === "n") return typeof v.v === "number" ? v.v : "";
      if (v.t === "s" || v.t === "str") return String(v.v == null ? "" : v.v).trim();
      if (v.t === "b") return v.v ? "TRUE" : "FALSE";
      if (v.t === "d") return v.v ? String(v.v) : "";
      return v.v == null ? "" : String(v.v);
    };
  }

  function parseDetail(wb, sheetName) {
    const ws = wb.Sheets[sheetName];
    if (!ws) return null;
    const get = cellGetter(ws);
    const products = [];
    for (let c = 4; c <= 13; c++) {
      const v = get(4, c);
      if (v !== "" && v != null) products.push(String(v));
    }
    const rows = [];
    let grp = "";
    const ref = ws["!ref"] ? XLSX.utils.decode_range(ws["!ref"]) : { e: { r: 120 } };
    const maxR = Math.min(ref.e.r + 1, 400);
    for (let r = 8; r <= maxR; r++) {
      const a = get(r, 1);
      if (typeof a === "string" && a.startsWith("※")) break;
      if (a !== "" && a != null) grp = String(a).trim();
      const item = get(r, 2);
      if (item === "" || item == null) continue;
      let total = 0; const texts = [];
      for (let c = 4; c <= 13; c++) {
        const v = get(r, c);
        if (typeof v === "number") total += v;
        else if (typeof v === "string" && v.trim()) {
          const s = v.trim();
          if (/^-?[\d,]+(\.\d+)?$/.test(s)) total += Number(s.replace(/,/g, ""));
          else texts.push(s);          // 슬래시·글자 — 여러 칸이면 ' / '로 이어 붙인다
        }
      }
      rows.push({
        group: grp, item: String(item).trim(),
        unit: String(get(r, 3) || "").trim(), total: total, text: texts.join(" / "),
      });
    }
    return { products: products, rows: rows };
  }

  function parseSwh(wb, sheetName) {
    const ws = wb.Sheets[sheetName];
    if (!ws) return [];
    const get = cellGetter(ws);
    const out = [];
    for (let r = 8; r <= 24; r++) {
      const item = get(r, 2);
      if (item === "" || item == null) continue;
      const b = get(r, 3);
      const a = get(r, 4);
      const e = get(r, 5);
      const numeric = typeof b === "number" && typeof a === "number";
      out.push({
        item: String(item).trim(),
        before: b === "" || b == null ? "" : b,
        after: a === "" || a == null ? "" : a,
        note: typeof e === "number" ? "" : String(e || "").trim(),
        diff: numeric ? a - b : "",
      });
    }
    return out;
  }

  function parseHistory(wb, sheetName) {
    const ws = wb.Sheets[sheetName];
    if (!ws) return [];
    const get = cellGetter(ws);
    const ref = ws["!ref"] ? XLSX.utils.decode_range(ws["!ref"]) : { e: { r: 40 } };
    const maxR = Math.min(ref.e.r + 1, 200);
    const out = [];
    let section = "";
    for (let r = 6; r <= maxR; r++) {
      const a = get(r, 1);
      if (typeof a === "string" && /^[①②③]/.test(a)) section = a.trim();
      if (typeof a === "number") {
        out.push({
          section: section, no: a,
          q: String(get(r, 2) || ""),
          check: String(get(r, 3) || "").trim(),
          detail: String(get(r, 4) || "").trim(),
        });
      }
    }
    return out;
  }

  function parseComments(wb, sheetName) {
    const ws = wb.Sheets[sheetName];
    if (!ws) return [];
    const get = cellGetter(ws);
    const ref = ws["!ref"] ? XLSX.utils.decode_range(ws["!ref"]) : { e: { r: 50 } };
    let start = -1;
    for (let r = 15; r <= ref.e.r + 1; r++) {
      const v = get(r, 1);
      if (typeof v === "string" && v.startsWith("■")) { start = r + 1; break; }
    }
    if (start < 0) return [];
    for (let r = start; r <= ref.e.r + 1; r++) {
      const v = get(r, 1);
      if (typeof v === "string" && v.trim() && !v.startsWith("※")) {
        return v.split("\n").map((s) => s.trim()).filter(Boolean);
      }
    }
    return [];
  }

  function mergeRows(before, after) {
    const amap = new Map(after.rows.map((r) => [r.item, r]));
    const out = [];
    const seen = new Set();
    before.rows.forEach(function (b) {
      const a = amap.get(b.item) || {};
      seen.add(b.item);
      out.push({
        group: b.group || a.group || "", item: b.item, unit: b.unit || a.unit || "",
        before: b.total || 0, after: a.total || 0,
        textB: b.text || "", textA: a.text || "",
      });
    });
    after.rows.forEach(function (a) {
      if (seen.has(a.item)) return;
      out.push({
        group: a.group || "", item: a.item, unit: a.unit || "",
        before: 0, after: a.total || 0, textB: "", textA: a.text || "",
      });
    });
    return out;
  }

  function readWorkbook(buf, fileName) {
    const wb = XLSX.read(buf, { type: "array" });
    const sBefore = findSheet(wb, "Before_기존보험");
    const sAfter = findSheet(wb, "AFTER_리모델링");
    if (!sBefore || !sAfter) {
      throw new Error("시트 «Before_기존보험»·«AFTER_리모델링»을 찾지 못했습니다. 보장분석표_리뉴얼_v2.xlsx 형식인지 확인해 주세요.");
    }
    const before = parseDetail(wb, sBefore);
    const after = parseDetail(wb, sAfter);
    if (!before.rows.length || !after.rows.length) {
      throw new Error("담보 행을 읽지 못했습니다. 8행부터 «구분 / 담보 항목» 형식으로 입력되어 있는지 확인해 주세요.");
    }
    const gb = cellGetter(wb.Sheets[sBefore]);
    const sSwh = findSheet(wb, "승환계약_비교");
    const sHist = findSheet(wb, "병력사항_고지체크");
    const sSum = findSheet(wb, "고객요약_비교표");
    const gs = sSum ? cellGetter(wb.Sheets[sSum]) : null;

    // 고객명/상담일: 고객요약_비교표(B4, E4) 우선, 없으면 Before_기존보험(D3, H3)
    const rawName = (gs ? gs(4, 2) : "") || gb(3, 4) || "";
    const rawDate = (gs ? gs(4, 5) : "") || gb(3, 8) || "";
    const rawManager = (gs ? gs(4, 7) : "") || gb(3, 11) || D.MANAGER;

    const next = {
      name: String(rawName || "").trim(),
      date: String(rawDate || "").trim(),
      manager: String(rawManager || "").trim() || D.MANAGER,
      productsBefore: before.products,
      productsAfter: after.products,
      rows: mergeRows(before, after),
      comments: sSum ? parseComments(wb, sSum) : [],
      swh: sSwh ? parseSwh(wb, sSwh) : [],
      history: sHist ? parseHistory(wb, sHist) : [],
    };
    if (!next.rows.length) {
      next.rows = D.TEMPLATE_ROWS.map((r) => ({
        group: r.group, item: r.item, unit: r.unit, before: 0, after: 0, textB: "", textA: "",
      }));
    }
    syncTemplateRows(next);   // 옛 양식 파일이어도 새로 추가된 담보 행을 편집기에 보여 준다
    if (!next.swh.length) {
      next.swh = D.TEMPLATE_SWH.map((r) => ({ item: r.item, before: "", after: "", note: "", diff: "" }));
    }
    if (!next.history.length) {
      next.history = D.TEMPLATE_HISTORY.map((r) => ({ section: r.section, no: r.no, q: r.q, check: "", detail: "" }));
    }
    return { data: next, file: fileName, count: next.rows.length };
  }

  /* ------------------------------------------------------------ 액션 */
  function handleFile(file) {
    if (!file) return;
    if (!/\.(xlsx|xlsm|xls)$/i.test(file.name)) {
      toast("엑셀 파일(.xlsx)만 올릴 수 있습니다.", "err");
      return;
    }
    const reader = new FileReader();
    reader.onload = function () {
      try {
        const res = readWorkbook(new Uint8Array(reader.result), file.name);
        data = res.data;
        sampleMode = false;
        renderForm();
        persist();
        toast("엑셀을 불러왔습니다 · " + (data.name || "고객명 없음") + " · 담보 " + res.count + "개", "ok");
        $("#dropHint").textContent = file.name;
      } catch (err) {
        toast(err.message || "엑셀을 읽지 못했습니다.", "err");
        console.error(err);
      }
    };
    reader.onerror = function () { toast("파일을 읽지 못했습니다.", "err"); };
    reader.readAsArrayBuffer(file);
  }

  /* ------------------------------------------------------------ 시작 */
  function init() {
    const restored = restore();
    if (!restored) { data = D.sample(); sampleMode = true; }

    const mark = $("#brandMark");
    if (mark) mark.innerHTML = D.LOGO_SVG;

    /* 탭 */
    $("#tabs").innerHTML = TABS.map((t) =>
      '<button class="tab" data-tab="' + t.id + '">' + t.label + "</button>").join("");
    $("#tabs").addEventListener("click", (e) => {
      const b = e.target.closest(".tab");
      if (b) activateTab(b.dataset.tab);
    });

    /* 편집 이벤트 */
    const editor = $("#editor");
    editor.addEventListener("input", onEditorInput);
    editor.addEventListener("focusin", onFocusFormat);
    editor.addEventListener("focusout", onBlurFormat);
    editor.addEventListener("change", onEditorInput);

    /* 파일 */
    const input = $("#fileInput");
    input.addEventListener("change", () => handleFile(input.files[0]));
    const drop = $("#drop");
    ["dragenter", "dragover"].forEach((ev) => drop.addEventListener(ev, (e) => {
      e.preventDefault(); drop.classList.add("over");
    }));
    ["dragleave", "drop"].forEach((ev) => drop.addEventListener(ev, (e) => {
      e.preventDefault(); drop.classList.remove("over");
    }));
    drop.addEventListener("drop", (e) => {
      const f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
      handleFile(f);
    });
    $("#btnPick").addEventListener("click", () => input.click());
    $("#drop").addEventListener("click", (e) => {
      if (e.target.closest("#btnPick")) return;
      input.click();
    });

    /* 상단 버튼 */
    $("#btnSample").addEventListener("click", function () {
      if (!confirm("샘플(가상 고객 홍길동) 데이터로 바꿀까요?\n지금 편집 중인 내용은 사라집니다.")) return;
      data = D.sample();
      sampleMode = true;
      renderForm(); persist();
      toast("샘플을 불러왔습니다 · 가상 고객(홍길동) 데이터입니다.", "ok");
      $("#dropHint").textContent = "샘플 데이터";
    });
    $("#btnReset").addEventListener("click", function () {
      if (!confirm("모든 입력을 지우고 빈 양식으로 시작할까요?\n지금 편집 중인 내용은 사라집니다.")) return;
      data = D.blank();
      sampleMode = false;
      try { localStorage.removeItem(STORE_KEY); } catch (e) {}
      renderForm(); persist();
      toast("빈 양식으로 초기화했습니다.", "ok");
      $("#dropHint").textContent = "";
    });
    $("#btnPrint").addEventListener("click", function () {
      renderSummary();
      $("#printRoot").innerHTML = R.build(data, { sample: sampleMode });
      R.fit($("#printRoot"));
      setTimeout(() => window.print(), 60);
    });

    /* 모바일 편집/미리보기 전환 */
    $$(".mswitch button").forEach(function (b) {
      b.addEventListener("click", function () {
        $$(".mswitch button").forEach((x) => x.classList.toggle("on", x === b));
        document.body.classList.toggle("view-preview", b.dataset.view === "preview");
        if (b.dataset.view === "preview") setTimeout(layoutPreview, 30);
      });
    });

    window.addEventListener("resize", debounce(layoutPreview, 120));
    window.addEventListener("beforeprint", function () {
      $("#printRoot").innerHTML = R.build(data, { sample: sampleMode });
      R.fit($("#printRoot"));
    });

    const tip = $("#pvTip");
    const tipBtn = $("#tipToggle");
    if (tipBtn && tip) {
      tipBtn.addEventListener("click", function () { tip.hidden = !tip.hidden; });
    }

    renderForm();
    $("#dropHint").textContent = restored ? "이전 작업을 이어서 불러왔습니다" : "샘플 데이터";

    /* 검수(자동 테스트)용 최소 노출 */
    window.BJApp = {
      getData: function () { return data; },
      isSample: function () { return sampleMode; },
      loadExcel: handleFile,
    };
  }

  document.addEventListener("DOMContentLoaded", init);
})();

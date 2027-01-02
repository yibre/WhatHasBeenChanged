// app_ppt.js — 파워포인트 탭의 화면 로직. app.js의 worker와 공용 함수($, esc, save, overlay 등),
// app_word.js의 spansHtml()을 같이 쓴다 (파일 바이트는 워커 밖으로 나가지 않는다).

const pptFiles = { a: null, b: null };
const PPT_EXT_RE = /\.(pptx|pptm|potx|ppsx)$/i;
const PPT_SLIDE_CAP = 30;         // 한 번에 그릴 슬라이드 수
let pptResult = null, pptShown = PPT_SLIDE_CAP, pptFailState = null;

/* ── 파일 선택 ─────────────────────────────── */
function renderPptFail() {
  const h = $("#hintPpt");
  h.textContent = pptFailState ? t(pptFailState.key, ...pptFailState.args) : t("hint_default");
  h.classList.toggle("bad", !!pptFailState);
}

function failPpt(key, ...args) {
  pptFailState = { key, args };
  renderPptFail();
}

function clearFailPpt() {
  pptFailState = null;
  renderPptFail();
}

/** 워커가 돌려준 오류를 사용자용 문구로 바꾼다. */
function onPptError(data) {
  const known = (data.message || "").match(/(ENCRYPTED_FILE|NOT_A_PPT_FILE):([^\n]+)/);
  if (known) {
    failPpt(known[1] === "ENCRYPTED_FILE" ? "encrypted_file_ppt" : "file_type_error_ppt", known[2].trim());
    return;
  }
  if (data.stage) setRuntime(t("error_title", data.stage), "error");
  failPpt("error_message", data.stage, data.message);
}

async function acceptPpt(side, file) {
  if (!PPT_EXT_RE.test(file.name)) {
    failPpt("file_type_error_ppt", file.name);
    return;
  }
  const head = new Uint8Array(await file.slice(0, 8).arrayBuffer());
  if (OLE_SIGNATURE.every((b, i) => head[i] === b)) {
    failPpt("encrypted_file_ppt", file.name);
    return;
  }
  clearFailPpt();
  pptFiles[side] = file;
  paintPpt(side);
  refreshRunButtonPpt();
}

function paintPpt(side) {
  const well = side === "a" ? $("#wellPptA") : $("#wellPptB");
  const f = pptFiles[side];
  well.classList.toggle("filled", !!f);
  well.querySelector(".well-name").textContent = f ? f.name : t("well_placeholder");
  well.querySelector(".well-meta").textContent = f
    ? `${(f.size / 1024).toFixed(0)} KB · ${new Date(f.lastModified).toLocaleDateString(t("date_locale"))}`
    : "";
}

function refreshRunButtonPpt() {
  $("#runPpt").disabled = !(ready && pptFiles.a && pptFiles.b);
}

function setupPptWell(well) {
  const side = well.dataset.side;
  const input = well.querySelector("input");
  well.addEventListener("click", () => input.click());
  well.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") { e.preventDefault(); input.click(); }
  });
  input.addEventListener("change", () => input.files[0] && acceptPpt(side, input.files[0]));
  ["dragenter", "dragover"].forEach((ev) =>
    well.addEventListener(ev, (e) => { e.preventDefault(); well.classList.add("over"); }));
  ["dragleave", "drop"].forEach((ev) =>
    well.addEventListener(ev, (e) => { e.preventDefault(); well.classList.remove("over"); }));
  well.addEventListener("drop", (e) => {
    const f = e.dataTransfer.files[0];
    if (f) acceptPpt(side, f);
  });
}

$("#swapPpt").addEventListener("click", () => {
  [pptFiles.a, pptFiles.b] = [pptFiles.b, pptFiles.a];
  paintPpt("a"); paintPpt("b");
});

/* ── 비교 실행 ─────────────────────────────── */
$("#runPpt").addEventListener("click", async () => {
  if (!pptFiles.a || !pptFiles.b) return;
  clearFailPpt();
  overlay(true, t("overlay_reading"));
  const [a, b] = await Promise.all([pptFiles.a.arrayBuffer(), pptFiles.b.arrayBuffer()]);
  overlay(true, t("overlay_comparing"));
  const ua = new Uint8Array(a), ub = new Uint8Array(b);
  worker.postMessage({
    type: "compare", kind: "ppt", id: ++seq,
    a: ua, b: ub,
    nameA: pptFiles.a.name, nameB: pptFiles.b.name,
    options: { ignore_case: $("#optCasePpt").checked, ignore_space: $("#optSpacePpt").checked },
  }, [ua.buffer, ub.buffer]);
});

/* ── 결과 그리기 ───────────────────────────── */
function renderPpt(res) {
  pptResult = res;
  pptShown = PPT_SLIDE_CAP;
  $("#samplePpt").hidden = true;
  $("#resultPpt").hidden = false;
  drawPpt();
  if (res.no_match) failPpt("ppt_no_match");
  else if (res.size_changed) failPpt("ppt_size_changed");
}

function drawPpt() {
  drawPptSummary();
  drawPptSlides();
  drawPptList($("#filterPpt").value.trim().toLowerCase());
}

function drawPptSummary() {
  const s = pptResult.summary;
  const items = [
    ["slide_add", "add"], ["slide_del", "del"], ["slide_move", "mod"],
    ["obj_add", "add"], ["obj_del", "del"], ["obj_move", "mod"], ["obj_text", "mod"], ["obj_image", "mod"],
  ];
  $("#summaryPpt").innerHTML = items.every(([k]) => !s[k])
    ? `<div class="stat"><b>0</b><span>${t("summary_same")}</span></div>`
    : items.map(([k, kind]) =>
      `<div class="stat ${s[k] ? kind : "zero"}"><b>${s[k]}</b><span>${t(`sum_${k}`)}</span></div>`).join("");
}

const pptCls = (s) => (s === ADD ? "add" : s === DEL ? "del" : s === MOD ? "mod" : "same");
const pptName = (x) => x.name || t(`ppt_kind_${x.kind}`);

function pptBox(box, cls, inner = "") {
  const [x, y, w, h, rot] = box;
  const turn = rot ? ` transform="rotate(${rot} ${x + w / 2} ${y + h / 2})"` : "";
  return `<g class="${cls}"${turn}><rect x="${x}" y="${y}" width="${Math.max(w, 1)}" height="${Math.max(h, 1)}"/>${inner}</g>`;
}

/** 슬라이드 약식 그림: 오브젝트를 상자로 그리고, 옮겨진 것은 이전 자리를 점선으로 잇는다. */
function slideSvg(slide) {
  const [w, h] = slide.s === DEL ? pptResult.size.a : pptResult.size.b;
  // 그룹 상자는 바뀐 경우에만 그린다 (안쪽 오브젝트를 가리지 않게)
  const visible = slide.shapes.filter((x) => x.box && (x.kind !== "group" || x.s !== SAME));
  const order = [...visible.filter((x) => x.s === SAME), ...visible.filter((x) => x.s !== SAME)];
  const ghosts = [], bodies = [];
  for (const x of order) {
    const [bx, by, bw, bh] = x.box;
    const label = x.kind === "picture" || x.kind === "frame" ? (x.text || t(`ppt_kind_${x.kind}`)) : x.text;
    const inner = label && x.kind !== "group"
      ? `<foreignObject x="${bx}" y="${by}" width="${Math.max(bw, 1)}" height="${Math.max(bh, 1)}"><div xmlns="http://www.w3.org/1999/xhtml" style="font-size:${Number(x.fs)}px">${esc(label)}</div></foreignObject>`
      : "";
    bodies.push(pptBox(x.box, `o ${pptCls(x.s)} k-${x.kind}`, inner));
    if (x.old) {
      const c = (b) => [b[0] + b[2] / 2, b[1] + b[3] / 2];
      const [x1, y1] = c(x.old), [x2, y2] = c(x.box);
      ghosts.push(pptBox(x.old, "ghost"));
      if (Math.hypot(x2 - x1, y2 - y1) > 4) ghosts.push(`<line class="trail" x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}"/><circle class="tip" cx="${x2}" cy="${y2}" r="5"/>`);
    }
  }
  return `<svg class="slide" viewBox="0 0 ${w} ${h}" role="img" aria-label="${esc(slideLabel(slide))}">${bodies.join("")}${ghosts.join("")}</svg>`;
}

function slideLabel(s) {
  if (s.s === ADD) return t("ppt_slide", s.b);
  if (s.s === DEL || s.a === s.b) return t("ppt_slide", s.a);
  return `${t("ppt_slide", s.a)} → ${s.b}`;
}

const cm = (pt) => (pt / 28.3465).toFixed(2);

/** 바뀐 내용 한 건의 이전/이후 값을 글로 적는다. */
function pptValues(x, kind) {
  const f = x.from, n = x.to;
  if (kind === "move") return [t("ppt_pos", cm(f[0]), cm(f[1])), t("ppt_pos", cm(n[0]), cm(n[1]))];
  if (kind === "resize") return [`${cm(f[2])} × ${cm(f[3])} cm`, `${cm(n[2])} × ${cm(n[3])} cm`];
  if (kind === "rotate") return [`${f[4]}°`, `${n[4]}°`];
  if (kind === "text") return [x.o, x.text];
  return ["", ""];
}

function pptChangeItems(slide) {
  return slide.shapes.filter((x) => x.s !== SAME).map((x) => {
    const name = `<b>${esc(pptName(x))}</b>`;
    if (x.s !== MOD) {
      return `<li class="${pptCls(x.s)}">${name} ${t(x.s === ADD ? "legend_add" : "legend_del")}${x.text ? ` — ${esc(x.text)}` : ""}</li>`;
    }
    const parts = x.ch.map((k) => {
      if (k === "text") return `<span class="txt">${spansHtml(x.d)}</span>`;
      const [o, n] = pptValues(x, k);
      return `${t(`ppt_ch_${k}`)}${o ? `: ${o} → ${n}` : ""}`;
    });
    return `<li class="mod">${name} ${parts.join(" · ")}</li>`;
  }).join("");
}

function drawPptSlides() {
  const wrap = $("#pptSlideWrap");
  const changed = pptResult.slides.filter((s) => s.s !== SAME);
  if (!changed.length) {
    wrap.innerHTML = `<p class="empty">${t("summary_same")}</p>`;
    return;
  }
  const html = [];
  let same = 0, drawn = 0;
  const flush = () => { if (same) html.push(`<p class="wgap">${t("ppt_gap", same)}</p>`); same = 0; };
  for (const s of pptResult.slides) {
    if (s.s === SAME) { same++; continue; }
    if (drawn === pptShown) break;
    flush();
    drawn++;
    const tags = [s.s === ADD && "ppt_tag_add", s.s === DEL && "ppt_tag_del", s.moved && "ppt_tag_move"].filter(Boolean);
    const items = pptChangeItems(s);
    html.push(`<article class="pslide ${pptCls(s.s)}">
      <h3>${slideLabel(s)}${s.title ? ` <span>${esc(s.title)}</span>` : ""}${tags.map((k) => ` <em>${t(k)}</em>`).join("")}</h3>
      ${slideSvg(s)}${items ? `<ul>${items}</ul>` : ""}</article>`);
  }
  if (drawn === changed.length) flush();
  wrap.innerHTML = html.join("") + (changed.length > drawn
    ? `<button type="button" class="more">${t("ppt_more", changed.length - drawn)}</button>` : "");
  const more = wrap.querySelector(".more");
  more && more.addEventListener("click", () => { pptShown += PPT_SLIDE_CAP; drawPptSlides(); });
}

/** 변경 목록 표에 넣을 행: [슬라이드, 오브젝트, 종류, 이전, 이후] */
function pptRows() {
  const rows = [];
  for (const s of pptResult.slides) {
    const label = slideLabel(s);
    if (s.s === ADD) rows.push([label, "", t("ppt_tag_add"), "", s.title]);
    if (s.s === DEL) rows.push([label, "", t("ppt_tag_del"), s.title, ""]);
    // 앞 슬라이드가 지워지면 순서가 바뀌었어도 번호는 같을 수 있다. 그때 "4 → 4"로 적지 않는다
    if (s.moved) rows.push([label, "", t("ppt_tag_move"), ...(s.a === s.b ? ["", ""] : [String(s.a), String(s.b)])]);
    for (const x of s.shapes) {
      if (x.s === ADD) rows.push([label, pptName(x), t("legend_add"), "", x.text]);
      else if (x.s === DEL) rows.push([label, pptName(x), t("legend_del"), x.text, ""]);
      else if (x.s === MOD) x.ch.forEach((k) => rows.push([label, pptName(x), t(`ppt_ch_${k}`), ...pptValues(x, k)]));
    }
  }
  return rows;
}

function drawPptList(q = "") {
  const all = pptRows();
  const rows = all.filter((r) => !q || r.some((v) => v.toLowerCase().includes(q)));
  $("#pptListWrap").innerHTML = rows.length === 0
    ? `<p class="empty">${all.length ? t("list_no_match") : t("summary_same")}</p>`
    : `<table class="list"><thead><tr>
        <th>${t("ppt_th_slide")}</th><th>${t("ppt_th_object")}</th><th>${t("ppt_th_change")}</th><th>${t("list_th_prev_val")}</th><th>${t("list_th_next_val")}</th>
      </tr></thead><tbody>${rows.slice(0, 4000).map((r) =>
      `<tr><td class="addr">${esc(r[0])}</td><td>${esc(r[1])}</td><td>${esc(r[2])}</td><td class="o">${esc(r[3])}</td><td class="n">${esc(r[4])}</td></tr>`).join("")}</tbody></table>`;
}

$("#filterPpt").addEventListener("input", (e) => drawPptList(e.target.value.trim().toLowerCase()));

/* ── 언어 전환 ─────────────────────────────── */
function onLangSwitchPpt() {
  paintPpt("a"); paintPpt("b");
  renderPptFail();
  if (pptResult) drawPpt();
}

/* ── 시작 ─────────────────────────────────── */
[$("#wellPptA"), $("#wellPptB")].forEach(setupPptWell);

// =====================================================================
// KINETIC TASK PANE APP  v0.2
// UI state, Office.js calls (read selection, export, reinsert, undo).
// Runs in "preview only" mode when opened outside PowerPoint.
// =====================================================================

import { PRESETS, CATEGORIES, ORDERS, getPreset, DEFAULT_FEEL } from "./engine.js";
import { applyKinetic, applyDirect, restoreNamesOnly, slideInfo } from "./pptx.js";
import { playPreview, playDirect } from "./preview.js";
import { analyse, direct, resolvePreset, STYLES, ROLES } from "./director.js";

// ---------------------------------------------------------------------
// [SECTION: STATE]
// ---------------------------------------------------------------------
const state = {
  cat: "sig",
  presetId: "mask-rise",
  total: 1100,
  spread: 0.4,
  order: "lr",
  feel: { ...DEFAULT_FEEL },
  trigger: "click",
  mode: "split",            // split | whole
  selection: [],
  previewText: "KINETIC",
  inOffice: false,
  undo: null,
  view: "presets",          // presets | direct
  direct: {
    styleId: "cinematic", pace: null, overlap: null, start: "click",
    overrides: {}, excluded: {},
    shapes: [], info: null, analysis: [], result: null, slideId: null, undo: null,
  },
};

const $ = s => document.querySelector(s);
const pct = v => Math.round(v * 100) + "%";

// ---------------------------------------------------------------------
// [SECTION: TEXT MEASURE]  width in points with real installed fonts
// ---------------------------------------------------------------------
const mctx = document.createElement("canvas").getContext("2d");
function measure(text, font) {
  mctx.font = `${font.italic ? "italic " : ""}${font.bold ? "bold " : ""}${font.size}px "${font.name}", sans-serif`;
  return mctx.measureText(text).width;
}

// ---------------------------------------------------------------------
// [SECTION: RENDER UI]
// ---------------------------------------------------------------------
function renderTabs() {
  $("#tabs").innerHTML = CATEGORIES.map(([id, label]) =>
    `<button class="tab ${id} ${state.cat === id ? "on" : ""}" data-cat="${id}">${label}</button>`).join("");
}
function renderPresets() {
  $("#presets").innerHTML = PRESETS.filter(p => p.cat === state.cat).map(p => `
    <button class="card ${p.id === state.presetId ? "on" : ""}" data-id="${p.id}">
      ${p.tag ? `<span class="card-tag">${p.tag}</span>` : ""}
      <span class="card-name">${p.name}</span>
      <span class="card-desc">${p.desc}</span>
    </button>`).join("");
}
function renderControls() {
  $("#order").innerHTML = Object.entries(ORDERS).map(([k, v]) => `<option value="${k}" ${k === state.order ? "selected" : ""}>${v}</option>`).join("");
  $("#total").value = state.total;
  $("#total-val").textContent = (state.total / 1000).toFixed(2) + " s";
  $("#spread").value = Math.round(state.spread * 100);
  $("#spread-val").textContent = pct(state.spread);
  for (const k of ["bounce", "snap", "intensity"]) {
    $("#" + k).value = Math.round(state.feel[k] * 100);
    $("#" + k + "-val").textContent = pct(state.feel[k]);
  }
  document.querySelectorAll("[data-trigger]").forEach(b => b.classList.toggle("on", b.dataset.trigger === state.trigger));
  document.querySelectorAll("[data-mode]").forEach(b => b.classList.toggle("on", b.dataset.mode === state.mode));
}

function previewMode() {
  const p = getPreset(state.presetId);
  if (p.textOnly) return "text";
  if (state.selection.length && state.mode === "whole") return "objects";
  if (p.cat === "object" && !(state.selection.length === 1 && state.mode === "split")) return "objects";
  return "text";
}
const settings = () => ({ total: state.total, spread: state.spread, order: state.order, feel: state.feel });

function replay() {
  if (state.view === "direct") return replayDirect();
  const p = getPreset(state.presetId);
  playPreview($("#stage"), {
    preset: p, settings: settings(), mode: previewMode(), text: state.previewText,
    timelineSvg: $("#timeline"), curveSvg: $("#curve"),
    onTick: prog => { $("#scrub").style.width = prog * 100 + "%"; },
  });
  $("#preset-title").textContent = p.name;
  $("#entries").textContent = entriesLabel(p);
}

function entriesLabel(p) {
  const sel = state.selection;
  const n = sel.length === 1 && sel[0].text && state.mode === "split"
    ? Array.from(sel[0].text).filter(c => c.trim()).length
    : sel.length ? sel.length
    : Array.from(state.previewText).filter(c => c.trim()).length;
  const helpers = p.scramble ? n * p.scramble.ghosts : p.echo ? n * p.echo.copies : 0;
  let s = `${n} ${n === 1 ? "entry" : "entries"} · ${(state.total / 1000).toFixed(2)} s`;
  if (helpers) s += ` · +${helpers} helper`;
  if (p.mask) s += " · mask";
  return s;
}

function renderSelection() {
  const el = $("#selection");
  if (!state.inOffice) { el.innerHTML = `<b>Preview mode</b> · open in PowerPoint to apply`; return; }
  if (!state.selection.length) { el.innerHTML = `Select text or objects on the slide`; return; }
  const s = state.selection;
  el.innerHTML = s.length === 1
    ? `<b>${escapeHtml(s[0].name)}</b>${s[0].text ? ` · “${escapeHtml(s[0].text.slice(0, 24))}”` : ""}`
    : `<b>${s.length} objects</b>`;
  const canSplit = s.length === 1 && !!s[0].text;
  $("#mode-split").disabled = !canSplit;
  if (!canSplit && state.mode === "split") state.mode = "whole";
  renderControls();
}
const escapeHtml = t => String(t).replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));

function status(msg, kind = "") {
  const el = $("#status");
  el.textContent = msg;
  el.className = "status " + kind;
}

// ---------------------------------------------------------------------
// [SECTION: EVENTS]
// ---------------------------------------------------------------------
function wire() {
  $("#tabs").addEventListener("click", e => {
    const b = e.target.closest("[data-cat]"); if (!b) return;
    state.cat = b.dataset.cat;
    selectPreset(PRESETS.find(p => p.cat === state.cat).id);
    renderTabs();
  });
  $("#presets").addEventListener("click", e => { const b = e.target.closest("[data-id]"); if (b) selectPreset(b.dataset.id); });
  $("#order").addEventListener("change", e => { state.order = e.target.value; replay(); });
  $("#total").addEventListener("input", e => { state.total = +e.target.value; renderControls(); replay(); });
  $("#spread").addEventListener("input", e => { state.spread = +e.target.value / 100; renderControls(); replay(); });
  for (const k of ["bounce", "snap", "intensity"])
    $("#" + k).addEventListener("input", e => { state.feel[k] = +e.target.value / 100; renderControls(); replay(); });
  document.querySelectorAll("[data-trigger]").forEach(b => b.addEventListener("click", () => { state.trigger = b.dataset.trigger; renderControls(); }));
  document.querySelectorAll("[data-mode]").forEach(b => b.addEventListener("click", () => { if (b.disabled) return; state.mode = b.dataset.mode; renderControls(); replay(); }));
  $("#replay").addEventListener("click", replay);
  $("#apply").addEventListener("click", apply);
  $("#undo").addEventListener("click", undo);
  $("#preview-text").addEventListener("input", e => { state.previewText = e.target.value || "KINETIC"; replay(); });
  let rt; window.addEventListener("resize", () => { clearTimeout(rt); rt = setTimeout(replay, 120); });
  wireDirect();
}

function selectPreset(id) {
  const p = getPreset(id);
  state.presetId = id;
  state.total = p.total; state.spread = p.spread; state.order = p.order;   // each preset brings its tuned timing
  if (p.textOnly && state.selection.length === 1 && state.selection[0].text) state.mode = "split";
  renderPresets(); renderControls(); replay();
  if (p.textOnly && state.mode === "whole" && state.selection.length) status(`${p.name} needs a text box in Letters mode.`, "warn");
}

// ---------------------------------------------------------------------
// [SECTION: OFFICE - READ SELECTION]
// ---------------------------------------------------------------------
async function readSelection() {
  try {
    await PowerPoint.run(async ctx => {
      const shapes = ctx.presentation.getSelectedShapes();
      shapes.load("items/id,items/name,items/type,items/left,items/top,items/width,items/height");
      await ctx.sync();
      const out = [];
      for (const sh of shapes.items) {
        const item = { id: sh.id, name: sh.name, type: sh.type, geom: { left: sh.left, top: sh.top, width: sh.width, height: sh.height } };
        if (["TextBox", "GeometricShape", "Placeholder"].includes(sh.type)) {
          const tf = sh.textFrame;
          tf.load("hasText,leftMargin,rightMargin,topMargin,bottomMargin,verticalAlignment");
          const tr = tf.textRange;
          tr.load("text");
          tr.font.load("name,size,bold,italic,color");
          tr.paragraphFormat.load("horizontalAlignment");
          item._tf = tf; item._tr = tr;
        }
        out.push(item);
      }
      await ctx.sync();
      for (const it of out) {
        if (it._tf && it._tf.hasText) {
          it.text = it._tr.text.replace(/\r/g, "\n").trim();
          it.font = { name: it._tr.font.name, size: it._tr.font.size, bold: it._tr.font.bold, italic: it._tr.font.italic, color: it._tr.font.color };
          it.align = it._tr.paragraphFormat.horizontalAlignment;
          it.vAlign = it._tf.verticalAlignment;
          it.margins = { left: it._tf.leftMargin, right: it._tf.rightMargin, top: it._tf.topMargin, bottom: it._tf.bottomMargin };
        }
        delete it._tf; delete it._tr;
      }
      state.selection = out;
    });
  } catch (e) {
    state.selection = [];
  }
  if (state.view === "direct") { await maybeReread(); return; }
  if (state.selection.length === 1 && state.selection[0].text) {
    state.previewText = state.selection[0].text.split("\n")[0];
    $("#preview-text").value = state.previewText;
    if (state.mode !== "whole") state.mode = "split";
  } else if (state.selection.length) {
    state.mode = "whole";
  }
  renderSelection(); replay();
}

// ---------------------------------------------------------------------
// [SECTION: OFFICE - APPLY]
// ---------------------------------------------------------------------
async function apply() {
  if (!state.inOffice) { status("Open this panel inside PowerPoint to apply.", "warn"); return; }
  if (!state.selection.length) { status("Select something on the slide first.", "warn"); return; }
  const preset = getPreset(state.presetId);
  $("#apply").disabled = true;
  status("Working…");
  try {
    await PowerPoint.run(async ctx => {
      const slides = ctx.presentation.getSelectedSlides();
      slides.load("items/id,items/index");
      const shapes = ctx.presentation.getSelectedShapes();
      shapes.load("items/id,items/name");
      await ctx.sync();
      const slide = slides.items[0];
      const stamp = Date.now().toString(36);

      const targets = shapes.items.map((sh, k) => {
        const sel = state.selection.find(s => s.id === sh.id) || {};
        const t = { tag: `kinetic_${stamp}_${k}`, origName: sh.name, mode: state.mode === "split" && sel.text ? "split" : "whole",
          font: sel.font, geom: sel.geom, align: sel.align, vAlign: sel.vAlign, margins: sel.margins };
        sh.name = t.tag;
        return t;
      });
      await ctx.sync();

      let exported;
      try {
        const res = slide.exportAsBase64();
        await ctx.sync();
        exported = res.value;
      } finally {
        shapes.items.forEach((sh, k) => { sh.name = targets[k].origName; });
        await ctx.sync();
      }

      const { b64, count } = await applyKinetic(exported, { targets, preset, trigger: state.trigger, settings: settings() }, measure);
      const backup = await restoreNamesOnly(exported, targets);

      ctx.presentation.insertSlidesFromBase64(b64, { formatting: "KeepSourceFormatting", targetSlideId: slide.id });
      await ctx.sync();
      slide.delete();
      await ctx.sync();

      const all = ctx.presentation.slides;
      all.load("items/id");
      await ctx.sync();
      const fresh = all.items[slide.index];
      ctx.presentation.setSelectedSlides([fresh.id]);
      await ctx.sync();

      state.undo = { slideId: fresh.id, backup };
      $("#undo").disabled = false;
      status(`Done. ${preset.name} added to ${count} ${count === 1 ? "piece" : "pieces"}. Shift+F5 to watch.`, "ok");
    });
  } catch (e) {
    console.error(e);
    status(e.message || String(e), "err");
  } finally {
    $("#apply").disabled = false;
    readSelection();
  }
}

// ---------------------------------------------------------------------
// [SECTION: OFFICE - UNDO]
// ---------------------------------------------------------------------
async function undo() {
  if (!state.undo) return;
  try {
    await PowerPoint.run(async ctx => {
      const cur = ctx.presentation.slides.getItem(state.undo.slideId);
      cur.load("index");
      await ctx.sync();
      ctx.presentation.insertSlidesFromBase64(state.undo.backup, { formatting: "KeepSourceFormatting", targetSlideId: state.undo.slideId });
      await ctx.sync();
      const idx = cur.index;
      cur.delete();
      await ctx.sync();
      const all = ctx.presentation.slides; all.load("items/id"); await ctx.sync();
      ctx.presentation.setSelectedSlides([all.items[idx].id]);
      await ctx.sync();
    });
    state.undo = null;
    $("#undo").disabled = true;
    status("Slide restored.", "ok");
  } catch (e) {
    status("Could not undo: " + (e.message || e), "err");
  }
}


// =====================================================================
// [SECTION: AUTO-DIRECT]  read whole slide -> roles -> choreography
// =====================================================================
const D = () => state.direct;
const secs = ms => (ms / 1000).toFixed(2) + " s";

// sample slide for preview mode (outside PowerPoint)
const DEMO = {
  info: { slideW: 960, slideH: 540, bg: "#121a2e", byName: {
    "Photo": { fill: "linear-gradient(135deg,#ff6b4a,#6f3cff 55%,#121a2e)" },
    "Card 1": { fill: "#c8ff3e", geom: "roundRect" }, "Card 2": { fill: "#ff6b4a", geom: "roundRect" }, "Card 3": { fill: "#6fc3ff", geom: "roundRect" } } },
  shapes: [
    { id: "d0", name: "Photo", type: "Image", geom: { left: 560, top: 0, width: 400, height: 540 } },
    { id: "d1", name: "Title 1", type: "TextBox", text: "KINETIC", font: { name: "Impact", size: 110, color: "#F5F2EA" }, align: "Left", vAlign: "Top", margins: { left: 7.2, right: 7.2, top: 3.6, bottom: 3.6 }, geom: { left: 48, top: 96, width: 500, height: 140 } },
    { id: "d2", name: "Subtitle 2", type: "TextBox", text: "MOTION FOR SLIDES", font: { name: "Segoe UI", size: 26, bold: true, color: "#C8FF3E" }, align: "Left", vAlign: "Top", margins: { left: 7.2, right: 7.2, top: 3.6, bottom: 3.6 }, geom: { left: 52, top: 238, width: 480, height: 44 } },
    { id: "d3", name: "Body 3", type: "TextBox", text: "Springs, masks and choreography,\nbuilt in one click.", font: { name: "Segoe UI", size: 16, color: "#B9C0CF" }, align: "Left", vAlign: "Top", margins: { left: 7.2, right: 7.2, top: 3.6, bottom: 3.6 }, geom: { left: 52, top: 292, width: 460, height: 56 } },
    { id: "d4", name: "Card 1", type: "GeometricShape", text: "Mask", font: { name: "Segoe UI", size: 15, bold: true, color: "#11140A" }, align: "Center", geom: { left: 56, top: 396, width: 140, height: 84 } },
    { id: "d5", name: "Card 2", type: "GeometricShape", text: "Echo", font: { name: "Segoe UI", size: 15, bold: true, color: "#11140A" }, align: "Center", geom: { left: 212, top: 396, width: 140, height: 84 } },
    { id: "d6", name: "Card 3", type: "GeometricShape", text: "Orbit", font: { name: "Segoe UI", size: 15, bold: true, color: "#11140A" }, align: "Center", geom: { left: 368, top: 396, width: 140, height: 84 } },
  ],
};

function directStatus(msg, kind = "") { const el = $("#status-direct"); el.textContent = msg; el.className = "status " + kind; }

function computeDirection() {
  const d = D();
  if (!d.info) return;
  d.analysis = analyse(d.shapes, { w: d.info.slideW, h: d.info.slideH });
  d.result = direct(d.analysis, { styleId: d.styleId, pace: d.pace, overlap: d.overlap, overrides: d.overrides, excluded: d.excluded,
    maskOk: !!d.info.bg, maskCheck: (g, mode) => maskFits(g, mode) });
}

// would a mask cover under this role hide another object behind it?
// mirrors maskBox() in pptx.js, using live geometry from PowerPoint
function maskFits(g, mode) {
  const d = D();
  const z = new Map(d.shapes.map((s, i) => [s.id, i]));
  let boxes;
  if (mode === "split") {
    const s = g.shapes[0], m = s.margins || { left: 7.2, right: 7.2 };
    const w = measure(s.text, s.font), innerL = s.geom.left + m.left, innerW = s.geom.width - m.left - m.right;
    const a = { Center: "c", Right: "r" }[s.align];
    const x = a === "c" ? innerL + (innerW - w) / 2 : a === "r" ? innerL + innerW - w : innerL;
    boxes = [{ x: x - s.font.size * 0.25, y: s.geom.top, w: w + s.font.size * 0.5, h: s.geom.height }];
  } else boxes = g.shapes.map(s => ({ x: s.geom.left, y: s.geom.top, w: s.geom.width, h: s.geom.height }));
  const x0 = Math.min(...boxes.map(b => b.x)), x1 = Math.max(...boxes.map(b => b.x + b.w));
  const y0 = Math.min(...boxes.map(b => b.y)), y1 = Math.max(...boxes.map(b => b.y + b.h));
  const h = (y1 - y0) * 1.35, pad = (y1 - y0) * 0.12;
  const cover = { x: x0 - pad, w: x1 - x0 + pad * 2, y: y1, h };     // the "below" cover (mask presets in styles rise from below)
  const top = Math.max(...g.shapes.map(s => z.get(s.id)));
  return !d.shapes.some(o => !g.shapes.includes(o) && z.get(o.id) < top &&
    Math.min(cover.x + cover.w, o.geom.left + o.geom.width) - Math.max(cover.x, o.geom.left) > 1 &&
    Math.min(cover.y + cover.h, o.geom.top + o.geom.height) - Math.max(cover.y, o.geom.top) > 1);
}

function renderDirect() {
  const d = D(), st = STYLES[d.styleId];
  $("#styles").innerHTML = Object.entries(STYLES).map(([id, s]) =>
    `<button class="style ${id === d.styleId ? "on" : ""}" data-style="${id}"><b>${s.name}</b><span>${s.blurb}</span></button>`).join("");
  $("#pace").value = Math.round((d.pace ?? st.pace) * 100);
  $("#pace-val").textContent = Math.round((d.pace ?? st.pace) * 100) + "%";
  $("#overlap").value = Math.round((d.overlap ?? st.overlap) * 100);
  $("#overlap-val").textContent = Math.round((d.overlap ?? st.overlap) * 100) + "%";
  document.querySelectorAll("[data-dstart]").forEach(b => b.classList.toggle("on", b.dataset.dstart === d.start));
  if (!d.result) { $("#roles").innerHTML = ""; $("#direct-summary").textContent = "Reading slide…"; return; }

  const live = d.result.groups.filter(g => !g.still);
  const counts = live.map(g => `${g.shapes.length > 1 ? g.shapes.length + " " : ""}${g.label.toLowerCase()}`);
  $("#direct-summary").innerHTML = live.length
    ? `Found <b>${counts.join(", ")}</b>. Whole slide plays in <b>${secs(d.result.total)}</b>.`
    : `Nothing to animate on this slide.`;

  $("#roles").innerHTML = d.result.groups.map(g => {
    const names = g.shapes.map(s => s.name).join(", ");
    if (g.still) return `<div class="role still"><div><div class="role-name">${g.label}</div><div class="role-objs">${escapeHtml(names)}</div></div></div>`;
    const opts = PRESETS.filter(p => p.cls === "entr" && !(g.mode !== "split" && (p.textOnly || p.id === "tracking")))
      .map(p => `<option value="${p.id}" ${p.id === g.presetId ? "selected" : ""}>${p.name}${p.tag ? " · " + p.tag : ""}</option>`).join("");
    const note = g.swapped ? `<div class="note">${getPreset(g.wantedId).name} needs ${g.swapReason}, so ${getPreset(g.presetId).name} is used.</div>` : "";
    return `<div class="role ${g.include ? "" : "off"}" data-role="${g.role}">
      <input type="checkbox" ${g.include ? "checked" : ""} data-inc="${g.role}" title="Include">
      <div><div class="role-name">${g.label}${g.mode === "split" ? ` <span class="role-objs">· ${g.pieces} letters</span>` : g.shapes.length > 1 ? ` <span class="role-objs">· ${g.shapes.length}</span>` : ""}</div>
        <div class="role-objs">${escapeHtml(names)}</div></div>
      <div class="role-time">${g.include ? secs(g.offset) : "off"}</div>
      <select data-pick="${g.role}">${opts}</select>${note}
    </div>`;
  }).join("");
}

function replayDirect() {
  const d = D();
  $("#preset-title").textContent = d.result ? `Auto-Direct · ${STYLES[d.styleId].name}` : "Auto-Direct";
  $("#entries").textContent = d.result ? `${d.result.groups.filter(g => g.include && !g.still).length} roles · ${secs(d.result.total)}` : "";
  if (!d.result || !d.info) { $("#stage").innerHTML = ""; return; }
  playDirect($("#stage"), { direction: d.result, info: d.info, shapes: d.shapes, timelineSvg: $("#timeline"),
    onTick: p => { $("#scrub").style.width = p * 100 + "%"; } });
}

function redirect() { computeDirection(); renderDirect(); replayDirect(); }

function setView(v) {
  state.view = v;
  document.querySelectorAll("[data-view]").forEach(b => b.classList.toggle("on", b.dataset.view === v));
  $("#direct-view").hidden = v !== "direct";
  $("#preset-view").hidden = v !== "presets";
  $("#preview-text").hidden = v === "direct";
  if (v === "direct") readSlide(); else { $("#stage").style.background = ""; replay(); }
}

// ---- read every shape on the current slide ----
async function readSlide() {
  const d = D();
  if (!state.inOffice) { d.shapes = DEMO.shapes; d.info = DEMO.info; redirect(); return; }
  $("#direct-summary").textContent = "Reading slide…";
  try {
    await PowerPoint.run(async ctx => {
      const slides = ctx.presentation.getSelectedSlides();
      slides.load("items/id");
      await ctx.sync();
      const slide = slides.items[0];
      if (!slide) throw new Error("Select a slide first.");
      d.slideId = slide.id;
      const shapes = slide.shapes;
      shapes.load("items/id,items/name,items/type,items/left,items/top,items/width,items/height");
      const exp = slide.exportAsBase64();
      await ctx.sync();
      const out = [];
      for (const sh of shapes.items) {
        const item = { id: sh.id, name: sh.name, type: sh.type, geom: { left: sh.left, top: sh.top, width: sh.width, height: sh.height } };
        if (["TextBox", "GeometricShape", "Placeholder"].includes(sh.type)) {
          const tf = sh.textFrame;
          tf.load("hasText,leftMargin,rightMargin,topMargin,bottomMargin,verticalAlignment");
          const tr = tf.textRange; tr.load("text"); tr.font.load("name,size,bold,italic,color"); tr.paragraphFormat.load("horizontalAlignment");
          item._tf = tf; item._tr = tr;
        }
        out.push(item);
      }
      await ctx.sync();
      for (const it of out) {
        if (it._tf && it._tf.hasText && it._tr.text.trim()) {
          it.text = it._tr.text.replace(/\r/g, "\n").replace(/\n+$/, "");
          it.font = { name: it._tr.font.name, size: it._tr.font.size, bold: it._tr.font.bold, italic: it._tr.font.italic, color: it._tr.font.color };
          it.align = it._tr.paragraphFormat.horizontalAlignment;
          it.vAlign = it._tf.verticalAlignment;
          it.margins = { left: it._tf.leftMargin, right: it._tf.rightMargin, top: it._tf.topMargin, bottom: it._tf.bottomMargin };
        }
        delete it._tf; delete it._tr;
      }
      d.shapes = out;
      d.info = await slideInfo(exp.value);
    });
    redirect();
  } catch (e) {
    console.error(e);
    $("#direct-summary").textContent = "Couldn't read this slide: " + (e.message || e);
  }
}

async function maybeReread() {
  try {
    let id = null;
    await PowerPoint.run(async ctx => { const s = ctx.presentation.getSelectedSlides(); s.load("items/id"); await ctx.sync(); id = s.items[0] && s.items[0].id; });
    if (id && id !== D().slideId) readSlide();
  } catch (e) { /* ignore */ }
}

// ---- apply the whole choreography ----
async function applyDirectNow() {
  if (!state.inOffice) { directStatus("Open this panel inside PowerPoint to apply.", "warn"); return; }
  const d = D();
  const live = (d.result?.groups || []).filter(g => g.include && !g.still);
  if (!live.length) { directStatus("Nothing selected to animate.", "warn"); return; }
  $("#apply-direct").disabled = true;
  directStatus("Directing…");
  try {
    await PowerPoint.run(async ctx => {
      const slide = ctx.presentation.slides.getItem(d.slideId);
      slide.load("id,index");
      const stamp = Date.now().toString(36);
      let k = 0;
      const groups = live.map(g => ({
        label: g.label, preset: getPreset(g.presetId), settings: g.settings, offset: g.offset,
        targets: g.shapes.map(s => ({ tag: `kinetic_${stamp}_${k++}`, origName: s.name, id: s.id,
          mode: g.mode === "split" ? "split" : "whole", font: s.font, geom: s.geom, align: s.align, vAlign: s.vAlign, margins: s.margins })),
      }));
      const all = groups.flatMap(g => g.targets);
      const handles = all.map(t => { const sh = slide.shapes.getItem(t.id); sh.name = t.tag; return sh; });
      await ctx.sync();
      let exported;
      try { const r = slide.exportAsBase64(); await ctx.sync(); exported = r.value; }
      finally { handles.forEach((sh, i) => { sh.name = all[i].origName; }); await ctx.sync(); }

      const res = await applyDirect(exported, groups, d.start, measure, p => resolvePreset(p.id, "split", false));
      const backup = await restoreNamesOnly(exported, all);
      ctx.presentation.insertSlidesFromBase64(res.b64, { formatting: "KeepSourceFormatting", targetSlideId: slide.id });
      await ctx.sync();
      slide.delete();
      await ctx.sync();
      const slides = ctx.presentation.slides; slides.load("items/id"); await ctx.sync();
      const fresh = slides.items[slide.index];
      ctx.presentation.setSelectedSlides([fresh.id]);
      await ctx.sync();
      d.slideId = fresh.id;
      d.undo = { slideId: fresh.id, backup };
      $("#undo-direct").disabled = false;
      directStatus(`Directed ${res.groups} roles (${res.count} pieces).${res.skipped.length ? ` Left alone, already animated: ${res.skipped.join(", ")}.` : ""}${res.notes.length ? " " + res.notes.join(" ") : ""} Shift+F5 to watch.`, "ok");
    });
  } catch (e) {
    console.error(e);
    directStatus(e.message || String(e), "err");
  } finally {
    $("#apply-direct").disabled = false;
  }
}

async function undoDirect() {
  const d = D();
  if (!d.undo) return;
  try {
    await PowerPoint.run(async ctx => {
      const cur = ctx.presentation.slides.getItem(d.undo.slideId);
      cur.load("index"); await ctx.sync();
      ctx.presentation.insertSlidesFromBase64(d.undo.backup, { formatting: "KeepSourceFormatting", targetSlideId: d.undo.slideId });
      await ctx.sync();
      const idx = cur.index; cur.delete(); await ctx.sync();
      const all = ctx.presentation.slides; all.load("items/id"); await ctx.sync();
      ctx.presentation.setSelectedSlides([all.items[idx].id]); await ctx.sync();
      d.slideId = all.items[idx].id;
    });
    d.undo = null; $("#undo-direct").disabled = true;
    directStatus("Slide restored.", "ok");
  } catch (e) { directStatus("Could not undo: " + (e.message || e), "err"); }
}

function wireDirect() {
  document.querySelectorAll("[data-view]").forEach(b => b.addEventListener("click", () => setView(b.dataset.view)));
  $("#styles").addEventListener("click", e => {
    const b = e.target.closest("[data-style]"); if (!b) return;
    const d = D(); d.styleId = b.dataset.style; d.pace = null; d.overlap = null; d.overrides = {};
    redirect();
  });
  $("#roles").addEventListener("change", e => {
    const d = D();
    if (e.target.dataset.inc) d.excluded[e.target.dataset.inc] = !e.target.checked;
    if (e.target.dataset.pick) d.overrides[e.target.dataset.pick] = e.target.value;
    redirect();
  });
  $("#pace").addEventListener("input", e => { D().pace = +e.target.value / 100; redirect(); });
  $("#overlap").addEventListener("input", e => { D().overlap = +e.target.value / 100; redirect(); });
  document.querySelectorAll("[data-dstart]").forEach(b => b.addEventListener("click", () => { D().start = b.dataset.dstart; renderDirect(); }));
  $("#read-slide").addEventListener("click", readSlide);
  $("#apply-direct").addEventListener("click", applyDirectNow);
  $("#undo-direct").addEventListener("click", undoDirect);
}

// ---------------------------------------------------------------------
// [SECTION: BOOT]
// ---------------------------------------------------------------------
function boot() {
  const p = getPreset(state.presetId);
  state.total = p.total; state.spread = p.spread; state.order = p.order;
  renderTabs(); renderPresets(); renderControls(); wire(); renderSelection(); replay();
}

if (window.Office && Office.onReady) {
  Office.onReady(info => {
    if (info.host === Office.HostType.PowerPoint) {
      if (!Office.context.requirements.isSetSupported("PowerPointApi", "1.8")) {
        boot();
        status("This PowerPoint is too old for Kinetic (needs PowerPointApi 1.8). Update Microsoft 365.", "err");
        return;
      }
      state.inOffice = true;
      boot();
      Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, () => readSelection());
      readSelection();
    } else boot();
  });
} else {
  boot();
}

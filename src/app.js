// =====================================================================
// KINETIC TASK PANE APP
// UI state, Office.js calls (read selection, export, reinsert, undo).
// Runs in "preview only" mode when opened outside PowerPoint.
// =====================================================================

import { PRESETS, CATEGORIES, ORDERS, getPreset } from "./engine.js";
import { applyKinetic, restoreNamesOnly } from "./pptx.js";
import { playPreview } from "./preview.js";

// ---------------------------------------------------------------------
// [SECTION: STATE]
// ---------------------------------------------------------------------
const state = {
  cat: "enter",
  presetId: "spring-rise",
  total: 1100,
  spread: 0.45,
  order: "lr",
  trigger: "click",
  mode: "split",            // split | whole
  selection: [],            // shapes from PowerPoint
  previewText: "KINETIC",
  inOffice: false,
  undo: null,               // { slideId, backupB64 }
};

const $ = s => document.querySelector(s);

// ---------------------------------------------------------------------
// [SECTION: TEXT MEASURE]  width in points, using real installed fonts
// ---------------------------------------------------------------------
const canvas = document.createElement("canvas");
const mctx = canvas.getContext("2d");
function measure(text, font) {
  mctx.font = `${font.italic ? "italic " : ""}${font.bold ? "bold " : ""}${font.size}px "${font.name}", sans-serif`;
  return mctx.measureText(text).width;
}

// ---------------------------------------------------------------------
// [SECTION: RENDER UI]
// ---------------------------------------------------------------------
function renderTabs() {
  $("#tabs").innerHTML = CATEGORIES.map(([id, label]) =>
    `<button class="tab ${state.cat === id ? "on" : ""}" data-cat="${id}">${label}</button>`).join("");
}
function renderPresets() {
  const list = PRESETS.filter(p => p.cat === state.cat);
  $("#presets").innerHTML = list.map(p => `
    <button class="card ${p.id === state.presetId ? "on" : ""}" data-id="${p.id}">
      <span class="card-name">${p.name}</span>
      <span class="card-desc">${p.desc}</span>
    </button>`).join("");
}
function renderControls() {
  $("#order").innerHTML = Object.entries(ORDERS).map(([k, v]) => `<option value="${k}" ${k === state.order ? "selected" : ""}>${v}</option>`).join("");
  $("#total").value = state.total;
  $("#total-val").textContent = (state.total / 1000).toFixed(1) + " s";
  $("#spread").value = Math.round(state.spread * 100);
  $("#spread-val").textContent = Math.round(state.spread * 100) + "%";
  document.querySelectorAll("[data-trigger]").forEach(b => b.classList.toggle("on", b.dataset.trigger === state.trigger));
  document.querySelectorAll("[data-mode]").forEach(b => b.classList.toggle("on", b.dataset.mode === state.mode));
}
function previewMode() {
  const p = getPreset(state.presetId);
  if (state.selection.length && state.mode === "whole") return "objects";
  if (p.cat === "object" && !state.selection.length) return "objects";
  return "text";
}
function replay() {
  const p = getPreset(state.presetId);
  playPreview($("#stage"), {
    preset: p,
    settings: { total: state.total, spread: state.spread, order: state.order },
    mode: previewMode(),
    text: state.previewText,
    onTick: (t, end) => { $("#scrub").style.width = (t / end) * 100 + "%"; },
  });
  $("#preset-title").textContent = p.name;
  $("#entries").textContent = entriesLabel();
}
function entriesLabel() {
  const n = state.mode === "split" && state.selection.length === 1 && state.selection[0].text
    ? Array.from(state.selection[0].text).filter(c => c.trim()).length
    : Math.max(state.selection.length, 1);
  return `${n} ${n === 1 ? "entry" : "entries"} · ${(state.total / 1000).toFixed(1)} s`;
}
function renderSelection() {
  const el = $("#selection");
  if (!state.inOffice) { el.innerHTML = `<b>Preview mode.</b> Open inside PowerPoint to apply.`; return; }
  if (!state.selection.length) { el.innerHTML = `Select a text box, picture or shape on the slide.`; return; }
  const s = state.selection;
  el.innerHTML = s.length === 1
    ? `<b>${escapeHtml(s[0].name)}</b>${s[0].text ? ` · “${escapeHtml(s[0].text.slice(0, 28))}”` : ""}`
    : `<b>${s.length} objects</b> selected`;
  const canSplit = s.length === 1 && s[0].text;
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
    const first = PRESETS.find(p => p.cat === state.cat);
    selectPreset(first.id);
    renderTabs();
  });
  $("#presets").addEventListener("click", e => {
    const b = e.target.closest("[data-id]"); if (b) selectPreset(b.dataset.id);
  });
  $("#order").addEventListener("change", e => { state.order = e.target.value; replay(); });
  $("#total").addEventListener("input", e => { state.total = +e.target.value; renderControls(); replay(); });
  $("#spread").addEventListener("input", e => { state.spread = +e.target.value / 100; renderControls(); replay(); });
  document.querySelectorAll("[data-trigger]").forEach(b => b.addEventListener("click", () => { state.trigger = b.dataset.trigger; renderControls(); }));
  document.querySelectorAll("[data-mode]").forEach(b => b.addEventListener("click", () => { if (b.disabled) return; state.mode = b.dataset.mode; renderControls(); replay(); }));
  $("#replay").addEventListener("click", replay);
  $("#apply").addEventListener("click", apply);
  $("#undo").addEventListener("click", undo);
  $("#preview-text").addEventListener("input", e => { state.previewText = e.target.value || "KINETIC"; replay(); });
}

function selectPreset(id) {
  const p = getPreset(id);
  state.presetId = id;
  // each preset comes with its own tuned timing
  state.total = p.total; state.spread = p.spread; state.order = p.order;
  renderPresets(); renderControls(); replay();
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
// export slide -> add animation XML -> insert new slide -> delete old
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

      // tag shapes so we can find them in the XML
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

      const { b64, count } = await applyKinetic(exported, {
        targets, preset, trigger: state.trigger,
        settings: { total: state.total, spread: state.spread, order: state.order },
      }, measure);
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
      status(`Done. ${preset.name} added as ${count} ${count === 1 ? "entry" : "entries"}. Press Shift+F5 to watch.`, "ok");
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
// [SECTION: OFFICE - UNDO]  puts back the slide exactly as before Apply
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

// ---------------------------------------------------------------------
// [SECTION: BOOT]
// ---------------------------------------------------------------------
function boot() {
  renderTabs(); renderPresets(); renderControls(); wire(); renderSelection(); replay();
  window.addEventListener("resize", replay);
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

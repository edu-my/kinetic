// =====================================================================
// KINETIC LIVE PREVIEW  v0.3
// One animation core used two ways:
//   playPreview  - one preset on sample text / blocks
//   playDirect   - the real slide (text, pictures, fills) with the
//                  whole Auto-Direct choreography
// Same plan/state math as the slide compiler.
// =====================================================================

import { buildContexts, stateAt, clamp, seg, scrambleChars, getPreset } from "./engine.js";

let raf = 0;
const SVGNS = "http://www.w3.org/2000/svg";
const svgEl = (svg, tag, attrs) => { const e = document.createElementNS(SVGNS, tag); for (const k in attrs) e.setAttribute(k, attrs[k]); svg.appendChild(e); return e; };

// ---------------------------------------------------------------------
// [SECTION: ITEM BUILDERS]
// ---------------------------------------------------------------------
// letters laid out inside a box (stage px). font: {name,size(px),bold,italic,color}
function letterItems(stage, text, box, font, align, preset) {
  const css = `font-family:"${font.name}",Impact,sans-serif;font-size:${font.size}px;font-weight:${font.bold ? 700 : 400};font-style:${font.italic ? "italic" : "normal"};color:${font.color || "#f5f2ea"}`;
  const probe = document.createElement("span");
  probe.className = "pv-letter";
  probe.style.cssText = css + ";position:absolute;visibility:hidden";
  stage.appendChild(probe);
  const w = t => { probe.textContent = t; return probe.offsetWidth; };
  const chars = Array.from(text);
  const total = w(text);
  const left = align === "ctr" ? box.x + (box.w - total) / 2 : align === "r" ? box.x + box.w - total : box.x;
  const lineH = font.size * 1.15;
  const top = box.anchor === "ctr" ? box.y + (box.h - lineH) / 2 : box.anchor === "b" ? box.y + box.h - lineH : box.y;
  const items = [];
  chars.forEach((ch, k) => {
    if (!ch.trim()) return;
    const x = left + w(text.slice(0, k)), cw = w(ch);
    const make = (cls, opacity) => {
      const el = document.createElement("span");
      el.className = "pv-item pv-letter " + cls;
      el.style.cssText = css + `;left:${x}px;top:${top}px;width:${cw}px`;
      el.textContent = ch;
      if (opacity != null) el.style.opacity = opacity;
      stage.appendChild(el);
      return el;
    };
    const idx = items.length;
    const trails = preset.echo ? preset.echo.alpha.map((a, j) => ({ el: make("pv-trail", a / 100), lag: preset.echo.lagMs * (j + 1) })) : [];
    const el = make("");
    items.push({ el, ch, trails, ghosts: preset.scramble ? scrambleChars(idx, ch, preset.scramble.ghosts) : null, box: { x, y: top, w: cw, h: lineH } });
  });
  probe.remove();
  if (preset.mask && items.length) {
    const line = document.createElement("div");
    line.className = "pv-maskline";
    line.style.top = (preset.mask === "above" ? top : top + lineH) + "px";
    line.style.left = Math.min(...items.map(i => i.box.x)) + "px";
    line.style.width = (Math.max(...items.map(i => i.box.x + i.box.w)) - Math.min(...items.map(i => i.box.x))) + "px";
    stage.appendChild(line);
  }
  return items;
}

function blockItem(stage, box, opts = {}) {
  const el = document.createElement("div");
  el.className = "pv-item pv-block " + (opts.cls || "");
  Object.assign(el.style, { left: box.x + "px", top: box.y + "px", width: box.w + "px", height: box.h + "px" });
  if (opts.image) { el.style.backgroundImage = `url("${opts.image}")`; el.classList.add("pv-img"); }
  else if (opts.fill) el.style.background = opts.fill;
  if (opts.round) el.style.borderRadius = opts.round;
  if (opts.text) {
    el.textContent = opts.text;
    Object.assign(el.style, { fontFamily: `"${opts.font.name}", sans-serif`, fontSize: opts.font.size + "px", fontWeight: opts.font.bold ? 700 : 400, color: opts.font.color || "#f5f2ea", textAlign: opts.align === "ctr" ? "center" : opts.align === "r" ? "right" : "left" });
    el.classList.add("pv-textblock");
    if (opts.fill || opts.image) {        // shapes centre their text like PowerPoint does
      Object.assign(el.style, { display: "flex", alignItems: "center", justifyContent: opts.align === "l" ? "flex-start" : opts.align === "r" ? "flex-end" : "center" });
    }
  }
  stage.appendChild(el);
  return { el, box };
}

// ---------------------------------------------------------------------
// [SECTION: TIMELINE + CURVE]
// rows: [{ start, dur, cls, label }]
// ---------------------------------------------------------------------
function drawTimeline(svg, rows, end, labelled) {
  svg.innerHTML = "";
  const W = svg.clientWidth || 300;
  const shown = rows.slice(0, 14);
  const rowH = labelled ? 12 : Math.max(3, Math.min(7, 54 / shown.length)), gap = labelled ? 5 : 2;
  const labW = labelled ? 92 : 0;
  const H = shown.length * (rowH + gap) + 4;
  svg.setAttribute("viewBox", `0 0 ${W} ${H}`);
  svg.style.height = H + "px";
  const X = t => labW + (t / end) * (W - labW - 2);
  shown.forEach((r, k) => {
    const y = 2 + k * (rowH + gap);
    if (labelled) { const t = svgEl(svg, "text", { x: 0, y: y + rowH - 2, class: "tl-label" }); t.textContent = r.label; }
    svgEl(svg, "rect", { x: X(r.start), y, width: Math.max(2, X(r.start + r.dur) - X(r.start)), height: rowH, rx: Math.min(rowH / 2, 4), class: "tl-bar tl-" + r.cls });
  });
  const head = svgEl(svg, "line", { y1: 0, y2: H, class: "tl-head" });
  return p => { head.setAttribute("x1", X(p * end)); head.setAttribute("x2", X(p * end)); };
}

export function drawCurve(svg, preset, ctx) {
  svg.innerHTML = "";
  const W = svg.clientWidth || 300, H = svg.clientHeight || 90, pad = 8;
  svg.setAttribute("viewBox", `0 0 ${W} ${H}`);
  const N = 90, S = [];
  for (let k = 0; k <= N; k++) S.push(stateAt(preset, k / N, ctx));
  const ch = { x: S.map(s => s.x), y: S.map(s => s.y), sx: S.map(s => s.sx - 1), sy: S.map(s => s.sy - 1), r: S.map(s => s.r / 360) };
  let best = "y", range = -1;
  for (const [k, v] of Object.entries(ch)) { const rg = Math.max(...v) - Math.min(...v); if (rg > range) { range = rg; best = k; } }
  const v = ch[best];
  const ref = Math.abs(v[0]) > 1e-6 ? v[0] : (Math.max(...v.map(Math.abs)) || 1);
  const norm = v.map(a => a / ref);
  const lo = Math.min(0, ...norm), hi = Math.max(1, ...norm);
  const X = k => pad + (k / N) * (W - pad * 2);
  const Y = n => pad + (1 - (n - lo) / (hi - lo)) * (H - pad * 2);
  svgEl(svg, "line", { x1: pad, x2: W - pad, y1: Y(0), y2: Y(0), class: "cv-rest" });
  svgEl(svg, "line", { x1: pad, x2: W - pad, y1: Y(1), y2: Y(1), class: "cv-start" });
  const d = norm.map((n, k) => `${k ? "L" : "M"}${X(k).toFixed(1)},${Y(n).toFixed(1)}`).join("");
  svgEl(svg, "path", { d: `${d}L${X(N)},${Y(0)}L${X(0)},${Y(0)}Z`, class: "cv-fill" });
  svgEl(svg, "path", { d, class: "cv-line" });
  const dot = svgEl(svg, "circle", { r: 3.5, class: "cv-dot", cx: X(0), cy: Y(norm[0]) });
  const label = svgEl(svg, "text", { x: W - pad, y: H - 4, class: "cv-label", "text-anchor": "end" });
  label.textContent = { x: "position x", y: "position y", sx: "scale x", sy: "scale y", r: "rotation" }[best];
  return u => { const k = Math.round(clamp(u) * N); dot.setAttribute("cx", X(k)); dot.setAttribute("cy", Y(norm[k])); };
}

// ---------------------------------------------------------------------
// [SECTION: ANIMATION CORE]
// entries: [{ item, preset, ctx, offset }]
// ---------------------------------------------------------------------
function animate(stage, entries, { end, onFrame }) {
  cancelAnimationFrame(raf);
  const W = stage.clientWidth, H = stage.clientHeight, hold = 1000;
  const t0 = performance.now();

  const frame = now => {
    const t = (now - t0) % (end + hold);
    for (const { item: it, preset, ctx: q, offset } of entries) {
      const local = t - offset - q.delay;
      const u = clamp(local / q.d);
      const s = stateAt(preset, u, q);
      let visible = s.vis;
      if (preset.cls === "entr" && (local < 0 || u < (preset.showAt || 0))) visible = false;
      if (preset.cls === "exit" && local >= q.d) visible = false;

      let opacity = 1, clip = "none";
      if (preset.mask) {
        const ty = s.y * H / Math.max(s.sy, 0.01);
        clip = preset.mask === "below" ? `inset(-60% -50% ${Math.max(0, ty)}px -50%)` : `inset(${Math.max(0, -ty)}px -50% -60% -50%)`;
      }
      for (const f of preset.filters || []) {
        const fp = seg(u, f.u0, f.u1), shown = f.dir === "in" ? fp : 1 - fp;
        if (f.type === "fade") opacity *= shown;
        if (f.type === "wipe") { const hide = (1 - shown) * 100; clip = f.from === "right" ? `inset(0 0 0 ${hide}%)` : `inset(0 ${hide}% 0 0)`; }
      }
      if (it.ghosts) {
        const ra = preset.scramble.revealAt;
        if (local >= 0 && u < ra) { it.el.textContent = it.ghosts[Math.min(it.ghosts.length - 1, Math.floor((u / ra) * it.ghosts.length))]; it.el.classList.add("pv-decoy"); visible = true; }
        else { it.el.textContent = it.ch; it.el.classList.remove("pv-decoy"); }
      }
      const st = it.el.style;
      st.visibility = visible ? "visible" : "hidden";
      st.opacity = opacity;
      st.clipPath = clip;
      st.transformOrigin = preset.anchor === "bottom" ? "50% 100%" : "50% 50%";
      st.transform = `translate(${s.x * W}px, ${s.y * H}px) rotate(${s.r}deg) scale(${s.sx}, ${s.sy})`;
      for (const tr of it.trails || []) {
        const lt = local - tr.lag, tu = clamp(lt / q.d), ts = stateAt(preset, tu, q);
        tr.el.style.visibility = lt >= 0 && tu < preset.echo.hideAt ? "visible" : "hidden";
        tr.el.style.transform = `translate(${ts.x * W}px, ${ts.y * H}px) rotate(${ts.r}deg) scale(${ts.sx}, ${ts.sy})`;
      }
    }
    if (onFrame) onFrame(Math.min(t, end), end);
    raf = requestAnimationFrame(frame);
  };
  raf = requestAnimationFrame(frame);
}
export function stopPreview() { cancelAnimationFrame(raf); }

const targetsFrom = (items, W, H) => items.map(it => ({
  area: it.box.w * it.box.h, wFrac: it.box.w / W, hFrac: it.box.h / H,
  cxAbs: (it.box.x + it.box.w / 2) / W, cyAbs: (it.box.y + it.box.h / 2) / H,
}));

// ---------------------------------------------------------------------
// [SECTION: SINGLE PRESET PREVIEW]
// ---------------------------------------------------------------------
export function playPreview(stage, { preset, settings, mode, text, timelineSvg, curveSvg, onTick }) {
  stage.innerHTML = "";
  stage.style.aspectRatio = "16 / 9";
  stage.style.background = "";
  const W = stage.clientWidth, H = stage.clientHeight;
  let items;
  if (mode === "objects") {
    items = [
      { x: 0.12, y: 0.40, w: 0.22, h: 0.30, c: "var(--pv-b1)" },
      { x: 0.36, y: 0.28, w: 0.34, h: 0.46, c: "var(--pv-b2)" },
      { x: 0.74, y: 0.48, w: 0.16, h: 0.22, c: "var(--pv-b3)" },
    ].map(b => blockItem(stage, { x: b.x * W, y: b.y * H, w: b.w * W, h: b.h * H }, { fill: b.c, round: "6px" }));
  } else {
    const str = text || "KINETIC";
    const probe = document.createElement("span");
    probe.className = "pv-letter"; probe.style.cssText = `position:absolute;visibility:hidden;font-family:Impact,sans-serif;font-size:${H * 0.36}px`;
    probe.textContent = str; stage.appendChild(probe);
    const size = Math.min(H * 0.36, H * 0.36 * (W * 0.84) / probe.offsetWidth);
    probe.remove();
    items = letterItems(stage, str, { x: 0, y: 0, w: W, h: H, anchor: "ctr" }, { name: "Impact", size, color: "#f5f2ea" }, "ctr", preset);
  }
  if (!items.length) return;
  const ctxs = buildContexts(preset, targetsFrom(items, W, H), settings);
  const end = Math.max(...ctxs.map(q => q.delay + q.d + (preset.echo ? preset.echo.lagMs * preset.echo.copies : 0)));
  const head = timelineSvg ? drawTimeline(timelineSvg, ctxs.map(c => ({ start: c.delay, dur: c.d, cls: preset.cls })), end, false) : null;
  const mid = Math.floor((items.length - 1) / 2);
  const dot = curveSvg ? drawCurve(curveSvg, preset, ctxs[mid]) : null;
  animate(stage, items.map((item, i) => ({ item, preset, ctx: ctxs[i], offset: 0 })), {
    end,
    onFrame: (t, e) => { if (head) head(t / e); if (dot) dot((t - ctxs[mid].delay) / ctxs[mid].d); if (onTick) onTick(t / e); },
  });
}

// ---------------------------------------------------------------------
// [SECTION: WHOLE-SLIDE PREVIEW]
// direction: result of director.direct(); info: { slideW, slideH, bg,
// byName }; still shapes (background, excluded) are drawn without motion
// ---------------------------------------------------------------------
const ALIGN = { Left: "l", Center: "ctr", Right: "r" };
const VALIGN = { Top: "t", Middle: "ctr", Bottom: "b", TopCentered: "t", MiddleCentered: "ctr", BottomCentered: "b" };

export function playDirect(stage, { direction, info, shapes, timelineSvg, onTick }) {
  stage.innerHTML = "";
  stage.style.aspectRatio = `${info.slideW} / ${info.slideH}`;
  stage.style.background = info.bg || "#ffffff";
  const W = stage.clientWidth, H = stage.clientHeight, k = W / info.slideW;
  const px = g => ({ x: g.left * k, y: g.top * k, w: g.width * k, h: g.height * k });
  const meta = s => (info.byName || {})[s.name] || {};

  // z-order: follow the slide's own order so overlaps look right
  const order = new Map(shapes.map((s, i) => [s.id, i]));
  const drawStill = s => {
    const m = meta(s), box = px(s.geom);
    const it = s.text && !m.fill
      ? blockItem(stage, box, { text: s.text, font: { ...s.font, size: (s.font?.size || 18) * k }, align: ALIGN[s.align] || "l" })
      : blockItem(stage, box, { image: m.image, fill: m.fill || (s.type === "Image" ? "#8892a6" : "#3a4152"), round: m.geom === "roundRect" ? "8px" : "",
          text: s.text, font: s.text ? { ...s.font, size: (s.font?.size || 18) * k } : null, align: ALIGN[s.align] || "ctr" });
    it.el.style.zIndex = (order.get(s.id) ?? 0) + 1;
    return it;
  };
  const live = direction.groups.filter(g => g.include && !g.still);
  const stillShapes = direction.groups.filter(g => !g.include || g.still).flatMap(g => g.shapes);
  [...stillShapes].sort((a, b) => order.get(a.id) - order.get(b.id)).forEach(drawStill);

  const entries = [], rows = [];
  for (const g of live) {
    const preset = getPreset(g.presetId);
    let items = [];
    if (g.mode === "split") {
      const s = g.shapes[0], m = s.margins || { left: 7.2, right: 7.2, top: 3.6, bottom: 3.6 };
      const box = { x: (s.geom.left + m.left) * k, y: (s.geom.top + m.top) * k, w: (s.geom.width - m.left - m.right) * k, h: (s.geom.height - m.top - m.bottom) * k, anchor: VALIGN[s.vAlign] || "t" };
      items = letterItems(stage, s.text, box, { ...s.font, size: (s.font?.size || 40) * k }, ALIGN[s.align] || "l", preset);
      const z = order.get(s.id) + 1;
      items.forEach(it => { it.el.style.zIndex = z; (it.trails || []).forEach(t => (t.el.style.zIndex = z)); });
    } else {
      items = g.shapes.map(drawStill);          // reading order = stagger order
    }
    if (!items.length) continue;
    const ctxs = buildContexts(preset, targetsFrom(items, W, H), g.settings);
    items.forEach((item, i) => entries.push({ item, preset, ctx: ctxs[i], offset: g.offset }));
    rows.push({ start: g.offset, dur: g.dur, cls: preset.cls, label: g.label });
  }
  const end = Math.max(1, ...rows.map(r => r.start + r.dur));
  const head = timelineSvg ? drawTimeline(timelineSvg, rows, end, true) : null;
  animate(stage, entries, { end, onFrame: (t, e) => { if (head) head(t / e); if (onTick) onTick(t / e); } });
}

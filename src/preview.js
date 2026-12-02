// =====================================================================
// KINETIC LIVE PREVIEW
// Plays a preset inside the task pane using the exact same plan() and
// state() as the slide compiler, so what you see is what you get.
// =====================================================================

import { plan, stateAt, rankDepth, clamp, seg } from "./engine.js";

let raf = 0;

// [SECTION: BUILD ITEMS]  letters for text presets, blocks for objects
function buildItems(stage, mode, text) {
  stage.querySelectorAll(".pv-item").forEach(n => n.remove());
  const W = stage.clientWidth, H = stage.clientHeight;
  const items = [];

  if (mode === "objects") {
    const blocks = [
      { w: 0.22, h: 0.30, x: 0.12, y: 0.38, c: "var(--pv-b1)" },
      { w: 0.34, h: 0.46, x: 0.36, y: 0.26, c: "var(--pv-b2)" },
      { w: 0.16, h: 0.22, x: 0.74, y: 0.46, c: "var(--pv-b3)" },
    ];
    for (const b of blocks) {
      const el = document.createElement("div");
      el.className = "pv-item pv-block";
      Object.assign(el.style, { left: b.x * W + "px", top: b.y * H + "px", width: b.w * W + "px", height: b.h * H + "px", background: b.c });
      stage.appendChild(el);
      items.push({ el, area: b.w * b.h });
    }
    return items;
  }

  const chars = Array.from(text || "KINETIC").filter(c => c.trim());
  const probe = document.createElement("span");
  probe.className = "pv-item pv-letter";
  probe.textContent = (text || "KINETIC");
  probe.style.visibility = "hidden";
  stage.appendChild(probe);
  let size = H * 0.34;
  probe.style.fontSize = size + "px";
  const fit = (W * 0.84) / probe.offsetWidth;
  if (fit < 1) size *= fit;
  probe.remove();

  // lay letters out on one baseline
  const row = [];
  let x = 0;
  for (const ch of Array.from(text || "KINETIC")) {
    const el = document.createElement("span");
    el.className = "pv-item pv-letter";
    el.textContent = ch;
    el.style.fontSize = size + "px";
    stage.appendChild(el);
    const w = el.offsetWidth;
    if (ch.trim()) row.push({ el, x, w });
    else el.remove();
    x += w;
  }
  const left = (W - x) / 2, top = (H - size * 1.15) / 2;
  for (const r of row) {
    r.el.style.left = left + r.x + "px";
    r.el.style.top = top + "px";
    items.push({ el: r.el, area: r.w * size });
  }
  return items;
}

// [SECTION: PLAY LOOP]
export function playPreview(stage, { preset, settings, mode, text, onTick }) {
  cancelAnimationFrame(raf);
  const items = buildItems(stage, mode, text);
  if (!items.length) return;
  const W = stage.clientWidth, H = stage.clientHeight;
  const p = plan(preset, items.length, settings);
  const depths = rankDepth(items);
  const end = Math.max(...p.map(q => q.delay + q.d));
  const hold = 900;
  const t0 = performance.now();

  const frame = now => {
    const t = (now - t0) % (end + hold);
    items.forEach((it, i) => {
      const q = p[i];
      const local = t - q.delay;
      const u = clamp(local / q.d);
      const ctx = { ...q, n: items.length, total: settings.total, depth: depths[i] };
      const s = stateAt(preset, u, ctx);

      let visible = s.vis;
      if (preset.cls === "entr" && local < 0) visible = false;
      if (preset.cls === "exit" && local >= q.d) visible = false;

      let opacity = 1, clip = "none";
      for (const f of preset.filters || []) {
        const fp = seg(u, f.u0, f.u1);
        const shown = f.dir === "in" ? fp : 1 - fp;
        if (f.type === "fade") opacity *= shown;
        if (f.type === "wipe") {
          const hide = (1 - shown) * 100;
          clip = f.from === "right" ? `inset(0 0 0 ${hide}%)` : `inset(0 ${hide}% 0 0)`;
        }
      }
      const st = it.el.style;
      st.visibility = visible ? "visible" : "hidden";
      st.opacity = opacity;
      st.clipPath = clip;
      st.transformOrigin = preset.anchor === "bottom" ? "50% 100%" : "50% 50%";
      st.transform = `translate(${s.x * W}px, ${s.y * H}px) rotate(${s.r}deg) scale(${s.sx}, ${s.sy})`;
    });
    if (onTick) onTick(Math.min(t, end), end);
    raf = requestAnimationFrame(frame);
  };
  raf = requestAnimationFrame(frame);
}

export function stopPreview() { cancelAnimationFrame(raf); }

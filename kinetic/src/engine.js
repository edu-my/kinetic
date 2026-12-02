// =====================================================================
// KINETIC ENGINE
// Pure motion logic: curves, presets, stagger, and the compiler that
// turns a preset into PowerPoint animation XML (one entry per object).
// No Office or DOM code in this file.
// =====================================================================

// ---------------------------------------------------------------------
// [SECTION: CURVES]
// ---------------------------------------------------------------------
export const clamp = (v, a = 0, b = 1) => Math.min(b, Math.max(a, v));
export const seg = (u, a, b) => clamp((u - a) / (b - a));          // local 0..1 inside [a,b]
export const lerp = (a, b, t) => a + (b - a) * t;

const rawSpring = (t, z, w) => {
  const wd = w * Math.sqrt(1 - z * z);
  return 1 - Math.exp(-z * w * t) * (Math.cos(wd * t) + (z * w / wd) * Math.sin(wd * t));
};
// damped spring 0 -> 1 with overshoot, corrected so it lands exactly on 1
export function spring(t, z = 0.32, w = 11) {
  t = clamp(t);
  return rawSpring(t, z, w) + (1 - rawSpring(1, z, w)) * t;
}
export function bounce(t) {
  const n = 7.5625, d = 2.75; t = clamp(t);
  if (t < 1 / d) return n * t * t;
  if (t < 2 / d) { t -= 1.5 / d; return n * t * t + 0.75; }
  if (t < 2.5 / d) { t -= 2.25 / d; return n * t * t + 0.9375; }
  t -= 2.625 / d; return n * t * t + 0.984375;
}
export const easeOutCubic = t => 1 - Math.pow(1 - clamp(t), 3);
export const easeInCubic = t => Math.pow(clamp(t), 3);
export const easeOutQuint = t => 1 - Math.pow(1 - clamp(t), 5);
export const easeInOutSine = t => -(Math.cos(Math.PI * clamp(t)) - 1) / 2;
export const easeOutBack = (t, s = 1.7) => { t = clamp(t) - 1; return t * t * ((s + 1) * t + s) + 1; };

// piecewise-linear lookup: keys = [[u, value], ...]
export function keyed(u, keys) {
  if (u <= keys[0][0]) return keys[0][1];
  for (let k = 1; k < keys.length; k++) {
    if (u <= keys[k][0]) {
      const [u0, v0] = keys[k - 1], [u1, v1] = keys[k];
      return lerp(v0, v1, (u - u0) / (u1 - u0));
    }
  }
  return keys[keys.length - 1][1];
}

// deterministic random per target, so preview and slide match
export function seeded(seed) {
  let a = seed >>> 0;
  return () => {
    a |= 0; a = (a + 0x6D2B79F5) | 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

// ---------------------------------------------------------------------
// [SECTION: STAGGER ORDERS]  returns 0..1 start position per target
// ---------------------------------------------------------------------
export const ORDERS = {
  lr: "Left to right",
  rl: "Right to left",
  center: "Ripple from centre",
  edges: "Close in from edges",
  random: "Random",
  drumroll: "Drumroll (accelerating)",
};

export function orderPositions(n, mode, seed = 7) {
  if (n <= 1) return [0];
  const c = (n - 1) / 2;
  switch (mode) {
    case "rl": return [...Array(n)].map((_, i) => (n - 1 - i) / (n - 1));
    case "center": return [...Array(n)].map((_, i) => Math.abs(i - c) / c);
    case "edges": return [...Array(n)].map((_, i) => 1 - Math.abs(i - c) / c);
    case "random": {
      const r = seeded(seed), idx = [...Array(n).keys()];
      for (let i = n - 1; i > 0; i--) { const j = Math.floor(r() * (i + 1)); [idx[i], idx[j]] = [idx[j], idx[i]]; }
      return [...Array(n)].map((_, i) => idx.indexOf(i) / (n - 1));
    }
    case "drumroll": return [...Array(n)].map((_, i) => Math.pow(i / (n - 1), 0.65));
    default: return [...Array(n)].map((_, i) => i / (n - 1));
  }
}

// ---------------------------------------------------------------------
// [SECTION: PRESETS]
// state(u, c) returns any of {x, y, sx, sy, r, vis}
//   x, y : offset as a fraction of slide width / height
//   sx,sy: scale multipliers     r: degrees     vis: false hides it
// c = { i, n, rnd(), d (ms, this object's duration), base (ms, motion
//       duration), delay (ms), total (ms), depth (0 far .. 1 near) }
// filters: [{ type: 'fade'|'wipe', dir: 'in'|'out', u0, u1, from }]
// anchor 'bottom' keeps the object's feet planted when it squashes.
// syncEnd: every object's entry runs to the shared end time, which
//          lets a preset play unison beats after the stagger.
// ---------------------------------------------------------------------
const fadeIn = (u1 = 0.2) => [{ type: "fade", dir: "in", u0: 0, u1 }];

export const PRESETS = [
  // ===== TEXT ENTRANCES ==============================================
  {
    id: "spring-rise", name: "Spring Rise", cat: "enter", cls: "entr",
    desc: "Rises with a real spring, overshoots and settles.",
    total: 1100, spread: 0.45, order: "lr",
    filters: fadeIn(0.22),
    state: u => ({ y: 0.12 * (1 - spring(u)) }),
  },
  {
    id: "elastic-pop", name: "Elastic Pop", cat: "enter", cls: "entr",
    desc: "Scales 0 to 120 to 95 to 100%. Bouncy and bright.",
    total: 1100, spread: 0.4, order: "center",
    state: u => { const s = Math.max(spring(u, 0.28, 13), 0); return { sx: s, sy: s }; },
  },
  {
    id: "gravity", name: "Gravity Bounce", cat: "enter", cls: "entr",
    desc: "Falls from above and bounces three times.",
    total: 1500, spread: 0.45, order: "drumroll",
    state: u => ({ y: -0.55 * (1 - bounce(u)) }),
  },
  {
    id: "pendulum", name: "Pendulum", cat: "enter", cls: "entr",
    desc: "Swings in from a tilt like a hanging sign.",
    total: 1500, spread: 0.4, order: "lr",
    filters: fadeIn(0.15),
    state: u => ({ r: -65 * (1 - spring(u, 0.22, 12)), y: -0.05 * (1 - spring(u)) }),
  },
  {
    id: "scatter", name: "Scatter Assemble", cat: "enter", cls: "entr",
    desc: "Starts scattered and spun, springs into place.",
    total: 1500, spread: 0.3, order: "random",
    filters: fadeIn(0.25),
    state: (u, c) => {
      const r = seeded(c.i * 97 + 13);
      const dx = (r() - 0.5) * 0.9, dy = (r() - 0.5) * 0.76, dr = (r() - 0.5) * 400;
      const s = spring(u, 0.42, 9);
      return { x: dx * (1 - s), y: dy * (1 - s), r: dr * (1 - s) };
    },
  },
  {
    id: "squash", name: "Squash & Stretch", cat: "enter", cls: "entr", anchor: "bottom",
    desc: "Cartoon drop: stretches falling, squashes on impact.",
    total: 1300, spread: 0.5, order: "lr",
    state: u => {
      if (u < 0.4) { const f = u / 0.4; return { y: -0.55 * (1 - f * f), sx: 0.85, sy: 1.2 }; }
      const k = [[0.4, 0, 0.9, 1.15], [0.5, 0, 1.35, 0.62], [0.62, -0.05, 0.88, 1.15],
                 [0.75, 0, 1.12, 0.88], [0.87, 0, 0.97, 1.03], [1, 0, 1, 1]];
      return {
        y: keyed(u, k.map(e => [e[0], e[1]])),
        sx: keyed(u, k.map(e => [e[0], e[2]])),
        sy: keyed(u, k.map(e => [e[0], e[3]])),
      };
    },
  },
  {
    id: "snap-up", name: "Snap Up", cat: "enter", cls: "entr", anchor: "bottom",
    desc: "Shoots up from below, stretched, then snaps tight.",
    total: 900, spread: 0.45, order: "lr",
    filters: fadeIn(0.15),
    state: u => ({
      y: 0.14 * (1 - easeOutBack(seg(u, 0, 0.7), 2.2)),
      sy: 1 + 0.4 * (1 - easeOutCubic(seg(u, 0, 0.55))),
      sx: 1 - 0.12 * (1 - easeOutCubic(seg(u, 0, 0.55))),
    }),
  },
  {
    id: "stamp", name: "Stamp", cat: "enter", cls: "entr", anchor: "bottom",
    desc: "Slams down from big to normal with a little tilt.",
    total: 1000, spread: 0.5, order: "random",
    filters: fadeIn(0.18),
    state: (u, c) => {
      const r = seeded(c.i * 31 + 5);
      const e = easeInCubic(seg(u, 0, 0.4));
      const hit = Math.sin(Math.PI * seg(u, 0.4, 0.75));
      const s = 1.8 - 0.8 * e;
      return { sx: s * (1 + 0.1 * hit), sy: s * (1 - 0.14 * hit), r: (r() - 0.5) * 28 * (1 - easeOutCubic(seg(u, 0, 0.6))) };
    },
  },
  {
    id: "glitch", name: "Glitch In", cat: "enter", cls: "entr",
    desc: "Flickers and jitters sideways, then locks in.",
    total: 800, spread: 0.35, order: "random",
    state: (u, c) => {
      const step = Math.floor(u * 14);
      const r = seeded(c.i * 131 + step);
      const on = (u < 0.08) || (u >= 0.15 && u < 0.26) || (u >= 0.33 && u < 0.45) || u >= 0.5;
      return { x: u < 0.7 ? (r() - 0.5) * 0.05 : 0, vis: on };
    },
  },

  // ===== COMBOS: several moves inside ONE entry per object ============
  {
    id: "assemble-thump", name: "Assemble + Thump", cat: "combo", cls: "entr", syncEnd: true,
    desc: "Scatters in, then every piece thumps together on the beat.",
    total: 1800, spread: 0.3, order: "random",
    filters: fadeIn(0.18),
    state: (u, c) => {
      const ms = u * c.d, g = c.delay + ms;
      const r = seeded(c.i * 97 + 13);
      const dx = (r() - 0.5) * 0.9, dy = (r() - 0.5) * 0.76, dr = (r() - 0.5) * 400;
      const s = spring(ms / (c.base * 0.8), 0.42, 9);
      const th = seg(g, c.total - 420, c.total);
      const pulse = keyed(th, [[0, 1], [0.15, 1.18], [0.35, 1], [0.55, 1.1], [0.75, 1], [1, 1]]);
      return { x: dx * (1 - s), y: dy * (1 - s), r: dr * (1 - s), sx: pulse, sy: pulse };
    },
  },
  {
    id: "rise-ripple", name: "Rise + Ripple", cat: "combo", cls: "entr", syncEnd: true,
    desc: "Springs up, then a wave runs across the whole word.",
    total: 2100, spread: 0.3, order: "lr",
    filters: fadeIn(0.15),
    state: (u, c) => {
      const ms = u * c.d, g = c.delay + ms;
      const rise = 0.12 * (1 - spring(ms / c.base));
      const waveStart = c.total - 620 + (c.n > 1 ? (c.i / (c.n - 1)) * 300 : 0);
      const h = Math.sin(Math.PI * seg(g, waveStart, waveStart + 320));
      return { y: rise - 0.06 * h, sx: 1 + 0.06 * h, sy: 1 + 0.06 * h };
    },
  },
  {
    id: "drop-beat", name: "Drop the Beat", cat: "combo", cls: "entr", anchor: "bottom", syncEnd: true,
    desc: "Squash-lands one by one, crouches, then all jump together.",
    total: 2200, spread: 0.35, order: "lr",
    state: (u, c) => {
      const ms = u * c.d, g = c.delay + ms, lu = clamp(ms / c.base);
      let y = 0, sx = 1, sy = 1;
      if (lu < 0.45) { const f = lu / 0.45; y = -0.5 * (1 - f * f); sx = 0.88; sy = 1.15; }
      else {
        const k = [[0.45, 1.3, 0.68], [0.6, 0.92, 1.1], [0.78, 1.05, 0.95], [1, 1, 1]];
        sx = keyed(lu, k.map(e => [e[0], e[1]])); sy = keyed(lu, k.map(e => [e[0], e[2]]));
      }
      // unison crouch then jump at the end
      const j = seg(g, c.total - 560, c.total);
      if (j > 0) {
        const crouch = Math.sin(Math.PI * seg(j, 0, 0.3));
        const air = Math.sin(Math.PI * seg(j, 0.3, 0.8));
        const land = Math.sin(Math.PI * seg(j, 0.8, 1));
        y += -0.09 * air;
        sx *= 1 + 0.12 * crouch - 0.05 * air + 0.1 * land;
        sy *= 1 - 0.16 * crouch + 0.08 * air - 0.12 * land;
      }
      return { y, sx, sy };
    },
  },

  // ===== EMPHASIS (already on screen) ================================
  {
    id: "wave", name: "Wave", cat: "emph", cls: "emph",
    desc: "Two hops travelling along the line.",
    total: 1400, spread: 0.45, order: "lr",
    state: u => ({ y: -0.07 * Math.pow(Math.abs(Math.sin(2 * Math.PI * u)), 1.4) }),
  },
  {
    id: "heartbeat", name: "Heartbeat", cat: "emph", cls: "emph",
    desc: "Double thump, all together. Feels like a pulse.",
    total: 1000, spread: 0.05, order: "lr",
    state: u => { const s = keyed(u, [[0, 1], [0.12, 1.16], [0.24, 1], [0.36, 1.09], [0.5, 1], [1, 1]]); return { sx: s, sy: s }; },
  },
  {
    id: "jelly", name: "Jelly", cat: "emph", cls: "emph", anchor: "bottom",
    desc: "Width and height wobble out of phase, then calm.",
    total: 1200, spread: 0.3, order: "center",
    state: u => { const v = Math.sin(u * Math.PI * 5) * Math.exp(-3.2 * u); return { sx: 1 + 0.28 * v, sy: 1 - 0.22 * v }; },
  },
  {
    id: "spotlight", name: "Spotlight Lift", cat: "emph", cls: "emph",
    desc: "Each piece lifts and grows in turn, karaoke style.",
    total: 1600, spread: 0.65, order: "lr",
    state: u => { const h = Math.sin(Math.PI * u); return { y: -0.05 * h, sx: 1 + 0.15 * h, sy: 1 + 0.15 * h }; },
  },

  // ===== OBJECTS (pictures, shapes, groups) ==========================
  {
    id: "fly-over", name: "Fly Over", cat: "object", cls: "entr",
    desc: "Arcs in from off-slide, banks like a plane, settles.",
    total: 1400, spread: 0.25, order: "lr",
    state: u => {
      const s = spring(u, 0.5, 8);
      return { x: -1.1 * (1 - s), y: -0.18 * Math.sin(Math.PI * clamp(s)), r: 14 * (1 - s) };
    },
  },
  {
    id: "wipe-drift", name: "Wipe + Drift", cat: "object", cls: "entr",
    desc: "Wipes on while slowly zooming out, Ken Burns style.",
    total: 1400, spread: 0.3, order: "lr",
    filters: [{ type: "wipe", dir: "in", u0: 0, u1: 0.6, from: "left" }],
    state: u => { const e = easeOutCubic(u); return { sx: 1.08 - 0.08 * e, sy: 1.08 - 0.08 * e, x: 0.02 * (1 - e) }; },
  },
  {
    id: "spin-settle", name: "Spin Settle", cat: "object", cls: "entr",
    desc: "Spins three quarters and springs to full size.",
    total: 1200, spread: 0.3, order: "lr",
    state: u => { const s = spring(u, 0.35, 10); return { r: -270 * (1 - s), sx: 0.2 + 0.8 * s, sy: 0.2 + 0.8 * s }; },
  },
  {
    id: "parallax", name: "Parallax In", cat: "object", cls: "entr",
    desc: "Layers slide in together; bigger objects travel further, so they feel closer.",
    total: 1300, spread: 0, order: "lr",
    filters: fadeIn(0.3),
    state: (u, c) => ({ x: (0.12 + 0.6 * c.depth) * (1 - easeOutQuint(u)) }),
  },

  // ===== EXITS =========================================================
  {
    id: "blow-away", name: "Blow Away", cat: "exit", cls: "exit",
    desc: "Tiny dip, then accelerates up and away spinning.",
    total: 1100, spread: 0.4, order: "lr",
    filters: [{ type: "fade", dir: "out", u0: 0.65, u1: 1 }],
    state: u => {
      if (u < 0.15) return { y: 0.02 * Math.sin(Math.PI * u / 0.15) };
      const v = Math.pow((u - 0.15) / 0.85, 2.2);
      return { x: 0.55 * v, y: -0.75 * v, r: 140 * v * v };
    },
  },
  {
    id: "implode", name: "Implode", cat: "exit", cls: "exit",
    desc: "Swells a little, then collapses to nothing.",
    total: 800, spread: 0.4, order: "edges",
    state: u => { const s = u < 0.3 ? 1 + 0.18 * Math.sin(Math.PI * u / 0.3) : 1 - Math.pow((u - 0.3) / 0.7, 1.8); return { sx: Math.max(s, 0), sy: Math.max(s, 0) }; },
  },
  {
    id: "fly-out", name: "Fly Out", cat: "exit", cls: "exit",
    desc: "Pulls back, then rockets off to the right.",
    total: 1000, spread: 0.25, order: "rl",
    state: u => {
      if (u < 0.15) return { x: -0.03 * Math.sin(Math.PI * u / 0.15) };
      const v = easeInCubic(seg(u, 0.15, 1));
      return { x: 1.3 * v, y: -0.08 * v, r: 12 * v };
    },
  },
  {
    id: "wipe-away", name: "Wipe Away", cat: "exit", cls: "exit",
    desc: "Wipes off while drifting forward.",
    total: 1100, spread: 0.3, order: "lr",
    filters: [{ type: "wipe", dir: "out", u0: 0.1, u1: 1, from: "right" }],
    state: u => ({ x: 0.03 * easeInCubic(u) }),
  },
];

export const CATEGORIES = [
  ["enter", "Text in"], ["combo", "Combos"], ["emph", "Emphasis"], ["object", "Objects"], ["exit", "Exit"],
];
export const getPreset = id => PRESETS.find(p => p.id === id);

// ---------------------------------------------------------------------
// [SECTION: PLAN]  who starts when, and for how long
// Shared by the live preview and the XML compiler so they always match.
// ---------------------------------------------------------------------
export function plan(preset, n, { total, spread, order, seed = 7 }) {
  const sp = n > 1 ? clamp(spread, 0, 0.9) : 0;
  const base = Math.max(120, total * (1 - sp));
  const pos = orderPositions(n, order, seed);
  return pos.map((p, i) => {
    const delay = Math.round(p * total * sp);
    const d = preset.syncEnd ? Math.max(base, total - delay) : base;
    return { i, delay, d: Math.round(d), base: Math.round(base) };
  });
}

export function stateAt(preset, u, ctx) {
  const s = preset.state(clamp(u), ctx) || {};
  return { x: s.x ?? 0, y: s.y ?? 0, sx: s.sx ?? 1, sy: s.sy ?? 1, r: s.r ?? 0, vis: s.vis ?? true };
}

// ---------------------------------------------------------------------
// [SECTION: XML COMPILER]
// ---------------------------------------------------------------------
const f4 = v => { v = Math.round(v * 10000) / 10000 + 0; return v.toFixed(4); };
const sg = v => { const s = f4(v); return s.startsWith("-") ? s : "+" + s; };

export class IdGen { constructor(start) { this.n = start; } next() { return ++this.n; } }

const tgt = spid => `<p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>`;

function setVis(ids, spid, visible, at) {
  return `<p:set><p:cBhvr><p:cTn id="${ids.next()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="${Math.round(at)}"/></p:stCondLst></p:cTn>${tgt(spid)}` +
    `<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="${visible ? "visible" : "hidden"}"/></p:to></p:set>`;
}

function animFormula(ids, spid, attr, pts, dur) {
  const tav = pts.map(([u, v]) => `<p:tav tm="${Math.round(u * 100000)}"><p:val><p:strVal val="${v}"/></p:val></p:tav>`).join("");
  return `<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="${ids.next()}" dur="${dur}" fill="hold"/>${tgt(spid)}` +
    `<p:attrNameLst><p:attrName>${attr}</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst>${tav}</p:tavLst></p:anim>`;
}

function animRotation(ids, spid, pts, dur) {
  const tav = pts.map(([u, v]) => `<p:tav tm="${Math.round(u * 100000)}"><p:val><p:fltVal val="${v.toFixed(2)}"/></p:val></p:tav>`).join("");
  return `<p:anim calcmode="lin" valueType="num"><p:cBhvr><p:cTn id="${ids.next()}" dur="${dur}" fill="hold"/>${tgt(spid)}` +
    `<p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst>${tav}</p:tavLst></p:anim>`;
}

function animFilter(ids, spid, f, d) {
  const filter = f.type === "wipe" ? `wipe(${f.from || "left"})` : "fade";
  const dur = Math.max(1, Math.round((f.u1 - f.u0) * d));
  return `<p:animEffect transition="${f.dir}" filter="${filter}"><p:cBhvr><p:cTn id="${ids.next()}" dur="${dur}"><p:stCondLst><p:cond delay="${Math.round(f.u0 * d)}"/></p:stCondLst></p:cTn>${tgt(spid)}</p:cBhvr></p:animEffect>`;
}

const PRESET_ID = { entr: 10, emph: 32, exit: 10 };

/** Builds ONE effect (one Animation Pane entry) for one object. */
export function compileEffect(ids, preset, ctx, target, delay, nodeType) {
  const { spid, baseRot = 0 } = target;
  const d = ctx.d;
  const steps = Math.max(12, Math.ceil(d / 25));
  const S = [];
  for (let k = 0; k <= steps; k++) { const u = k / steps; S.push([u, stateAt(preset, u, ctx)]); }

  const REST = { x: 0, y: 0, sx: 1, sy: 1, r: 0 };
  const varies = key => S.some(([, s]) => Math.abs(s[key] - REST[key]) > 1e-4);
  const bottom = preset.anchor === "bottom";
  let beh = "";

  // visibility
  if (preset.cls === "entr") beh += setVis(ids, spid, true, 0);
  let prev = true;
  for (let k = 1; k < S.length; k++) {
    const v = S[k][1].vis;
    if (v !== prev) { beh += setVis(ids, spid, v, S[k][0] * d); prev = v; }
  }

  // motion tracks
  if (varies("x")) beh += animFormula(ids, spid, "ppt_x", S.map(([u, s]) => [u, `#ppt_x${sg(s.x)}`]), d);
  if (varies("y") || (bottom && varies("sy")))
    beh += animFormula(ids, spid, "ppt_y", S.map(([u, s]) => [u, `#ppt_y${sg(s.y)}${bottom ? `${sg((1 - s.sy) / 2)}*#ppt_h` : ""}`]), d);
  if (varies("sx")) beh += animFormula(ids, spid, "ppt_w", S.map(([u, s]) => [u, `#ppt_w*${f4(Math.max(s.sx, 0))}`]), d);
  if (varies("sy")) beh += animFormula(ids, spid, "ppt_h", S.map(([u, s]) => [u, `#ppt_h*${f4(Math.max(s.sy, 0))}`]), d);
  if (varies("r")) beh += animRotation(ids, spid, S.map(([u, s]) => [u, baseRot + s.r]), d);

  for (const f of preset.filters || []) beh += animFilter(ids, spid, f, d);
  if (preset.cls === "exit") beh += setVis(ids, spid, false, d);

  return `<p:par><p:cTn id="${ids.next()}" presetID="${PRESET_ID[preset.cls]}" presetClass="${preset.cls}" presetSubtype="0" fill="hold" nodeType="${nodeType}">` +
    `<p:stCondLst><p:cond delay="${Math.round(delay)}"/></p:stCondLst><p:childTnLst>${beh}</p:childTnLst></p:cTn></p:par>`;
}

/** All effects for a set of targets. Delays are relative to the group start. */
export function compileGroup(ids, preset, targets, settings, firstNodeType) {
  const p = plan(preset, targets.length, settings);
  const depths = rankDepth(targets);
  let xml = "", end = 0;
  targets.forEach((t, i) => {
    const ctx = { ...p[i], n: targets.length, total: settings.total, depth: depths[i] };
    xml += compileEffect(ids, preset, ctx, t, p[i].delay, i === 0 ? firstNodeType : "withEffect");
    end = Math.max(end, p[i].delay + p[i].d);
  });
  return { xml, end };
}

// bigger objects read as nearer -> depth 1
export function rankDepth(targets) {
  const areas = targets.map(t => (t.area || 1));
  const lo = Math.min(...areas), hi = Math.max(...areas);
  return areas.map(a => (hi === lo ? 0.5 : (a - lo) / (hi - lo)));
}

// =====================================================================
// KINETIC ENGINE  v0.2
// Pure motion logic: curves, feel (physics), presets, stagger, and the
// compiler that turns a preset into PowerPoint animation XML.
// No Office or DOM code in this file.
// =====================================================================

// ---------------------------------------------------------------------
// [SECTION: CURVES]
// ---------------------------------------------------------------------
export const clamp = (v, a = 0, b = 1) => Math.min(b, Math.max(a, v));
export const seg = (u, a, b) => clamp((u - a) / (b - a));
export const lerp = (a, b, t) => a + (b - a) * t;

const rawSpring = (t, z, w) => {
  if (z >= 1) z = 0.999;
  const wd = w * Math.sqrt(1 - z * z);
  return 1 - Math.exp(-z * w * t) * (Math.cos(wd * t) + (z * w / wd) * Math.sin(wd * t));
};
// damped spring 0 -> 1 with overshoot, corrected to land exactly on 1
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
// [SECTION: FEEL]  Figma-style physics knobs, all 0..1, default 0.5
//   bounce:    0 = no overshoot (critically damped) .. 1 = very springy
//   snap:      0 = lazy .. 1 = snappy (spring stiffness)
//   intensity: 0 = subtle .. 1 = huge (distance / rotation / scale)
// ---------------------------------------------------------------------
export const DEFAULT_FEEL = { bounce: 0.5, snap: 0.5, intensity: 0.5 };

export function spr(u, c, z = 0.32, w = 11) {
  const f = (c && c.feel) || DEFAULT_FEEL;
  const zf = f.bounce < 0.5 ? lerp(2.6, 1, f.bounce / 0.5) : lerp(1, 0.45, (f.bounce - 0.5) / 0.5);
  const wf = lerp(0.6, 1.6, f.snap);
  return spring(u, Math.min(z * zf, 0.98), w * wf);
}
const ampOf = c => lerp(0.35, 1.9, ((c && c.feel) || DEFAULT_FEEL).intensity);

// ---------------------------------------------------------------------
// [SECTION: STAGGER ORDERS]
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
// [SECTION: SCRAMBLE CHARACTERS]  shared by preview and slide
// ---------------------------------------------------------------------
// narrow-ish glyphs only, so decoys don't spill into neighbours
const GLYPHS_UP = "ABCDEFHKLNPRSTUXYZ023456789$?";
const GLYPHS_LO = "abcdeghknopqrsuvxyz023456789$?";
export function scrambleChars(i, ch, count) {
  const r = seeded(i * 7919 + 17);
  const set = ch === ch.toLowerCase() && ch !== ch.toUpperCase() ? GLYPHS_LO : GLYPHS_UP;
  const out = [];
  while (out.length < count) {
    const g = set[Math.floor(r() * set.length)];
    if (g !== ch && g !== out[out.length - 1]) out.push(g);
  }
  return out;
}

// ---------------------------------------------------------------------
// [SECTION: PRESETS]
// state(u, c) returns any of {x, y, sx, sy, r, vis}
//   x, y: offset as fraction of slide width / height; sx, sy: scale;
//   r: degrees; vis: false hides.
// c = { i, n, d, base, delay, total, depth, feel,
//       w, h (object size as slide fraction), cx, cy (object centre
//       minus group centre, slide fraction) }
// Extra flags:
//   anchor 'bottom'  keep feet planted when squashing
//   syncEnd          all objects run to the shared end (unison beats)
//   showAt           entrance appears at this u instead of 0
//   mask 'below'|'above'   adds a background-coloured cover shape
//   scramble {ghosts, revealAt}   decoy letters flash before the real one
//   echo {copies, lagMs, alpha[], hideAt}   motion-blur trail copies
//   textOnly         needs Letters mode
// ---------------------------------------------------------------------
const fadeIn = (u1 = 0.2) => [{ type: "fade", dir: "in", u0: 0, u1 }];

export const PRESETS = [
  // ===== SIGNATURE: things PowerPoint cannot build ====================
  {
    id: "mask-rise", name: "Mask Rise", cat: "sig", cls: "entr", mask: "below", tag: "MASK",
    desc: "Letters rise from behind an invisible line. Classic title-card reveal.",
    total: 1100, spread: 0.4, order: "lr",
    state: (u, c) => ({ y: c.h * 1.08 * (1 - spr(u, c, 0.62, 10)) }),
  },
  {
    id: "mask-drop", name: "Mask Drop", cat: "sig", cls: "entr", mask: "above", tag: "MASK",
    desc: "Drops down out of a hidden slot, with a little settle.",
    total: 1100, spread: 0.4, order: "rl",
    state: (u, c) => ({ y: -c.h * 1.08 * (1 - spr(u, c, 0.55, 10)) }),
  },
  {
    id: "scramble", name: "Scramble Decode", cat: "sig", cls: "entr", textOnly: true, tag: "TEXT",
    scramble: { ghosts: 6, revealAt: 0.72 }, showAt: 0.72,
    desc: "Random characters flicker in each slot, then decode to the real word.",
    total: 1300, spread: 0.45, order: "lr",
    state: (u, c) => {
      const p = seg(u, 0.72, 1);
      const s = 1 + 0.25 * ampOf(c) * (1 - spr(p, c, 0.4, 12));
      return { sx: s, sy: s };
    },
  },
  {
    id: "echo", name: "Echo Trail", cat: "sig", cls: "entr", textOnly: true, tag: "BLUR",
    echo: { copies: 3, lagMs: 55, alpha: [55, 32, 16], hideAt: 0.55 },
    desc: "Flies in with fading ghost copies behind it, like motion blur.",
    total: 1200, spread: 0.4, order: "lr",
    filters: fadeIn(0.12),
    state: (u, c) => ({ x: -0.32 * ampOf(c) * (1 - spr(u, c, 0.5, 9)) }),
  },
  {
    id: "tracking", name: "Tracking Expand", cat: "sig", cls: "entr", tag: "CINE",
    desc: "Starts bunched in the middle and breathes out to full width. Movie-title feel.",
    total: 1800, spread: 0, order: "center",
    filters: fadeIn(0.55),
    state: (u, c) => { const e = easeOutQuint(u); return { x: -c.cx * 0.8 * (1 - e) }; },
  },
  {
    id: "orbit", name: "Orbit In", cat: "sig", cls: "entr", tag: "PATH",
    desc: "Each piece spirals in on its own orbit, then lands in place.",
    total: 1700, spread: 0.35, order: "random",
    filters: fadeIn(0.2),
    state: (u, c) => {
      const e = easeOutCubic(u);
      const r = 0.3 * ampOf(c) * (1 - e);
      const th = (c.i * 2.4) + 3 * Math.PI * (1 - e);
      return { x: r * Math.cos(th), y: r * Math.sin(th) * 1.5, r: 300 * (1 - e) };
    },
  },

  // ===== TEXT ENTRANCES ==============================================
  {
    id: "spring-rise", name: "Spring Rise", cat: "enter", cls: "entr",
    desc: "Rises with a real spring, overshoots and settles.",
    total: 1100, spread: 0.45, order: "lr",
    filters: fadeIn(0.22),
    state: (u, c) => ({ y: 0.12 * ampOf(c) * (1 - spr(u, c)) }),
  },
  {
    id: "elastic-pop", name: "Elastic Pop", cat: "enter", cls: "entr",
    desc: "Scales up past full size and wobbles back.",
    total: 1100, spread: 0.4, order: "center",
    state: (u, c) => { const s = Math.max(spr(u, c, 0.28, 13), 0); return { sx: s, sy: s }; },
  },
  {
    id: "gravity", name: "Gravity Bounce", cat: "enter", cls: "entr",
    desc: "Falls from above and bounces three times.",
    total: 1500, spread: 0.45, order: "drumroll",
    state: (u, c) => ({ y: -0.55 * ampOf(c) * (1 - bounce(u)) }),
  },
  {
    id: "pendulum", name: "Pendulum", cat: "enter", cls: "entr",
    desc: "Swings in from a tilt like a hanging sign.",
    total: 1500, spread: 0.4, order: "lr",
    filters: fadeIn(0.15),
    state: (u, c) => ({ r: -65 * ampOf(c) * (1 - spr(u, c, 0.22, 12)), y: -0.05 * (1 - spr(u, c)) }),
  },
  {
    id: "scatter", name: "Scatter Assemble", cat: "enter", cls: "entr",
    desc: "Starts scattered and spun, springs into place.",
    total: 1500, spread: 0.3, order: "random",
    filters: fadeIn(0.25),
    state: (u, c) => {
      const r = seeded(c.i * 97 + 13), a = ampOf(c);
      const dx = (r() - 0.5) * 0.9 * a, dy = (r() - 0.5) * 0.76 * a, dr = (r() - 0.5) * 400 * a;
      const s = spr(u, c, 0.42, 9);
      return { x: dx * (1 - s), y: dy * (1 - s), r: dr * (1 - s) };
    },
  },
  {
    id: "squash", name: "Squash & Stretch", cat: "enter", cls: "entr", anchor: "bottom",
    desc: "Cartoon drop: stretches falling, squashes on impact.",
    total: 1300, spread: 0.5, order: "lr",
    state: (u, c) => {
      const a = ampOf(c);
      if (u < 0.4) { const f = u / 0.4; return { y: -0.55 * a * (1 - f * f), sx: 0.85, sy: 1.2 }; }
      const k = [[0.4, 0, 0.9, 1.15], [0.5, 0, 1.35, 0.62], [0.62, -0.05, 0.88, 1.15],
                 [0.75, 0, 1.12, 0.88], [0.87, 0, 0.97, 1.03], [1, 0, 1, 1]];
      return { y: keyed(u, k.map(e => [e[0], e[1]])), sx: keyed(u, k.map(e => [e[0], e[2]])), sy: keyed(u, k.map(e => [e[0], e[3]])) };
    },
  },
  {
    id: "snap-up", name: "Snap Up", cat: "enter", cls: "entr", anchor: "bottom",
    desc: "Shoots up from below, stretched, then snaps tight.",
    total: 900, spread: 0.45, order: "lr",
    filters: fadeIn(0.15),
    state: (u, c) => ({
      y: 0.14 * ampOf(c) * (1 - easeOutBack(seg(u, 0, 0.7), 2.2)),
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
      const s = 1 + 0.8 * ampOf(c) * (1 - e);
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
      return { x: u < 0.7 ? (r() - 0.5) * 0.05 * ampOf(c) : 0, vis: on };
    },
  },

  // ===== COMBOS ======================================================
  {
    id: "assemble-thump", name: "Assemble + Thump", cat: "combo", cls: "entr", syncEnd: true,
    desc: "Scatters in, then every piece thumps together on the beat.",
    total: 1800, spread: 0.3, order: "random",
    filters: fadeIn(0.18),
    state: (u, c) => {
      const ms = u * c.d, g = c.delay + ms, a = ampOf(c);
      const r = seeded(c.i * 97 + 13);
      const dx = (r() - 0.5) * 0.9 * a, dy = (r() - 0.5) * 0.76 * a, dr = (r() - 0.5) * 400 * a;
      const s = spr(ms / (c.base * 0.8), c, 0.42, 9);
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
      const rise = 0.12 * ampOf(c) * (1 - spr(ms / c.base, c));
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
      const ms = u * c.d, g = c.delay + ms, lu = clamp(ms / c.base), a = ampOf(c);
      let y = 0, sx = 1, sy = 1;
      if (lu < 0.45) { const f = lu / 0.45; y = -0.5 * a * (1 - f * f); sx = 0.88; sy = 1.15; }
      else {
        const k = [[0.45, 1.3, 0.68], [0.6, 0.92, 1.1], [0.78, 1.05, 0.95], [1, 1, 1]];
        sx = keyed(lu, k.map(e => [e[0], e[1]])); sy = keyed(lu, k.map(e => [e[0], e[2]]));
      }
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
  {
    id: "mask-thump", name: "Mask Rise + Thump", cat: "combo", cls: "entr", mask: "below", syncEnd: true, tag: "MASK",
    desc: "Rises from behind the line, then the whole word pulses on the beat.",
    total: 1700, spread: 0.35, order: "lr",
    state: (u, c) => {
      const ms = u * c.d, g = c.delay + ms;
      const y = c.h * 1.08 * (1 - spr(ms / c.base, c, 0.62, 10));
      const th = seg(g, c.total - 380, c.total);
      const p = keyed(th, [[0, 1], [0.2, 1.14], [0.45, 1], [0.65, 1.06], [1, 1]]);
      return { y, sx: p, sy: p };
    },
  },

  // ===== EMPHASIS ====================================================
  {
    id: "wave", name: "Wave", cat: "emph", cls: "emph",
    desc: "Two hops travelling along the line.",
    total: 1400, spread: 0.45, order: "lr",
    state: (u, c) => ({ y: -0.07 * ampOf(c) * Math.pow(Math.abs(Math.sin(2 * Math.PI * u)), 1.4) }),
  },
  {
    id: "heartbeat", name: "Heartbeat", cat: "emph", cls: "emph",
    desc: "Double thump, all together. Feels like a pulse.",
    total: 1000, spread: 0.05, order: "lr",
    state: (u, c) => { const a = ampOf(c); const s = 1 + a * (keyed(u, [[0, 1], [0.12, 1.16], [0.24, 1], [0.36, 1.09], [0.5, 1], [1, 1]]) - 1); return { sx: s, sy: s }; },
  },
  {
    id: "jelly", name: "Jelly", cat: "emph", cls: "emph", anchor: "bottom",
    desc: "Width and height wobble out of phase, then calm.",
    total: 1200, spread: 0.3, order: "center",
    state: (u, c) => { const v = Math.sin(u * Math.PI * 5) * Math.exp(-3.2 * u) * ampOf(c); return { sx: 1 + 0.28 * v, sy: 1 - 0.22 * v }; },
  },
  {
    id: "spotlight", name: "Spotlight Lift", cat: "emph", cls: "emph",
    desc: "Each piece lifts and grows in turn, karaoke style.",
    total: 1600, spread: 0.65, order: "lr",
    state: (u, c) => { const h = Math.sin(Math.PI * u) * ampOf(c); return { y: -0.05 * h, sx: 1 + 0.15 * h, sy: 1 + 0.15 * h }; },
  },

  // ===== OBJECTS =====================================================
  {
    id: "fly-over", name: "Fly Over", cat: "object", cls: "entr",
    desc: "Arcs in from off-slide, banks like a plane, settles.",
    total: 1400, spread: 0.25, order: "lr",
    state: (u, c) => { const s = spr(u, c, 0.5, 8); return { x: -1.1 * (1 - s), y: -0.18 * ampOf(c) * Math.sin(Math.PI * clamp(s)), r: 14 * ampOf(c) * (1 - s) }; },
  },
  {
    id: "wipe-drift", name: "Wipe + Drift", cat: "object", cls: "entr",
    desc: "Wipes on while slowly zooming out, Ken Burns style.",
    total: 1400, spread: 0.3, order: "lr",
    filters: [{ type: "wipe", dir: "in", u0: 0, u1: 0.6, from: "left" }],
    state: (u, c) => { const e = easeOutCubic(u), a = ampOf(c); return { sx: 1 + 0.08 * a * (1 - e), sy: 1 + 0.08 * a * (1 - e), x: 0.02 * a * (1 - e) }; },
  },
  {
    id: "spin-settle", name: "Spin Settle", cat: "object", cls: "entr",
    desc: "Spins three quarters and springs to full size.",
    total: 1200, spread: 0.3, order: "lr",
    state: (u, c) => { const s = spr(u, c, 0.35, 10); return { r: -270 * ampOf(c) * (1 - s), sx: 0.2 + 0.8 * s, sy: 0.2 + 0.8 * s }; },
  },
  {
    id: "parallax", name: "Parallax In", cat: "object", cls: "entr",
    desc: "Layers slide in together; bigger objects travel further, so they feel closer.",
    total: 1300, spread: 0, order: "lr",
    filters: fadeIn(0.3),
    state: (u, c) => ({ x: (0.12 + 0.6 * c.depth) * ampOf(c) * (1 - easeOutQuint(u)) }),
  },

  // ===== EXITS =======================================================
  {
    id: "mask-sink", name: "Mask Sink", cat: "exit", cls: "exit", mask: "below", tag: "MASK",
    desc: "Drops back down behind the invisible line.",
    total: 900, spread: 0.4, order: "lr",
    state: (u, c) => ({ y: c.h * 1.1 * easeInCubic(seg(u, 0.08, 1)) - 0.012 * Math.sin(Math.PI * seg(u, 0, 0.16)) }),
  },
  {
    id: "blow-away", name: "Blow Away", cat: "exit", cls: "exit",
    desc: "Tiny dip, then accelerates up and away spinning.",
    total: 1100, spread: 0.4, order: "lr",
    filters: [{ type: "fade", dir: "out", u0: 0.65, u1: 1 }],
    state: (u, c) => {
      if (u < 0.15) return { y: 0.02 * Math.sin(Math.PI * u / 0.15) };
      const v = Math.pow((u - 0.15) / 0.85, 2.2) * ampOf(c);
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
  ["sig", "Signature"], ["combo", "Combos"], ["enter", "Text in"], ["emph", "Emphasis"], ["object", "Objects"], ["exit", "Exit"],
];
export const getPreset = id => PRESETS.find(p => p.id === id);

// ---------------------------------------------------------------------
// [SECTION: PLAN]  shared by preview and compiler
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

// geometry is optional; fractions of slide size
export function buildContexts(preset, targets, settings) {
  const p = plan(preset, targets.length, settings);
  const depths = rankDepth(targets);
  const gx = targets.map(t => t.cxAbs ?? 0.5), gy = targets.map(t => t.cyAbs ?? 0.5);
  const mx = (Math.min(...gx) + Math.max(...gx)) / 2, my = (Math.min(...gy) + Math.max(...gy)) / 2;
  return targets.map((t, i) => ({
    ...p[i], n: targets.length, total: settings.total, depth: depths[i],
    feel: settings.feel || DEFAULT_FEEL,
    w: t.wFrac ?? 0.06, h: t.hFrac ?? 0.2, cx: (t.cxAbs ?? 0.5) - mx, cy: (t.cyAbs ?? 0.5) - my,
  }));
}

export function stateAt(preset, u, ctx) {
  const s = preset.state(clamp(u), ctx) || {};
  return { x: s.x ?? 0, y: s.y ?? 0, sx: s.sx ?? 1, sy: s.sy ?? 1, r: s.r ?? 0, vis: s.vis ?? true };
}

export function rankDepth(targets) {
  const areas = targets.map(t => (t.area || 1));
  const lo = Math.min(...areas), hi = Math.max(...areas);
  return areas.map(a => (hi === lo ? 0.5 : (a - lo) / (hi - lo)));
}

// ---------------------------------------------------------------------
// [SECTION: XML COMPILER]
// ---------------------------------------------------------------------
const f4 = v => { v = Math.round(v * 10000) / 10000 + 0; return v.toFixed(4); };
const sg = v => { const s = f4(v); return s.startsWith("-") ? s : "+" + s; };

export class IdGen { constructor(start) { this.n = start; } next() { return ++this.n; } }

const tgt = spid => `<p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>`;

function setVis(ids, spid, visible, at) {
  return `<p:set><p:cBhvr><p:cTn id="${ids.next()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="${Math.max(0, Math.round(at))}"/></p:stCondLst></p:cTn>${tgt(spid)}` +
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
function wrapEffect(ids, cls, delay, nodeType, beh) {
  return `<p:par><p:cTn id="${ids.next()}" presetID="${PRESET_ID[cls]}" presetClass="${cls}" presetSubtype="0" fill="hold" nodeType="${nodeType}">` +
    `<p:stCondLst><p:cond delay="${Math.max(0, Math.round(delay))}"/></p:stCondLst><p:childTnLst>${beh}</p:childTnLst></p:cTn></p:par>`;
}

function sampleStates(preset, ctx) {
  const steps = Math.max(12, Math.ceil(ctx.d / 25));
  const S = [];
  for (let k = 0; k <= steps; k++) { const u = k / steps; S.push([u, stateAt(preset, u, ctx)]); }
  return S;
}

function motionTracks(ids, spid, preset, S, d, baseRot) {
  const REST = { x: 0, y: 0, sx: 1, sy: 1, r: 0 };
  const varies = key => S.some(([, s]) => Math.abs(s[key] - REST[key]) > 1e-4);
  const bottom = preset.anchor === "bottom";
  let beh = "";
  if (varies("x")) beh += animFormula(ids, spid, "ppt_x", S.map(([u, s]) => [u, `#ppt_x${sg(s.x)}`]), d);
  if (varies("y") || (bottom && varies("sy")))
    beh += animFormula(ids, spid, "ppt_y", S.map(([u, s]) => [u, `#ppt_y${sg(s.y)}${bottom ? `${sg((1 - s.sy) / 2)}*#ppt_h` : ""}`]), d);
  if (varies("sx")) beh += animFormula(ids, spid, "ppt_w", S.map(([u, s]) => [u, `#ppt_w*${f4(Math.max(s.sx, 0))}`]), d);
  if (varies("sy")) beh += animFormula(ids, spid, "ppt_h", S.map(([u, s]) => [u, `#ppt_h*${f4(Math.max(s.sy, 0))}`]), d);
  if (varies("r")) beh += animRotation(ids, spid, S.map(([u, s]) => [u, baseRot + s.r]), d);
  return beh;
}

/** Main entry for one object, plus separate entries for its companions
 *  (scramble decoys, echo trails). */
export function compileEffect(ids, preset, ctx, target, delay, nodeType) {
  const { spid, baseRot = 0 } = target;
  const d = ctx.d;
  const S = sampleStates(preset, ctx);
  let beh = "";

  if (preset.cls === "entr") beh += setVis(ids, spid, true, (preset.showAt || 0) * d);
  let prev = true;
  for (let k = 1; k < S.length; k++) {
    const v = S[k][1].vis;
    if (v !== prev) { beh += setVis(ids, spid, v, S[k][0] * d); prev = v; }
  }
  beh += motionTracks(ids, spid, preset, S, d, baseRot);
  for (const f of preset.filters || []) beh += animFilter(ids, spid, f, d);
  if (preset.cls === "exit") beh += setVis(ids, spid, false, d);

  let xml = wrapEffect(ids, preset.cls, delay, nodeType, beh);

  // scramble decoys: each flashes in its own time slot
  for (const g of target.ghosts || []) {
    xml += wrapEffect(ids, "entr", delay, "withEffect",
      setVis(ids, g.spid, true, g.u0 * d) + setVis(ids, g.spid, false, g.u1 * d));
  }
  // echo trails: same motion, started a little later, gone before landing
  for (const t of target.trails || []) {
    const tb = setVis(ids, t.spid, true, 0) + motionTracks(ids, t.spid, preset, S, d, baseRot) +
      setVis(ids, t.spid, false, preset.echo.hideAt * d);
    xml += wrapEffect(ids, "entr", delay + t.lagMs, "withEffect", tb);
  }
  return xml;
}

// offset (ms) shifts the whole group; used by Auto-Direct to sequence roles
export function compileGroup(ids, preset, targets, settings, firstNodeType, offset = 0) {
  const ctxs = buildContexts(preset, targets, settings);
  let xml = "", end = 0;
  targets.forEach((t, i) => {
    xml += compileEffect(ids, preset, ctxs[i], t, offset + ctxs[i].delay, i === 0 ? firstNodeType : "withEffect");
    end = Math.max(end, offset + ctxs[i].delay + ctxs[i].d);
  });
  return { xml, end };
}

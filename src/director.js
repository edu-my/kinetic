// =====================================================================
// KINETIC AUTO-DIRECT
// Reads every shape on a slide, decides what each one is (title,
// subtitle, hero image, cards...), and builds one choreography:
// which motion each role gets, and when each one starts.
// Pure logic: no Office or DOM code.
// =====================================================================

import { getPreset, plan } from "./engine.js";

// ---------------------------------------------------------------------
// [SECTION: ROLES]  order here = order they enter
// ---------------------------------------------------------------------
export const ROLES = {
  hero:     { label: "Hero image", seq: 0 },
  title:    { label: "Title",      seq: 1 },
  subtitle: { label: "Subtitle",   seq: 2 },
  image:    { label: "Images",     seq: 3 },
  card:     { label: "Cards & shapes", seq: 4 },
  body:     { label: "Body text",  seq: 5 },
  accent:   { label: "Lines & accents", seq: 6 },
  background: { label: "Background (kept still)", seq: 99 },
};

// ---------------------------------------------------------------------
// [SECTION: STYLES]  role -> preset, plus physics feel and pace
// ---------------------------------------------------------------------
export const STYLES = {
  cinematic: {
    name: "Cinematic", blurb: "Slow reveals, masks and drift.",
    feel: { bounce: 0.25, snap: 0.4, intensity: 0.45 }, pace: 1.15, overlap: 0.45,
    map: { hero: "wipe-drift", title: "mask-rise", subtitle: "tracking", image: "wipe-drift", card: "parallax", body: "spring-rise", accent: "wipe-drift" },
  },
  energetic: {
    name: "Energetic", blurb: "Fast, punchy, lands on a beat.",
    feel: { bounce: 0.7, snap: 0.8, intensity: 0.6 }, pace: 0.85, overlap: 0.55,
    map: { hero: "fly-over", title: "assemble-thump", subtitle: "snap-up", image: "fly-over", card: "elastic-pop", body: "snap-up", accent: "wipe-drift" },
  },
  elegant: {
    name: "Elegant", blurb: "Soft springs, no fuss.",
    feel: { bounce: 0.15, snap: 0.35, intensity: 0.35 }, pace: 1.25, overlap: 0.5,
    map: { hero: "wipe-drift", title: "mask-rise", subtitle: "spring-rise", image: "wipe-drift", card: "parallax", body: "spring-rise", accent: "wipe-drift" },
  },
  playful: {
    name: "Playful", blurb: "Bouncy, cartoon physics.",
    feel: { bounce: 0.85, snap: 0.6, intensity: 0.6 }, pace: 1.0, overlap: 0.45,
    map: { hero: "spin-settle", title: "drop-beat", subtitle: "elastic-pop", image: "spin-settle", card: "gravity", body: "pendulum", accent: "elastic-pop" },
  },
  techy: {
    name: "Techy", blurb: "Decoding text and glitches.",
    feel: { bounce: 0.35, snap: 0.8, intensity: 0.5 }, pace: 0.9, overlap: 0.5,
    map: { hero: "wipe-drift", title: "scramble", subtitle: "glitch", image: "wipe-drift", card: "snap-up", body: "glitch", accent: "wipe-drift" },
  },
};

// when a preset can't be used (whole-object text, no solid background)
const FALLBACK = { scramble: "glitch", echo: "spring-rise", tracking: "mask-rise", "mask-rise": "spring-rise", "mask-drop": "spring-rise", "mask-thump": "assemble-thump" };

// ---------------------------------------------------------------------
// [SECTION: ANALYSE]
// shapes: [{ id, name, type, geom{left,top,width,height} (pt),
//            text?, font?{size}, ... }]   slide: { w, h } in pt
// ---------------------------------------------------------------------
export function analyse(shapes, slide) {
  const area = s => s.geom.width * s.geom.height;
  const slideArea = slide.w * slide.h;
  const byReading = (a, b) => (a.geom.top - b.geom.top) || (a.geom.left - b.geom.left);
  const groups = {};
  const put = (role, s) => (groups[role] = groups[role] || []).push(s);

  const rest = [];
  for (const s of shapes) {
    if (area(s) >= slideArea * 0.8) put("background", s);
    else rest.push(s);
  }

  const isTextBox = s => ["TextBox", "Placeholder"].includes(s.type) && s.text;
  const texts = rest.filter(isTextBox);
  const others = rest.filter(s => !isTextBox(s));

  // title: biggest font, ties go to the topmost
  const bySize = [...texts].sort((a, b) => (b.font?.size || 0) - (a.font?.size || 0) || a.geom.top - b.geom.top);
  const title = bySize[0];
  if (title) put("title", title);
  // subtitle: big-ish, short, closest to the title
  const subs = bySize.slice(1).filter(s => (s.font?.size || 0) >= (title.font?.size || 0) * 0.22 && s.text.split("\n").length <= 2 && s.text.length <= 60);
  subs.sort((a, b) => Math.abs(a.geom.top - title.geom.top) - Math.abs(b.geom.top - title.geom.top));
  const subtitle = subs[0];
  if (subtitle) put("subtitle", subtitle);
  texts.filter(s => s !== title && s !== subtitle).sort(byReading).forEach(s => put("body", s));

  const images = others.filter(s => s.type === "Image").sort((a, b) => area(b) - area(a));
  if (images[0] && area(images[0]) >= slideArea * 0.12) put("hero", images.shift());
  images.sort(byReading).forEach(s => put("image", s));

  others.filter(s => s.type === "Line").forEach(s => put("accent", s));
  others.filter(s => !["Image", "Line"].includes(s.type))
    .sort((a, b) => (a.geom.left - b.geom.left) || (a.geom.top - b.geom.top))
    .forEach(s => put("card", s));

  return Object.entries(groups)
    .map(([role, list]) => ({ role, shapes: list }))
    .sort((a, b) => ROLES[a.role].seq - ROLES[b.role].seq);
}

// ---------------------------------------------------------------------
// [SECTION: DIRECT]  analysis + style -> timed groups
// opts: { styleId, pace, overlap, overrides{role: presetId},
//         excluded{role: true}, maskOk, maskCheck(group, mode), feel? }
// ---------------------------------------------------------------------
export function canSplit(s) {
  return !!s.text && !s.text.includes("\n") && s.text.trim().length > 1 && s.text.length <= 40;
}

export function resolvePreset(id, mode, maskOk) {
  let p = getPreset(id), guard = 0;
  while (p && guard++ < 4 && ((p.textOnly && mode !== "split") || (p.mask && !maskOk) || (p.id === "tracking" && mode !== "split"))) {
    p = getPreset(FALLBACK[p.id] || "spring-rise");
  }
  return p;
}

export function direct(analysis, opts) {
  const style = STYLES[opts.styleId] || STYLES.cinematic;
  const pace = opts.pace ?? style.pace;
  const overlap = opts.overlap ?? style.overlap;
  const feel = opts.feel || style.feel;
  const out = [];
  let cursor = 0;

  for (const g of analysis) {
    if (g.role === "background") { out.push({ ...g, label: ROLES.background.label, include: false, still: true }); continue; }
    const include = !(opts.excluded || {})[g.role];
    const textRole = ["title", "subtitle"].includes(g.role);
    const mode = textRole && g.shapes.length === 1 && canSplit(g.shapes[0]) ? "split" : "whole";
    const wanted = (opts.overrides || {})[g.role] || style.map[g.role];
    const maskOk = opts.maskOk !== false && (!opts.maskCheck || opts.maskCheck(g, mode));
    const preset = resolvePreset(wanted, mode, maskOk);
    const n = mode === "split" ? Array.from(g.shapes[0].text).filter(c => c.trim()).length : g.shapes.length;

    const settings = {
      total: Math.round(preset.total * pace),
      spread: mode === "split" ? preset.spread : (n > 1 ? Math.min(preset.spread || 0.35, 0.5) : 0),
      order: mode === "split" ? preset.order : (preset.id === "parallax" ? "lr" : "lr"),
      feel,
    };
    const p = plan(preset, Math.max(n, 1), settings);
    const dur = Math.max(...p.map(q => q.delay + q.d));
    const group = {
      ...g, label: ROLES[g.role].label, include, mode, presetId: preset.id, wantedId: wanted,
      swapped: preset.id !== wanted, swapReason: preset.id !== wanted ? (getPreset(wanted).mask && !maskOk ? (opts.maskOk === false ? "a solid background" : "room below the text (it would cover another object)") : "single-line text") : null, settings, offset: include ? cursor : 0, dur, pieces: n,
    };
    out.push(group);
    if (include) cursor += Math.round(dur * (1 - overlap));
  }
  const live = out.filter(g => g.include && !g.still);
  const total = live.length ? Math.max(...live.map(g => g.offset + g.dur)) : 0;
  return { groups: out, total, style };
}

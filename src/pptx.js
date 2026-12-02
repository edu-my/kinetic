// =====================================================================
// KINETIC SLIDE PIPELINE  v0.2
// Opens an exported single-slide .pptx (base64), splits text into
// letters, adds helper shapes (mask covers, scramble decoys, echo
// trails), appends animations to the existing timeline, returns base64.
// Needs: JSZip (global), DOMParser, XMLSerializer.
// =====================================================================

import { compileGroup, IdGen, scrambleChars } from "./engine.js";

const NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main";
const NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const NS_R = "http://schemas.openxmlformats.org/package/2006/relationships";
const EMU_PER_PT = 12700;
const E = v => Math.round(v * EMU_PER_PT);

// ---------------------------------------------------------------------
// [SECTION: ZIP + XML HELPERS]
// ---------------------------------------------------------------------
const parse = s => new DOMParser().parseFromString(s, "application/xml");
async function readXml(zip, path) { const f = zip.file(path); return f ? parse(await f.async("string")) : null; }

async function openSlide(b64) {
  const zip = await JSZip.loadAsync(b64, { base64: true });
  const path = Object.keys(zip.files).find(p => /^ppt\/slides\/slide\d+\.xml$/.test(p));
  if (!path) throw new Error("Could not find the slide inside the exported file.");
  const doc = await readXml(zip, path);
  const pres = await readXml(zip, "ppt/presentation.xml");
  const sz = pres && $$(pres, NS_P, "sldSz")[0];
  const slideW = sz ? +sz.getAttribute("cx") / EMU_PER_PT : 960;
  const slideH = sz ? +sz.getAttribute("cy") / EMU_PER_PT : 540;
  return { zip, path, doc, slideW, slideH };
}
async function saveSlide({ zip, path, doc }) {
  zip.file(path, new XMLSerializer().serializeToString(doc));
  return zip.generateAsync({ type: "base64", compression: "DEFLATE" });
}

const $$ = (el, ns, name) => Array.from(el.getElementsByTagNameNS(ns, name));
const child = (el, ns, name) => el && Array.from(el.childNodes).find(n => n.nodeType === 1 && n.namespaceURI === ns && n.localName === name);
const kids = (el, ns, name) => Array.from(el.childNodes).filter(n => n.nodeType === 1 && n.namespaceURI === ns && (!name || n.localName === name));
const esc = s => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

function frag(doc, xml) {
  const wrap = parse(`<w xmlns:p="${NS_P}" xmlns:a="${NS_A}">${xml}</w>`);
  const err = wrap.getElementsByTagName("parsererror")[0];
  if (err) throw new Error("Internal XML error: " + err.textContent.slice(0, 120));
  return Array.from(wrap.documentElement.childNodes).map(n => doc.importNode(n, true));
}

function findShapeByName(doc, name) {
  const c = $$(doc, NS_P, "cNvPr").find(e => e.getAttribute("name") === name);
  return c ? { cNvPr: c, el: c.parentNode.parentNode } : null;
}
const maxShapeId = doc => Math.max(1, ...$$(doc, NS_P, "cNvPr").map(e => +e.getAttribute("id") || 0));
function xfrmRotation(el) {
  const x = $$(el, NS_A, "xfrm")[0] || $$(el, NS_P, "xfrm")[0];
  return x ? (+x.getAttribute("rot") || 0) / 60000 : 0;
}
const insertAfter = (node, ref) => ref.parentNode.insertBefore(node, ref.nextSibling);

// ---------------------------------------------------------------------
// [SECTION: NAME TAGS]
// ---------------------------------------------------------------------
function restoreTags(doc, targets) {
  for (const t of targets) {
    const s = findShapeByName(doc, t.tag);
    if (s) s.cNvPr.setAttribute("name", t.origName);
  }
}
export async function restoreNamesOnly(b64, targets) {
  const s = await openSlide(b64);
  restoreTags(s.doc, targets);
  return saveSlide(s);
}

// ---------------------------------------------------------------------
// [SECTION: BACKGROUND COLOUR]  needed for mask covers
// slide -> layout -> master, resolving theme colours
// ---------------------------------------------------------------------
async function relTarget(zip, partPath, typeEnd) {
  const dir = partPath.slice(0, partPath.lastIndexOf("/"));
  const relsPath = `${dir}/_rels/${partPath.slice(partPath.lastIndexOf("/") + 1)}.rels`;
  const rels = await readXml(zip, relsPath);
  if (!rels) return null;
  const r = $$(rels, NS_R, "Relationship").find(x => (x.getAttribute("Type") || "").endsWith(typeEnd));
  if (!r) return null;
  const parts = (dir + "/" + r.getAttribute("Target")).split("/");
  const out = [];
  for (const p of parts) { if (p === "..") out.pop(); else if (p && p !== ".") out.push(p); }
  return out.join("/");
}

function colourEl(container) {
  return container && kids(container, NS_A).find(n => ["srgbClr", "schemeClr", "sysClr", "prstClr"].includes(n.localName));
}

async function slideBackground({ zip, path, doc }) {
  const layoutPath = await relTarget(zip, path, "/slideLayout");
  const layout = layoutPath && await readXml(zip, layoutPath);
  const masterPath = layoutPath && await relTarget(zip, layoutPath, "/slideMaster");
  const master = masterPath && await readXml(zip, masterPath);
  const themePath = masterPath && await relTarget(zip, masterPath, "/theme");
  const theme = themePath && await readXml(zip, themePath);

  const clrMap = master && $$(master, NS_P, "clrMap")[0];
  const scheme = theme && $$(theme, NS_A, "clrScheme")[0];
  const resolve = el => {
    if (!el) return null;
    if (el.localName === "srgbClr") return el.getAttribute("val");
    if (el.localName === "sysClr") return el.getAttribute("lastClr");
    if (el.localName === "schemeClr" && scheme) {
      let key = el.getAttribute("val");
      if (clrMap && clrMap.getAttribute(key)) key = clrMap.getAttribute(key);
      const slot = child(scheme, NS_A, key);
      return resolve(colourEl(slot));
    }
    return null;
  };

  for (const d of [doc, layout, master]) {
    if (!d) continue;
    const bg = $$(d, NS_P, "bg")[0];
    if (!bg) continue;
    const bgPr = child(bg, NS_P, "bgPr");
    if (bgPr) {
      const solid = child(bgPr, NS_A, "solidFill");
      if (solid) return resolve(colourEl(solid));
      return null;                       // gradient / picture background
    }
    const ref = child(bg, NS_P, "bgRef");
    if (ref) return resolve(colourEl(ref));
  }
  return "FFFFFF";                        // PowerPoint default
}

// ---------------------------------------------------------------------
// [SECTION: TEXT SPLITTER]
// ---------------------------------------------------------------------
const ALIGN = { Left: "l", Center: "ctr", Right: "r", Justify: "l", JustifyLow: "l", Distributed: "ctr", ThaiDistributed: "ctr" };
const VALIGN = { Top: "t", Middle: "ctr", Bottom: "b", TopCentered: "t", MiddleCentered: "ctr", BottomCentered: "b" };

function ensureRunProps(doc, rPr, font) {
  if (!rPr.getAttribute("sz") && font.size) rPr.setAttribute("sz", Math.round(font.size * 100));
  if (!rPr.hasAttribute("b") && font.bold) rPr.setAttribute("b", "1");
  if (!rPr.hasAttribute("i") && font.italic) rPr.setAttribute("i", "1");
  const fills = ["solidFill", "gradFill", "noFill", "pattFill", "blipFill", "grpFill"];
  const hasFill = kids(rPr, NS_A).some(n => fills.includes(n.localName));
  if (!hasFill && font.color && /^#?[0-9a-f]{6}$/i.test(font.color)) {
    const [fill] = frag(doc, `<a:solidFill><a:srgbClr val="${font.color.replace("#", "").toUpperCase()}"/></a:solidFill>`);
    const ln = child(rPr, NS_A, "ln");
    rPr.insertBefore(fill, ln ? ln.nextSibling : rPr.firstChild);
  }
  if (!child(rPr, NS_A, "latin") && font.name) {
    const [latin] = frag(doc, `<a:latin typeface="${esc(font.name)}"/>`);
    const before = kids(rPr, NS_A).find(n => ["ea", "cs", "sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst"].includes(n.localName));
    rPr.insertBefore(latin, before || null);
  }
}

// rPr copy with transparent text (alpha in %)
function rPrWithAlpha(doc, rPr, alphaPct) {
  const c = rPr.cloneNode(true);
  const fill = child(c, NS_A, "solidFill");
  const col = colourEl(fill);
  if (col) {
    kids(col, NS_A, "alpha").forEach(n => col.removeChild(n));
    const [a] = frag(doc, `<a:alpha val="${Math.round(alphaPct * 1000)}"/>`);
    col.appendChild(a);
  }
  return c;
}

const serRPr = rPr => new XMLSerializer().serializeToString(rPr).replace(/ xmlns:a="[^"]*"/g, "");

function letterXml(id, name, box, m, anchor, rPrXml, ch) {
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${esc(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="${E(box.x)}" y="${E(box.y)}"/><a:ext cx="${E(box.w)}" cy="${E(box.h)}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
    `<p:txBody><a:bodyPr wrap="none" lIns="0" rIns="0" tIns="${E(m.top)}" bIns="${E(m.bottom)}" anchor="${anchor}" rtlCol="0"><a:noAutofit/></a:bodyPr>` +
    `<a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r>${rPrXml}<a:t>${esc(ch)}</a:t></a:r></a:p></p:txBody></p:sp>`;
}

function splitText(doc, shape, t, measure, preset, idRef) {
  const { el } = shape;
  const txBody = child(el, NS_P, "txBody");
  if (!txBody) throw new Error(`"${t.origName}" has no text to split.`);
  const paras = kids(txBody, NS_A, "p").filter(p => $$(p, NS_A, "t").some(x => x.textContent.length));
  if (paras.length !== 1) throw new Error(`"${t.origName}" has ${paras.length} lines of text. Letter split works on one line for now; choose "Whole object" or put each line in its own text box.`);
  if (Math.abs(xfrmRotation(el)) > 0.01) throw new Error(`"${t.origName}" is rotated. Straighten it before splitting into letters.`);

  const chars = [];
  for (const r of kids(paras[0], NS_A).filter(n => n.localName === "r" || n.localName === "fld")) {
    const rPr = child(r, NS_A, "rPr");
    const text = (child(r, NS_A, "t") || {}).textContent || "";
    for (const ch of Array.from(text)) chars.push({ ch, rPr });
  }
  const full = chars.map(c => c.ch).join("");
  const font = t.font;
  const { left, top, width, height } = t.geom;
  const m = t.margins;
  const innerL = left + m.left, innerW = width - m.left - m.right;
  const totalW = measure(full, font);
  const algn = ALIGN[t.align] || "l";
  const start = algn === "ctr" ? innerL + (innerW - totalW) / 2 : algn === "r" ? innerL + innerW - totalW : innerL;
  const pad = font.size * 0.25;
  const anchor = VALIGN[t.vAlign] || "t";

  const letters = [];
  chars.forEach((c, k) => {
    if (!c.ch.trim()) return;
    const x0 = start + measure(full.slice(0, k), font);
    const w = measure(c.ch, font);
    const box = { x: x0 - pad, y: top, w: w + pad * 2, h: height };
    const rPr = c.rPr ? c.rPr.cloneNode(true) : doc.createElementNS(NS_A, "a:rPr");
    ensureRunProps(doc, rPr, font);
    const idx = letters.length;
    const baseName = `${t.origName} · ${c.ch}${idx + 1}`;

    // echo trails go behind the letter
    const trails = [];
    if (preset.echo) {
      for (let j = preset.echo.copies - 1; j >= 0; j--) {
        const id = ++idRef.n;
        const [n] = frag(doc, letterXml(id, `${baseName} echo ${j + 1}`, box, m, anchor, serRPr(rPrWithAlpha(doc, rPr, preset.echo.alpha[j])), c.ch));
        el.parentNode.insertBefore(n, el);
        trails.unshift({ spid: id, lagMs: preset.echo.lagMs * (j + 1) });
      }
    }
    const id = ++idRef.n;
    const [node] = frag(doc, letterXml(id, baseName, box, m, anchor, serRPr(rPr), c.ch));
    el.parentNode.insertBefore(node, el);

    // scramble decoys sit on top of the letter
    const ghosts = [];
    if (preset.scramble) {
      const { ghosts: G, revealAt } = preset.scramble;
      scrambleChars(idx, c.ch, G).forEach((g, j) => {
        const gid = ++idRef.n;
        const [n] = frag(doc, letterXml(gid, `${baseName} decoy ${j + 1}`, box, m, anchor, serRPr(rPr), g));
        el.parentNode.insertBefore(n, el);
        ghosts.push({ spid: gid, u0: (j / G) * revealAt, u1: ((j + 1) / G) * revealAt });
      });
    }
    letters.push({ spid: id, area: w * height, baseRot: 0, box, trails, ghosts, node });
  });
  const lastNode = el.previousSibling;
  el.parentNode.removeChild(el);
  return { letters, lastNode };
}

// ---------------------------------------------------------------------
// [SECTION: MASK COVER]  a background-coloured rectangle that hides
// anything moving past the line. Sits just above the animated shapes.
// ---------------------------------------------------------------------
function maskBox(boxes, dir) {
  const x0 = Math.min(...boxes.map(b => b.x)), x1 = Math.max(...boxes.map(b => b.x + b.w));
  const y0 = Math.min(...boxes.map(b => b.y)), y1 = Math.max(...boxes.map(b => b.y + b.h));
  const h = (y1 - y0) * 1.35, padX = (y1 - y0) * 0.12;
  return { x: x0 - padX, w: x1 - x0 + padX * 2, h, y: dir === "above" ? y0 - h : y1 };
}

// shapes BEHIND the cover that it would hide (shapes in front are safe)
function maskConflicts(doc, box, topmost, animatedEls) {
  const hits = [];
  const tree = topmost.parentNode;
  for (const el of Array.from(tree.childNodes)) {
    if (el === topmost) break;
    if (el.nodeType !== 1 || animatedEls.has(el)) continue;
    const x = $$(el, NS_A, "xfrm")[0] || $$(el, NS_P, "xfrm")[0];
    const off = x && child(x, NS_A, "off"), ext = x && child(x, NS_A, "ext");
    if (!off || !ext) continue;
    const b = { x: +off.getAttribute("x") / EMU_PER_PT, y: +off.getAttribute("y") / EMU_PER_PT, w: +ext.getAttribute("cx") / EMU_PER_PT, h: +ext.getAttribute("cy") / EMU_PER_PT };
    const overlap = Math.min(box.x + box.w, b.x + b.w) - Math.max(box.x, b.x) > 1 && Math.min(box.y + box.h, b.y + b.h) - Math.max(box.y, b.y) > 1;
    if (overlap) { const c = $$(el, NS_P, "cNvPr")[0]; hits.push(c ? c.getAttribute("name") : "an object"); }
  }
  return hits;
}

function addMaskCover(doc, box, colour, afterNode, idRef, label) {
  const id = ++idRef.n;
  const xml = `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Kinetic mask · ${esc(label)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="${E(box.x)}" y="${E(box.y)}"/><a:ext cx="${E(box.w)}" cy="${E(box.h)}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${colour}"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>`;
  const [n] = frag(doc, xml);
  insertAfter(n, afterNode);
}

// ---------------------------------------------------------------------
// [SECTION: TIMELINE MERGE]
// ---------------------------------------------------------------------
const SEQ_TAIL =
  `<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>` +
  `<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>`;

const maxTimeId = timing => Math.max(2, ...$$(timing, NS_P, "cTn").map(c => +c.getAttribute("id") || 0));

function ensureMainSeq(doc) {
  const sld = doc.documentElement;
  let timing = child(sld, NS_P, "timing");
  if (!timing) {
    [timing] = frag(doc, `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst/></p:cTn></p:par></p:tnLst></p:timing>`);
    sld.insertBefore(timing, child(sld, NS_P, "extLst") || null);
  }
  let main = $$(timing, NS_P, "cTn").find(c => c.getAttribute("nodeType") === "mainSeq");
  if (!main) {
    const rootCTn = $$(timing, NS_P, "cTn").find(c => c.getAttribute("nodeType") === "tmRoot");
    let list = child(rootCTn, NS_P, "childTnLst");
    if (!list) { list = doc.createElementNS(NS_P, "p:childTnLst"); rootCTn.appendChild(list); }
    const [seq] = frag(doc, `<p:seq concurrent="1" nextAc="seek"><p:cTn id="${maxTimeId(timing) + 1}" dur="indefinite" nodeType="mainSeq"><p:childTnLst/></p:cTn>${SEQ_TAIL}</p:seq>`);
    list.insertBefore(seq, list.firstChild);
    main = child(seq, NS_P, "cTn");
  }
  let list = child(main, NS_P, "childTnLst");
  if (!list) { list = doc.createElementNS(NS_P, "p:childTnLst"); main.appendChild(list); }
  return { timing, list };
}

function condDelay(cTn) {
  const c = child(child(cTn, NS_P, "stCondLst"), NS_P, "cond");
  const v = c && c.getAttribute("delay");
  return v && /^\d+$/.test(v) ? +v : 0;
}
function endOf(cTn) {
  const dur = /^\d+$/.test(cTn.getAttribute("dur") || "") ? +cTn.getAttribute("dur") : 0;
  const rep = /^\d+$/.test(cTn.getAttribute("repeatCount") || "") ? +cTn.getAttribute("repeatCount") / 1000 : 1;
  let inner = dur * rep;
  const walk = el => {
    for (const n of Array.from(el.childNodes)) {
      if (n.nodeType !== 1) continue;
      if (n.namespaceURI === NS_P && n.localName === "cTn") inner = Math.max(inner, condDelay(n) + endOf(n));
      else walk(n);
    }
  };
  walk(cTn);
  return inner;
}

function appendGroup(doc, groupXml, trigger) {
  const { timing, list } = ensureMainSeq(doc);
  const ids = new IdGen(maxTimeId(timing));
  const clicks = kids(list, NS_P, "par");

  let subDelay = 0, host = null;
  if (trigger !== "click" && clicks.length) {
    host = child(child(clicks[clicks.length - 1], NS_P, "cTn"), NS_P, "childTnLst");
    const subs = kids(host, NS_P, "par").map(p => child(p, NS_P, "cTn"));
    if (trigger === "with") subDelay = subs.length ? condDelay(subs[subs.length - 1]) : 0;
    else subDelay = Math.max(0, ...subs.map(s => condDelay(s) + endOf(s)));
  }
  const firstNode = trigger === "click" ? "clickEffect" : trigger === "with" ? "withEffect" : "afterEffect";
  const { xml } = groupXml(ids, firstNode);
  const sub = `<p:par><p:cTn id="${ids.next()}" fill="hold"><p:stCondLst><p:cond delay="${subDelay}"/></p:stCondLst><p:childTnLst>${xml}</p:childTnLst></p:cTn></p:par>`;

  if (host) frag(doc, sub).forEach(n => host.appendChild(n));
  else {
    const auto = trigger !== "click" ? `<p:cond evt="onBegin" delay="0"><p:tn val="${list.parentNode.getAttribute("id")}"/></p:cond>` : "";
    frag(doc, `<p:par><p:cTn id="${ids.next()}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/>${auto}</p:stCondLst><p:childTnLst>${sub}</p:childTnLst></p:cTn></p:par>`)
      .forEach(n => list.appendChild(n));
  }
}

// ---------------------------------------------------------------------
// [SECTION: PREPARE ONE GROUP]  split / tag / mask; returns targets
// ---------------------------------------------------------------------
function animatedSpids(doc) {
  const timing = child(doc.documentElement, NS_P, "timing");
  return new Set(timing ? $$(timing, NS_P, "spTgt").map(e => e.getAttribute("spid")) : []);
}

// onConflict: 'throw' (Presets view) or 'fallback' (Auto-Direct)
async function prepareGroup(s, targets, preset, measure, idRef, bgCache, onConflict = "throw", fallbackFor = null) {
  const { doc, slideW, slideH } = s;
  const anim = [], boxes = [], ends = [], animatedEls = new Set();
  for (const t of targets) {
    const shape = findShapeByName(doc, t.tag);
    if (!shape) throw new Error(`Could not find "${t.origName}" on the exported slide.`);
    if (t.mode === "split") {
      const r = splitText(doc, shape, t, measure, preset, idRef);
      r.letters.forEach(l => { anim.push(l); boxes.push(l.box); animatedEls.add(l.node); });
      ends.push(r.lastNode);
    } else {
      if (preset.textOnly) throw new Error(`${preset.name} works on text letters. Select a text box and choose "Letters".`);
      shape.cNvPr.setAttribute("name", t.origName);
      const box = { x: t.geom.left, y: t.geom.top, w: t.geom.width, h: t.geom.height };
      anim.push({ spid: +shape.cNvPr.getAttribute("id"), area: box.w * box.h, baseRot: xfrmRotation(shape.el), box });
      boxes.push(box);
      ends.push(shape.el);
      animatedEls.add(shape.el);
    }
  }
  for (const a of anim) {
    a.wFrac = a.box.w / slideW; a.hFrac = a.box.h / slideH;
    a.cxAbs = (a.box.x + a.box.w / 2) / slideW; a.cyAbs = (a.box.y + a.box.h / 2) / slideH;
  }
  let used = preset, note = null;
  if (preset.mask && anim.length) {
    if (bgCache.v === undefined) bgCache.v = await slideBackground(s);
    const topmost = ends.reduce((a, b) => (a.compareDocumentPosition(b) & 4 ? b : a));
    const box = maskBox(boxes, preset.mask);
    const hits = bgCache.v ? maskConflicts(doc, box, topmost, animatedEls) : [];
    if (!bgCache.v || hits.length) {
      const why = !bgCache.v ? "the slide background isn't a solid colour" : `it would hide part of ${hits.slice(0, 3).map(h => `"${h}"`).join(", ")}`;
      if (onConflict === "throw") throw new Error(`${preset.name} can't be used here: ${why}. ${!bgCache.v ? "Set Format Background > Solid fill, or" : "Move that object, or"} pick a non-mask effect.`);
      used = fallbackFor(preset);
      note = `${preset.name} switched to ${used.name}: ${why}.`;
    } else {
      addMaskCover(doc, box, bgCache.v, topmost, idRef, preset.name);
    }
  }
  return { anim, preset: used, note };
}

// ---------------------------------------------------------------------
// [SECTION: MAIN ENTRY - ONE PRESET]
// job = { targets:[{tag, origName, mode, font, geom (pt), align, vAlign,
//          margins}], preset, settings, trigger }
// ---------------------------------------------------------------------
export async function applyKinetic(b64, job, measure) {
  const s = await openSlide(b64);
  const idRef = { n: maxShapeId(s.doc) };
  const { anim } = await prepareGroup(s, job.targets, job.preset, measure, idRef, {});
  restoreTags(s.doc, job.targets);
  if (!anim.length) throw new Error("Nothing to animate. The text may be only spaces.");
  appendGroup(s.doc, (ids, firstNode) => compileGroup(ids, job.preset, anim, job.settings, firstNode), job.trigger);
  return { b64: await saveSlide(s), count: anim.length };
}

// ---------------------------------------------------------------------
// [SECTION: MAIN ENTRY - AUTO-DIRECT]
// groups = [{ label, targets:[...as above], preset, settings, offset }]
// start: 'auto' (plays by itself) | 'click' (one click) | 'each' (click per role)
// Objects that already have animation are left alone.
// ---------------------------------------------------------------------
export async function applyDirect(b64, groups, start, measure, fallbackFor) {
  const s = await openSlide(b64);
  const { doc } = s;
  const idRef = { n: maxShapeId(doc) };
  const already = animatedSpids(doc);
  const skipped = [], notes = [];
  const ready = [];
  const allTargets = groups.flatMap(g => g.targets);

  for (const g of groups) {
    const fresh = g.targets.filter(t => {
      const sh = findShapeByName(doc, t.tag);
      if (sh && already.has(sh.cNvPr.getAttribute("id"))) { skipped.push(t.origName); return false; }
      return true;
    });
    if (!fresh.length) continue;
    const r = await prepareGroup(s, fresh, g.preset, measure, idRef, s.bg || (s.bg = {}), "fallback", fallbackFor);
    if (r.note) notes.push(r.note);
    if (r.anim.length) ready.push({ ...g, preset: r.preset, anim: r.anim });
  }
  restoreTags(doc, allTargets);
  if (!ready.length) throw new Error(skipped.length ? "Everything on this slide is already animated. Nothing new to direct." : "Nothing to animate on this slide.");

  if (start === "each") {
    for (const g of ready)
      appendGroup(doc, (ids, first) => compileGroup(ids, g.preset, g.anim, g.settings, first, 0), "click");
  } else {
    // shift so the first included group starts at 0
    const base = Math.min(...ready.map(g => g.offset));
    appendGroup(doc, (ids, first) => {
      let xml = "", end = 0;
      ready.forEach((g, k) => {
        const r = compileGroup(ids, g.preset, g.anim, g.settings, k === 0 ? first : "withEffect", g.offset - base);
        xml += r.xml; end = Math.max(end, r.end);
      });
      return { xml, end };
    }, start === "auto" ? "after" : "click");
  }
  return { b64: await saveSlide(s), count: ready.reduce((n, g) => n + g.anim.length, 0), groups: ready.length, skipped, notes };
}

// ---------------------------------------------------------------------
// [SECTION: SLIDE INFO]  size, background, picture data and fill colours
// for the whole-slide preview. Keyed by shape name.
// ---------------------------------------------------------------------
export async function slideInfo(b64) {
  const s = await openSlide(b64);
  const { zip, path, doc, slideW, slideH } = s;
  const bg = await slideBackground(s);
  const relsPath = path.replace("slides/", "slides/_rels/") + ".rels";
  const rels = await readXml(zip, relsPath);
  const relMap = {};
  if (rels) for (const r of $$(rels, NS_R, "Relationship")) relMap[r.getAttribute("Id")] = r.getAttribute("Target");
  const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const byName = {};

  for (const c of $$(doc, NS_P, "cNvPr")) {
    const name = c.getAttribute("name");
    if (!name || byName[name]) continue;
    const el = c.parentNode.parentNode;
    const info = {};
    const spPr = child(el, NS_P, "spPr");
    const fill = spPr && child(spPr, NS_A, "solidFill");
    const col = fill && colourEl(fill);
    if (col && col.localName === "srgbClr") info.fill = "#" + col.getAttribute("val");
    const geom = spPr && child(spPr, NS_A, "prstGeom");
    if (geom) info.geom = geom.getAttribute("prst");
    const blip = $$(el, NS_A, "blip")[0];
    const rid = blip && blip.getAttributeNS(NS_REL, "embed");
    if (rid && relMap[rid]) {
      const p = ("ppt/slides/" + relMap[rid]).replace(/[^/]+\/\.\.\//g, "");
      const f = zip.file(p);
      if (f) {
        const ext = p.split(".").pop().toLowerCase();
        const mime = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", svg: "image/svg+xml", webp: "image/webp" }[ext];
        if (mime) info.image = `data:${mime};base64,` + await f.async("base64");
      }
    }
    byName[name] = info;
  }
  return { slideW, slideH, bg: bg ? "#" + bg : null, byName };
}

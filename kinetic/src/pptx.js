// =====================================================================
// KINETIC SLIDE PIPELINE
// Opens an exported single-slide .pptx (base64), splits text into
// letters, appends Kinetic animations to the slide's existing timeline
// (nothing already there is removed), and returns a new base64 file.
// Needs: JSZip (global), DOMParser, XMLSerializer (browser built-ins).
// =====================================================================

import { compileGroup, IdGen } from "./engine.js";

const NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main";
const NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const EMU_PER_PT = 12700;

// ---------------------------------------------------------------------
// [SECTION: ZIP HELPERS]
// ---------------------------------------------------------------------
async function openSlide(b64) {
  const zip = await JSZip.loadAsync(b64, { base64: true });
  const path = Object.keys(zip.files).find(p => /^ppt\/slides\/slide\d+\.xml$/.test(p));
  if (!path) throw new Error("Could not find the slide inside the exported file.");
  const doc = new DOMParser().parseFromString(await zip.file(path).async("string"), "application/xml");
  return { zip, path, doc };
}
async function saveSlide({ zip, path, doc }) {
  zip.file(path, new XMLSerializer().serializeToString(doc));
  return zip.generateAsync({ type: "base64", compression: "DEFLATE" });
}

const $$ = (el, ns, name) => Array.from(el.getElementsByTagNameNS(ns, name));
const child = (el, ns, name) => Array.from(el.childNodes).find(n => n.nodeType === 1 && n.namespaceURI === ns && n.localName === name);
const kids = (el, ns, name) => Array.from(el.childNodes).filter(n => n.nodeType === 1 && n.namespaceURI === ns && (!name || n.localName === name));
const esc = s => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

// parse an XML string with p: and a: prefixes into nodes for `doc`
function frag(doc, xml) {
  const wrap = new DOMParser().parseFromString(`<w xmlns:p="${NS_P}" xmlns:a="${NS_A}">${xml}</w>`, "application/xml");
  const err = wrap.getElementsByTagName("parsererror")[0];
  if (err) throw new Error("Internal XML error: " + err.textContent.slice(0, 120));
  return Array.from(wrap.documentElement.childNodes).map(n => doc.importNode(n, true));
}

function findShapeByName(doc, name) {
  const c = $$(doc, NS_P, "cNvPr").find(e => e.getAttribute("name") === name);
  return c ? { cNvPr: c, el: c.parentNode.parentNode } : null;
}
function maxShapeId(doc) {
  return Math.max(1, ...$$(doc, NS_P, "cNvPr").map(e => +e.getAttribute("id") || 0));
}
function xfrmRotation(el) {
  const x = $$(el, NS_A, "xfrm")[0] || $$(el, NS_P, "xfrm")[0];
  return x ? (+x.getAttribute("rot") || 0) / 60000 : 0;
}

// ---------------------------------------------------------------------
// [SECTION: NAME TAGS]  selected shapes are renamed to unique tags
// before export so we can find them in the XML; names go back after.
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
// [SECTION: TEXT SPLITTER]  one text box -> one box per letter
// info comes from Office.js: font, geometry (pt), alignment, margins
// measure(text, font) returns width in points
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

function splitText(doc, shape, t, measure) {
  const { el } = shape;
  const txBody = child(el, NS_P, "txBody");
  if (!txBody) throw new Error(`"${t.origName}" has no text to split.`);
  const paras = kids(txBody, NS_A, "p").filter(p => $$(p, NS_A, "t").some(x => x.textContent.length));
  if (paras.length !== 1) throw new Error(`"${t.origName}" has ${paras.length} lines of text. Letter split works on one line for now; choose "Whole object" or put each line in its own text box.`);
  if (Math.abs(xfrmRotation(el)) > 0.01) throw new Error(`"${t.origName}" is rotated. Straighten it before splitting into letters.`);

  // characters with their own run formatting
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

  let id = maxShapeId(doc);
  const ser = new XMLSerializer();
  const letters = [];
  chars.forEach((c, k) => {
    if (!c.ch.trim()) return;
    const x0 = start + measure(full.slice(0, k), font);
    const w = measure(c.ch, font);
    const rPr = c.rPr ? c.rPr.cloneNode(true) : doc.createElementNS(NS_A, "a:rPr");
    ensureRunProps(doc, rPr, font);
    const rPrXml = ser.serializeToString(rPr).replace(/ xmlns:a="[^"]*"/g, "");
    const name = `${t.origName} · ${c.ch}${letters.length + 1}`;
    const xml =
      `<p:sp><p:nvSpPr><p:cNvPr id="${++id}" name="${esc(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
      `<p:spPr><a:xfrm><a:off x="${Math.round((x0 - pad) * EMU_PER_PT)}" y="${Math.round(top * EMU_PER_PT)}"/>` +
      `<a:ext cx="${Math.round((w + pad * 2) * EMU_PER_PT)}" cy="${Math.round(height * EMU_PER_PT)}"/></a:xfrm>` +
      `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
      `<p:txBody><a:bodyPr wrap="none" lIns="0" rIns="0" tIns="${Math.round(m.top * EMU_PER_PT)}" bIns="${Math.round(m.bottom * EMU_PER_PT)}" anchor="${anchor}" rtlCol="0"><a:noAutofit/></a:bodyPr>` +
      `<a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r>${rPrXml}<a:t>${esc(c.ch)}</a:t></a:r></a:p></p:txBody></p:sp>`;
    const [node] = frag(doc, xml);
    el.parentNode.insertBefore(node, el);
    letters.push({ spid: id, area: w * height, baseRot: 0 });
  });
  el.parentNode.removeChild(el);
  return letters;
}

// ---------------------------------------------------------------------
// [SECTION: TIMELINE MERGE]  append to whatever is already on the slide
// ---------------------------------------------------------------------
const SEQ_TAIL =
  `<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>` +
  `<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>`;

function ensureMainSeq(doc) {
  const sld = doc.documentElement;
  let timing = child(sld, NS_P, "timing");
  if (!timing) {
    [timing] = frag(doc, `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst/></p:cTn></p:par></p:tnLst></p:timing>`);
    const ext = child(sld, NS_P, "extLst");
    sld.insertBefore(timing, ext || null);
  }
  let main = $$(timing, NS_P, "cTn").find(c => c.getAttribute("nodeType") === "mainSeq");
  if (!main) {
    const rootCTn = $$(timing, NS_P, "cTn").find(c => c.getAttribute("nodeType") === "tmRoot");
    let list = child(rootCTn, NS_P, "childTnLst");
    if (!list) { list = doc.createElementNS(NS_P, "p:childTnLst"); rootCTn.appendChild(list); }
    const [seq] = frag(doc, `<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst/></p:cTn>${SEQ_TAIL}</p:seq>`);
    // keep id unique even if 2 is taken
    seq.firstChild.setAttribute("id", String(maxTimeId(timing) + 1));
    list.insertBefore(seq, list.firstChild);
    main = seq.firstChild;
  }
  let list = child(main, NS_P, "childTnLst");
  if (!list) { list = doc.createElementNS(NS_P, "p:childTnLst"); main.appendChild(list); }
  return { timing, main, list };
}

function maxTimeId(timing) {
  return Math.max(2, ...$$(timing, NS_P, "cTn").map(c => +c.getAttribute("id") || 0));
}

function condDelay(cTn) {
  const st = child(cTn, NS_P, "stCondLst");
  const c = st && child(st, NS_P, "cond");
  const v = c && c.getAttribute("delay");
  return v && /^\d+$/.test(v) ? +v : 0;
}
// how long a timing node runs (ms), looking through its children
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
    const last = child(clicks[clicks.length - 1], NS_P, "cTn");
    host = child(last, NS_P, "childTnLst");
    const subs = kids(host, NS_P, "par").map(p => child(p, NS_P, "cTn"));
    if (trigger === "with") subDelay = subs.length ? condDelay(subs[subs.length - 1]) : 0;
    else subDelay = Math.max(0, ...subs.map(s => condDelay(s) + endOf(s)));
  }
  const firstNode = trigger === "click" ? "clickEffect" : trigger === "with" ? "withEffect" : "afterEffect";
  const { xml } = groupXml(ids, firstNode);
  const sub = `<p:par><p:cTn id="${ids.next()}" fill="hold"><p:stCondLst><p:cond delay="${subDelay}"/></p:stCondLst><p:childTnLst>${xml}</p:childTnLst></p:cTn></p:par>`;

  if (host) {
    frag(doc, sub).forEach(n => host.appendChild(n));
  } else {
    const auto = trigger !== "click" ? `<p:cond evt="onBegin" delay="0"><p:tn val="${list.parentNode.getAttribute("id")}"/></p:cond>` : "";
    const click = `<p:par><p:cTn id="${ids.next()}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/>${auto}</p:stCondLst><p:childTnLst>${sub}</p:childTnLst></p:cTn></p:par>`;
    frag(doc, click).forEach(n => list.appendChild(n));
  }
}

// ---------------------------------------------------------------------
// [SECTION: MAIN ENTRY]
// job = { targets:[{tag, origName, mode:'split'|'whole', font, geom,
//          align, vAlign, margins}], preset, settings, trigger }
// ---------------------------------------------------------------------
export async function applyKinetic(b64, job, measure) {
  const s = await openSlide(b64);
  const { doc } = s;

  let animTargets = [];
  for (const t of job.targets) {
    const shape = findShapeByName(doc, t.tag);
    if (!shape) throw new Error(`Could not find "${t.origName}" on the exported slide.`);
    if (t.mode === "split") {
      animTargets.push(...splitText(doc, shape, t, measure));
    } else {
      shape.cNvPr.setAttribute("name", t.origName);
      animTargets.push({ spid: +shape.cNvPr.getAttribute("id"), area: t.geom.width * t.geom.height, baseRot: xfrmRotation(shape.el) });
    }
  }
  restoreTags(doc, job.targets);
  if (!animTargets.length) throw new Error("Nothing to animate. The text may be only spaces.");

  appendGroup(doc, (ids, firstNode) => compileGroup(ids, job.preset, animTargets, job.settings, firstNode), job.trigger);
  return { b64: await saveSlide(s), count: animTargets.length };
}

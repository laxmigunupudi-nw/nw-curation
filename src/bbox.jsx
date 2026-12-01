// ── BOUNDING BOXES ────────────────────────────────────────────
// Used by answer boxes whose Input Type is "bbox" and Comparison Type is "iou" or "iou:<overlap>" (for example iou:0.5).
//
// The answer is a JSON list of boxes. Positions are shares of the image size (0 to 1), so the screen size does not matter:
//   [{"label":"Car","x":0.12,"y":0.30,"w":0.25,"h":0.40,"attrs":{"occlusion":"no","movement":"moving"}}]
// "[]" means "nothing to mark in this image" and is a real answer.
//
// The classes come from the field's Dropdown Values, in one of two forms:
//   Car; Truck; Bus                                   → classes only, no attributes
//   {"classes":[{"name":"Car","attributes":[{"name":"occlusion","values":["yes","no","unknown"]}]}]}
//                                                     → classes with attributes (made by the Taskmonk converter)
// Only the attributes listed there are asked for and scored. The JSON form may also hold the scoring settings:
//   "scoring":{"weights":{"boxes":40,"classes":30,"attributes":30},"extra_penalty":0.25}      (these are the defaults)
//
// Scoring. A drawn box "finds" a correct box when they overlap at least the threshold (IoU). Then, counting over the CORRECT boxes:
//   Boxes      = (boxes found − extra_penalty × extra boxes) ÷ correct boxes        (never below 0)
//   Classes    = boxes found with the right class ÷ correct boxes
//   Attributes = right attribute values ÷ all attributes of all correct boxes   (only on boxes found with the right class)
//   Score      = weighted average of the three (weights as above; without attributes, Boxes and Classes share the weight)
// A missed box therefore counts against all three parts; an extra box only against Boxes.
// For one image this gives the image score (saved in responses.score). For a whole contest the counts of all images are added up
// first and the same formula is applied once (the results view does this from responses.box_counts), so images with more boxes count more.
import { useState, useEffect, useRef, useLayoutEffect } from "react";

export const isBboxField = f => String(f?.input_type || "").trim().toLowerCase() === "bbox";
export const isIouType = ct => /^iou(:|$)/i.test(String(ct || "").trim());

// The overlap needed for a drawn box to count as a golden box: "iou" → 0.5, "iou:0.7" → 0.7
export function iouThreshold(ct) {
  const m = String(ct || "").trim().match(/^iou:\s*([0-9.]+)$/i);
  const t = m ? parseFloat(m[1]) : 0.5;
  return t > 0 && t <= 1 ? t : 0.5;
}

const clamp01 = v => Math.min(1, Math.max(0, v));
const r4 = v => Math.round(v * 10000) / 10000;
const norm = s => String(s ?? "").trim().toLowerCase();
const normVal = v => (Array.isArray(v) ? v : [v]).map(norm).filter(Boolean).sort().join("|");

// Classes and their attributes, from the field's Dropdown Values
export function parseSchema(dropdownValues) {
  const s = String(dropdownValues || "").trim();
  if (s.startsWith("{")) {
    try {
      const j = JSON.parse(s);
      const classes = (j.classes || []).map(c => ({
        name: String(c.name || "").trim(),
        attributes: (c.attributes || []).map(a => ({ name: String(a.name || "").trim(), values: (a.values || []).map(v => String(v).trim()).filter(Boolean) }))
          .filter(a => a.name),
      })).filter(c => c.name);
      return { classes, scoring: readScoring(j.scoring) };
    } catch { return { classes: [], error: "The class list in Dropdown Values is not valid JSON." }; }
  }
  return { classes: s.split(";").map(x => x.trim()).filter(Boolean).map(name => ({ name, attributes: [] })), scoring: readScoring() };
}
export const DEFAULT_SCORING = { wb: 40, wc: 30, wa: 30, p: 0.25 };
function readScoring(sc) {
  const w = sc?.weights || {};
  const num = (v, d) => { const n = Number(v); return Number.isFinite(n) && n >= 0 ? n : d; };
  return { wb: num(w.boxes, 40), wc: num(w.classes, 30), wa: num(w.attributes, 30), p: num(sc?.extra_penalty, 0.25) };
}
const classOf = (schema, label) => schema.classes.find(c => norm(c.name) === norm(label));

// Reads an answer or golden value. Returns a list of boxes, or null if the text is not a valid box list.
export function parseBoxes(v) {
  if (v === null || v === undefined) return null;
  const s = String(v).trim();
  if (s === "") return null;
  let a;
  try { a = JSON.parse(s); } catch { return null; }
  if (!Array.isArray(a)) return null;
  const out = [];
  for (const b of a) {
    if (!b || typeof b !== "object") return null;
    const x = Number(b.x), y = Number(b.y), w = Number(b.w), h = Number(b.h);
    if (![x, y, w, h].every(Number.isFinite) || w <= 0 || h <= 0) return null;
    const attrs = {};
    if (b.attrs && typeof b.attrs === "object") for (const [k, val] of Object.entries(b.attrs)) attrs[String(k).trim()] = val;
    out.push({ label: String(b.label ?? "").trim(), x, y, w, h, attrs });
  }
  return out;
}

export function boxesToString(boxes) {
  return JSON.stringify(boxes.map(b => {
    const o = { label: b.label, x: r4(b.x), y: r4(b.y), w: r4(b.w), h: r4(b.h) };
    const a = Object.fromEntries(Object.entries(b.attrs || {}).filter(([, v]) => v !== "" && v !== null && v !== undefined));
    if (Object.keys(a).length) o.attrs = a;
    return o;
  }));
}

export function iou(a, b) {
  const ix = Math.max(0, Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x));
  const iy = Math.max(0, Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y));
  const inter = ix * iy;
  const uni = a.w * a.h + b.w * b.h - inter;
  return uni > 0 ? inter / uni : 0;
}

// Pairs drawn boxes with golden boxes that overlap at least t. A same-class pair is preferred, then the larger overlap.
// Each box is used once. Returns [{u, g, iou}].
export function matchBoxes(user, gold, t) {
  const cands = [];
  user.forEach((u, i) => gold.forEach((g, j) => {
    const v = iou(u, g);
    if (v >= t) cands.push({ i, j, v, same: norm(u.label) === norm(g.label) ? 1 : 0 });
  }));
  cands.sort((a, b) => b.same - a.same || b.v - a.v);
  const ui = new Set(), gj = new Set(), pairs = [];
  for (const c of cands) {
    if (ui.has(c.i) || gj.has(c.j)) continue;
    ui.add(c.i); gj.add(c.j); pairs.push({ u: c.i, g: c.j, iou: c.v });
  }
  return pairs;
}

// The full breakdown: counts of boxes found, extra, right classes and right attributes, also per class and per attribute.
export function scoreBoxesDetail(uv, gv, ct, schema = { classes: [] }) {
  const g = parseBoxes(gv), u0 = parseBoxes(uv);
  const empty = { points: 0, possible: 0, found: 0, classRight: 0, golden: 0, drawn: 0, extra: 0, attrRight: 0, attrTotal: 0, perClass: {}, perAttr: {}, pairs: [] };
  if (g === null) return { ...empty, invalidGolden: true };
  const u = u0 || [];
  const d = { ...empty, golden: g.length, drawn: u.length, blank: u0 === null };
  if (u0 === null) {   // a blank answer: nothing found, but the golden boxes still count
    g.forEach(gb => { d.possible += 2 + attrsOf(schema, gb).length; bump(d.perClass, gb.label, 0); attrsOf(schema, gb).forEach(a => bump(d.perAttr, a, 0)); d.attrTotal += attrsOf(schema, gb).length; });
    return d;
  }
  const pairs = matchBoxes(u, g, iouThreshold(ct));
  d.pairs = pairs;
  const byG = new Map(pairs.map(p => [p.g, p.u]));
  g.forEach((gb, j) => {
    const attrs = attrsOf(schema, gb);
    d.possible += 2 + attrs.length;
    d.attrTotal += attrs.length;
    const ui = byG.get(j);
    if (ui === undefined) { bump(d.perClass, gb.label, 0); attrs.forEach(a => bump(d.perAttr, a, 0)); return; }
    const ub = u[ui];
    d.found++; d.points++;
    const right = norm(ub.label) === norm(gb.label);
    if (right) { d.classRight++; d.points++; }
    bump(d.perClass, gb.label, right ? 1 : 0);
    attrs.forEach(a => {
      const ok = right && normVal(findAttr(ub.attrs, a)) === normVal(findAttr(gb.attrs, a));
      if (ok) { d.attrRight++; d.points++; }
      bump(d.perAttr, a, ok ? 1 : 0);
    });
  });
  d.extra = u.length - pairs.length;
  d.possible += d.extra;
  return d;
}
function findAttr(attrs, name) {   // attribute names are matched without regard to case or spaces at the ends
  if (!attrs) return undefined;
  const k = Object.keys(attrs).find(k => norm(k) === norm(name));
  return k === undefined ? undefined : attrs[k];
}
function attrsOf(schema, gb) {   // the attributes that count for a golden box: listed for its class AND given a value in the golden data
  const c = classOf(schema, gb.label);
  if (!c) return [];
  return c.attributes.map(a => a.name).filter(a => normVal(findAttr(gb.attrs, a)) !== "");
}
function bump(m, k, ok) { const e = m[k] || (m[k] = { right: 0, total: 0 }); e.total++; e.right += ok; }

// The three parts and the weighted score from counts: g correct boxes, f found, e extra, c right class, a right attributes, t attributes.
// The same formula is used for one image and, with the counts added up, for a whole contest (see the results view).
export function weightedScore({ g, f, e, c, a, t }, sc = DEFAULT_SCORING) {
  if (g === 0) return { boxes: e === 0 ? 1 : 0, classes: null, attributes: null, score: e === 0 ? 1 : 0 };   // nothing to mark
  const boxes = Math.max(0, f - sc.p * e) / g, classes = c / g, attributes = t > 0 ? a / t : null;
  const W = sc.wb + sc.wc + (attributes === null ? 0 : sc.wa);
  const score = W > 0 ? (sc.wb * boxes + sc.wc * classes + (attributes === null ? 0 : sc.wa * attributes)) / W : 0;
  return { boxes, classes, attributes, score };
}
const countsOf = d => ({ g: d.golden, f: d.found, e: d.extra, c: d.classRight, a: d.attrRight, t: d.attrTotal });

// Score from 0 to 1 for one image (what is saved in responses.score). A blank answer is 0; "nothing to mark" on an empty image is 1.
export function scoreBoxes(uv, gv, ct, schema) {
  const d = scoreBoxesDetail(uv, gv, ct, schema);
  if (d.invalidGolden || d.blank) return 0;
  return weightedScore(countsOf(d), schema?.scoring || DEFAULT_SCORING).score;
}

// The counts saved with each box answer (responses.box_counts), so the results view can add them up across all images:
// g correct boxes, f found, e extra, c right class, a right attributes, t attributes; and the scoring settings used.
export function boxCounts(uv, gv, ct, schema) {
  const d = scoreBoxesDetail(uv, gv, ct, schema);
  const sc = schema?.scoring || DEFAULT_SCORING;
  const k = d.invalidGolden ? { g: 0, f: 0, e: 0, c: 0, a: 0, t: 0 } : d.blank ? { ...countsOf(d), f: 0, e: 0, c: 0, a: 0 } : countsOf(d);
  return { box_counts: { ...k, wb: sc.wb, wc: sc.wc, wa: sc.wa, p: sc.p } };
}

// ── colours ──
const PALETTE = ["#2563eb", "#db2777", "#16a34a", "#ea580c", "#7c3aed", "#0891b2", "#ca8a04", "#dc2626", "#4f46e5", "#0d9488", "#be123c"];
const colourOf = (label, labels) => {
  const i = labels.findIndex(l => norm(l) === norm(label));
  return PALETTE[(i < 0 ? labels.length : i) % PALETTE.length];
};

// Loading state of a picture. A picture already in the browser's cache can finish loading before React's effects run,
// so the state is reset only when the link really changes, and an already-loaded picture is marked ready at once.
function useImageStatus(url) {
  const [st, setSt] = useState("loading");
  const prev = useRef(url);
  useEffect(() => { if (prev.current !== url) { prev.current = url; setSt("loading"); } }, [url]);
  const imgRef = el => { if (el && el.complete && el.naturalWidth > 0) setSt(s => s === "ready" ? s : "ready"); };
  return [st, setSt, imgRef];
}

// A scrollable, zoomable picture with an SVG layer on top. Ctrl (or ⌘) + mouse wheel zooms at the pointer.
function useZoom() {
  const [zoom, setZoom] = useState(1);
  const vp = useRef(null);
  const pending = useRef(null);
  function zoomTo(z, cx, cy) {   // cx, cy: point in the viewport (px) that should stay still
    const el = vp.current; if (!el) { setZoom(z); return; }
    const nz = Math.min(16, Math.max(1, Math.round(z * 100) / 100));
    const r = el.getBoundingClientRect();
    const px = cx ?? r.width / 2, py = cy ?? r.height / 2;
    const fx = (el.scrollLeft + px) / zoom, fy = (el.scrollTop + py) / zoom;   // position at zoom 1
    pending.current = { left: fx * nz - px, top: fy * nz - py };
    setZoom(nz);
  }
  useLayoutEffect(() => {
    const el = vp.current, p = pending.current;
    if (el && p) { el.scrollLeft = p.left; el.scrollTop = p.top; pending.current = null; }
  }, [zoom]);
  useEffect(() => {
    const el = vp.current; if (!el) return;
    function wheel(e) {
      if (!(e.ctrlKey || e.metaKey)) return;
      e.preventDefault();
      const r = el.getBoundingClientRect();
      zoomTo(zoom * (e.deltaY < 0 ? 1.25 : 0.8), e.clientX - r.left, e.clientY - r.top);
    }
    el.addEventListener("wheel", wheel, { passive: false });
    return () => el.removeEventListener("wheel", wheel);
  });
  return { zoom, zoomTo, vp };
}

function ZoomBar({ zoom, zoomTo, extra }) {
  const b = { padding: "2px 9px", fontSize: 13, borderRadius: 6, border: "1px solid var(--border)", background: "#fff", cursor: "pointer" };
  return (
    <div className="fx ac" style={{ gap: 6, flexWrap: "wrap" }}>
      <button type="button" style={b} onClick={() => zoomTo(zoom / 1.5)} disabled={zoom <= 1} title="Zoom out">−</button>
      <span className="xs mono" style={{ minWidth: 42, textAlign: "center" }}>{Math.round(zoom * 100)}%</span>
      <button type="button" style={b} onClick={() => zoomTo(zoom * 1.5)} disabled={zoom >= 16} title="Zoom in">+</button>
      <button type="button" style={b} onClick={() => zoomTo(1)} disabled={zoom === 1}>Fit</button>
      {extra}
      <span className="xs m3">Ctrl + mouse wheel zooms</span>
    </div>
  );
}

const MIN_PX = 3;   // smallest box kept: 3 screen pixels each way (so a click without a drag draws nothing; zoom in for tiny objects)

// ── Drawing tool for participants ──
export function BboxField({ fieldDef, imageUrl, initialValue, disabled, onSave, onImageDone }) {
  const schema = parseSchema(fieldDef.dropdown_values);
  const labels = schema.classes.map(c => c.name);
  const [boxes, setBoxes] = useState(() => parseBoxes(initialValue) || []);
  const [answered, setAnswered] = useState(() => parseBoxes(initialValue) !== null);
  const [sel, setSel] = useState(-1);
  const [label, setLabel] = useState(labels[0] || "");
  const [draft, setDraft] = useState(null);
  const [pan, setPan] = useState(false);
  const [space, setSpace] = useState(false);
  const [imgSt, setImgSt, imgRef] = useImageStatus(imageUrl);
  const [disp, setDisp] = useState({ w: 1, h: 1 });
  const { zoom, zoomTo, vp } = useZoom();
  const svgRef = useRef(null);
  const drag = useRef(null);
  const lastSaved = useRef(initialValue);

  useEffect(() => {   // a new value from outside (another task, or reloaded answers); our own saves coming back are ignored
    if (initialValue === lastSaved.current) return;
    lastSaved.current = initialValue;
    const b = parseBoxes(initialValue);
    setBoxes(b || []); setAnswered(b !== null); setSel(-1);
  }, [initialValue]);

  useEffect(() => {   // the drawn size of the picture, so the corner handles stay the same size on screen at any zoom
    const el = svgRef.current; if (!el || typeof ResizeObserver === "undefined") return;
    const ro = new ResizeObserver(() => setDisp({ w: el.clientWidth || 1, h: el.clientHeight || 1 }));
    ro.observe(el); return () => ro.disconnect();
  }, [imgSt]);

  function commit(next) {
    setBoxes(next); setAnswered(true);
    const v = boxesToString(next);
    lastSaved.current = v;
    onSave(fieldDef.field_name, v);
  }

  function pt(e) {
    const r = svgRef.current.getBoundingClientRect();
    return { x: clamp01((e.clientX - r.left) / r.width), y: clamp01((e.clientY - r.top) / r.height) };
  }

  function down(e, mode, i) {
    if (imgSt !== "ready") return;
    if (pan || space || e.button === 1 || (disabled && mode === "new")) {   // move the picture around
      e.preventDefault();
      svgRef.current.setPointerCapture?.(e.pointerId);
      drag.current = { mode: "pan", sx: e.clientX, sy: e.clientY, sl: vp.current.scrollLeft, st: vp.current.scrollTop };
      return;
    }
    if (disabled) { if (mode !== "new") setSel(i); return; }
    e.preventDefault(); e.stopPropagation();
    svgRef.current.setPointerCapture?.(e.pointerId);
    const p = pt(e);
    // Only the selected box can be moved. Pressing on any other box starts a NEW box (objects overlap in busy scenes);
    // a click there without dragging just selects that box.
    if (mode === "move" && i !== sel) { mode = "new"; }
    if (mode === "new") {
      if (!label) return;
      drag.current = { mode, start: p, clicked: i };
      setDraft({ label, x: p.x, y: p.y, w: 0, h: 0 });
    } else {
      setSel(i);
      drag.current = { mode, i, start: p, orig: { ...boxes[i] } };
    }
  }

  function move(e) {
    const d = drag.current; if (!d) return;
    if (d.mode === "pan") { vp.current.scrollLeft = d.sl - (e.clientX - d.sx); vp.current.scrollTop = d.st - (e.clientY - d.sy); return; }
    const p = pt(e);
    if (d.mode === "new") {
      setDraft({ label, x: Math.min(d.start.x, p.x), y: Math.min(d.start.y, p.y), w: Math.abs(p.x - d.start.x), h: Math.abs(p.y - d.start.y) });
      return;
    }
    const o = d.orig, dx = p.x - d.start.x, dy = p.y - d.start.y;
    let n;
    if (d.mode === "move") {
      n = { ...o, x: clamp01(Math.min(o.x + dx, 1 - o.w)), y: clamp01(Math.min(o.y + dy, 1 - o.h)) };
    } else {   // resize from a corner: "nw", "ne", "sw", "se"
      let x1 = o.x, y1 = o.y, x2 = o.x + o.w, y2 = o.y + o.h;
      if (d.mode.includes("w")) x1 = p.x; if (d.mode.includes("e")) x2 = p.x;
      if (d.mode.includes("n")) y1 = p.y; if (d.mode.includes("s")) y2 = p.y;
      n = { ...o, x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1) };
    }
    setBoxes(bs => bs.map((b, k) => k === d.i ? n : b));
  }

  function up() {
    const d = drag.current; if (!d) return;
    drag.current = null;
    if (d.mode === "pan") return;
    if (d.mode === "new") {
      const b = draft; setDraft(null);
      if (b && b.w * disp.w >= MIN_PX && b.h * disp.h >= MIN_PX) { const next = [...boxes, { ...b, label, attrs: {} }]; commit(next); setSel(next.length - 1); }
      else setSel(d.clicked ?? -1);   // a click without a drag: select the box under the pointer, or nothing
      return;
    }
    const b = boxes[d.i];
    if (b.w * disp.w < MIN_PX || b.h * disp.h < MIN_PX) { commit(boxes.map((x, k) => k === d.i ? d.orig : x)); return; }   // too small: put it back
    if (b.x !== d.orig.x || b.y !== d.orig.y || b.w !== d.orig.w || b.h !== d.orig.h) commit(boxes);
  }

  function remove(i) { commit(boxes.filter((_, k) => k !== i)); setSel(-1); }
  function relabel(i, l) {   // keep only the attributes the new class also has
    const c = classOf(schema, l);
    const keep = new Set((c?.attributes || []).map(a => norm(a.name)));
    commit(boxes.map((b, k) => k === i ? { ...b, label: l, attrs: Object.fromEntries(Object.entries(b.attrs || {}).filter(([n]) => keep.has(norm(n)))) } : b));
  }
  function setAttr(i, name, v) { commit(boxes.map((b, k) => k === i ? { ...b, attrs: { ...(b.attrs || {}), [name]: v } } : b)); }
  const missing = b => (classOf(schema, b.label)?.attributes || []).filter(a => normVal(findAttr(b.attrs, a.name)) === "").length;

  useEffect(() => {
    function kd(e) {
      if (e.target && /input|select|textarea/i.test(e.target.tagName)) return;
      if (e.code === "Space" && imgSt === "ready") { if (!space) setSpace(true); e.preventDefault(); return; }
      if (disabled) return;
      if (/^[1-9]$/.test(e.key) && labels[+e.key - 1]) { setLabel(labels[+e.key - 1]); return; }
      if (sel < 0) return;
      if (e.key === "Delete" || e.key === "Backspace") { e.preventDefault(); remove(sel); }
      if (e.key === "Escape") setSel(-1);
    }
    function ku(e) { if (e.code === "Space") setSpace(false); }
    window.addEventListener("keydown", kd); window.addEventListener("keyup", ku);
    return () => { window.removeEventListener("keydown", kd); window.removeEventListener("keyup", ku); };
  });

  const hx = 8 / disp.w * 100, hy = 8 / disp.h * 100;   // corner handle: 8 px on screen
  const handles = b => b.w * disp.w >= 24 && b.h * disp.h >= 24;   // a box too small on screen shows no handles: zoom in to resize it
  const selBox = sel >= 0 ? boxes[sel] : null;
  const selClass = selBox ? classOf(schema, selBox.label) : null;
  const needAttrs = boxes.filter(b => missing(b) > 0).length;
  const cursor = pan || space ? (drag.current?.mode === "pan" ? "grabbing" : "grab") : disabled ? "default" : "crosshair";
  const btn = on => ({ padding: "3px 10px", borderRadius: 6, fontSize: 12, cursor: "pointer", border: "1px solid var(--border)", background: on ? "var(--text)" : "#fff", color: on ? "#fff" : "var(--text)" });

  return (
    <div>
      <label className="fl">{fieldDef.field_name}</label>
      {schema.error && <div className="xs" style={{ color: "var(--red)", marginBottom: 6 }}>{schema.error}</div>}
      {!imageUrl ? <div className="xs" style={{ color: "var(--red)" }}>No image is set for this item, so boxes cannot be drawn.</div> : (
        <>
          {!disabled && (
            <div className="fx ac wrap" style={{ marginBottom: 8, gap: 6 }}>
              <span className="xs m3">Draw as:</span>
              {labels.length === 0 && <span className="xs" style={{ color: "var(--red)" }}>No classes configured</span>}
              {labels.map((l, k) => (
                <button key={l} type="button" onClick={() => setLabel(l)} title={k < 9 ? `Key ${k + 1}` : ""}
                  style={{ padding: "3px 10px", borderRadius: 14, fontSize: 12, cursor: "pointer",
                    border: `2px solid ${colourOf(l, labels)}`, background: label === l ? colourOf(l, labels) : "#fff",
                    color: label === l ? "#fff" : colourOf(l, labels), fontWeight: 600 }}>{k < 9 ? `${k + 1} ` : ""}{l}</button>
              ))}
            </div>
          )}
          <div style={{ marginBottom: 6 }}>
            <ZoomBar zoom={zoom} zoomTo={zoomTo} extra={
              <button type="button" style={btn(pan)} onClick={() => setPan(p => !p)} title="Or hold the space bar">{pan ? "✋ Moving picture" : "✋ Move picture"}</button>
            } />
          </div>
          {imgSt === "loading" && <div className="xs m3" style={{ padding: 8 }}><span className="sp" /> Loading image…</div>}
          {imgSt === "failed" && <div className="xs" style={{ color: "var(--red)", padding: 8 }}>Could not load this image. <a href={imageUrl} target="_blank" rel="noreferrer">Open it in a new tab</a>.</div>}
          <div ref={vp} style={{ overflow: "auto", maxHeight: "72vh", border: "1px solid var(--border)", borderRadius: 6, background: "#111", display: imgSt === "ready" ? "block" : "none" }}>
            <div style={{ position: "relative", width: `${zoom * 100}%`, lineHeight: 0, userSelect: "none" }}>
              <img ref={imgRef} src={imageUrl} alt="" draggable={false} onLoad={() => { setImgSt("ready"); onImageDone && onImageDone(); }} onError={() => { setImgSt("failed"); onImageDone && onImageDone(); }}
                style={{ width: "100%", display: "block" }} />
              {imgSt === "ready" && (
                <svg ref={svgRef} viewBox="0 0 100 100" preserveAspectRatio="none"
                  style={{ position: "absolute", inset: 0, width: "100%", height: "100%", touchAction: "none", cursor }}
                  onPointerDown={e => down(e, "new")} onPointerMove={move} onPointerUp={up} onPointerCancel={up}>
                  {boxes.map((b, i) => {
                    const c = colourOf(b.label, labels), on = i === sel;
                    return (
                      <g key={i}>
                        <rect x={b.x * 100} y={b.y * 100} width={b.w * 100} height={b.h * 100} fill={c} fillOpacity={on ? 0.25 : 0.06}
                          stroke={on ? "#fff" : c} strokeWidth={on ? 2.5 : 1.5} vectorEffect="non-scaling-stroke"
                          style={{ cursor: pan || space ? "inherit" : disabled ? "pointer" : on ? "move" : "crosshair" }} onPointerDown={e => down(e, "move", i)} />
                        {on && <rect x={b.x * 100} y={b.y * 100} width={b.w * 100} height={b.h * 100} fill="none" stroke={c} strokeWidth={1.5} strokeDasharray="4 3" vectorEffect="non-scaling-stroke" pointerEvents="none" />}
                        {on && !disabled && handles(b) && [["nw", b.x, b.y], ["ne", b.x + b.w, b.y], ["sw", b.x, b.y + b.h], ["se", b.x + b.w, b.y + b.h]].map(([m, px, py]) => (
                          <rect key={m} x={px * 100 - hx / 2} y={py * 100 - hy / 2} width={hx} height={hy} fill="#fff" stroke={c} strokeWidth={1.5}
                            vectorEffect="non-scaling-stroke" style={{ cursor: `${m}-resize` }} onPointerDown={e => down(e, m, i)} />
                        ))}
                      </g>
                    );
                  })}
                  {draft && <rect x={draft.x * 100} y={draft.y * 100} width={draft.w * 100} height={draft.h * 100} fill="none"
                    stroke={colourOf(label, labels)} strokeWidth={1.5} strokeDasharray="5 3" vectorEffect="non-scaling-stroke" />}
                </svg>
              )}
            </div>
          </div>

          {/* the selected box: class and attributes */}
          {selBox && (
            <div style={{ marginTop: 8, padding: "8px 10px", border: `2px solid ${colourOf(selBox.label, labels)}`, borderRadius: 8 }}>
              <div className="fx ac wrap" style={{ gap: 8, marginBottom: selClass?.attributes.length ? 8 : 0 }}>
                <span className="xs fw6">Box {sel + 1}</span>
                {disabled ? <span className="xs">{selBox.label}</span> : (
                  <select value={selBox.label} onChange={e => relabel(sel, e.target.value)} style={{ width: "auto", padding: "2px 6px", fontSize: 12 }}>
                    {!classOf(schema, selBox.label) && <option value={selBox.label}>{selBox.label || "(no class)"}</option>}
                    {labels.map(l => <option key={l} value={l}>{l}</option>)}
                  </select>
                )}
                {!disabled && <button type="button" className="bg bxs" onClick={() => remove(sel)}>Delete box</button>}
                <button type="button" className="bg bxs" onClick={() => setSel(-1)}>Done</button>
              </div>
              {selClass?.attributes.length > 0 && (
                <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill,minmax(170px,1fr))", gap: 6 }}>
                  {selClass.attributes.map(a => {
                    const v = findAttr(selBox.attrs, a.name);
                    const val = Array.isArray(v) ? v[0] ?? "" : v ?? "";
                    return (
                      <label key={a.name} className="xs" style={{ display: "flex", flexDirection: "column", gap: 2 }}>
                        <span className={val ? "m3" : ""} style={val ? {} : { color: "var(--red)", fontWeight: 600 }}>{a.name}</span>
                        <select value={val} disabled={disabled} onChange={e => setAttr(sel, a.name, e.target.value)} style={{ padding: "2px 6px", fontSize: 12 }}>
                          <option value="">Select…</option>
                          {!a.values.some(x => norm(x) === norm(val)) && val && <option value={val}>{val}</option>}
                          {a.values.map(x => <option key={x} value={x}>{x}</option>)}
                        </select>
                      </label>
                    );
                  })}
                </div>
              )}
            </div>
          )}

          {/* all boxes */}
          <div style={{ marginTop: 8 }}>
            <div className="xs m3" style={{ marginBottom: 4 }}>
              {boxes.length === 0
                ? (answered ? "Answer saved: nothing to mark in this image." : disabled ? "No boxes drawn." : "Drag on the image to draw a box. Click a box to select it; then drag it to move it, or drag a corner to resize it. Dragging on an unselected box draws a new box. Hold the space bar (or use Move picture) to move around when zoomed in.")
                : <>{boxes.length} box{boxes.length === 1 ? "" : "es"}{needAttrs > 0 && <span style={{ color: "var(--red)", fontWeight: 600 }}> · {needAttrs} still need attributes</span>}. Click one to {disabled ? "see" : "edit"} it.</>}
            </div>
            {boxes.length > 0 && (
              <div style={{ display: "flex", flexWrap: "wrap", gap: 4, maxHeight: 130, overflowY: "auto" }}>
                {boxes.map((b, i) => {
                  const m = missing(b);
                  return (
                    <button key={i} type="button" onClick={() => setSel(i)}
                      style={{ fontSize: 11, padding: "2px 7px", borderRadius: 10, cursor: "pointer", border: `1.5px solid ${colourOf(b.label, labels)}`,
                        background: i === sel ? colourOf(b.label, labels) : "#fff", color: i === sel ? "#fff" : "var(--text)" }}>
                      {i + 1} {b.label}{m > 0 ? ` ⚠${m}` : ""}
                    </button>
                  );
                })}
              </div>
            )}
            {!disabled && (
              <div className="fx" style={{ gap: 8, marginTop: 6 }}>
                {boxes.length === 0 && !answered && <button type="button" className="bg bxs" onClick={() => commit([])}>Nothing to mark in this image</button>}
                {boxes.length > 0 && <button type="button" className="bg bxs" onClick={() => { if (confirm("Remove all boxes on this image?")) { commit([]); setSel(-1); } }}>Clear all</button>}
              </div>
            )}
          </div>
        </>
      )}
    </div>
  );
}

// ── Box-by-box feedback: one row per box, saying what is right and what is wrong ──
// kind: "right" (found, right class, all attributes right), "attrs" (found, right class, some attributes wrong),
//       "class" (found, wrong class), "missed" (a correct box nobody drew), "extra" (a drawn box that matches no correct box)
export function compareBoxes(uv, gv, ct, schema = { classes: [] }) {
  const u = parseBoxes(uv) || [], g = parseBoxes(gv) || [];
  const t = iouThreshold(ct);
  const pairs = matchBoxes(u, g, t);
  const byU = new Map(pairs.map(p => [p.u, p])), byG = new Map(pairs.map(p => [p.g, p]));
  const best = (b, list) => list.reduce((acc, x, k) => { const v = iou(b, x); return v > acc.v ? { k, v } : acc; }, { k: -1, v: 0 });
  const rows = [];
  g.forEach((gb, j) => {
    const p = byG.get(j);
    if (!p) { const bu = best(gb, u); rows.push({ kind: "missed", g: j, u: null, iou: bu.v, near: bu.k, gLabel: gb.label }); return; }
    const ub = u[p.u];
    const right = norm(ub.label) === norm(gb.label);
    const attrs = attrsOf(schema, gb).map(a => ({ name: a, mine: findAttr(ub.attrs, a), correct: findAttr(gb.attrs, a) }))
      .map(x => ({ ...x, ok: right && normVal(x.mine) === normVal(x.correct) }));
    const kind = !right ? "class" : attrs.some(a => !a.ok) ? "attrs" : "right";
    rows.push({ kind, g: j, u: p.u, iou: p.iou, gLabel: gb.label, uLabel: ub.label, attrs });
  });
  u.forEach((ub, i) => {
    if (byU.has(i)) return;
    const bg = best(ub, g);
    rows.push({ kind: "extra", g: null, u: i, iou: bg.v, near: bg.k, uLabel: ub.label });
  });
  const order = { class: 0, missed: 1, extra: 2, attrs: 3, right: 4 };
  rows.sort((a, b) => order[a.kind] - order[b.kind] || (a.g ?? 1e9) - (b.g ?? 1e9) || (a.u ?? 1e9) - (b.u ?? 1e9));
  return { rows, threshold: t, u, g };
}

const KIND = {
  right:  { text: "Right",            colour: "#16a34a" },
  attrs:  { text: "Attributes wrong", colour: "#ca8a04" },
  class:  { text: "Wrong class",      colour: "#ea580c" },
  missed: { text: "Missed",           colour: "#dc2626" },
  extra:  { text: "Extra box",        colour: "#7c3aed" },
};
const pct = v => `${Math.round(v * 100)}%`;
const show = v => Array.isArray(v) ? v.join(", ") : (v === undefined || v === null || v === "" ? "(not set)" : String(v));

// ── Read-only view after Validate: the correct boxes and the person's boxes, with box-by-box feedback ──
// showMatch=false (scores later): only both sets of boxes, with no right/wrong colours, figures or feedback.
export function BboxCompare({ imageUrl, userValue, goldenValue, dropdownValues, comparisonType, showMatch = true }) {
  const schema = parseSchema(dropdownValues);
  const labels = schema.classes.map(c => c.name);
  const [st, setSt, imgRef] = useImageStatus(imageUrl);
  const { zoom, zoomTo, vp } = useZoom();
  const [view, setView] = useState("both");
  const [filter, setFilter] = useState("mistakes");
  const [selRow, setSelRow] = useState(null);
  const d = scoreBoxesDetail(userValue, goldenValue, comparisonType, schema);
  const { rows, threshold, u, g } = compareBoxes(userValue, goldenValue, comparisonType, schema);
  const rowOfU = new Map(rows.filter(r => r.u !== null).map(r => [r.u, r]));
  const rowOfG = new Map(rows.filter(r => r.g !== null).map(r => [r.g, r]));
  const sel = selRow !== null ? rows[selRow] : null;
  const counts = Object.fromEntries(Object.keys(KIND).map(k => [k, rows.filter(r => r.kind === k).length]));
  const shown = rows.map((r, k) => [r, k]).filter(([r]) => filter === "all" || r.kind === filter || (filter === "mistakes" && r.kind !== "right"));

  function pick(k) {   // select a row and bring its box into view (zoomed in a little if it is small)
    setSelRow(k);
    const r = rows[k]; const b = r.g !== null ? g[r.g] : u[r.u];
    const el = vp.current; if (!el || !b) return;
    const w = el.clientWidth, want = Math.min(16, Math.max(zoom, b.w * zoom * w < 40 ? 40 / (b.w * w) : zoom));
    const z = Math.round(want * 100) / 100;
    const cx = (b.x + b.w / 2), cy = (b.y + b.h / 2);
    if (z !== zoom) zoomTo(z);
    setTimeout(() => {
      const inner = el.firstChild; if (!inner) return;
      el.scrollLeft = cx * inner.clientWidth - el.clientWidth / 2;
      el.scrollTop = cy * inner.clientHeight - el.clientHeight / 2;
    }, 30);
  }
  const btn = on => ({ padding: "2px 8px", borderRadius: 6, fontSize: 12, cursor: "pointer", border: "1px solid var(--border)", background: on ? "#1a1d2e" : "#fff", color: on ? "#fff" : "#1a1d2e" });
  const isSelU = i => sel && sel.u === i, isSelG = j => sel && sel.g === j;
  const colU = i => !showMatch ? colourOf(u[i].label, labels) : KIND[rowOfU.get(i)?.kind || "extra"].colour;

  return (
    <div>
      {showMatch && (
        <div className="xs" style={{ marginBottom: 6, lineHeight: 1.6 }}>
          {(() => { const ws = weightedScore(countsOf(d), schema.scoring || DEFAULT_SCORING); const sc = schema.scoring || DEFAULT_SCORING; return (<>
            <div><b>Image score {pct(ws.score)}</b>
              <span className="m3"> · Boxes {pct(ws.boxes)} ({sc.wb}%) · Classes {ws.classes === null ? "—" : pct(ws.classes)} ({sc.wc}%){ws.attributes !== null && <> · Attributes {pct(ws.attributes)} ({sc.wa}%)</>}</span></div>
            <div>Found <b>{d.found}</b> of {d.golden} boxes
              {d.extra > 0 && <> · <span style={{ color: KIND.extra.colour }}>{d.extra} extra</span> (each costs {sc.p} of a box)</>}
              {" "}· right class <b>{d.classRight}</b> of {d.golden}
              {d.attrTotal > 0 && <> · attributes right <b>{d.attrRight}</b> of {d.attrTotal}</>}
              <span className="m3"> · a box is found when it overlaps a correct box by at least {pct(threshold)} (IoU)</span></div>
          </>); })()}
        </div>
      )}
      <div style={{ marginBottom: 6 }}>
        <ZoomBar zoom={zoom} zoomTo={zoomTo} extra={<>
          <button type="button" style={btn(view === "both")} onClick={() => setView("both")}>Both</button>
          <button type="button" style={btn(view === "mine")} onClick={() => setView("mine")}>Mine</button>
          <button type="button" style={btn(view === "correct")} onClick={() => setView("correct")}>Correct</button>
        </>} />
      </div>
      {imageUrl && (
        <div ref={vp} style={{ overflow: "auto", maxHeight: "70vh", border: "1px solid var(--border)", borderRadius: 6, background: "#111" }}>
          <div style={{ position: "relative", width: `${zoom * 100}%`, lineHeight: 0 }}>
            {st === "failed" && <div className="xs" style={{ color: "var(--red)", lineHeight: 1.4, padding: 8 }}>Could not load this image.</div>}
            <img ref={imgRef} src={imageUrl} alt="" draggable={false} onLoad={() => setSt("ready")} onError={() => setSt("failed")}
              style={{ width: "100%", display: st === "ready" ? "block" : "none" }} />
            {st === "ready" && (
              <svg viewBox="0 0 100 100" preserveAspectRatio="none" style={{ position: "absolute", inset: 0, width: "100%", height: "100%" }}>
                {view !== "mine" && g.map((b, j) => {
                  const r = rowOfG.get(j), on = isSelG(j);
                  const c = !showMatch ? "#fff" : r?.kind === "missed" ? KIND.missed.colour : "#fff";
                  return <rect key={"g" + j} x={b.x * 100} y={b.y * 100} width={b.w * 100} height={b.h * 100} fill={on ? c : "transparent"} fillOpacity={on ? 0.2 : 0}
                    stroke={c} strokeWidth={on ? 3 : 1.5} strokeDasharray="4 3" vectorEffect="non-scaling-stroke"
                    style={{ cursor: showMatch ? "pointer" : "default" }} onClick={() => showMatch && r && pick(rows.indexOf(r))} />;
                })}
                {view !== "correct" && u.map((b, i) => {
                  const r = rowOfU.get(i), on = isSelU(i);
                  return <rect key={"u" + i} x={b.x * 100} y={b.y * 100} width={b.w * 100} height={b.h * 100} fill={colU(i)} fillOpacity={on ? 0.3 : 0.1}
                    stroke={on ? "#fff" : colU(i)} strokeWidth={on ? 3 : 1.5} vectorEffect="non-scaling-stroke"
                    style={{ cursor: showMatch ? "pointer" : "default" }} onClick={() => showMatch && r && pick(rows.indexOf(r))} />;
                })}
              </svg>
            )}
          </div>
        </div>
      )}
      <div className="xs m3" style={{ marginTop: 4, lineHeight: 1.5 }}>
        Dashed: correct boxes{showMatch ? " (red dashed = missed)" : ""}. Solid: your boxes
        {showMatch ? <> — {Object.entries(KIND).filter(([k]) => k !== "missed").map(([k, v]) => <span key={k} style={{ color: v.colour, fontWeight: 600, marginRight: 8 }}>■ {v.text}</span>)}. Click any box to see why.</> : "."}
      </div>

      {showMatch && sel && (   // the selected box, explained
        <div style={{ marginTop: 8, padding: "8px 10px", borderRadius: 8, border: `2px solid ${KIND[sel.kind].colour}` }}>
          <div className="xs fw6" style={{ color: KIND[sel.kind].colour, marginBottom: 4 }}>{KIND[sel.kind].text}</div>
          <div className="xs" style={{ lineHeight: 1.6 }}>
            {sel.kind === "missed" && <>Correct box {sel.g + 1} (<b>{sel.gLabel}</b>) was not found. {sel.near >= 0 && sel.iou > 0
              ? <>Your closest box is box {sel.near + 1} ({u[sel.near].label}), overlapping only {pct(sel.iou)}; at least {pct(threshold)} is needed.</>
              : <>None of your boxes overlaps it.</>}</>}
            {sel.kind === "extra" && <>Your box {sel.u + 1} (<b>{sel.uLabel}</b>) does not match any correct box. {sel.near >= 0 && sel.iou > 0
              ? <>The closest correct box is box {sel.near + 1} ({g[sel.near].label}), overlapping {pct(sel.iou)}; at least {pct(threshold)} is needed{rowOfG.get(sel.near)?.u !== null && rowOfG.get(sel.near)?.u !== undefined ? <>, and that box is already matched by your box {rowOfG.get(sel.near).u + 1}</> : null}.</>
              : <>There is no correct box there.</>}</>}
            {(sel.kind === "right" || sel.kind === "attrs" || sel.kind === "class") && <>
              Your box {sel.u + 1} matches correct box {sel.g + 1} · overlap (IoU) <b>{pct(sel.iou)}</b> ✓ ·
              class: yours <b>{sel.uLabel}</b>, correct <b>{sel.gLabel}</b> {sel.kind === "class" ? "✗" : "✓"}
              {sel.attrs.length > 0 && (
                <table style={{ marginTop: 6, borderCollapse: "collapse", fontSize: 12 }}>
                  <thead><tr><th style={{ textAlign: "left", paddingRight: 14 }}>Attribute</th><th style={{ textAlign: "left", paddingRight: 14 }}>Yours</th><th style={{ textAlign: "left", paddingRight: 14 }}>Correct</th><th /></tr></thead>
                  <tbody>{sel.attrs.map(a => (
                    <tr key={a.name} style={{ color: a.ok ? "inherit" : "#dc2626" }}>
                      <td style={{ paddingRight: 14 }}>{a.name}</td><td style={{ paddingRight: 14 }}>{sel.kind === "class" ? "—" : show(a.mine)}</td>
                      <td style={{ paddingRight: 14 }}>{show(a.correct)}</td><td>{a.ok ? "✓" : "✗"}</td>
                    </tr>))}</tbody>
                </table>
              )}
              {sel.kind === "class" && sel.attrs.length > 0 && <div className="m3" style={{ marginTop: 4 }}>Attributes count only when the class is right.</div>}
            </>}
          </div>
        </div>
      )}

      {showMatch && rows.length > 0 && (   // every box in a list
        <div style={{ marginTop: 8 }}>
          <div className="fx ac wrap" style={{ gap: 6, marginBottom: 6 }}>
            <button type="button" style={btn(filter === "mistakes")} onClick={() => setFilter("mistakes")}>Mistakes ({rows.length - counts.right})</button>
            {Object.entries(KIND).map(([k, v]) => counts[k] > 0 && (
              <button key={k} type="button" style={btn(filter === k)} onClick={() => setFilter(k)}>{v.text} ({counts[k]})</button>
            ))}
            <button type="button" style={btn(filter === "all")} onClick={() => setFilter("all")}>All ({rows.length})</button>
          </div>
          <div style={{ maxHeight: 260, overflowY: "auto", border: "1px solid var(--border)", borderRadius: 6 }}>
            <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
              <thead style={{ position: "sticky", top: 0, background: "#f0f2f8" }}>
                <tr>{["Result", "Your box", "Correct box", "Overlap (IoU)", "Attributes"].map(h => <th key={h} style={{ textAlign: "left", padding: "4px 8px" }}>{h}</th>)}</tr>
              </thead>
              <tbody>
                {shown.length === 0 && <tr><td colSpan={5} style={{ padding: 8 }} className="m3">Nothing here.</td></tr>}
                {shown.map(([r, k]) => {
                  const wrongA = (r.attrs || []).filter(a => !a.ok);
                  return (
                    <tr key={k} onClick={() => pick(k)} style={{ cursor: "pointer", background: k === selRow ? "#e4e7f2" : "transparent", borderTop: "1px solid var(--border)" }}>
                      <td style={{ padding: "3px 8px", color: KIND[r.kind].colour, fontWeight: 600, whiteSpace: "nowrap" }}>{KIND[r.kind].text}</td>
                      <td style={{ padding: "3px 8px" }}>{r.u !== null ? `${r.u + 1} · ${r.uLabel}` : "—"}</td>
                      <td style={{ padding: "3px 8px" }}>{r.g !== null ? `${r.g + 1} · ${r.gLabel}` : "—"}</td>
                      <td style={{ padding: "3px 8px" }}>{r.iou > 0 ? pct(r.iou) : "—"}{(r.kind === "missed" || r.kind === "extra") && r.iou > 0 ? " (too low)" : ""}</td>
                      <td style={{ padding: "3px 8px" }}>{r.attrs?.length ? (r.kind === "class" ? "not counted" : wrongA.length ? wrongA.map(a => a.name).join(", ") + " wrong" : "all right") : "—"}</td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
}

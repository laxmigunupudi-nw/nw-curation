"""Turns a Taskmonk bounding-box export into a NextChallenge domain: a golden file and a config file.

Usage (Python 3 with openpyxl):
  python tools/taskmonk_bbox_to_golden.py EXPORT.json LINKS.xlsx CLASSES.xlsx OUT_NAME [--iou 0.5] [--column Annotations]

  EXPORT.json   Taskmonk output: one record per image, boxes in the "Annotations" column (the final, reviewed boxes).
  LINKS.xlsx    two columns: image name (e.g. 1020) and its public link.
  CLASSES.xlsx  the class sheet: classes | attributes | attribute_values | ... (one row per class and attribute).
                Only the classes and attributes listed here are asked for and scored.
  OUT_NAME      writes golden_<OUT_NAME>.xlsx and config_<OUT_NAME>.xlsx, and prints a report.
  --weights 40,30,30 and --extra-penalty 0.25 set the scoring (boxes, classes, attributes; cost of one extra box).
"""
import json, sys, argparse, collections, os
import openpyxl

EXCEL_CELL_LIMIT = 32767

def clean(s):
    return " ".join(str(s or "").split())

def load_classes(path, export_classes):
    """Reads the class sheet. Fixes two known slips and reports them: spaces around names,
    and an attribute written in the class column (e.g. 'pillion rider' under Rider)."""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = next((w for w in wb if w.max_row > 1 and str(w.cell(1, 1).value or "").strip().lower() == "classes"), None)
    if ws is None:
        sys.exit("No sheet with a 'classes' column found in " + path)
    order, classes, notes = [], {}, []
    last = None
    for cls, attr, vals, *_ in ws.iter_rows(min_row=2, values_only=True):
        cls, attr = clean(cls), clean(attr)
        if not cls and not attr:
            continue
        if cls and not attr and last and cls not in classes:
            # an attribute name that slipped into the class column: give it to the class above, values from the export
            vals2 = export_classes.get(last, {}).get(cls.lower())
            notes.append(f"Row '{cls}' has no attribute; read as attribute '{cls}' of class '{last}'"
                         + (f" with values {vals2} (from the Taskmonk export)." if vals2 else " (no values found; it is left out)."))
            if vals2:
                classes[last].append({"name": cls, "values": vals2})
            continue
        if cls not in classes:
            classes[cls] = []; order.append(cls)
        last = cls
        if attr:
            values = [clean(v) for v in str(vals or "").split(",") if clean(v)]
            if not values:
                values = export_classes.get(cls, {}).get(attr.lower()) or []
                notes.append(f"'{cls}' / '{attr}' has no values in the sheet; " + (f"used {values} from the export." if values else "none found."))
            classes[cls].append({"name": attr, "values": values})
    return [{"name": c, "attributes": classes[c]} for c in order], notes

def export_class_values(rec):
    """Attribute values per class from the 'Classes' column of the Taskmonk export (used only to fill gaps)."""
    out = {}
    try:
        cl = json.loads(rec.get("Classes") or "{}")
    except Exception:
        return out
    for name, spec in cl.items():
        try:
            spec = json.loads(spec) if isinstance(spec, str) else spec
        except Exception:
            continue
        if not isinstance(spec, dict):
            continue
        m = {}
        for a in spec.get("attributes", []):
            pv = a.get("possible_value") or []
            vals = [clean(v) for p in pv for v in str(p).split(",") if clean(v)]
            m[clean(a.get("name")).lower()] = vals
        out[clean(name)] = m
    return out

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("export"); ap.add_argument("links"); ap.add_argument("classes"); ap.add_argument("name")
    ap.add_argument("--iou", default="0.5"); ap.add_argument("--column", default="Annotations")
    ap.add_argument("--field", default="Objects"); ap.add_argument("--category", default="Image annotation")
    ap.add_argument("--weights", default="40,30,30", help="boxes,classes,attributes weights (default 40,30,30)")
    ap.add_argument("--extra-penalty", type=float, default=0.25, help="what one extra box costs, as a share of one box (default 0.25)")
    a = ap.parse_args()

    recs = json.load(open(a.export, encoding="utf-8"))
    exp_cls = export_class_values(recs[0]) if recs else {}
    classes, notes = load_classes(a.classes, exp_cls)
    cls_by = {c["name"].lower(): c for c in classes}

    lwb = openpyxl.load_workbook(a.links, data_only=True); lws = lwb.worksheets[0]
    links = {}
    for row in lws.iter_rows(min_row=2, values_only=True):
        if row and row[0] is not None and row[1]:
            links[os.path.splitext(clean(row[0]))[0]] = clean(row[1])

    report = collections.defaultdict(collections.Counter)
    rows, problems = [], []
    for rec in recs:
        media = clean(rec.get("MediaUrl")).rsplit("/", 1)[-1]
        key = os.path.splitext(media)[0]
        link = links.get(key)
        if not link:
            problems.append(f"No link for image {media}"); continue
        if os.path.splitext(link.split("?")[0])[1].lower() != os.path.splitext(media)[1].lower():
            problems.append(f"{media}: the link's file type differs ({link}). Check it is the same picture.")
        raw = rec.get(a.column)
        anns = json.loads(raw) if isinstance(raw, str) and raw.strip() else (raw or [])
        boxes = []
        for b in anns:
            if b.get("shape") != "rectangle":
                problems.append(f"{media}: a '{b.get('shape')}' shape was skipped (only rectangles are supported)"); continue
            xs = [p[0] for p in b["points"]]; ys = [p[1] for p in b["points"]]
            lab = clean((b.get("label") or [""])[0])
            c = cls_by.get(lab.lower())
            report["boxes per class"][lab] += 1
            if not c:
                problems.append(f"{media}: class '{lab}' is not in the class sheet; the box is kept, but its attributes are not scored")
            attrs = {}
            for k, v in (b.get("attributes") or {}).items():
                k2 = clean(k)
                vals = [clean(x) for x in (v if isinstance(v, list) else [v]) if clean(x)]
                if not vals:
                    continue
                attrs[k2] = vals[0] if len(vals) == 1 else vals
                if c:
                    ca = next((x for x in c["attributes"] if x["name"].lower() == k2.lower()), None)
                    if ca is None:
                        report["attributes in the export but not in the sheet (not scored)"][f"{lab}/{k2}"] += 1
                    elif any(x.lower() not in [y.lower() for y in ca["values"]] for x in vals):
                        problems.append(f"{media}: {lab}/{k2} = {vals} is not one of {ca['values']}")
            x0, x1, y0, y1 = min(xs), max(xs), min(ys), max(ys)
            x0, y0 = max(0.0, x0), max(0.0, y0); x1, y1 = min(1.0, x1), min(1.0, y1)
            box = {"label": c["name"] if c else lab, "x": round(x0, 5), "y": round(y0, 5), "w": round(x1 - x0, 5), "h": round(y1 - y0, 5)}
            if box["w"] <= 0 or box["h"] <= 0:
                problems.append(f"{media}: a box of zero size was skipped"); continue
            if attrs:
                box["attrs"] = attrs
            boxes.append(box)
        golden = json.dumps(boxes, separators=(",", ":"))
        if len(golden) > EXCEL_CELL_LIMIT:
            problems.append(f"{media}: {len(boxes)} boxes are too long for one Excel cell ({len(golden)} characters)")
        rows.append([key, a.category, link, golden, len(boxes)])

    # golden file
    gwb = openpyxl.Workbook(); g = gwb.active; g.title = "Golden"
    g.append(["Item ID", "Category", "Image", a.field])
    for r in rows:
        g.append(r[:4])
    g.column_dimensions["C"].width = 70; g.column_dimensions["D"].width = 100
    gout = f"golden_{a.name}.xlsx"; gwb.save(gout)

    # config file: the image, and one bbox answer box whose Dropdown Values hold the classes and attributes
    wb, wc, wa = [float(x) for x in a.weights.split(",")]
    scoring = {"weights": {"boxes": wb, "classes": wc, "attributes": wa}, "extra_penalty": a.extra_penalty}
    schema = json.dumps({"classes": classes, "scoring": scoring}, separators=(",", ":"))
    cwb = openpyxl.Workbook(); c = cwb.active; c.title = "Config"
    c.append(["Field Name", "Field Role", "Input Type", "Comparison Type", "Dropdown Values", "Display Order"])
    c.append(["Image", "image", "as_is", "as_is", None, 1])
    c.append([a.field, "curate", "bbox", f"iou:{a.iou}", schema, 2])
    cout = f"config_{a.name}.xlsx"; cwb.save(cout)

    print(f"Wrote {gout} ({len(rows)} images, {sum(r[4] for r in rows)} boxes) and {cout}")
    print("Boxes per image:", {r[0]: r[4] for r in rows})
    print("Scoring:", scoring)
    print("Classes (hotkey order):", [x["name"] for x in classes])
    for x in classes:
        print(f"  {x['name']}: " + ", ".join(f"{t['name']} {t['values']}" for t in x["attributes"]))
    for k, cnt in report.items():
        print(k + ":", dict(cnt))
    for n in notes:
        print("NOTE:", n)
    for p in sorted(set(problems)):
        print("CHECK:", p)

if __name__ == "__main__":
    main()

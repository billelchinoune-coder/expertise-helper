# -*- coding: utf-8 -*-
"""Read-only AutoCAD COM inspector used to build benchmark reference JSON."""
import os, sys, json, time, math, shutil
sys.path.insert(0, r"C:/Users/Bill/Desktop/_expertise_app")
import cadplan


def num(v):
    try:
        f = float(v)
        return round(f, 4) if math.isfinite(f) else None
    except Exception:
        return None


def pt(v):
    try:
        return [round(float(v[0]), 3), round(float(v[1]), 3), round(float(v[2]), 3)]
    except Exception:
        try:
            return [round(float(v[0]), 3), round(float(v[1]), 3)]
        except Exception:
            return None


def bb(e):
    try:
        mn, mx = e.GetBoundingBox()
        return {"min": pt(mn)[:2], "max": pt(mx)[:2]}
    except Exception:
        return None


def get(o, name, default=None):
    try:
        v = getattr(o, name)
        if isinstance(v, (int, float, str, bool)) or v is None:
            return v
        return v
    except Exception:
        return default


def inspect(path, out_json):
    acad = cadplan.attach()
    doc = acad.Documents.Open(path, True)
    time.sleep(0.8)
    try:
        info = {"path": path, "dwgname": str(doc.GetVariable("DWGNAME")), "entities": [], "layers": [],
                "blocks": [], "blockrefs": [], "texts": [], "summary": {}}
        try:
            for i in range(doc.Layers.Count):
                l = doc.Layers.Item(i)
                info["layers"].append({"name": str(l.Name), "color": get(l, "Color"), "linetype": get(l, "Linetype"),
                                       "lineweight": get(l, "Lineweight"), "on": get(l, "LayerOn")})
        except Exception as ex:
            info["layer_error"] = repr(ex)
        try:
            for i in range(doc.Blocks.Count):
                b = doc.Blocks.Item(i)
                try:
                    info["blocks"].append({"name": str(b.Name), "count": int(b.Count)})
                except Exception:
                    info["blocks"].append({"name": str(b.Name)})
        except Exception as ex:
            info["block_error"] = repr(ex)
        ms = doc.ModelSpace
        cnt = int(ms.Count)
        info["summary"]["modelspace_count"] = cnt
        by = {}
        byc = {}
        for i in range(cnt):
            try:
                e = ms.Item(i)
            except Exception:
                continue
            en = str(get(e, "EntityName", "?"))
            lay = str(get(e, "Layer", ""))
            col = get(e, "Color", None)
            rec = {"i": i, "type": en, "layer": lay, "color": col, "bb": bb(e)}
            if en in ("AcDbPolyline", "AcDb2dPolyline", "AcDbLine"):
                rec["closed"] = bool(get(e, "Closed", False)) if en != "AcDbLine" else False
                rec["constwidth"] = num(get(e, "ConstantWidth", None))
                rec["area"] = num(get(e, "Area", None))
                rec["length"] = num(get(e, "Length", None))
                try:
                    co = e.Coordinates
                    rec["points"] = [[round(float(co[j]), 3), round(float(co[j + 1]), 3)] for j in range(0, len(co), 2)]
                except Exception:
                    pass
            elif en == "AcDbText":
                rec["text"] = str(get(e, "TextString", ""))
                rec["height"] = num(get(e, "Height", None))
                rec["rotation"] = num(get(e, "Rotation", None))
                rec["insertion"] = pt(get(e, "InsertionPoint", None))
            elif en == "AcDbMText":
                rec["text"] = str(get(e, "TextString", ""))
                rec["height"] = num(get(e, "Height", None))
                rec["rotation"] = num(get(e, "Rotation", None))
                rec["attachment"] = get(e, "AttachmentPoint", None)
                rec["insertion"] = pt(get(e, "InsertionPoint", None))
                rec["width"] = num(get(e, "Width", None))
            elif en == "AcDbHatch":
                rec["pattern"] = str(get(e, "PatternName", ""))
                rec["pattern_scale"] = num(get(e, "PatternScale", None))
                rec["angle"] = num(get(e, "PatternAngle", None))
                rec["solid"] = bool(get(e, "Solid", False)) if hasattr(e, "Solid") else None
                rec["area"] = num(get(e, "Area", None))
                try:
                    loops = {}
                    for k in range(min(4, int(e.NumberOfLoops))):
                        try:
                            loops[k] = [list(map(lambda z: round(float(z), 3), p)) for p in e.GetLoopAt(k)]
                        except Exception:
                            pass
                    if loops:
                        rec["loops"] = loops
                except Exception:
                    pass
            elif en == "AcDbRasterImage":
                rec["image_file"] = str(get(e, "ImageFile", ""))
                rec["image_size"] = pt(get(e, "ImageSize", None))
                rec["origin"] = pt(get(e, "Origin", None))
                rec["image_width"] = num(get(e, "ImageWidth", None))
                rec["image_height"] = num(get(e, "ImageHeight", None))
                rec["rotation"] = num(get(e, "Rotation", None))
            elif en == "AcDbBlockReference":
                rec["name"] = str(get(e, "Name", ""))
                rec["insertion"] = pt(get(e, "InsertionPoint", None))
                rec["rotation"] = num(get(e, "Rotation", None))
                rec["scale"] = [num(get(e, "XScaleFactor", None)), num(get(e, "YScaleFactor", None))]
                info["blockrefs"].append(rec)
            info["entities"].append(rec)
            by[en] = by.get(en, 0) + 1
            key = "%s|%s|%s" % (lay, en, col)
            byc[key] = byc.get(key, 0) + 1
            if en in ("AcDbText", "AcDbMText"):
                info["texts"].append({"type": en, "text": rec.get("text", ""), "height": rec.get("height"),
                                      "layer": lay, "color": col, "rotation": rec.get("rotation"),
                                      "attachment": rec.get("attachment"), "insertion": rec.get("insertion"),
                                      "bb": rec.get("bb")})
        info["summary"]["by_type"] = by
        info["summary"]["by_layer_type_color"] = byc
        info["summary"]["hatches"] = [{"pattern": r.get("pattern"), "scale": r.get("pattern_scale"),
                                       "color": r.get("color"), "area": r.get("area"), "bb": r.get("bb")}
                                      for r in info["entities"] if r["type"] == "AcDbHatch"]
        info["summary"]["polylines_red"] = [r for r in info["entities"]
                                            if r["type"] in ("AcDbPolyline", "AcDb2dPolyline", "AcDbLine")
                                            and str(r.get("color")) in ("1", "1.0")]
        with open(out_json, "w", encoding="utf-8") as f:
            json.dump(info, f, ensure_ascii=False, indent=1)
        s = info["summary"]
        print("OK", os.path.basename(path), "ents", cnt, "types", {k: v for k, v in by.items() if v >= 5} or by,
              "red", len(s["polylines_red"]), "hatches", len(s["hatches"]), "->", out_json)
        return info
    finally:
        try:
            doc.Close(False)
        except Exception:
            pass


if __name__ == "__main__":
    src, dst = sys.argv[1], sys.argv[2]
    inspect(src, dst)

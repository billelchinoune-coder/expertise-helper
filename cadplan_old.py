# -*- coding: utf-8 -*-
"""AutoCAD automation: build clean A3 sheet template and generate filled plan DWG."""
import os, re, shutil, time, math
import win32com.client
from win32com.client import VARIANT, pythoncom

APP_DIR = os.path.dirname(os.path.abspath(__file__))
TPL_DIR = os.path.join(APP_DIR, "templates")
os.makedirs(TPL_DIR, exist_ok=True)
SHEET_BASE = os.path.join(TPL_DIR, "sheet_base.dwg")
SHEET_SRC = r"D:\arch\SALEH BEY\قطعة أرض\6549-MSAHEL HICHEM\Dessin1.dwg"

WINDOW = (3185.2, 1607.1, 3455.2, 1836.3)   # map window inside A3 sheet
SHEET = (3165.2, 1578.5, 3585.2, 1875.5)
INSET = (3467.0, 1640.0, 3563.0, 1726.0)     # satellite image box in title column

def attach(visible=True):
    try:
        pythoncom.CoInitialize()
    except Exception:
        pass
    try:
        acad = win32com.client.GetActiveObject("AutoCAD.Application")
    except Exception:
        acad = win32com.client.Dispatch("AutoCAD.Application")
        acad.Visible = visible
    try:
        acad.Visible = True
    except Exception:
        pass
    return acad

def doc_exists(acad, path):
    want = os.path.normcase(os.path.abspath(path))
    try:
        for i in range(acad.Documents.Count):
            d = acad.Documents.Item(i)
            try:
                fn = d.FullName
                if fn and os.path.normcase(os.path.abspath(fn)) == want:
                    return True
            except Exception:
                pass
    except Exception:
        pass
    return False

def open_or_get(acad, path, retries=4):
    """Return already-open document for path, else open it (with COM busy retries)."""
    want = os.path.normcase(os.path.abspath(path))
    last = None
    for attempt in range(retries):
        try:
            for i in range(acad.Documents.Count):
                d = acad.Documents.Item(i)
                try:
                    fn = d.FullName
                    if fn and os.path.normcase(os.path.abspath(fn)) == want:
                        return d
                except Exception:
                    pass
            return acad.Documents.Open(path.replace("\\", "/"))
        except Exception as ex:
            last = ex
            time.sleep(1.2)
    raise last

def plain(t):
    t = t or ""
    t = re.sub(r"\\[A-Za-z][^;]*;", "", t)
    t = re.sub(r"\\[A-Za-z0-9|\.\-;,]+;?", "", t)
    t = t.replace("{", "").replace("}", "").replace("\\P", " ")
    return re.sub(r"\s+", " ", t).strip()

def fmt_mtext(text, color=None):
    c = f"\\C{color};" if color is not None else ""
    return "{\\fArial|b0|i0|c178|p34;" + c + text + "}"

def _ent_bbox(e):
    try:
        on = e.ObjectName
        if on == "AcDbLine":
            a, b = e.StartPoint, e.EndPoint
            return (min(a[0], b[0]), min(a[1], b[1]), max(a[0], b[0]), max(a[1], b[1]))
        if on == "AcDbPolyline":
            c = list(e.Coordinates)
            xs = c[0::2]; ys = c[1::2]
            return (min(xs), min(ys), max(xs), max(ys))
        if on in ("AcDbText", "AcDbMText"):
            p = e.InsertionPoint
            return (p[0], p[1], p[0], p[1])
        if on == "AcDbCircle":
            p = e.Center; r = float(e.Radius)
            return (p[0] - r, p[1] - r, p[0] + r, p[1] + r)
        mn, mx = e.GetBoundingBox()
        return (mn[0], mn[1], mx[0], mx[1])
    except Exception:
        return None

def build_sheet_base():
    """Derive a clean A3 sheet (frame, cartouche, table, legend) from a finished plan."""
    shutil.copyfile(SHEET_SRC, SHEET_BASE)
    acad = attach()
    doc = open_or_get(acad, SHEET_BASE)
    time.sleep(1.0)
    ms = doc.ModelSpace
    to_del = []
    for i in range(ms.Count):
        e = ms.Item(i)
        on = e.ObjectName
        if on == "AcDbRasterImage":
            to_del.append(e); continue
        bb = _ent_bbox(e)
        if not bb:
            continue
        x0, y0, x1, y1 = bb
        # delete entities outside the outer sheet
        if x1 < SHEET[0] - 1 or x0 > SHEET[2] + 1 or y1 < SHEET[1] - 1 or y0 > SHEET[3] + 1:
            to_del.append(e); continue
        # inside map window interior -> old drawing, remove (keep window border polylines themselves)
        inside_window = (x0 > WINDOW[0] + 2 and x1 < WINDOW[2] - 2 and y0 > WINDOW[1] + 2 and y1 < WINDOW[3] - 2)
        if inside_window:
            to_del.append(e); continue
    for e in to_del:
        try:
            e.Delete()
        except Exception:
            pass
    doc.Save()
    print("sheet base built; deleted", len(to_del), "remaining", doc.ModelSpace.Count)
    return SHEET_BASE

def _find_text(texts, rx, xrel=None, yrel=None, xmax=None, xmin=None):
    best = None
    for t in texts:
        if re.search(rx, t["plain"]):
            if xmax is not None and t["x"] > xmax: continue
            if xmin is not None and t["x"] < xmin: continue
            if yrel is not None and abs(t["y"] - yrel) > 2.5: continue
            if xrel is not None:
                d = abs(t["x"] - xrel)
                if best is None or d < best[0]: best = (d, t)
            else:
                return t
    return best[1] if best else None

def _send(doc, cmd, retries=4):
    last = None
    for _ in range(retries):
        try:
            doc.SendCommand(cmd)
            return True
        except Exception as ex:
            last = ex
            time.sleep(0.8)
    raise last

def _read_texts(ms):
    out = []
    for i in range(ms.Count):
        e = ms.Item(i)
        if e.ObjectName != "AcDbMText":
            continue
        try:
            out.append({"obj": e, "raw": str(e.TextString), "plain": plain(str(e.TextString)),
                        "x": float(e.InsertionPoint[0]), "y": float(e.InsertionPoint[1])})
        except Exception:
            pass
    return out

def _set(t, text, color=None):
    """Set MTEXT while keeping the original font/color formatting codes."""
    if t is None:
        return False
    try:
        raw = t.get("raw") or ""
        old = t.get("plain") or ""
        if old and old in raw:
            newraw = raw.replace(old, str(text), 1)
            t["obj"].TextString = newraw
        else:
            t["obj"].TextString = fmt_mtext(text, color)
        t["plain"] = str(text); t["raw"] = str(t["obj"].TextString)
        return True
    except Exception:
        return False

def _replace_tokens(t, new_tokens):
    """Replace numeric/alnum tokens of the plain text inside the raw string, keeping formatting."""
    if t is None:
        return False
    try:
        raw = t.get("raw") or ""
        old_tokens = re.findall(r"[0-9A-Za-z]+", t.get("plain") or "")
        if not old_tokens:
            return _set(t, " ".join(str(x) for x in new_tokens))
        for old, new in zip(old_tokens, new_tokens):
            if old and old in raw:
                raw = raw.replace(old, str(new), 1)
        t["obj"].TextString = raw
        t["raw"] = raw
        t["plain"] = plain(raw)
        return True
    except Exception:
        return False

def _source_frame_bbox(doc):
    ms = doc.ModelSpace
    best = None
    for i in range(ms.Count):
        e = ms.Item(i)
        if e.ObjectName != "AcDbPolyline":
            continue
        try:
            if not e.Closed: continue
            n = len(e.Coordinates) // 2
            if n not in (4, 5): continue
            a = float(e.Area)
            if a < 10000: continue
            bb = _ent_bbox(e)
            if bb and (best is None or a > best[0]):
                best = (a, bb)
        except Exception:
            pass
    return best

def generate_plan(raw_dwg, out_dwg, F, satellite_jpg=None):
    """Create filled plan DWG: sheet from template + raw survey drawing + satellite inset.
    F: ref, year, wilaya, daira, commune, demandeur, section, group, part, area, date_str, plan_title
    """
    if not os.path.exists(SHEET_BASE):
        build_sheet_base()
    if os.path.abspath(raw_dwg) == os.path.abspath(out_dwg):
        raise ValueError("raw_dwg == out_dwg")
    os.makedirs(os.path.dirname(out_dwg), exist_ok=True)
    acad = attach()
    # close any open document pointing to out_dwg before overwriting
    try:
        target = os.path.normcase(os.path.abspath(out_dwg))
        for i in range(acad.Documents.Count, 0, -1):
            d = acad.Documents.Item(i - 1)
            try:
                if os.path.normcase(os.path.abspath(d.FullName)) == target:
                    d.Close(False)
            except Exception:
                pass
    except Exception:
        pass
    for _ in range(5):
        try:
            shutil.copyfile(SHEET_BASE, out_dwg)
            break
        except PermissionError:
            time.sleep(1.0)
    else:
        raise PermissionError("الملف مفتوح في AutoCAD: " + out_dwg)
    # read source frame bbox
    src_was_open = doc_exists(acad, raw_dwg)
    src = open_or_get(acad, raw_dwg)
    time.sleep(0.8)
    frm = _source_frame_bbox(src)
    if not src_was_open:
        try:
            src.Close(False)
        except Exception:
            pass
    if not frm:
        raise RuntimeError("لم أجد إطار مخطط الرفع في " + raw_dwg)
    (sx0, sy0, sx1, sy1) = frm[1]
    sw, sh = sx1 - sx0, sy1 - sy0
    scx, scy = (sx0 + sx1) / 2, (sy0 + sy1) / 2
    # target inner box (margin 5mm inside window)
    tx0, ty0, tx1, ty1 = WINDOW[0] + 5, WINDOW[1] + 5, WINDOW[2] - 5, WINDOW[3] - 5
    scale = min((tx1 - tx0) / sw, (ty1 - ty0) / sh)
    tcx, tcy = (tx0 + tx1) / 2, (ty0 + ty1) / 2
    ins = [tcx - scale * scx, tcy - scale * scy, 0.0]

    doc = open_or_get(acad, out_dwg)
    time.sleep(0.8)
    ms = doc.ModelSpace

    # 1) insert raw drawing as block (LISP -INSERT), explode, collect new entities
    before = set()
    for i in range(ms.Count):
        try:
            before.add(str(ms.Item(i).Handle))
        except Exception:
            pass
    path_fwd = raw_dwg.replace("\\", "/")
    lisp = '(command "_.-INSERT" "%s" "_non" \'(%.4f %.4f 0.0) "%s" "%s" "0")\n' % (
        path_fwd, ins[0], ins[1], ("%.6f" % scale), ("%.6f" % scale))
    _send(doc, lisp)
    time.sleep(1.0)
    _send(doc, '(command "_.EXPLODE" (entlast))\n')
    time.sleep(1.0)
    expl = []
    for i in range(ms.Count):
        try:
            e = ms.Item(i)
            if str(e.Handle) not in before:
                expl.append(e)
        except Exception:
            pass
    sq = scale * scale
    src_frame_area = frm[0] * sq
    for e in expl:
        try:
            on = e.ObjectName
            kill = False
            if on == "AcDbRasterImage":
                kill = True
            else:
                bb = _ent_bbox(e)
                if bb:
                    x0, y0, x1, y1 = bb
                    if x1 < WINDOW[0] - 2 or x0 > WINDOW[2] + 2 or y1 < WINDOW[1] - 2 or y0 > WINDOW[3] + 2:
                        kill = True
                elif on not in ("CvDbPLPoint",):
                    # entities without bbox: leave only known point objects
                    pass
            if kill:
                e.Delete()
        except Exception:
            pass

    # 2) satellite image in title column inset
    if satellite_jpg and os.path.exists(satellite_jpg):
        try:
            from PIL import Image
            with Image.open(satellite_jpg) as im:
                pw, ph = im.size
            bw, bh = INSET[2] - INSET[0], INSET[3] - INSET[1]
            s_img = min(bw / pw, bh / ph)
            w, h = pw * s_img, ph * s_img
            ip = [INSET[0] + (bw - w) / 2, INSET[1] + (bh - h) / 2, 0.0]
            ms.AddRaster(satellite_jpg, VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, ip), w, 0.0)
        except Exception as ex:
            print("raster err", ex)

    # 3) fill cartouche texts
    texts = _read_texts(ms)
    ref_val = _find_text(texts, r"^\d{4}\s*/\s*\d{3,4}|^\d{3,4}\s*/\s*\d{4}", xrel=3510, yrel=1835)
    _replace_tokens(ref_val, [F.get("year", ""), F.get("ref", "")])
    # labelled values: find label then value mtext left of it on same line
    def set_value_after(label_rx, value, yrel=None, xmin=None, xmax=None):
        lab = _find_text(texts, label_rx, yrel=yrel, xmin=xmin, xmax=xmax)
        if not lab: return False
        cands = [t for t in texts if abs(t["y"] - lab["y"]) < 2.0 and t is not lab and t["x"] < lab["x"] - 3 and t["x"] > lab["x"] - 45]
        cands.sort(key=lambda t: lab["x"] - t["x"])
        # pick the first value-like text (not a label)
        for c in cands:
            if not re.search(r"[:：]", c["plain"]):
                return _set(c, value)
        return False
    set_value_after(r"^الولاية", F.get("wilaya", ""))
    set_value_after(r"^الدائرة|^الدا", F.get("daira", ""))
    set_value_after(r"^البلدية", F.get("commune", ""))
    set_value_after(r"^الطالب", F.get("demandeur", ""))
    lab_date = _find_text(texts, r"^بتاريخ")
    if lab_date:
        cands = [t for t in texts if abs(t["y"] - lab_date["y"]) < 2.0 and t is not lab_date
                 and not re.search(r"[:：]", t["plain"])]
        if cands:
            cands.sort(key=lambda t: abs(t["x"] - lab_date["x"]))
            toks = re.findall(r"[0-9]+", str(F.get("date_str", "")))
            if len(toks) >= 3:
                _replace_tokens(cands[0], toks[:3])
            elif len(toks) == 1:
                _replace_tokens(cands[0], toks)
    # title line (keep template's colored structure; only swap commune name unless custom title given)
    old_commune = ""
    for t in texts:
        if "لبلدية" in t["plain"] and t["x"] < 3350:
            m = re.search(r"لبلدية\s+(.+)$", t["plain"])
            old_commune = (m.group(1).strip() if m else "")
            custom = (F.get("plan_title") or "").strip()
            if custom:
                # rebuild with same color pattern as template (green main phrase, red document phrase)
                raw_new = ("{\\fArial|b0|i0|c178|p34;\\L\\C3;" + custom + "}")
                try:
                    t["obj"].TextString = raw_new
                except Exception:
                    pass
            elif old_commune:
                raw0 = t.get("raw") or ""
                if old_commune in raw0:
                    t["obj"].TextString = raw0.replace(old_commune, F.get("commune", ""))
                else:
                    _set(t, t["plain"].replace(old_commune, F.get("commune", "")))
            break
    # section border label
    for t in texts:
        if re.match(r"^قسم\s*[:：]", t["plain"]):
            _replace_tokens(t, [str(F.get("section", ""))])
    # area table cells (around y 1745..1770, right column)
    for t in texts:
        p = t["plain"]
        if t["x"] > 3470 and 1743 < t["y"] < 1770:
            if re.match(r"^جزء", p):
                _replace_tokens(t, [str(F.get("part", "")) + " "])
            elif re.match(r"^\d+(\.\d+)?$", p) and t["x"] < 3500:
                try:
                    _set(t, f"{float(F.get('area') or 0):.2f}")
                except Exception:
                    pass
            elif re.match(r"^\d+$", p) and t["x"] > 3535:
                _replace_tokens(t, [str(F.get("section", ""))])

    try:
        doc.SendCommand('(command "_.ZOOM" "_E")\n')
    except Exception:
        pass
    doc.Save()
    return out_dwg

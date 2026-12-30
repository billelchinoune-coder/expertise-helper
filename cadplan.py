# -*- coding: utf-8 -*-
"""AutoCAD automation: generate the filled A3 plan from the reference sheet template."""
import os, re, shutil, time, math
import win32com.client
from win32com.client import VARIANT, pythoncom

APP_DIR = os.path.dirname(os.path.abspath(__file__))
TPL_DIR = os.path.join(APP_DIR, "templates")
os.makedirs(TPL_DIR, exist_ok=True)
SHEET_BASE = os.path.join(TPL_DIR, "sheet_base.dwg")

# ---------------------------------------------------------------------------
# Multi-case reference model book (data/plan_lessons.json built from benchmarks/)
# ---------------------------------------------------------------------------
_LESSONS_CACHE = None
_ACTIVE_CASE = None


def load_plan_lessons(force=False):
    global _LESSONS_CACHE
    if _LESSONS_CACHE is not None and not force:
        return _LESSONS_CACHE
    import json as _json
    p = os.path.join(APP_DIR, "data", "plan_lessons.json")
    try:
        _LESSONS_CACHE = _json.load(open(p, "r", encoding="utf-8"))
    except Exception:
        _LESSONS_CACHE = {"cases": [], "labels": {}, "styles": {}}
    return _LESSONS_CACHE


def select_closest_model(F, info=None):
    """Pick the closest benchmark reference case for this dossier."""
    global _ACTIVE_CASE
    L = load_plan_lessons()
    cases = L.get("cases") or []
    if not cases:
        _ACTIVE_CASE = None
        return None
    F = F or {}
    try:
        groups = F.get("groups") or []
        gcount = len(groups) if groups else 1
    except Exception:
        gcount = 1
    old_case = str(F.get("old_case") or "").strip().lower()
    old_enabled = bool(F.get("old_enabled")) or old_case in ("numbered", "unnumbered", "two") or \
        bool(F.get("old_num") or F.get("old_num2")) or ("مطابقة المخطط القديم" in str(F.get("type") or ""))
    old_unnumbered = (old_case == "unnumbered") or bool(F.get("old_unnumbered"))
    bnd = F.get("boundaries") or {}
    bkeys = set(str(k).upper() for k in bnd.keys())
    diag = bool(bkeys & {"NW", "NE", "SE", "SW"}) and not (bkeys & {"N", "S", "E", "W"})
    btxt = " ".join(str(v or "") for v in bnd.values())
    kind = str(F.get("kind") or F.get("detected_kind") or F.get("designation") or "")
    try:
        area = float(str(F.get("area") or 0).replace(",", "."))
    except Exception:
        area = 0.0
    wadi = ("واد" in btxt) or ("واد" in str(F.get("designation") or ""))
    paved = any(k in btxt for k in ("طريق معبد", "وطني", "شارع")) or ("طريق معبد" in kind)
    in_progress = ("في طور الإنجاز" in kind) or bool(F.get("in_progress"))
    rural = area >= 10000.0 or bool(F.get("rural")) or ("قطعة أرض" in kind and area >= 5000.0)
    old_matching = ("مطابقة" in str(F.get("type") or "")) or bool(F.get("old_matching"))
    multi = gcount >= 2
    wanted = {
        "multi_group": multi, "old_unnumbered": old_unnumbered,
        "old_numbered": old_enabled and not old_unnumbered, "old_number_columns": old_enabled and not old_unnumbered,
        "old_matching": old_matching, "diagonal_boundaries": diag, "wadi": wadi,
        "paved_or_national_road": paved, "in_progress_angle": in_progress, "rural": rural,
    }
    wts = {"multi_group": 8, "old_unnumbered": 9, "old_numbered": 6, "old_number_columns": 2,
           "old_matching": 3, "diagonal_boundaries": 9, "wadi": 5, "paved_or_national_road": 3,
           "in_progress_angle": 5, "rural": 4}
    best, best_score = None, None
    for c in cases:
        fl = c.get("flags") or {}
        s = 0
        for k, want in wanted.items():
            if not want:
                continue
            if k == "old_numbered" and old_unnumbered:
                continue
            if fl.get(k):
                s += wts.get(k, 2)
            elif k in ("multi_group", "diagonal_boundaries", "old_unnumbered"):
                s -= 4
        if not multi and not old_enabled and not diag and not wadi and not in_progress:
            if (fl.get("group_count") or 1) == 1 and not fl.get("old_unnumbered"):
                s += 2
            if c.get("case_id") in ("C8_benadja_single_clean", "C3_haddad_multi_group"):
                s += 1
        if best_score is None or s > best_score:
            best, best_score = c, s
    _ACTIVE_CASE = best
    try:
        F["_model_case"] = (best or {}).get("case_id")
    except Exception:
        pass
    print("cadplan closest model: %s (score %s) -> %s" % ((best or {}).get("case_id"), best_score,
          (best or {}).get("export_png")), flush=True)
    return best


def _lesson_hatch_scale(default=0.4):
    try:
        c = _ACTIVE_CASE or {}
        hs = (c.get("styles") or {}).get("hatch_styles") or {}
        for k in hs:
            if str(k).startswith("ANSI31"):
                for part in str(k).split("|"):
                    if part.startswith("scale="):
                        v = float(part.split("=", 1)[1])
                        if 0.1 <= v <= 2.0:
                            return v
    except Exception:
        pass
    return default


def _lesson_green_width(default=0.7):
    try:
        c = _ACTIVE_CASE or {}
        w = (c.get("styles") or {}).get("green_parcel_width")
        if w is not None:
            fv = float(w)
            if 0.5 <= fv <= 1.0:
                return fv
    except Exception:
        pass
    return default


def _lesson_survey_width(default=0.25):
    try:
        c = _ACTIVE_CASE or {}
        rpw = (c.get("styles") or {}).get("red_polylines_widths") or {}
        # Pick crisp representative width capped at 0.35 so thin survey lines never bury walls
        vals = []
        for k, cnt in rpw.items():
            try:
                fk = float(k)
                if 0.15 <= fk <= 0.6:
                    vals.append((int(cnt or 0), fk))
            except Exception:
                pass
        if vals:
            vals.sort(key=lambda z: -z[0])
            return min(0.35, max(0.22, vals[0][1]))
    except Exception:
        pass
    return default


def _find_model_image(case):
    """Locate the real office model PNG (benchmarks/exports/<case_id>.png) for visual comparison."""
    try:
        if not case:
            return None
        rel = str(case.get("export_png") or "").strip()
        cid = str(case.get("case_id") or "").strip()
        roots = [
            os.path.dirname(os.path.abspath(__file__)),
            os.getcwd(),
        ]
        cands = []
        for rt in roots:
            if rel:
                cands.append(os.path.join(rt, rel.replace("/", os.sep)))
            if cid:
                cands.append(os.path.join(rt, "benchmarks", "exports", cid + ".png"))
                cands.append(os.path.join(rt, "benchmarks", "screenshots_for_ai", cid + ".png"))
        for cp in cands:
            if os.path.exists(cp) and os.path.getsize(cp) > 1000:
                return cp
    except Exception:
        pass
    return None


def _vision_align_cadastral_to_sat(sat_img_path, img_x0, img_y0, ref_w, ref_h,
                                   ref_rings, site_pts_ref, bx, by, out_stem=None):
    """Render a zoomed 1:1 metric overlay (Google photo + green levant parcel + red cadastral plan
    + 20m labeled grid) and ask the vision model to inspect houses, roads, wadis/valleys and land
    boundaries. Returns pure rigid translation (dx_m, dy_m, report) — NEVER rescales or rotates!"""
    report = {"checked": False, "aligned": True, "applied_dx_m": 0.0, "applied_dy_m": 0.0,
              "confidence": 0.0, "reference_features": [], "notes": ""}
    try:
        if not (sat_img_path and os.path.exists(sat_img_path) and ref_rings and ref_w > 5.0 and ref_h > 5.0):
            return 0.0, 0.0, report
        import base64, json as _json
        from PIL import Image, ImageDraw
        import app as _app
        if not _app._deepseek_key():
            return 0.0, 0.0, report
        im = Image.open(sat_img_path).convert("RGB")
        pw, ph = im.size
        if pw < 64 or ph < 64:
            return 0.0, 0.0, report
        sx = float(pw) / float(ref_w)
        sy = float(ph) / float(ref_h)

        # Zoomed crop (~110m radius around parcel) so houses/roads/wadis/boundaries are crystal clear
        half_m = min(max(ref_w, ref_h) * 0.45, 110.0)
        half_m = max(half_m, 65.0)
        cx0 = max(img_x0, bx - half_m); cx1 = min(img_x0 + ref_w, bx + half_m)
        cy0 = max(img_y0, by - half_m); cy1 = min(img_y0 + ref_h, by + half_m)
        if cx1 - cx0 < 30.0 or cy1 - cy0 < 30.0:
            cx0, cy0, cx1, cy1 = img_x0, img_y0, img_x0 + ref_w, img_y0 + ref_h

        def _render_overlay(rings_draw, save_path=None):
            b0 = (int(max(0, (cx0 - img_x0) * sx)),
                  int(max(0, (img_y0 + ref_h - cy1) * sy)),
                  int(min(pw, (cx1 - img_x0) * sx)),
                  int(min(ph, (img_y0 + ref_h - cy0) * sy)))
            if b0[2] - b0[0] < 40 or b0[3] - b0[1] < 40:
                return None
            crop = im.crop(b0).convert("RGB")
            cw, ch = crop.size
            max_side = 1100
            sc = float(max_side) / float(max(cw, ch)) if max(cw, ch) > max_side else 1.0
            nw, nh = max(64, int(round(cw * sc))), max(64, int(round(ch * sc)))
            crop = crop.resize((nw, nh), Image.LANCZOS)
            dr = ImageDraw.Draw(crop)
            def to_px(qx, qy):
                return ((qx - cx0) / (cx1 - cx0) * nw, (cy1 - qy) / (cy1 - cy0) * nh)
            # Crisp 20m metric grid anchored at parcel centre (bx, by)
            step_m = 20.0
            gx = bx - math.floor((bx - cx0) / step_m) * step_m
            while gx <= cx1:
                px_x, _ = to_px(gx, by)
                dr.line([(px_x, 0), (px_x, nh)], fill=(255, 255, 0), width=1)
                off = int(round(gx - bx))
                dr.text((px_x + 3, 6), f"{off:+d}mE" if off != 0 else "0", fill=(255, 255, 0))
                gx += step_m
            gy = by - math.floor((by - cy0) / step_m) * step_m
            while gy <= cy1:
                _, px_y = to_px(bx, gy)
                dr.line([(0, px_y), (nw, px_y)], fill=(255, 255, 0), width=1)
                off = int(round(gy - by))
                dr.text((6, px_y + 2), f"{off:+d}mN" if off != 0 else "0", fill=(255, 255, 0))
                gy += step_m
            # Red cadastral survey rings
            for rr in rings_draw:
                if len(rr) < 3:
                    continue
                pts = [to_px(qx, qy) for (qx, qy) in rr]
                pts.append(pts[0])
                dr.line(pts, fill=(255, 40, 40), width=2)
            # Green thick levant parcel outline
            if site_pts_ref and len(site_pts_ref) >= 3:
                gpts = [to_px(qx, qy) for (qx, qy) in site_pts_ref]
                gpts.append(gpts[0])
                dr.line(gpts, fill=(0, 255, 0), width=4)
            dr.text((8, nh - 18), "N=UP | Grid=20m | GREEN=Levant | RED=Cadastral Survey", fill=(255, 255, 255))
            if save_path:
                try: crop.save(save_path, quality=90)
                except Exception: pass
            return crop

        before_path = (out_stem + "_align_before.jpg") if out_stem else None
        crop_im = _render_overlay(ref_rings, before_path)
        if crop_im is None:
            return 0.0, 0.0, report
        import io
        buf = io.BytesIO()
        crop_im.save(buf, format="JPEG", quality=88)
        b64 = base64.b64encode(buf.getvalue()).decode()
        prompt = (
            "أنت مهندس خبير عقاري ومسّاح في الجزائر. هذه صورة قمر صناعي من Google Earth (الشمال للأعلى) "
            "فوقها:\n"
            "- الأخضر السميك: قطعة الرفع الطبوغرافي الحقيقية (لا يتغير سلمها أبداً).\n"
            "- الأحمر: حدود مخطط المسح العام (لا يتغير سلمها أو دورانها أبداً، مسموح فقط إزاحة أفقية dx_m وعمودية dy_m بالمتر!).\n"
            "- الشبكة الصفراء: خطوات كل 20 متراً (+mE شرقاً، -mE غرباً، +mN شمالاً، -mN جنوباً).\n"
            "قارن الخطوط الحمراء مباشرة مع المعالم الظاهرة في الصورة الحقيقية: المساكن والمباني، الطرق والمسالك والممرات، الأودية والوديان، وحدود الأراضي والحقول والجدران.\n"
            "هل الخطوط الحمراء مطابقة جيداً للمعالم في الصورة وخاصة حول القطعة الخضراء؟ إن كانت منزاحة، أعط الإزاحة المطلوبة لتحريك الخطوط الحمراء (بدون تغيير السلم).\n"
            "أرجع JSON فقط بهذا الشكل:\n"
            '{"aligned": true, "dx_m": 0.0, "dy_m": 0.0, "confidence": 0.0, '
            '"reference_features": ["مساكن","طريق"], "notes": "شرح قصير بالعربية"}'
        )
        res = _app._deepseek_vision_multi_json(prompt, [(b64, "image/jpeg")], max_tokens=16000, timeout=90)
        if not isinstance(res, dict) or res.get("error"):
            report["notes"] = str((res or {}).get("error") or "")
            return 0.0, 0.0, report
        report["checked"] = True
        report["aligned"] = bool(res.get("aligned", True))
        try: conf = float(res.get("confidence") or 0.0)
        except Exception: conf = 0.0
        report["confidence"] = round(conf, 2)
        rf = res.get("reference_features")
        if isinstance(rf, list):
            report["reference_features"] = [str(x).strip() for x in rf if str(x).strip()][:6]
        report["notes"] = str(res.get("notes") or "")[:240]
        try:
            dx_m = float(res.get("dx_m") or 0.0)
            dy_m = float(res.get("dy_m") or 0.0)
        except Exception:
            dx_m = dy_m = 0.0
        dist_m = math.hypot(dx_m, dy_m)
        if (not report["aligned"]) and conf >= 0.55 and 0.4 <= dist_m <= 25.0:
            report["applied_dx_m"] = round(dx_m, 2)
            report["applied_dy_m"] = round(dy_m, 2)
            if out_stem:
                shifted = [[(qx + dx_m, qy + dy_m) for (qx, qy) in r] for r in ref_rings]
                _render_overlay(shifted, out_stem + "_align_after.jpg")
            print("vision align rigid shift (m):", round(dx_m, 2), round(dy_m, 2),
                  "conf:", report["confidence"], "refs:", report["reference_features"], flush=True)
            if out_stem:
                try: open(out_stem + "_align_report.json", "w", encoding="utf-8").write(_json.dumps(report, ensure_ascii=False, indent=2))
                except Exception: pass
            return dx_m, dy_m, report
        if out_stem:
            try: open(out_stem + "_align_report.json", "w", encoding="utf-8").write(_json.dumps(report, ensure_ascii=False, indent=2))
            except Exception: pass
        return 0.0, 0.0, report
    except Exception as ex:
        print("vision align err", repr(ex), flush=True)
        return 0.0, 0.0, report


def _render_plan_preview_png(ms, out_png, site_img_path=None):
    """Fast deterministic PIL rendering of the generated A3 sheet for visual model comparison
    (never triggers AutoCAD Plot dialogs or hangs COM)."""
    try:
        from PIL import Image, ImageDraw
        x0, y0, x1, y1 = SHEET
        W, H = 1560, int(round(1560 * (y1 - y0) / (x1 - x0)))
        im = Image.new("RGB", (W, H), (28, 33, 39))
        dr = ImageDraw.Draw(im)
        def to_px(qx, qy):
            return ((float(qx) - x0) / (x1 - x0) * W, (y1 - float(qy)) / (y1 - y0) * H)
        _ACI = {1: (255, 50, 50), 2: (255, 220, 40), 3: (40, 235, 70),
                4: (40, 220, 240), 5: (70, 140, 255), 6: (240, 70, 240),
                7: (245, 245, 245), 251: (110, 118, 128), 253: (155, 162, 170), 256: (240, 240, 240)}
        # Draw Google satellite inset raster first
        if site_img_path and os.path.exists(site_img_path):
            try:
                ri = Image.open(site_img_path).convert("RGB")
                p_tl = to_px(INSET[0], INSET[3]); p_br = to_px(INSET[2], INSET[1])
                rw_p = max(10, int(round(p_br[0] - p_tl[0])))
                rh_p = max(10, int(round(p_br[1] - p_tl[1])))
                ri = ri.resize((rw_p, rh_p), Image.LANCZOS)
                im.paste(ri, (int(round(p_tl[0])), int(round(p_tl[1]))))
            except Exception:
                pass
        # Draw entities inside SHEET
        texts_draw = []
        for i in range(ms.Count):
            try:
                e = ms.Item(i)
                on = e.ObjectName
                bb = _ent_bbox(e)
                if not bb or bb[2] < x0 - 2 or bb[0] > x1 + 2 or bb[3] < y0 - 2 or bb[1] > y1 + 2:
                    continue
                col = _ACI.get(int(getattr(e, "Color", 7) or 7), (220, 220, 220))
                if on == "AcDbLine":
                    p1 = to_px(e.StartPoint[0], e.StartPoint[1])
                    p2 = to_px(e.EndPoint[0], e.EndPoint[1])
                    dr.line([p1, p2], fill=col, width=1)
                elif on in ("AcDbPolyline", "AcDb2dPolyline"):
                    co = list(e.Coordinates)
                    step = 2 if on == "AcDbPolyline" else 3
                    pts = [to_px(co[k], co[k + 1]) for k in range(0, len(co) - 1, step)]
                    if len(pts) >= 2:
                        if bool(getattr(e, "Closed", False)):
                            pts.append(pts[0])
                        cw = float(getattr(e, "ConstantWidth", 0.0) or 0.0)
                        lw = 3 if cw >= 0.6 else (2 if cw >= 0.2 else 1)
                        dr.line(pts, fill=col, width=lw)
                elif on == "AcDbHatch":
                    p1 = to_px(bb[0], bb[3]); p2 = to_px(bb[2], bb[1])
                    dr.rectangle([p1, p2], outline=(105, 112, 120), width=1)
                elif on == "AcDbCircle":
                    c = e.Center; r = float(e.Radius)
                    p1 = to_px(c[0] - r, c[1] + r); p2 = to_px(c[0] + r, c[1] - r)
                    dr.ellipse([p1, p2], outline=col, width=1)
                elif on in ("AcDbMText", "AcDbText"):
                    texts_draw.append((bb, col, str(plain(e.TextString or ""))[:40]))
            except Exception:
                pass
        for bb, col, txt_s in texts_draw:
            p1 = to_px(bb[0], bb[3]); p2 = to_px(bb[2], bb[1])
            dr.rectangle([p1, p2], outline=col, width=1)
        im.save(out_png)
        return out_png if os.path.exists(out_png) else None
    except Exception as ex:
        print("preview render err", repr(ex), flush=True)
        return None


def _visual_compare_with_model(case, gen_png, out_json):
    """Show the real office benchmark model PNG side-by-side with the generated plan preview PNG
    to the vision model and save a structured visual audit JSON beside PV.dwg."""
    try:
        import base64, json as _json
        import app as _app
        if not case or not gen_png or not os.path.exists(gen_png):
            return None
        model_png = _find_model_image(case)
        if not model_png or not _app._deepseek_key():
            return None
        b_mod = base64.b64encode(open(model_png, "rb").read()).decode()
        b_gen = base64.b64encode(open(gen_png, "rb").read()).decode()
        prompt = (
            f"أنت مهندس خبير عقاري في الجزائر. الصورتان المرفقتان:\n"
            f"- الصورة الأولى: النموذج الأصلي المعتمد من مكتبي ({case.get('case_id')} — {case.get('title')}).\n"
            f"- الصورة الثانية: معاينة المخطط المولّد آلياً (المستطيلات تحدد مواقع النصوص والتسميات).\n"
            "قارن الترتيب العام بدقة: موقع الإطار، نافذة المخطط، توازن وتباعد التسميات وعدم تداخلها أو ابتعادها في الفراغ الأسود، "
            "وجود/غياب خطوط المسح الحمراء ومفتاح الرسم، جدول المساحة/المجموعات أسفل النافذة، صورة «موقع العقار» وعنوانها الأحمر.\n"
            "أرجع JSON فقط:\n"
            '{"similarity_score": 0, "alignment_ok": true, "issues": ["..."], "fixes": ["..."], "summary_ar": "جملة مختصرة"}'
        )
        res = _app._deepseek_vision_multi_json(
            prompt, [(b_mod, "image/png"), (b_gen, "image/png")], max_tokens=16000, timeout=120
        )
        if not isinstance(res, dict) or res.get("error"):
            return None
        audit = {
            "model_case": case.get("case_id"),
            "model_title": case.get("title"),
            "model_image": model_png,
            "preview_image": gen_png,
            "similarity_score": int(max(0, min(100, float(res.get("similarity_score") or 0)))),
            "alignment_ok": bool(res.get("alignment_ok", True)),
            "issues": [str(x).strip() for x in (res.get("issues") or []) if str(x).strip()][:6],
            "fixes": [str(x).strip() for x in (res.get("fixes") or []) if str(x).strip()][:6],
            "summary_ar": str(res.get("summary_ar") or "")[:300],
        }
        if out_json:
            open(out_json, "w", encoding="utf-8").write(_json.dumps(audit, ensure_ascii=False, indent=2))
        print("visual model audit:", audit["model_case"], "score=", audit["similarity_score"], flush=True)
        return audit
    except Exception as ex:
        print("visual audit err", repr(ex), flush=True)
        return None


def _neutralise_neon_colors(ms):
    """Checklist: no stray cyan/yellow/magenta levant lines inside the A3 sheet."""
    try:
        for i in range(ms.Count):
            try:
                e = ms.Item(i)
                if e.ObjectName not in ("AcDbPolyline", "AcDb2dPolyline", "AcDbLine"):
                    continue
                c = int(e.Color)
                if c not in (2, 4, 6):
                    continue
                bb = _ent_bbox(e)
                if not bb:
                    continue
                if bb[2] < SHEET[0] or bb[0] > SHEET[2] or bb[3] < SHEET[1] or bb[1] > SHEET[3]:
                    continue
                e.Color = 7
            except Exception:
                pass
    except Exception:
        pass


def _red_survey_line_count(ms):
    n = 0
    try:
        for i in range(ms.Count):
            try:
                e = ms.Item(i)
                if e.ObjectName not in ("AcDbPolyline", "AcDb2dPolyline", "AcDbLine"):
                    continue
                if int(e.Color) != 1:
                    continue
                try:
                    cw = float(e.ConstantWidth)
                except Exception:
                    cw = 0.0
                if not (0.15 <= cw <= 0.65):
                    continue
                bb = _ent_bbox(e)
                if not bb:
                    continue
                if bb[2] < WINDOW[0] or bb[0] > WINDOW[2] or bb[3] < 1850.0 or bb[1] > WINDOW[3]:
                    continue
                n += 1
            except Exception:
                pass
    except Exception:
        pass
    return n


def _sync_survey_legend_post(ms):
    """Drop orphan red survey legend + swatch when no red survey line exists in the map."""
    try:
        if _red_survey_line_count(ms) > 0:
            return
        dels = []
        leg_ys = []
        for i in range(ms.Count):
            try:
                e = ms.Item(i)
                if e.ObjectName != "AcDbMText":
                    continue
                t = plain(e.TextString)
                if ("حدود" in t) and ("مسح" in t) and ("الرفع" not in t) and ("الطبوغرافي" not in t):
                    bb = _ent_bbox(e)
                    if bb:
                        leg_ys.append(((bb[1] + bb[3]) / 2.0, bb[2], bb[0]))
                    dels.append(e)
            except Exception:
                pass
        for e in dels:
            try:
                e.Delete()
            except Exception:
                pass
        for i in range(ms.Count, 0, -1):
            try:
                e = ms.Item(i - 1)
                if e.ObjectName not in ("AcDbPolyline", "AcDb2dPolyline", "AcDbLine", "AcDbHatch", "AcDbSolid"):
                    continue
                if int(e.Color) != 1:
                    continue
                bb = _ent_bbox(e)
                if not bb:
                    continue
                yc = (bb[1] + bb[3]) / 2.0
                if (bb[2] - bb[0]) < 45.0 and (bb[3] - bb[1]) < 4.0 and 2750.0 <= bb[0] and bb[2] <= 2880.0 and 1812.0 <= yc <= 1855.0:
                    if (leg_ys and any(abs(yc - ly) < 7.5 for ly, _lx, _lx0 in leg_ys)) or (not leg_ys and 1822.0 <= yc <= 1852.0 and bb[2] < 2860.0):
                        e.Delete()
            except Exception:
                pass
        if leg_ys:
            print("survey legend post-sync: removed %d orphan item(s)" % len(dels), flush=True)
    except Exception as ex:
        print("survey legend post-sync err", repr(ex))

# 6703 model sheet geometry (mm, 1:1 A3)
SHEET = (2749.3, 1795.7, 3139.3, 2072.7)
WINDOW = (2759.3, 1811.0, 3029.9, 2041.9)          # big map window frame
INSET = (3039.3, 1841.5, 3139.3, 1945.5)           # "موقع العقار" google image box
COLORS = {"الأخضر": 3, "الأحمر": 1, "الأزرق": 5, "الأصفر": 2, "أخضر": 3, "أحمر": 1, "أزرق": 5}


def _ensure_north_arrow(ms):
    """Draw the office North arrow (ش) top-left inside WINDOW when sheet_base lacks a CHEMAL block."""
    try:
        for i in range(ms.Count):
            e = ms.Item(i)
            on = e.ObjectName
            if on == "AcDbBlockReference":
                bn = str(getattr(e, "Name", "") or "").upper()
                if bn.startswith("CHEMAL") or "NORD" in bn or "NORTH" in bn:
                    return
            elif on in ("AcDbMText", "AcDbText"):
                bb = _ent_bbox(e)
                if bb and bb[0] < 2820.0 and bb[1] > 1970.0 and "ش" in plain(str(e.TextString)):
                    return
        cx, cy = 2777.0, 2006.0
        y_bot, y_top = 1984.0, 2032.0
        # lower thick shaft + upper thin shaft
        for pts, cw in (([cx, y_bot, cx, cy - 4.5], 0.7), ([cx, cy + 4.5, cx, y_top], 0.25)):
            pl = ms.AddLightWeightPolyline(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, pts))
            pl.Color = 7
            try: pl.ConstantWidth = cw
            except Exception: pass
        # arrowhead at top
        ah = ms.AddLightWeightPolyline(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8,
             [cx - 1.3, y_top - 5.5, cx, y_top, cx + 1.3, y_top - 5.5, cx - 1.3, y_top - 5.5]))
        ah.Closed = True
        ah.Color = 7
        try: ah.ConstantWidth = 0.4
        except Exception: pass
        # circle + horizontal ticks + "ش"
        c = ms.AddCircle(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, (cx, cy, 0.0)), 4.5)
        c.Color = 7
        for pts in ([cx - 7.5, cy, cx - 4.5, cy], [cx + 4.5, cy, cx + 7.5, cy]):
            tk = ms.AddLightWeightPolyline(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, pts))
            tk.Color = 7
        _add_mtext_c(ms, cx, cy, "ش", height=3.8, width=0.0, color_code=7)
    except Exception as ex:
        print("north arrow err", repr(ex))

def attach(visible=True):
    try:
        pythoncom.CoInitialize()
    except Exception:
        pass
    try:
        acad = win32com.client.GetActiveObject("AutoCAD.Application")
    except Exception:
        acad = win32com.client.Dispatch("AutoCAD.Application")
    try:
        acad.Visible = visible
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
    want = os.path.normcase(os.path.abspath(path))
    last = None
    for _ in range(retries):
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
    c = ("\\C%d;" % color) if color is not None else ""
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

def _move_ent(doc, e, dx, dy):
    try:
        h = str(e.Handle)
    except Exception:
        return
    try:
        _send(doc, '(command "_.MOVE" (handent "%s") "" "_non" \'(0.0 0.0 0.0) "_non" \'(%.4f %.4f 0.0))\n' % (h, dx, dy))
        time.sleep(0.3)
    except Exception:
        pass

def _add_mtext(ms, x, y, text, height=3.0, width=0.0, color_code=None, att=2, rotation=0.0):
    """Add an MTEXT label styled like the reference plan labels (Arial p34).
    rotation is in degrees CCW."""
    try:
        colcode = ("\\C%d;" % color_code) if color_code else ""
        raw = "{\\fArial|b0|i0|c178|p34;" + colcode + str(text) + "}"
        constr = ("{\\fArial|b0|i0|c178|p34;" + colcode + str(text) + "}")
        e = None
        for _try in range(6):
            try:
                e = ms.AddMText(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, (x, y, 0.0)), height, constr)
                break
            except Exception:
                time.sleep(0.55)
        if e is None:
            return None
        try: e.AttachmentPoint = att
        except Exception: pass
        try: e.Width = float(width)
        except Exception: pass
        try: e.Height = float(height)
        except Exception: pass
        try: e.Color = color_code if color_code else 256
        except Exception: pass
        if rotation:
            try: e.Rotation = math.radians(float(rotation))
            except Exception: pass
        return e
    except Exception as ex:
        print("mtext err", ex)
        return None

def _add_mtext_c(ms, cx, cy, text, height=3.0, width=0.0, color_code=None):
    """MText exactly centered on (cx, cy), respecting explicit line breaks."""
    try:
        e = _add_mtext(ms, cx, cy, text, height, width, color_code=color_code, att=5)
        try:
            e.AttachmentPoint = 5
            e.InsertionPoint = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, (float(cx), float(cy), 0.0))
        except Exception:
            pass
        return e
    except Exception as ex:
        print("mtext_c err", ex)
        return None


def _hatch_angle(e):
    """Long-axis orientation of a hatch boundary in degrees CCW, normalized to (-90, 90]."""
    try:
        pts = []
        n = int(e.NumberOfLoops)
        for k in range(n):
            res = e.GetLoopAt(k)
            if not isinstance(res, tuple):
                res = (res,)
            for lp in res:
                try:
                    co = lp.Coordinates
                except Exception:
                    continue
                vals = [float(c) for c in co]
                for j in range(0, len(vals) - 1, 2):
                    pts.append((vals[j], vals[j + 1]))
        if len(pts) < 3:
            return 0.0
        mx = sum(p[0] for p in pts) / len(pts)
        my = sum(p[1] for p in pts) / len(pts)
        sxx = sum((p[0] - mx) ** 2 for p in pts)
        syy = sum((p[1] - my) ** 2 for p in pts)
        sxy = sum((p[0] - mx) * (p[1] - my) for p in pts)
        tr = sxx + syy
        det = sxx * syy - sxy * sxy
        disc = max(tr * tr / 4.0 - det, 0.0) ** 0.5
        l1 = tr / 2.0 + disc
        l2 = max(tr / 2.0 - disc, 1e-9)
        if l1 / l2 < 1.25:
            return 0.0
        deg = math.degrees(0.5 * math.atan2(2.0 * sxy, sxx - syy))
        while deg <= -90.0:
            deg += 180.0
        while deg > 90.0:
            deg -= 180.0
        if abs(deg) < 1.5:
            return 0.0
        return round(deg, 1)
    except Exception:
        return 0.0

def _outline_angle(ms, bb, pad=1.5):
    """Longest building-outline edge orientation (from levant polylines around a hatch bbox)."""
    try:
        x0, y0, x1, y1 = bb[0] - pad, bb[1] - pad, bb[2] + pad, bb[3] + pad
        best = (0.0, 0.0)
        for i in range(ms.Count):
            e = ms.Item(i)
            try:
                if e.ObjectName != "AcDbPolyline":
                    continue
                if int(e.Color) in (1, 3):
                    continue
                try:
                    if float(getattr(e, "ConstantWidth", 0.0) or 0.0) >= 0.4:
                        continue
                except Exception:
                    pass
                eb = _ent_bbox(e)
                if not eb:
                    continue
                if eb[2] < x0 or eb[0] > x1 or eb[3] < y0 or eb[1] > y1:
                    continue
                co = list(e.Coordinates)
                xs = co[0::2]; ys = co[1::2]
                for j in range(len(xs) - 1):
                    ax, ay = xs[j], ys[j]; bx, by = xs[j + 1], ys[j + 1]
                    if not (x0 <= ax <= x1 and y0 <= ay <= y1 and x0 <= bx <= x1 and y0 <= by <= y1):
                        continue
                    L = math.hypot(bx - ax, by - ay)
                    if L > best[0]:
                        deg = math.degrees(math.atan2(by - ay, bx - ax))
                        while deg > 90.0: deg -= 180.0
                        while deg <= -90.0: deg += 180.0
                        if abs(deg) < 1.5: deg = 0.0
                        best = (L, round(deg, 1))
            except Exception:
                pass
        if best[0] >= 3.0:
            return best[1]
    except Exception:
        pass
    return 0.0

def _place_center(doc, e, cx_des, cy_des):
    try:
        mn, mx = e.GetBoundingBox()
        bcx = (mn[0] + mx[0]) / 2.0; bcy = (mn[1] + mx[1]) / 2.0
        _move_ent(doc, e, cx_des - bcx, cy_des - bcy)
    except Exception as ex:
        print("place err", ex)

def _short_boundary(t):
    t = str(t or "").strip()
    t = re.sub(r"مجموعة\s+ملكية\s+رقم\s*(\d+)[\s،,]*قسم\s*\d+", r"مجموعة \1", t)
    t = re.sub(r"مجموعة\s+ملكية\s+رقم\s*(\d+)", r"مجموعة \1", t)
    t = re.sub(r"[،,]\s*قسم\s*\d+", "", t)
    return t.strip()

def _pad2(v):
    """Format cadastral numbers with two digits: 9 -> 09, 6 -> 06, 29 -> 29."""
    try:
        s = str(int(re.sub(r"\D", "", str(v)) or 0))
        return s.zfill(2) if len(s) < 2 else s
    except Exception:
        return str(v)

def _pad_refs_text(t):
    """Pad group/section numbers inside display text: مجموعة ... 6 -> 06 ; قسم 9 -> 09."""
    try:
        t = str(t or "")
        t = re.sub(r"(مجموعة\s*(?:ملكية\s*|الملكية\s*)?(?:رقم\s*|عدد\s*)?)(\d+)",
                   lambda m: m.group(1) + _pad2(m.group(2)), t)
        t = re.sub(r"(قسم\s*[:：]?\s*)(\d+)",
                   lambda m: m.group(1) + _pad2(m.group(2)), t)
        return t
    except Exception:
        return t

def _plan_label_env(ms, ins, scale, info):
    """Collect obstacles (shapely geoms), drawing block bbox and existing label rects in plan coords."""
    from shapely.geometry import LineString, Polygon, box
    obstacles = []
    occupied = []
    block = None
    def ext(b):
        nonlocal block
        if b is None:
            return
        if block is None:
            block = [float(b[0]), float(b[1]), float(b[2]), float(b[3])]
        else:
            block = [min(block[0], b[0]), min(block[1], b[1]), max(block[2], b[2]), max(block[3], b[3])]
    gbb = info.get("green_bb")
    if gbb:
        gp = (ins[0] + scale * gbb[0], ins[1] + scale * gbb[1], ins[0] + scale * gbb[2], ins[1] + scale * gbb[3])
        ext(gp)
        try: obstacles.append(box(gp[0] - 0.3, gp[1] - 0.3, gp[2] + 0.3, gp[3] + 0.3))
        except Exception: pass
    for i in range(ms.Count):
        e = ms.Item(i)
        on = e.ObjectName
        try:
            bb = _ent_bbox(e)
            if not bb:
                continue
            if bb[2] < WINDOW[0] or bb[0] > WINDOW[2] or bb[3] < 1850 or bb[1] > WINDOW[3]:
                continue
            if on == "AcDbHatch":
                b = (bb[0] - 0.5, bb[1] - 0.5, bb[2] + 0.5, bb[3] + 0.5)
                obstacles.append(box(*b)); ext(bb)
            elif on in ("AcDbPolyline", "AcDb2dPolyline"):
                col = int(e.Color)
                if col == 1:
                    continue  # our red overlays
                if (bb[2] - bb[0]) > 190 and (bb[3] - bb[1]) > 150:
                    continue  # outer sheet frame / map window border (not drawing content)
                co = list(e.Coordinates)
                pts = [(float(co[j]), float(co[j + 1])) for j in range(0, len(co) - 1, 2)]
                if len(pts) < 2:
                    continue
                ls = LineString(pts)
                obstacles.append(ls)
                closed = bool(e.Closed) or (len(pts) >= 3 and math.hypot(pts[0][0] - pts[-1][0], pts[0][1] - pts[-1][1]) < 0.4)
                if closed and len(pts) >= 3:
                    try:
                        pg = Polygon(pts)
                        if pg.is_valid and pg.area > 1.0:
                            obstacles.append(pg)
                    except Exception:
                        pass
                if (bb[2] - bb[0]) < 170 and (bb[3] - bb[1]) < 170:
                    if closed or col in (0, 256):
                        ext(bb)
            elif on == "AcDbMText":
                ip = e.InsertionPoint
                x, y = float(ip[0]), float(ip[1])
                if WINDOW[0] <= x <= WINDOW[2] and 1850 <= y <= WINDOW[3]:
                    mn, mx = e.GetBoundingBox()
                    occupied.append((float(mn[0]) - 1.0, float(mn[1]) - 1.0, float(mx[0]) + 1.0, float(mx[1]) + 1.0))
        except Exception:
            pass
    if block is None:
        block = list(WINDOW)
    return obstacles, block, occupied

def _rects_overlap(a, b):
    return not (a[2] <= b[0] or a[0] >= b[2] or a[3] <= b[1] or a[1] >= b[3])

def _place_label_free(doc, ms, text, side, block, obstacles, occupied, h=3.0, color_code=None, att=2):
    """Place an MText in a free white spot near the requested side of the drawing block (never on a house)."""
    try:
        from shapely.geometry import box
        text = str(text or "").strip()
        if not text:
            return None
        tw_est = min(125.0, max(9.0, len(text) * h * 0.55))
        bx0, by0, bx1, by1 = block
        bcx, bcy = (bx0 + bx1) / 2.0, (by0 + by1) / 2.0
        t = _add_mtext(ms, bcx, bcy, text, h, tw_est, color_code=color_code, att=att)
        if not t:
            return None
        mn, mx = t.GetBoundingBox()
        tw = float(mx[0] - mn[0]); th = float(mx[1] - mn[1])
        xmin = WINDOW[0] + 3.0 + tw / 2.0; xmax = WINDOW[2] - 3.0 - tw / 2.0
        ymin = WINDOW[1] + 3.0 + th / 2.0; ymax = WINDOW[3] - 3.0 - th / 2.0
        if xmin > xmax or ymin > ymax:
            try: t.Delete()
            except Exception: pass
            return None
        gap = 5.0
        if side == "N":
            base_x, base_y = bcx, by1 + gap + th / 2.0
        elif side == "S":
            base_x, base_y = bcx, by0 - gap - th / 2.0
        elif side == "E":
            base_x, base_y = bx1 + gap + tw / 2.0, bcy
        else:
            base_x, base_y = bx0 - gap - tw / 2.0, bcy
        base_x = max(xmin, min(xmax, base_x)); base_y = max(ymin, min(ymax, base_y))
        cands = []
        # ordered candidate centres: direct, perpendicular shifts, then radial search
        if side in ("N", "S"):
            sgn = 1 if side == "N" else -1
            for d in range(0, 130, 5):
                y = base_y + sgn * d
                for xo in (0, -12, 12, -24, 24, -38, 38, -54, 54, -72, 72, -92, 92, -114, 114):
                    cands.append((base_x + xo, y))
        elif side in ("E", "W"):
            sgn = 1 if side == "E" else -1
            for d in range(0, 130, 5):
                x = base_x + sgn * d
                for yo in (0, 9, -9, 18, -18, 28, -28, 42, -42, 58, -58, 76, -76, 96, -96):
                    cands.append((x, base_y + yo))
        # emergency radial candidates
        for r in range(10, 180, 10):
            for deg in range(0, 360, 30):
                cands.append((base_x + math.cos(math.radians(deg)) * r, base_y + math.sin(math.radians(deg)) * r))
        for (x, y) in cands:
            if not (xmin <= x <= xmax and ymin <= y <= ymax):
                continue
            rect = (x - tw / 2.0 - 0.6, y - th / 2.0 - 0.6, x + tw / 2.0 + 0.6, y + th / 2.0 + 0.6)
            if any(_rects_overlap(rect, o) for o in occupied):
                continue
            try:
                bx = box(*rect)
                if any(bx.intersects(g) for g in obstacles):
                    continue
            except Exception:
                pass
            _place_center(doc, t, x, y)
            occupied.append(rect)
            return t
        try:
            t.Delete()
        except Exception:
            pass
        return None
    except Exception as ex:
        print("free label err", ex)
        return None

def _place_red_numbers_near_parcel(doc, ms, ins, scale, info, F, max_n=3):
    """Like the office models: NO boundary phrase on the plan; only the red group number
    placed in free white space right next to the parcel (never on a building/hatch)."""
    try:
        from shapely.geometry import LineString, Polygon, box
        from shapely.ops import polygonize, unary_union
        gbb = info.get("green_bb")
        if not gbb:
            return
        rpts = info.get("main_pts")
        if rpts and len(rpts) >= 3:
            parcel = Polygon([(ins[0] + scale * float(x), ins[1] + scale * float(y)) for x, y in rpts])
            if not parcel.is_valid or parcel.area < 1.0:
                parcel = box(ins[0] + scale * gbb[0], ins[1] + scale * gbb[1], ins[0] + scale * gbb[2], ins[1] + scale * gbb[3])
        else:
            parcel = box(ins[0] + scale * gbb[0], ins[1] + scale * gbb[1], ins[0] + scale * gbb[2], ins[1] + scale * gbb[3])
        px0, py0, px1, py1 = parcel.bounds
        # building faces from the levant linework (polygonize small polylines)
        lines = []
        for i in range(ms.Count):
            e = ms.Item(i)
            if e.ObjectName not in ("AcDbPolyline", "AcDb2dPolyline"):
                continue
            try:
                col = int(e.Color)
                if col in (1, 3, 5):
                    continue
                bb = _ent_bbox(e)
                if not bb:
                    continue
                if bb[2] < WINDOW[0] or bb[0] > WINDOW[2] or bb[3] < 1850 or bb[1] > WINDOW[3]:
                    continue
                if (bb[2] - bb[0]) > 170 or (bb[3] - bb[1]) > 170:
                    continue
                co = list(e.Coordinates)
                pts = [(float(co[j]), float(co[j + 1])) for j in range(0, len(co) - 1, 2)]
                if len(pts) < 2:
                    continue
                if bool(e.Closed) and pts[0] != pts[-1]:
                    pts.append(pts[0])
                lines.append(LineString(pts))
            except Exception:
                pass
        faces = []
        if lines:
            try:
                for f in polygonize(unary_union(lines)):
                    if f.is_empty or f.geom_type != "Polygon":
                        continue
                    if 8.0 <= f.area / (scale * scale) <= 4000.0:
                        faces.append(f)
            except Exception:
                pass
        obst = [parcel] + faces
        # Include hatched building boxes so red group numbers never land on buildings
        try:
            for i in range(ms.Count):
                e = ms.Item(i)
                if e.ObjectName == "AcDbHatch":
                    bb = _ent_bbox(e)
                    if bb and bb[2] >= WINDOW[0] and bb[0] <= WINDOW[2] and bb[3] >= 1850 and bb[1] <= WINDOW[3]:
                        obst.append(box(bb[0] - 0.8, bb[1] - 0.8, bb[2] + 0.8, bb[3] + 0.8))
        except Exception:
            pass
        occupied = []
        for i in range(ms.Count):
            e = ms.Item(i)
            if e.ObjectName == "AcDbMText":
                try:
                    ip = e.InsertionPoint
                    x, y = float(ip[0]), float(ip[1])
                    if WINDOW[0] <= x <= WINDOW[2] and 1850 <= y <= WINDOW[3]:
                        mn, mx = e.GetBoundingBox()
                        occupied.append((float(mn[0]) - 1.0, float(mn[1]) - 1.0, float(mx[0]) + 1.0, float(mx[1]) + 1.0))
                except Exception:
                    pass
        labels = []
        try:
            gs = F.get("groups") or []
            if len(gs) > 1:
                for g in sorted(gs, key=lambda z: -(float(z.get("part_area") or 0))):
                    s = _pad2(int(re.sub(r"\D", "", str(g.get("grp") or 0)) or 0))
                    if s and s != "00" and s not in labels:
                        labels.append(s)
            else:
                s = _pad2(int(re.sub(r"\D", "", str(F.get("group") or 0)) or 0))
                if s and s != "00":
                    labels.append(s)
        except Exception:
            labels = []
        if not labels:
            return
        # Repeat a single large group number cleanly across up to max_n distinct open sides (like reference plan)
        targets = []
        if len(labels) == 1 and max_n and max_n > 1:
            targets = [labels[0]] * int(max_n)
        else:
            targets = labels[:max(len(labels), int(max_n or 1))]
        # Prefer distinct surrounding quadrants (NW, NE, S, W, E) so labels stay evenly balanced
        pcx_p = (px0 + px1) / 2.0; pcy_p = (py0 + py1) / 2.0
        quad_order = [(-1, 1), (1, 1), (0, -1), (-1, 0), (1, 0), (0, 1)]
        chosen = []
        used_quads = set()
        min_sep = 28.0 if len(labels) == 1 else 16.0
        for idx_t, txt in enumerate(targets):
            t0 = _add_mtext(ms, pcx_p, pcy_p, txt, 3.0, 10.0, color_code=1, att=5)
            if not t0:
                continue
            try:
                mn, mx = t0.GetBoundingBox()
                tw = float(mx[0] - mn[0]); th = float(mx[1] - mn[1])
            except Exception:
                tw = 3.5; th = 3.0
            try: t0.Delete()
            except Exception: pass
            placed = False
            pref_dirs = [quad_order[q] for q in range(len(quad_order)) if q not in used_quads] + quad_order
            for qx_d, qy_d in pref_dirs:
                if placed:
                    break
                for dist in range(10, 95, 4):
                    x0 = px0 - dist; x1 = px1 + dist; y0 = py0 - dist; y1 = py1 + dist
                    cands = []
                    n = max(2, int((x1 - x0) / 4.0))
                    for k in range(n + 1):
                        x = x0 + (x1 - x0) * k / n
                        cands.append((x, y0)); cands.append((x, y1))
                    m = max(2, int((y1 - y0) / 4.0))
                    for k in range(1, m):
                        y = y0 + (y1 - y0) * k / m
                        cands.append((x0, y)); cands.append((x1, y))
                    # Filter to requested quadrant direction
                    filt = []
                    for (cx, cy) in cands:
                        dx_ = cx - pcx_p; dy_ = cy - pcy_p
                        if qx_d != 0 and (dx_ * qx_d) < 2.0:
                            continue
                        if qy_d != 0 and (dy_ * qy_d) < 2.0:
                            continue
                        if qx_d == 0 and abs(dx_) > max((px1 - px0) * 0.9, 18.0):
                            continue
                        if qy_d == 0 and abs(dy_) > max((py1 - py0) * 0.9, 16.0):
                            continue
                        filt.append((cx, cy))
                    for (cx, cy) in filt:
                        if not (WINDOW[0] + 6 < cx < WINDOW[2] - 6 and WINDOW[1] + 6 < cy < WINDOW[3] - 6):
                            continue
                        rect = (cx - tw / 2.0, cy - th / 2.0, cx + tw / 2.0, cy + th / 2.0)
                        rb = box(rect[0] - 0.8, rect[1] - 0.8, rect[2] + 0.8, rect[3] + 0.8)
                        try:
                            if any(rb.intersects(g) for g in obst):
                                continue
                        except Exception:
                            pass
                        if any(_rects_overlap(rect, o) for o in occupied):
                            continue
                        if any(math.hypot(cx - q[0], cy - q[1]) < min_sep for q in chosen):
                            continue
                        t = _add_mtext(ms, cx, cy, txt, 3.0, 10.0, color_code=1, att=5)
                        if not t:
                            continue
                        _place_center(doc, t, cx, cy)
                        chosen.append((cx, cy))
                        occupied.append((rect[0] - 1.2, rect[1] - 1.2, rect[2] + 1.2, rect[3] + 1.2))
                        try:
                            used_quads.add(quad_order.index((qx_d, qy_d)))
                        except ValueError:
                            pass
                        placed = True
                        break
                    if placed:
                        break
    except Exception as ex:
        print("red numbers err", ex)

def _add_boundary_labels(doc, ms, ins, scale, info, F, cad_nb=None):
    """Like the models: parcel green label inside; NO boundary text on the AutoCAD plan;
    red group number(s) only in free white space next to the parcel."""
    try:
        gbb = info.get("green_bb")
        if not gbb:
            return
        bx0 = ins[0] + scale * gbb[0]; bx1 = ins[0] + scale * gbb[2]
        by0 = ins[1] + scale * gbb[1]; by1 = ins[1] + scale * gbb[3]
        cx, cy = (bx0 + bx1) / 2.0, (by0 + by1) / 2.0
        # For irregular/curved/diagonal parcels (like 23-BEN YAHYA), use the polygon's interior representative_point
        # so the green "XX جزء" label never sits on an inner edge line.
        try:
            _mpts_lbl = info.get("main_pts") or []
            if len(_mpts_lbl) >= 3:
                from shapely.geometry import Polygon as _SP_lbl
                _pp = _SP_lbl([(ins[0] + scale * float(x), ins[1] + scale * float(y)) for x, y in _mpts_lbl])
                if not _pp.is_valid:
                    _pp = _pp.buffer(0)
                if not _pp.is_empty:
                    _rp = _pp.representative_point()
                    cx, cy = float(_rp.x), float(_rp.y)
        except Exception:
            pass
        grp = F.get("group")
        if grp:
            part = (str(F.get("part") or "") + " ").strip()
            lab = (part + " " + _pad2(int(grp)) + " جزء").strip() if part else _pad2(int(grp)) + " جزء"
            t = _add_mtext(ms, cx, cy, lab, 3.0, 0.0, color_code=3)
            if t:
                _place_center(doc, t, cx, cy)
        is_small = False
        try:
            import core
            co_ = int(F.get("co") or 0)
            sec_ = int(re.sub(r"\D", "", str(F.get("section") or "")) or 0)
            grp_ = int(re.sub(r"\D", "", str(F.get("group") or "")) or 0)
            if co_ and sec_ and grp_:
                km_ = core.kml_lookup_any(co_, sec_, grp_)
                if km_ and km_.get("group_small"):
                    is_small = True
        except Exception:
            pass
        if grp and (not is_small or not cad_nb):
            _place_red_numbers_near_parcel(doc, ms, ins, scale, info, F, max_n=3)
    except Exception as ex:
        print("labels err", ex)

def _old_top_text(n):
    n = str(n or "").strip()
    if re.fullmatch(r"\d+", n):
        return n + " جزء"
    return n

def _old_inv_only(F):
    inv = str(F.get("old_inv") or "").strip()
    for pref in ("التحقيق الجزئي", "التحقيق الجماعي", "التحقيق"):
        if inv.startswith(pref):
            inv = inv[len(pref):].strip()
            break
    return inv

def _old_fraction_parts(F, num=None):
    top = _old_top_text(F.get("old_num") if num is None else num)
    if F.get("old_num2") is not None and num is not None:
        pass
    bottom = _old_inv_only(F)
    return top, bottom

def _add_old_fraction(ms, x, y_top, top, bottom, bar_w=12.4):
    """Blue old-plan fraction like models 4032/6399: top «26 جزء», blue bar, bottom «7045»."""
    try:
        _add_mtext(ms, x, y_top, top, 3.0, 0.0, color_code=5, att=1)
        if bottom:
            _add_mtext(ms, x + 1.1, y_top - 5.1, bottom, 3.0, 0.0, color_code=5, att=1)
            flat = [x + 0.3, y_top - 4.2, x + 0.3 + bar_w, y_top - 4.2]
            pl = ms.AddLightWeightPolyline(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, flat))
            pl.Color = 5
            try: pl.ConstantWidth = 0.3
            except Exception: pass
    except Exception as ex:
        print("old fraction err", ex)

def _old_fraction_width(top):
    return max(12.4, min(26.0, len(str(top)) * 2.0))

def _add_old_table(ms, F):
    """Add two BLUE columns to the right of the table: «الرقم القديم» / «التحقيق الجزئي» (no «الترقيم القديم» title cell)."""
    try:
        case = str(F.get("old_case") or "numbered")
        n1 = str(F.get("old_num") or "").strip()
        n2 = str(F.get("old_num2") or "").strip()
        inv = _old_inv_only(F)
        if case == "unnumbered":
            val_num = "بدون ترقيم"
        elif case == "two":
            parts = [x for x in (n1, n2) if x]
            val_num = " و ".join(_old_top_text(x) for x in parts) if parts else ""
        else:
            val_num = _old_top_text(n1) if n1 else ""
        if not val_num and not inv:
            return
        xL, xM, xR = 2977.32, 3000.32, 3023.32
        yB, yMid, yTop = 1822.13, 1836.58, 1846.58
        def _pl(flat, col=256, cw=0.0):
            try:
                e = ms.AddLightWeightPolyline(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, flat))
                e.Color = col
                if cw:
                    try: e.ConstantWidth = cw
                    except Exception: pass
            except Exception: pass
        _pl([xL, yB, xR, yB, xR, yTop, xL, yTop, xL, yB])
        _pl([xL, yMid, xR, yMid])
        _pl([xM, yB, xM, yTop])
        cx1 = (xL + xM) / 2.0; cx2 = (xM + xR) / 2.0
        yH = (yMid + yTop) / 2.0
        yV = (yB + yMid) / 2.0
        # headers: default color, SAME 3.0 height as the other fiche headers, wrapped to a second line
        _add_mtext_c(ms, cx1, yH, "الرقم\\Pالقديم", 3.0, 0.0, color_code=None)
        _add_mtext_c(ms, cx2, yH, "التحقيق\\Pالجزئي", 3.0, 0.0, color_code=None)
        # values: only the numbers are BLUE (color 5), same 3.0 height
        if val_num:
            _add_mtext_c(ms, cx1, yV, val_num, 3.0, 0.0, color_code=5)
        if inv:
            _add_mtext_c(ms, cx2, yV, inv, 3.0, 0.0, color_code=5)
    except Exception as ex:
        print("old table err", ex)

def _add_old_plan_layer(doc, ms, ins, scale, info, F):
    """Old-plan / old-number layer following models 5487/6009/4032/6399:
    - old label on the plan as a BLUE fraction: top «03 جزء», blue bar, bottom «6009»;
    - added «الترقيم القديم» columns (الرقم / التحقيق) to the table;
    - numbered/unnumbered: old label near the parcel; title unchanged;
    - two parcels: matching title + blue legend + blue old parcels (closed blue/ANCIEN polylines)
      at true scale, each labelled with its blue fraction."""
    try:
        case = str(F.get("old_case") or "numbered")
        n1 = str(F.get("old_num") or "").strip()
        n2 = str(F.get("old_num2") or "").strip()
        place = str(F.get("old_place") or "").strip()
        comm = str(F.get("commune") or "").strip()
        inv = _old_inv_only(F)

        # old parcel polygons (blue, true scale)
        polys = info.get("old_polys") or []
        drawn = []
        for pts in polys:
            try:
                flat = []
                for (rx, ry) in pts:
                    flat.extend([float(ins[0]) + float(scale) * float(rx), float(ins[1]) + float(scale) * float(ry)])
                if len(flat) < 6:
                    continue
                xs = flat[0::2]; ys = flat[1::2]
                if max(xs) < WINDOW[0] or min(xs) > WINDOW[2] or max(ys) < 1850 or min(ys) > WINDOW[3]:
                    continue
                pl = ms.AddLightWeightPolyline(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, flat))
                pl.Closed = True
                pl.Color = 5
                try: pl.ConstantWidth = 0.35
                except Exception: pass
                drawn.append((sum(xs) / len(xs), sum(ys) / len(ys)))
            except Exception:
                pass
        drawn.sort(key=lambda q: q[0])

        def free_frac(top, bottom):
            gb = info.get("green_bb") or info.get("site_green_bb")
            cand = []
            if gb:
                x0 = float(ins[0]) + float(scale) * float(gb[0]); x1 = float(ins[0]) + float(scale) * float(gb[2])
                y0 = float(ins[1]) + float(scale) * float(gb[1]); y1 = float(ins[1]) + float(scale) * float(gb[3])
                cx = (x0 + x1) / 2.0; cy = (y0 + y1) / 2.0
                cand = [(x1 + 5, cy + 5), (cx, y1 + 11), (x0 - 34, cy + 5), (cx - 20, y0 - 2),
                        (x1 + 5, y1 + 10), (x0 - 34, y1 + 10), (x1 + 5, y0 - 2), (x0 - 34, y0 - 2)]
            cand.append((2795.0, 1882.0))
            bw = _old_fraction_width(top)
            occ = []
            for i in range(ms.Count):
                e = ms.Item(i)
                try:
                    if e.ObjectName in ("AcDbMText", "AcDbText", "AcDbHatch"):
                        b = _ent_bbox(e)
                        if b and b[2] >= WINDOW[0] and b[0] <= WINDOW[2] and b[3] >= 1850 and b[1] <= WINDOW[3]:
                            occ.append((b[0] - 0.8, b[1] - 0.8, b[2] + 0.8, b[3] + 0.8))
                except Exception:
                    pass
            if gb:
                occ.append((float(ins[0]) + float(scale) * float(gb[0]) - 1.0,
                            float(ins[1]) + float(scale) * float(gb[1]) - 1.0,
                            float(ins[0]) + float(scale) * float(gb[2]) + 1.0,
                            float(ins[1]) + float(scale) * float(gb[3]) + 1.0))
            if gb:
                x0 = float(ins[0]) + float(scale) * float(gb[0]); x1 = float(ins[0]) + float(scale) * float(gb[2])
                y0 = float(ins[1]) + float(scale) * float(gb[1]); y1 = float(ins[1]) + float(scale) * float(gb[3])
                cx = (x0 + x1) / 2.0; cy = (y0 + y1) / 2.0
                for d in (6.0, 14.0, 24.0, 34.0):
                    cand.extend([
                        (x1 + d, cy + 5), (cx - bw / 2.0, y1 + d + 6), (x0 - bw - d, cy + 5), (cx - bw / 2.0, y0 - d),
                        (x1 + d, y1 + d + 5), (x0 - bw - d, y1 + d + 5), (x1 + d, y0 - d), (x0 - bw - d, y0 - d),
                    ])
            for (qx, qy) in cand:
                hb = (qx - 1.0, qy - 9.0, qx + bw + 1.0, qy + 1.0)
                if qx < WINDOW[0] + 3 or qx + bw > WINDOW[2] - 3 or qy - 9 < 1855 or qy > WINDOW[3] - 3:
                    continue
                if any(not (hb[2] < ob[0] or hb[0] > ob[2] or hb[3] < ob[1] or hb[1] > ob[3]) for ob in occ):
                    continue
                _add_old_fraction(ms, qx, qy, top, bottom, bw)
                return True
            qx, qy = cand[0]
            _add_old_fraction(ms, qx, qy, top, bottom, bw)
            return True

        # blue legend only when old boundary is really drawn or two-parcel matching
        if drawn or case == "two":
            try:
                flat = [2800.8, 1841.5, 2812.5, 1841.5]
                sw = ms.AddLightWeightPolyline(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, flat))
                sw.Color = 5
                try: sw.ConstantWidth = 0.3
                except Exception: pass
            except Exception:
                pass
            _add_mtext(ms, 2767.0, 1840.9, "حدود المخطط القديم", 2.5, 60.0)

        # matching title for the two-parcel (old plan matched to levant + survey) case
        if case == "two" and comm:
            new_title = "مطابقة المخطط القديم" + ((" " + place) if place else "") + \
                        " على الرفع الطبوغرافي وعلى مخطط المسح العام لبلدية " + comm
            for i in range(ms.Count):
                e = ms.Item(i)
                if e.ObjectName == "AcDbMText":
                    try:
                        t = plain(str(e.TextString))
                        ip = e.InsertionPoint
                        if "لبلدية" in t and float(ip[1]) > 2050:
                            e.TextString = fmt_mtext(new_title)
                            try: e.Width = max(float(e.Width or 0), 250.0)
                            except Exception: pass
                            break
                    except Exception:
                        pass

        # labels
        if case == "numbered" and n1:
            top, bottom = _old_top_text(n1), inv
            if drawn:
                cx, cy = drawn[0]
                bw = _old_fraction_width(top)
                _add_old_fraction(ms, cx - bw / 2.0, cy + 2.5, top, bottom, bw)
            else:
                free_frac(top, bottom)
        elif case == "two" and (n1 or n2):
            nums = [x for x in (n1, n2) if x]
            if drawn:
                for (cx, cy), nn in zip(drawn, nums):
                    top, bottom = _old_top_text(nn), inv
                    bw = _old_fraction_width(top)
                    _add_old_fraction(ms, cx - bw / 2.0, cy + 2.5, top, bottom, bw)
            else:
                top, bottom = " و ".join(_old_top_text(x) for x in nums), inv
                free_frac(top, bottom)
        elif case == "unnumbered":
            # plain blue «بدون ترقيم» near the parcel (like model 6009)
            try:
                gb = info.get("green_bb") or info.get("site_green_bb")
                if gb:
                    x1 = float(ins[0]) + float(scale) * float(gb[2])
                    y1 = float(ins[1]) + float(scale) * float(gb[3])
                    _add_mtext(ms, x1 + 5, y1 + 4, "بدون ترقيم", 3.0, 0.0, color_code=5, att=5)
            except Exception:
                pass
        _add_old_table(ms, F)
        print("old plan polys:", len(drawn), "labels:", len([x for x in (n1, n2) if x]), "case:", case, flush=True)
    except Exception as ex:
        print("old plan layer err", ex)

def _read_texts(ms):
    last = None
    for attempt in range(8):
        try:
            out = []
            n = ms.Count
            for i in range(n):
                e = ms.Item(i)
                if e.ObjectName != "AcDbMText":
                    continue
                try:
                    out.append({"obj": e, "raw": str(e.TextString), "plain": plain(str(e.TextString)),
                                "x": float(e.InsertionPoint[0]), "y": float(e.InsertionPoint[1])})
                except Exception:
                    pass
            return out
        except Exception as ex:
            last = ex
            # AutoCAD may be busy (RPC_E_CALL_REJECTED -2147418111) right after heavy edits/rasters
            time.sleep(0.9)
    raise last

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

def _set(t, text, color=None):
    """Set MTEXT while keeping the original font/color formatting codes."""
    if t is None:
        return False
    try:
        raw = t.get("raw") or ""
        old = t.get("plain") or ""
        if old and old in raw:
            t["obj"].TextString = raw.replace(old, str(text), 1)
        else:
            t["obj"].TextString = fmt_mtext(text, color)
        t["plain"] = plain(str(t["obj"].TextString)); t["raw"] = str(t["obj"].TextString)
        return True
    except Exception:
        return False

def _levant_path_near(ms, px, py, scale, tol_raw=4.0, minlen_raw=5.0):
    """Return (True, angle_deg) if a line/polyline drawn in the levant passes near (px,py) in plan coords.
    Used so road/path labels appear ONLY where the path is actually drawn in the levant plan."""
    try:
        tol = tol_raw * scale
        minlen = minlen_raw * scale
        best = (1e9, None)
        for i in range(ms.Count):
            e = ms.Item(i)
            try: on = e.ObjectName
            except Exception: continue
            if on not in ("AcDbPolyline", "AcDbLine", "AcDb2dPolyline"):
                continue
            try:
                col = int(e.Color)
                cw = float(getattr(e, "ConstantWidth", 0.0) or 0.0)
                closed = bool(getattr(e, "Closed", False))
            except Exception:
                col = 0; cw = 0.0; closed = False
            if col in (1, 3) or cw >= 0.4 or closed:
                continue
            try:
                bb = _ent_bbox(e)
            except Exception:
                continue
            if not bb:
                continue
            cx = (bb[0] + bb[2]) / 2.0; cy = (bb[1] + bb[3]) / 2.0
            if not (WINDOW[0] + 2 < cx < WINDOW[2] - 2 and 1852.0 < cy < WINDOW[3] - 2):
                continue
            pts = []
            try:
                if on == "AcDbPolyline":
                    co = e.Coordinates
                    pts = [(float(co[j]), float(co[j + 1])) for j in range(0, len(co) - 1, 2)]
                elif on == "AcDbLine":
                    sp = e.StartPoint; ep = e.EndPoint
                    pts = [(float(sp[0]), float(sp[1])), (float(ep[0]), float(ep[1]))]
                elif on == "AcDb2dPolyline":
                    co = e.Coordinates
                    pts = [(float(co[j]), float(co[j + 1])) for j in range(0, len(co) - 1, 2)]
            except Exception:
                continue
            if len(pts) < 2:
                continue
            for j in range(len(pts) - 1):
                ax, ay = pts[j]; bx, by = pts[j + 1]
                dx, dy = bx - ax, by - ay
                L = math.hypot(dx, dy)
                if L < minlen:
                    continue
                t = ((px - ax) * dx + (py - ay) * dy) / (L * L)
                t = max(0.0, min(1.0, t))
                qx, qy = ax + t * dx, ay + t * dy
                d = math.hypot(px - qx, py - qy)
                if d <= tol and d < best[0]:
                    deg = math.degrees(math.atan2(dy, dx))
                    while deg > 90: deg -= 180.0
                    while deg <= -90: deg += 180.0
                    if abs(deg) < 1.5: deg = 0.0
                    best = (d, round(deg, 1))
        if best[1] is None:
            return False, None
        return True, best[1]
    except Exception:
        return False, None

def _add_context_labels(doc, ms, ins, scale, info, F, satellite_jpg=None):
    """Fill the plan with surrounding buildings (from the levant hatches) and roads/open areas
    (read from the Google image with the vision model), like the office models."""
    try:
        gbb = info.get("green_bb")
        if not gbb:
            return
        gx0, gy0, gx1, gy1 = gbb
        fb = (info.get("frame") or [None, None])[1]
        gcx = (WINDOW[0] + WINDOW[2]) / 2.0; gcy = (WINDOW[1] + WINDOW[3]) / 2.0
        # occupied rectangles: existing texts inside the map window + optional hatch/parcel avoidance
        occupied = []
        hatch_boxes = []
        parcel_box_p = (
            ins[0] + scale * gx0 - 1.0, ins[1] + scale * gy0 - 1.0,
            ins[0] + scale * gx1 + 1.0, ins[1] + scale * gy1 + 1.0,
        )
        try:
            for i in range(ms.Count):
                e = ms.Item(i)
                if e.ObjectName == "AcDbMText":
                    ip = e.InsertionPoint
                    if ip and WINDOW[0] - 5 <= float(ip[0]) <= WINDOW[2] + 5 and WINDOW[1] - 5 <= float(ip[1]) <= WINDOW[3] + 5:
                        try:
                            mn, mx = e.GetBoundingBox()
                            occupied.append((float(mn[0]) - 1.5, float(mn[1]) - 1.5, float(mx[0]) + 1.5, float(mx[1]) + 1.5))
                        except Exception:
                            pass
                elif e.ObjectName == "AcDbHatch":
                    try:
                        hb = _ent_bbox(e)
                        if hb and hb[2] >= WINDOW[0] and hb[0] <= WINDOW[2] and hb[3] >= 1850 and hb[1] <= WINDOW[3]:
                            hatch_boxes.append((hb[0] - 0.6, hb[1] - 0.6, hb[2] + 0.6, hb[3] + 0.6))
                    except Exception:
                        pass
        except Exception:
            pass
        def overlaps(r, avoid_hatches=False, avoid_parcel=False):
            for (a0, b0, a1, b1) in occupied:
                if r[0] < a1 and r[2] > a0 and r[1] < b1 and r[3] > b0:
                    return True
            if avoid_parcel:
                a0, b0, a1, b1 = parcel_box_p
                if r[0] < a1 and r[2] > a0 and r[1] < b1 and r[3] > b0:
                    return True
            if avoid_hatches:
                for (a0, b0, a1, b1) in hatch_boxes:
                    if r[0] < a1 and r[2] > a0 and r[1] < b1 and r[3] > b0:
                        return True
            return False
        def place_free(text, px, py, h, w, away=True, rot=0.0, avoid_hatches=False, avoid_parcel=False):
            dx = px - gcx; dy = py - gcy
            d = math.hypot(dx, dy) or 1.0
            ux, uy = dx / d, dy / d
            offsets = [(0, 0)]
            for k in (5.0, 10.0, 16.0):
                offsets.append((ux * k, uy * k))
                offsets.append((-uy * k * 0.7, ux * k * 0.7))
                offsets.append((uy * k * 0.7, -ux * k * 0.7))
            while rot > 90.0:
                rot -= 180.0
            while rot <= -90.0:
                rot += 180.0
            if abs(rot) < 1.5:
                rot = 0.0
            _rad = math.radians(rot)
            _cr = abs(math.cos(_rad)); _sr = abs(math.sin(_rad))
            _ex = _cr * (w / 2.0) + _sr * (h / 2.0)
            _ey = _sr * (w / 2.0) + _cr * (h / 2.0)
            for (ox, oy) in offsets:
                qx = px + ox; qy = py + oy
                if not (WINDOW[0] + 6 < qx < WINDOW[2] - 6 and WINDOW[1] + 6 < qy < WINDOW[3] - 6):
                    continue
                rect = (qx - _ex - 1.2, qy - _ey - 1.2, qx + _ex + 1.2, qy + _ey + 1.2)
                if overlaps(rect, avoid_hatches=avoid_hatches, avoid_parcel=avoid_parcel):
                    continue
                t = _add_mtext(ms, qx, qy, text, h, w, color_code=None, att=5, rotation=rot)
                if not t:
                    continue
                occupied.append(rect)
                return True
            return False
        def place_force(text, px, py, h, w, rot=0.0, avoid_hatches=True, avoid_parcel=True, max_dist=18.0, strict_hatches=False):
            """Place a label without overlap; NEVER dump a label in empty space far from its feature."""
            if place_free(text, px, py, h, w, rot=rot, avoid_hatches=avoid_hatches, avoid_parcel=avoid_parcel) and max_dist >= 18.0:
                return True
            while rot > 90.0:
                rot -= 180.0
            while rot <= -90.0:
                rot += 180.0
            if abs(rot) < 1.5:
                rot = 0.0
            _rad = math.radians(rot)
            _cr = abs(math.cos(_rad)); _sr = abs(math.sin(_rad))
            _ex = _cr * (w / 2.0) + _sr * (h / 2.0)
            _ey = _sr * (w / 2.0) + _cr * (h / 2.0)
            cand = [(0.0, 0.0)]
            for k in (4.0, 6.0, 10.0, 14.0, 18.0, 24.0):
                if k > float(max_dist):
                    continue
                for deg in range(0, 360, 30):
                    rad = math.radians(deg)
                    cand.append((math.cos(rad) * k, math.sin(rad) * k))
            hatch_modes = [True] if (avoid_hatches and strict_hatches) else ([True, False] if avoid_hatches else [False])
            for strict_h in hatch_modes:
                for (ox, oy) in cand:
                    qx, qy = px + ox, py + oy
                    if not (WINDOW[0] + 6 < qx < WINDOW[2] - 6 and WINDOW[1] + 6 < qy < WINDOW[3] - 6):
                        continue
                    rect = (qx - _ex - 1.2, qy - _ey - 1.2, qx + _ex + 1.2, qy + _ey + 1.2)
                    if overlaps(rect, avoid_hatches=strict_h, avoid_parcel=avoid_parcel):
                        continue
                    t = _add_mtext(ms, qx, qy, text, h, w, color_code=None, att=5, rotation=rot)
                    if not t:
                        continue
                    occupied.append(rect)
                    return True
            return False

        # NOTE: Do NOT return early on boundaries here — let rotated building/hatch labels run FIRST
        # (like the clean كوسة صالح reference plan), then fill any missing boundary labels cleanly below.

        labeled_faces = []
        # ---- buildings formed by polylines (closed loops / chains of walls) ----
        try:
            from shapely.geometry import LineString, Point
            from shapely.ops import polygonize, unary_union
            lines = []
            for i in range(ms.Count):
                e = ms.Item(i)
                if e.ObjectName != "AcDbPolyline":
                    continue
                try:
                    col = int(e.Color)
                    if col in (1, 3, 5):
                        continue  # cadastral red, parcel green, wadi blue
                    bb = _ent_bbox(e)
                    if not bb:
                        continue
                    if bb[2] < WINDOW[0] + 3 or bb[0] > WINDOW[2] - 3 or bb[3] < 1850 or bb[1] > WINDOW[3] - 3:
                        continue
                    if (bb[2] - bb[0]) > 160 or (bb[3] - bb[1]) > 160:
                        continue  # window border / table
                    co = list(e.Coordinates)
                    pts = [(float(co[j]), float(co[j + 1])) for j in range(0, len(co) - 1, 2)]
                    if len(pts) < 2:
                        continue
                    if bool(e.Closed) and pts[0] != pts[-1]:
                        pts.append(pts[0])
                    lines.append(LineString(pts))
                except Exception:
                    pass
            faces = list(polygonize(unary_union(lines))) if lines else []
            _hbx = []
            try:
                for _i in range(ms.Count):
                    _e = ms.Item(_i)
                    if _e.ObjectName == "AcDbHatch":
                        _hb = _ent_bbox(_e)
                        if _hb: _hbx.append(_hb)
            except Exception:
                _hbx = []
            _houses_in_bounds = any("مسكن" in str(v or "") for v in (F.get("boundaries") or {}).values())
            for f in faces:
                try:
                    if f.is_empty or f.geom_type != "Polygon":
                        continue
                    if not _houses_in_bounds:
                        _has_in = any(f.contains(Point((hb[0]+hb[2])/2.0, (hb[1]+hb[3])/2.0)) for hb in _hbx)
                        if not _has_in:
                            continue  # roads/empty space enclosed by transport lines, not a building
                    raw_area = f.area / (scale * scale)
                    if raw_area < 10.0 or raw_area > 3000.0:
                        continue
                    c = f.centroid; pcx, pcy = c.x, c.y
                    rx = (pcx - ins[0]) / scale; ry = (pcy - ins[1]) / scale
                    if gx0 - 0.4 <= rx <= gx1 + 0.4 and gy0 - 0.4 <= ry <= gy1 + 0.4:
                        continue  # parcel itself
                    per = f.length
                    if per > 0 and (4.0 * math.pi * f.area / (per * per)) < 0.15:
                        continue  # very thin / elongated strip (road corridor, walls) not a building
                    try:
                        _mrr = f.minimum_rotated_rectangle
                        _mc = list(_mrr.exterior.coords)
                        _sd = sorted(math.hypot(_mc[k+1][0]-_mc[k][0], _mc[k+1][1]-_mc[k][1]) for k in range(len(_mc)-1))
                        if _sd and _sd[0] > 1e-6 and (_sd[-1] / _sd[0]) > 4.0:
                            continue  # road/wadi corridor strip, not a building
                    except Exception:
                        pass
                    b = f.bounds
                    fx0 = (b[0] - ins[0]) / scale; fx1 = (b[2] - ins[0]) / scale
                    fy0 = (b[1] - ins[1]) / scale; fy1 = (b[3] - ins[1]) / scale
                    ddx = max(gx0 - fx1, fx0 - gx1, 0.0); ddy = max(gy0 - fy1, fy0 - gy1, 0.0)
                    gap = math.hypot(ddx, ddy)
                    lab = "مسكن مجاور" if gap <= 2.5 else "مسكن خاص"
                    cs = list(f.exterior.coords)
                    bestL = 0.0; ang = 0.0
                    for j in range(len(cs) - 1):
                        ddx2 = cs[j + 1][0] - cs[j][0]; ddy2 = cs[j + 1][1] - cs[j][1]
                        L = math.hypot(ddx2, ddy2)
                        if L > bestL:
                            bestL = L
                            deg = math.degrees(math.atan2(ddy2, ddx2))
                            while deg > 90.0: deg -= 180.0
                            while deg <= -90.0: deg += 180.0
                            if abs(deg) < 1.5: deg = 0.0
                            ang = round(deg, 1)
                    labeled_faces.append((f, lab, ang, pcx, pcy))
                except Exception:
                    pass
            # label larger faces first
            labeled_faces.sort(key=lambda q: -q[0].area)
            for f, lab, ang, pcx, pcy in labeled_faces:
                if not (WINDOW[0] + 4 < pcx < WINDOW[2] - 4 and WINDOW[1] + 4 < pcy < WINDOW[3] - 4):
                    continue
                place_force(lab, pcx, pcy, 3.0, 22.8, rot=ang, avoid_hatches=False, avoid_parcel=True, max_dist=4.0)
        except Exception as ex:
            print("polygon labels err", ex)

        # ---- neighbour buildings from raw hatches not already covered by a polygon face ----
        try:
            hats = []
            for i in range(ms.Count):
                e = ms.Item(i)
                if e.ObjectName == "AcDbHatch":
                    bb = _ent_bbox(e)
                    if bb:
                        try: hang0 = _HATCH_ANG.get(str(e.Handle))
                        except Exception: hang0 = None
                        if hang0 is None:
                            hang0 = _hatch_angle(e)
                        if not hang0:
                            hang0 = _outline_angle(ms, bb)
                        hats.append((bb, hang0))
            own_hatch = None
            for bb, hang in hats:
                pcx = (bb[0] + bb[2]) / 2.0; pcy = (bb[1] + bb[3]) / 2.0
                rx = (pcx - ins[0]) / scale; ry = (pcy - ins[1]) / scale
                if fb and not (fb[0] - 2 <= rx <= fb[2] + 2 and fb[1] - 2 <= ry <= fb[3] + 2):
                    continue  # site copy
                if gx0 - 0.5 <= rx <= gx1 + 0.5 and gy0 - 0.5 <= ry <= gy1 + 0.5:
                    if info.get("parcel_kind") == "مسكن في طور الإنجاز":
                        own_hatch = (bb, hang)
                    continue  # the parcel's own building (labelled below if needed)
                # skip hatch if a polygon face covering it was already labelled
                try:
                    pt = Point(pcx, pcy)
                    if any((f.contains(pt) or f.distance(pt) <= 2.0) for f, _l, _a, _x, _y in labeled_faces):
                        continue
                except Exception:
                    pass
                hx0 = (bb[0] - ins[0]) / scale; hx1 = (bb[2] - ins[0]) / scale
                hy0 = (bb[1] - ins[1]) / scale; hy1 = (bb[3] - ins[1]) / scale
                ddx = max(gx0 - hx1, hx0 - gx1, 0.0)
                ddy = max(gy0 - hy1, hy0 - gy1, 0.0)
                gap = math.hypot(ddx, ddy)
                lab = "مسكن مجاور" if gap <= 2.5 else "مسكن خاص"
                if hx1 > gx0 and hx0 < gx1 and hx1 <= gx0 + 4 and gap == 0:
                    pcx = ins[0] + scale * ((hx0 + min(hx1, gx0)) / 2.0)
                if not (WINDOW[0] + 4 < pcx < WINDOW[2] - 4 and WINDOW[1] + 4 < pcy < WINDOW[3] - 4):
                    continue
                if (bb[2] - bb[0]) < 4.0 and (bb[3] - bb[1]) < 4.0:
                    continue
                place_force(lab, pcx, pcy, 3.0, 22.8, rot=hang, avoid_hatches=False, avoid_parcel=True, max_dist=4.0)
            # subject parcel's own achure = house under construction (like model 6734)
            if own_hatch:
                hb, hang = own_hatch
                hcx = (hb[0] + hb[2]) / 2.0; hcy = (hb[1] + hb[3]) / 2.0
                lab = info.get("parcel_kind") or "مسكن في طور الإنجاز"
                placed = False
                for dy in (-7.0, 7.0, 0.0, -10.0, 10.0):
                    qx, qy = hcx, hcy + dy
                    if not (WINDOW[0] + 6 < qx < WINDOW[2] - 6 and WINDOW[1] + 6 < qy < WINDOW[3] - 6):
                        continue
                    t = _add_mtext(ms, qx, qy, lab, 3.0, 22.8, color_code=None, att=5, rotation=hang)
                    if not t:
                        continue
                    try:
                        mn, mx = t.GetBoundingBox()
                        rect = (float(mn[0]) - 1.0, float(mn[1]) - 1.0, float(mx[0]) + 1.0, float(mx[1]) + 1.0)
                    except Exception:
                        placed = True; break
                    if not overlaps(rect):
                        occupied.append(rect)
                        placed = True; break
                    try:
                        t.Delete()
                    except Exception:
                        pass
                if not placed:
                    place_force(lab, hcx, hcy - 7.0, 3.0, 22.8, rot=hang)
        except Exception as ex:
            print("building labels err", ex)
        # ---- two blue lines = wadi (واد): label inside the channel between the banks ----
        try:
            from shapely.geometry import LineString, Point, box
            from shapely.ops import nearest_points
            blue = []
            for i in range(ms.Count):
                e = ms.Item(i)
                if e.ObjectName == "AcDbPolyline" and int(e.Color) == 5:
                    try:
                        if bool(e.Closed) or float(e.Area) > 1.0:
                            continue  # old-plan parcel polygons are blue too, not wadi banks
                    except Exception:
                        pass
                    bb = _ent_bbox(e)
                    if not bb:
                        continue
                    if bb[2] < WINDOW[0] or bb[0] > WINDOW[2] or bb[3] < 1850 or bb[1] > WINDOW[3]:
                        continue
                    co = list(e.Coordinates)
                    pts = [(float(co[j]), float(co[j + 1])) for j in range(0, len(co) - 1, 2)]
                    if len(pts) >= 2:
                        blue.append(pts)
            if len(blue) >= 2:
                obs = [f for f, _l, _a, _x, _y in labeled_faces]
                for i in range(ms.Count):
                    e = ms.Item(i)
                    if e.ObjectName == "AcDbHatch":
                        bb = _ent_bbox(e)
                        if bb:
                            obs.append(box(bb[0], bb[1], bb[2], bb[3]))
                candidates = []
                for i in range(len(blue)):
                    for j in range(i + 1, len(blue)):
                        pts = blue[i]
                        lj = LineString(blue[j])
                        samples = []
                        for k in range(len(pts) - 1):
                            x1, y1 = pts[k]; x2, y2 = pts[k + 1]
                            seglen = math.hypot(x2 - x1, y2 - y1)
                            nn = max(2, int(seglen / 4.0))
                            for qq in range(nn):
                                tt = qq / float(nn)
                                samples.append((x1 + (x2 - x1) * tt, y1 + (y2 - y1) * tt))
                        samples.append(pts[-1])
                        for (x, y) in samples:
                            p = Point(x, y)
                            try:
                                q = nearest_points(p, lj)[1]
                            except Exception:
                                continue
                            d = p.distance(q)
                            if d < 3.0 or d > 40.0:
                                continue
                            mx, my = (x + q.x) / 2.0, (y + q.y) / 2.0
                            ang = 0.0; best = 1e18
                            for k in range(len(pts) - 1):
                                sx, sy = pts[k]; ex, ey = pts[k + 1]
                                vx, vy = ex - sx, ey - sy; L2 = vx * vx + vy * vy or 1.0
                                t = max(0.0, min(1.0, ((x - sx) * vx + (y - sy) * vy) / L2))
                                px, py = sx + vx * t, sy + vy * t
                                dd = (x - px) ** 2 + (y - py) ** 2
                                if dd < best:
                                    best = dd
                                    ang = math.degrees(math.atan2(vy, vx))
                            while ang > 90.0: ang -= 180.0
                            while ang <= -90.0: ang += 180.0
                            if abs(ang) < 1.5: ang = 0.0
                            candidates.append((mx, my, round(ang, 1), d))
                cands = []
                for c in candidates:
                    if not any(math.hypot(c[0] - q[0], c[1] - q[1]) < 4.0 for q in cands):
                        cands.append(c)
                if cands:
                    n_all = sum(len(pts) for pts in blue)
                    bcx = sum(p[0] for pts in blue for p in pts) / n_all
                    bcy = sum(p[1] for pts in blue for p in pts) / n_all
                    scored = []
                    for (mx, my, ang, d) in cands:
                        if not (WINDOW[0] + 4 < mx < WINDOW[2] - 4 and WINDOW[1] + 4 < my < WINDOW[3] - 4):
                            continue
                        tb = box(mx - 5.0, my - 3.0, mx + 5.0, my + 3.0)
                        try:
                            if any(tb.intersects(g) for g in obs):
                                continue
                        except Exception:
                            pass
                        if any(_rects_overlap((mx - 5.0, my - 3.0, mx + 5.0, my + 3.0), o) for o in occupied):
                            continue
                        try:
                            mind = min([g.distance(Point(mx, my)) for g in obs] + [99.0])
                        except Exception:
                            mind = 99.0
                        cent = math.hypot(mx - bcx, my - bcy)
                        scored.append((mind - cent * 0.08 + min(d, 12.0) * 0.2, mx, my, ang))
                    scored.sort(reverse=True)
                    placed = False
                    for sc, mx, my, ang in scored:
                        t = _add_mtext(ms, mx, my, "واد", 3.0, 8.0, color_code=None, att=5, rotation=ang)
                        if not t:
                            continue
                        rect = None; bad = False
                        try:
                            mn, mx2 = t.GetBoundingBox()
                            rect = (float(mn[0]) - 0.5, float(mn[1]) - 0.5, float(mx2[0]) + 0.5, float(mx2[1]) + 0.5)
                            rb = box(*rect)
                            bad = any(rb.intersects(g) for g in obs) or any(_rects_overlap(rect, o) for o in occupied)
                        except Exception:
                            bad = False
                        if not bad:
                            if rect:
                                occupied.append(rect)
                            placed = True
                            break
                        try:
                            t.Delete()
                        except Exception:
                            pass
                    if not placed:
                        _place_label_free(doc, ms, "واد", "N", [bcx - 2.0, bcy - 2.0, bcx + 2.0, bcy + 2.0], obs, occupied, h=3.0)
        except Exception as ex:
            print("wadi label err", ex)
        # ---- roads / paths / open land read from the Google image ----
        try:
            co = int(F.get("co") or 0)
            if satellite_jpg and co:
                import locate
                labs = locate.detect_context_labels(info, satellite_jpg, co)
                _allowed_labels = ("مسلك ريفي", "طريق معبد", "طريق", "ممر", "واد")
                for it in labs or []:
                    if str(it.get("label") or "") not in _allowed_labels:
                        continue
                    rx = float(it.get("x")); ry = float(it.get("y"))
                    px = ins[0] + scale * rx; py = ins[1] + scale * ry
                    if gx0 - 1 <= rx <= gx1 + 1 and gy0 - 1 <= ry <= gy1 + 1:
                        continue
                    # road/path label only if the path is ALSO drawn in the levant plan
                    has_line, line_ang = _levant_path_near(ms, px, py, scale)
                    if not has_line:
                        continue
                    rotv = line_ang if line_ang is not None else float(it.get("angle") or 0.0)
                    place_force(str(it.get("label")), px, py, 3.0, 22.8, rot=rotv,
                                avoid_hatches=True, avoid_parcel=True, max_dist=10.0)
        except Exception as ex:
            print("context labels err", ex)
        # ---- guarantee: every boundary sentence in the report is also written next to its side ----
        try:
            bnd = F.get("boundaries") or {}
            gbb2 = info.get("green_bb") or info.get("site_green_bb")
            if isinstance(bnd, dict) and gbb2:
                gx0p = ins[0] + scale * float(gbb2[0]); gx1p = ins[0] + scale * float(gbb2[2])
                gy0p = ins[1] + scale * float(gbb2[1]); gy1p = ins[1] + scale * float(gbb2[3])
                pcx2 = (gx0p + gx1p) / 2.0; pcy2 = (gy0p + gy1p) / 2.0
                existing_txt = []
                for i in range(ms.Count):
                    e = ms.Item(i)
                    if e.ObjectName in ("AcDbMText", "AcDbText"):
                        try:
                            ip = e.InsertionPoint
                            if ip and WINDOW[0] - 3 <= float(ip[0]) <= WINDOW[2] + 3 and WINDOW[1] - 3 <= float(ip[1]) <= WINDOW[3] + 3:
                                existing_txt.append(plain(str(e.TextString)))
                        except Exception:
                            pass

                def _side_label(txt):
                    t = str(txt or "").strip()
                    if not t:
                        return ""
                    if "واد" in t:
                        return "واد"
                    if "مسلك" in t:
                        return "مسلك ريفي"
                    if "طريق" in t:
                        return "طريق معبد" if "معبد" in t else "طريق"
                    if "ممر" in t:
                        return "ممر"
                    if "مسكن" in t:
                        return "مسكن مجاور" if "مجاور" in t else "مسكن خاص"
                    if "فائض" in t or "مجموعة ملكية" in t:
                        return ""
                    return ""

                sides = {
                    "N": (pcx2, gy1p + 9.0),
                    "S": (pcx2, gy0p - 9.0),
                    "E": (gx1p + 12.0, pcy2),
                    "W": (gx0p - 12.0, pcy2),
                    "NW": (gx0p - 10.0, gy1p + 8.0),
                    "NE": (gx1p + 10.0, gy1p + 8.0),
                    "SE": (gx1p + 10.0, gy0p - 8.0),
                    "SW": (gx0p - 10.0, gy0p - 8.0),
                }
                for sd in ("N", "S", "E", "W", "NW", "NE", "SE", "SW"):
                    lbl = _side_label(bnd.get(sd))
                    if not lbl:
                        continue
                    px, py = sides[sd]
                    px = min(max(px, WINDOW[0] + 12), WINDOW[2] - 12)
                    py = min(max(py, 1858.0), WINDOW[3] - 8)
                    # Skip if the same category already sits on this side
                    is_road = lbl in ("طريق معبد", "طريق", "مسلك ريفي", "ممر")
                    is_house = lbl in ("مسكن مجاور", "مسكن خاص")
                    already_here = False
                    for i in range(ms.Count):
                        e = ms.Item(i)
                        if e.ObjectName in ("AcDbMText", "AcDbText"):
                            try:
                                pt_ = plain(str(e.TextString))
                                hit_cat = (lbl in pt_) or (is_house and "مسكن" in pt_)
                                if not hit_cat:
                                    continue
                                ip = e.InsertionPoint
                                if ip and math.hypot(float(ip[0]) - px, float(ip[1]) - py) < 28.0:
                                    already_here = True
                                    break
                            except Exception:
                                pass
                    if already_here:
                        continue
                    rot_use = 0.0
                    if is_road:
                        _has_l = False
                        try:
                            _has_l, _l_ang = _levant_path_near(ms, px, py, scale, tol_raw=10.0, minlen_raw=4.0)
                            if _has_l and _l_ang is not None:
                                rot_use = float(_l_ang)
                        except Exception:
                            _has_l = False
                        if not _has_l:
                            continue  # never place a road label in empty space without a drawn road
                        place_force(lbl, px, py, 3.0, 22.8, rot=rot_use,
                                    avoid_hatches=True, avoid_parcel=True, max_dist=10.0, strict_hatches=True)
                    elif is_house:
                        # Snap ONLY onto an actual building center on this side — NEVER drop "مسكن مجاور" on top of a road!
                        cand_b = []
                        for _f, _l, _a, bx, by in labeled_faces:
                            if math.hypot(px - bx, py - by) < 22.0:
                                cand_b.append((math.hypot(px - bx, py - by), bx, by, _a))
                        for hb in hatch_boxes:
                            hcx, hcy = (hb[0] + hb[2]) / 2.0, (hb[1] + hb[3]) / 2.0
                            if math.hypot(px - hcx, py - hcy) < 22.0:
                                cand_b.append((math.hypot(px - hcx, py - hcy), hcx, hcy, 0.0))
                        cand_b.sort(key=lambda z: z[0])
                        for _d, bx, by, bang in cand_b[:2]:
                            _on_rd = False
                            try:
                                _on_rd, _ = _levant_path_near(ms, bx, by, scale, tol_raw=2.5, minlen_raw=4.0)
                            except Exception:
                                _on_rd = False
                            if _on_rd:
                                continue
                            if place_force(lbl, bx, by, 3.0, 22.8, rot=bang,
                                           avoid_hatches=False, avoid_parcel=True, max_dist=4.0):
                                break
                    else:
                        place_force(lbl, px, py, 3.0, 22.8, rot=0.0,
                                    avoid_hatches=True, avoid_parcel=True, max_dist=12.0, strict_hatches=True)
        except Exception as ex:
            print("boundary guarantee err", ex)
    except Exception as ex:
        print("context labels err", ex)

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
        for _attempt in range(8):
            try:
                t["obj"].TextString = raw
                break
            except Exception:
                time.sleep(0.6)
        else:
            return False
        t["raw"] = raw
        t["plain"] = plain(raw)
        return True
    except Exception:
        return False

def _replace_tokens_smart(t, new_text):
    """Replace a text value keeping formatting."""
    if t is None: return False
    raw = t.get("raw") or ""
    old = t.get("plain") or ""
    if old and old in raw:
        raw = raw.replace(old, str(new_text), 1)
        t["obj"].TextString = raw
        t["raw"] = raw; t["plain"] = plain(raw)
        return True
    old_tokens = re.findall(r"[0-9A-Za-z]+", old)
    if old_tokens and any(tok.isdigit() for tok in old_tokens):
        return _replace_tokens(t, [new_text] * len(old_tokens))
    t["obj"].TextString = fmt_mtext(new_text)
    return True


def detect_parcel_kind(raw_dwg):
    """Read the raw DWG briefly and return the property kind from the parcel's achure/hatch."""
    try:
        acad = attach()
        was = doc_exists(acad, raw_dwg)
        doc = open_or_get(acad, raw_dwg)
        time.sleep(0.4)
        info = _source_info(doc)
        if not was:
            try: doc.Close(False)
            except Exception: pass
        return info.get("parcel_kind") or "قطعة أرض"
    except Exception as ex:
        print("kind detect err", ex)
        return None

def _normalize_info(info, k):
    """Divide all source-drawing coordinates by k (drawing units per metre). k=1 for a normal
    metre levant; k=2 for working drawings made at 1:500 paper scale (mm)."""
    try:
        k = float(k or 1.0)
    except Exception:
        k = 1.0
    if not info or abs(k - 1.0) < 1e-9:
        return info
    inf = dict(info)
    def dv(v):
        try: return float(v) / k
        except Exception: return v
    def dpt(p):
        return (dv(p[0]), dv(p[1]))
    if inf.get("main_pts"):
        inf["main_pts"] = [dpt(p) for p in inf["main_pts"]]
    if inf.get("site_pts"):
        inf["site_pts"] = [dpt(p) for p in inf["site_pts"]]
    for key in ("green_bb", "site_green_bb", "raster_bb"):
        if inf.get(key):
            inf[key] = [dv(v) for v in inf[key]]
    if inf.get("green_area"):
        try: inf["green_area"] = float(inf["green_area"]) / (k * k)
        except Exception: pass
    if inf.get("frame"):
        try:
            a, bb = inf["frame"]
            inf["frame"] = [float(a) / (k * k), [dv(v) for v in bb]]
        except Exception: pass
    if inf.get("old_polys"):
        try:
            inf["old_polys"] = [[dpt(p) for p in poly] for poly in inf["old_polys"]]
        except Exception: pass
    return inf


def raw_source_info(raw_dwg, unit_k=1.0):
    """Open raw drawing briefly and return its _source_info dict (or None)."""
    try:
        acad = attach()
        was = doc_exists(acad, raw_dwg)
        doc = open_or_get(acad, raw_dwg)
        time.sleep(0.4)
        info = _source_info(doc, unit_k=unit_k)
        if not was:
            try: doc.Close(False)
            except Exception: pass
        return info
    except Exception as ex:
        print("raw info err", ex)
        return None


def _source_info(doc, unit_k=1.0):
    """Inspect raw survey drawing: outer frame, google raster bbox, green parcel, hatch flag."""
    ms = doc.ModelSpace
    frame = None; raster_bb = None; hatches = []; greens = []
    rasters = []; vec_bbs = []; old_polys = []; pt_ins = []
    for i in range(ms.Count):
        e = ms.Item(i)
        try:
            on = e.ObjectName
            if on == "AcDbPolyline" and e.Closed:
                n = len(e.Coordinates) // 2
                a = float(e.Area)
                if n in (4, 5) and a > 10000:
                    bb = _ent_bbox(e)
                    if frame is None or a > frame[0]:
                        frame = (a, bb)
            elif on == "AcDbBlockReference":
                try:
                    ip = e.InsertionPoint
                    pt_ins.append((float(ip[0]), float(ip[1])))
                except Exception:
                    pass
            elif on == "AcDbRasterImage":
                bb = _ent_bbox(e)
                if bb:
                    try: rn = os.path.basename(str(e.ImageFile or ""))
                    except Exception: rn = ""
                    rasters.append((bb, rn))
                    if raster_bb is None or (bb[2]-bb[0]) > (raster_bb[2]-raster_bb[0]):
                        raster_bb = bb
            elif on in ("AcDbPolyline", "AcDbLine", "AcDbHatch", "AcDbArc", "AcDbCircle", "AcDbSpline", "AcDbEllipse"):
                vbb = _ent_bbox(e)
                if vbb:
                    vec_bbs.append(vbb)
            if on == "AcDbHatch":
                try:
                    try: hp = str(getattr(e, "PatternName", "") or "").upper()
                    except Exception: hp = ""
                    hatches.append((float(e.Area), _ent_bbox(e), hp))
                except Exception:
                    pass
            elif on == "AcDbPolyline" and int(e.Color) == 3:
                a = float(e.Area)
                if a > 1:
                    greens.append((a, _ent_bbox(e)))
            if on == "AcDbPolyline":
                try:
                    col = int(e.Color)
                    lay = str(e.Layer or "").upper()
                    co = list(e.Coordinates)
                    pts = [(float(co[j]), float(co[j + 1])) for j in range(0, len(co) - 1, 2)]
                    if len(pts) >= 3:
                        closed = bool(e.Closed) or (abs(pts[0][0] - pts[-1][0]) < 1e-6 and abs(pts[0][1] - pts[-1][1]) < 1e-6)
                        is_old = (col == 5) or any(k in lay for k in ("ANCIEN", "OLD", "قديم", "CAD_OLD"))
                        if is_old and closed and float(e.Area) > 0.5:
                            if abs(pts[0][0] - pts[-1][0]) < 1e-6 and abs(pts[0][1] - pts[-1][1]) < 1e-6:
                                pts = pts[:-1]
                            old_polys.append(pts)
                except Exception:
                    pass
        except Exception:
            pass
    green_area = green_bb = None
    # A raw DWG may hold several copies of the same green parcel (working copy with the
    # survey points + a paper-sheet copy inside an old frame).  Pick the copy surrounded
    # by the most survey block insertions (TCPOINT/points); ties -> largest area / inside frame.
    if greens:
        def _pt_score(bb):
            if not bb or not pt_ins:
                return 0
            cx = (bb[0] + bb[2]) / 2.0; cy = (bb[1] + bb[3]) / 2.0
            span = max(bb[2] - bb[0], bb[3] - bb[1])
            r = max(120.0, 2.0 * span)
            return sum(1 for px, py in pt_ins if abs(px - cx) <= r and abs(py - cy) <= r)
        def _in_raster(bb):
            if not bb or not raster_bb:
                return 0
            cx = (bb[0] + bb[2]) / 2.0; cy = (bb[1] + bb[3]) / 2.0
            return 1 if (raster_bb[0] <= cx <= raster_bb[2] and raster_bb[1] <= cy <= raster_bb[3]) else 0
        scored = [(_in_raster(bb), _pt_score(bb), a, bb) for a, bb in greens if bb]
        if scored:
            best = max(scored, key=lambda q: (q[0], q[1], q[2]))
            if best[0] > 0 or best[1] > 0:
                green_area, green_bb = best[2], best[3]
    if green_area is None and frame and greens:
        fx0, fy0, fx1, fy1 = frame[1]
        for a, bb in greens:
            if bb and bb[0] >= fx0 - 2 and bb[2] <= fx1 + 2 and bb[1] >= fy0 - 2 and bb[3] <= fy1 + 2:
                if green_area is None or a > green_area:
                    green_area, green_bb = a, bb
        if green_area is None:
            green_area, green_bb = max(greens, key=lambda g: g[0])
    if green_area is None and greens:
        green_area, green_bb = max(greens, key=lambda g: g[0])
    # reject a giant communal/sheet frame unrelated to the parcel size (would force 1/5000
    # and shrink the levant to a speck); synthesize a tight frame around the parcel instead
    if frame and green_bb:
        gspan = max(green_bb[2] - green_bb[0], green_bb[3] - green_bb[1])
        fspan = max(frame[1][2] - frame[1][0], frame[1][3] - frame[1][1])
        fcx = (frame[1][0] + frame[1][2]) / 2.0; fcy = (frame[1][1] + frame[1][3]) / 2.0
        gcx = (green_bb[0] + green_bb[2]) / 2.0; gcy = (green_bb[1] + green_bb[3]) / 2.0
        inside = (green_bb[0] >= frame[1][0] - 2 and green_bb[2] <= frame[1][2] + 2 and
                  green_bb[1] >= frame[1][1] - 2 and green_bb[3] <= frame[1][3] + 2)
        if gspan > 0 and fspan > 4.0 * gspan:
            frame = None
    frame_synth = False
    # drawings without a paper/survey frame (e.g. plan drawn directly over Google image):
    # synthesize the extents from the levant geometry near the green parcel
    if frame is None and green_bb and vec_bbs:
        gx = (green_bb[0] + green_bb[2]) / 2.0; gy = (green_bb[1] + green_bb[3]) / 2.0
        gsp = max(green_bb[2] - green_bb[0], green_bb[3] - green_bb[1])
        xs = [green_bb[0], green_bb[2]]; ys = [green_bb[1], green_bb[3]]
        for vb in vec_bbs:
            if vb[2] - vb[0] > 800 or vb[3] - vb[1] > 800:
                continue
            if gsp > 0 and ((vb[2] - vb[0]) > 4.0 * gsp or (vb[3] - vb[1]) > 4.0 * gsp):
                continue   # old big frame / duplicate block
            cx = (vb[0] + vb[2]) / 2.0; cy = (vb[1] + vb[3]) / 2.0
            if abs(cx - gx) <= 180 and abs(cy - gy) <= 180:
                xs += [vb[0], vb[2]]; ys += [vb[1], vb[3]]
        if xs and ys:
            fb = (min(xs), min(ys), max(xs), max(ys))
            if fb[2] - fb[0] > 1 and fb[3] - fb[1] > 1:
                frame = ((fb[2] - fb[0]) * (fb[3] - fb[1]), fb)
                frame_synth = True
    # choose the raster that belongs to the plan area: smallest raster containing the green parcel
    # (e.g. gg.jpg close-up vs g.jpg broad); otherwise keep the largest as before
    chosen_rbb = raster_bb; chosen_rname = ""
    if green_bb and rasters:
        gcx = (green_bb[0] + green_bb[2]) / 2.0; gcy = (green_bb[1] + green_bb[3]) / 2.0
        inside = []
        for rb, rn in rasters:
            if rb[0] <= gcx <= rb[2] and rb[1] <= gcy <= rb[3]:
                inside.append(((rb[2] - rb[0]) * (rb[3] - rb[1]), rb, rn))
        if inside:
            inside.sort(key=lambda q: q[0])
            chosen_rbb = inside[0][1]; chosen_rname = inside[0][2]
        else:
            for rb, rn in rasters:
                if rb == raster_bb:
                    chosen_rname = rn; break
    raster_bb = chosen_rbb
    has_hatch = False; parcel_hatch_pattern = ""
    if green_area and green_bb:
        gx0, gy0, gx1, gy1 = green_bb
        best = None
        for ha, hb, hp in hatches:
            if not hb:
                continue
            cx = (hb[0] + hb[2]) / 2.0; cy = (hb[1] + hb[3]) / 2.0
            if not (gx0 - 1.0 <= cx <= gx1 + 1.0 and gy0 - 1.0 <= cy <= gy1 + 1.0):
                continue
            ix0 = max(gx0, hb[0]); iy0 = max(gy0, hb[1]); ix1 = min(gx1, hb[2]); iy1 = min(gy1, hb[3])
            if ix1 <= ix0 or iy1 <= iy0:
                continue
            hbarea = (hb[2] - hb[0]) * (hb[3] - hb[1])
            if hbarea <= 0 or ((ix1 - ix0) * (iy1 - iy0)) / hbarea < 0.75:
                continue
            if ha > green_area * 1.25:
                continue
            if best is None or ha > best[0]:
                best = (ha, hp)
        if best:
            has_hatch = True; parcel_hatch_pattern = best[1]
    # achure type inside the green parcel decides the property kind:
    # ANGLE achure = مسكن في طور الإنجاز ; other building achure = مسكن ; none = قطعة أرض
    if has_hatch:
        parcel_kind = "مسكن في طور الإنجاز" if parcel_hatch_pattern == "ANGLE" else "مسكن"
    else:
        parcel_kind = "قطعة أرض"
    site_green_bb = None; site_pts = None; main_pts = None
    if raster_bb:
        for i in range(ms.Count):
            e = ms.Item(i)
            try:
                if e.ObjectName == "AcDbPolyline" and int(e.Color) == 3 and float(e.Area) > 1:
                    bb = _ent_bbox(e)
                    if not bb: continue
                    gx, gy = (bb[0] + bb[2]) / 2, (bb[1] + bb[3]) / 2
                    if raster_bb[0] <= gx <= raster_bb[2] and raster_bb[1] <= gy <= raster_bb[3]:
                        if site_green_bb is None or float(e.Area) > site_green_bb[0]:
                            site_green_bb = (float(e.Area), bb)
                            c = list(e.Coordinates)
                            site_pts = list(zip(c[0::2], c[1::2]))
            except Exception:
                pass
    if site_green_bb: site_green_bb = site_green_bb[1]
    if green_area and green_bb:
        best_mp = None
        gx0, gy0, gx1, gy1 = green_bb
        gcx, gcy = (gx0 + gx1) / 2.0, (gy0 + gy1) / 2.0
        for i in range(ms.Count):
            e = ms.Item(i)
            try:
                if e.ObjectName not in ("AcDbPolyline", "AcDb2dPolyline"):
                    continue
                col = int(e.Color)
                if col == 256:
                    try:
                        col = int(doc.Layers.Item(e.Layer).Color)
                    except Exception:
                        col = 256
                if col != 3:
                    continue
                ea = float(e.Area)
                if ea <= 1:
                    continue
                bb = _ent_bbox(e)
                if not bb:
                    continue
                if frame and not (bb[0] >= frame[1][0] - 2 and bb[2] <= frame[1][2] + 2):
                    continue
                cx_ = (bb[0] + bb[2]) / 2.0; cy_ = (bb[1] + bb[3]) / 2.0
                score = abs(ea - float(green_area)) + math.hypot(cx_ - gcx, cy_ - gcy) * 10.0
                if best_mp is None or score < best_mp[0]:
                    c = list(e.Coordinates)
                    stride = 3 if e.ObjectName == "AcDb2dPolyline" else 2
                    pts_cand = list(zip(c[0::stride], c[1::stride]))
                    if len(pts_cand) >= 3:
                        best_mp = (score, pts_cand)
            except Exception:
                pass
        if best_mp is not None:
            main_pts = best_mp[1]
    out = {"frame": frame, "raster_bb": raster_bb, "green_area": green_area, "green_bb": green_bb,
            "site_green_bb": site_green_bb, "site_pts": site_pts, "main_pts": main_pts, "has_hatch": has_hatch,
            "parcel_hatch_pattern": parcel_hatch_pattern, "parcel_kind": parcel_kind,
            "raster_name": chosen_rname, "frame_synth": frame_synth, "old_polys": old_polys}
    return _normalize_info(out, unit_k)

def suggest_physical_boundaries(doc, info, co, sat_jpg=None, unit_k=1.0):
    """Read the physical boundaries of the parcel from the levant linework + Google context:
    road corridor (two long parallel open polylines / long thin strip) -> «طريق»,
    adjacent houses (hatches, faces, open wall polylines/lines) -> «مسكن مجاور»,
    blue wadi banks -> «واد». Sides with nothing detected are omitted (never invent «فائض»)."""
    out = {}
    try:
        from shapely.geometry import LineString, Point, Polygon, box
        from shapely.ops import polygonize, unary_union, nearest_points
        if not info:
            return out
        uk = float(unit_k or 1.0)
        inv = 1.0 / uk
        gb = info.get("green_bb") or info.get("site_green_bb")
        if not gb:
            return out
        gx0, gy0, gx1, gy1 = [float(v) for v in gb]
        pcx, pcy = (gx0 + gx1) / 2.0, (gy0 + gy1) / 2.0
        pw, ph = max(gx1 - gx0, 1.0), max(gy1 - gy0, 1.0)
        p_span = max(pw, ph)
        mpts = info.get("main_pts") or []
        try:
            parcel = Polygon(mpts) if len(mpts) >= 3 else box(gx0, gy0, gx1, gy1)
            if parcel.is_empty or not parcel.is_valid:
                parcel = box(gx0, gy0, gx1, gy1)
        except Exception:
            parcel = box(gx0, gy0, gx1, gy1)

        def side_vec(nx, ny):
            ang = math.degrees(math.atan2(float(nx), float(ny))) % 360.0
            if ang < 22.5 or ang >= 337.5: return "N"
            if ang < 67.5: return "NE"
            if ang < 112.5: return "E"
            if ang < 157.5: return "SE"
            if ang < 202.5: return "S"
            if ang < 247.5: return "SW"
            if ang < 292.5: return "W"
            return "NW"

        def side_of(px, py):
            return side_vec(float(px) - pcx, float(py) - pcy)

        ms = doc.ModelSpace
        RMAX = 110.0
        RMAXr = RMAX * uk
        shapes = []      # non-green/non-blue/non-red polylines + lines near parcel
        blue_lines = []
        hatches = []
        def _dbb(bb):
            return [float(bb[0]) * inv, float(bb[1]) * inv, float(bb[2]) * inv, float(bb[3]) * inv] if bb else bb
        for i in range(ms.Count):
            e = ms.Item(i)
            try:
                on = e.ObjectName
                if on == "AcDbHatch":
                    bb = _ent_bbox(e)
                    if bb and not (bb[2] < gx0 - RMAXr or bb[0] > gx1 + RMAXr or bb[3] < gy0 - RMAXr or bb[1] > gy1 + RMAXr):
                        hatches.append(_dbb(bb))
                    continue
                if on == "AcDbLine":
                    bb = _ent_bbox(e)
                    if bb and not (bb[2] < gx0 - RMAXr or bb[0] > gx1 + RMAXr or bb[3] < gy0 - RMAXr or bb[1] > gy1 + RMAXr):
                        shapes.append({"pts": [(float(e.StartPoint[0]) * inv, float(e.StartPoint[1]) * inv),
                                               (float(e.EndPoint[0]) * inv, float(e.EndPoint[1]) * inv)],
                                       "closed": False, "col": int(e.Color), "bb": _dbb(bb), "kind": "line"})
                    continue
                if on != "AcDbPolyline":
                    continue
                col = int(e.Color)
                bb = _ent_bbox(e)
                if not bb:
                    continue
                if bb[2] < gx0 - RMAXr or bb[0] > gx1 + RMAXr or bb[3] < gy0 - RMAXr or bb[1] > gy1 + RMAXr:
                    continue
                co_ = list(e.Coordinates)
                pts = [(float(co_[j]) * inv, float(co_[j + 1]) * inv) for j in range(0, len(co_) - 1, 2)]
                if len(pts) < 2:
                    continue
                if col == 5:
                    if not bool(e.Closed):
                        blue_lines.append(LineString(pts))
                    continue
                if col == 3:
                    continue  # the parcel itself (or another highlighted parcel)
                if col == 1:
                    continue
                if ((bb[2] - bb[0]) * inv) > 150 or ((bb[3] - bb[1]) * inv) > 150:
                    continue
                try: _poly_area = abs(float(e.Area)) * inv * inv
                except Exception: _poly_area = 0.0
                shapes.append({"pts": pts, "closed": bool(e.Closed), "col": col, "bb": _dbb(bb), "kind": "poly", "area": _poly_area})
            except Exception:
                pass

        cands = {k: [] for k in ("N", "NE", "E", "SE", "S", "SW", "W", "NW")}
        # parcel edges with outward normal + 8-way side key
        edges_info = []
        for i in range(len(mpts)):
            a_ = mpts[i]; b_ = mpts[(i + 1) % len(mpts)]
            dx_, dy_ = float(b_[0]) - float(a_[0]), float(b_[1]) - float(a_[1])
            L_ = (dx_ * dx_ + dy_ * dy_) ** 0.5
            if L_ < 3.0:
                continue
            mx_, my_ = (float(a_[0]) + float(b_[0])) / 2.0, (float(a_[1]) + float(b_[1])) / 2.0
            nx_, ny_ = dy_ / L_, -dx_ / L_
            if (mx_ - pcx) * nx_ + (my_ - pcy) * ny_ < 0:
                nx_, ny_ = -nx_, -ny_
            edges_info.append((LineString([(float(a_[0]), float(a_[1])), (float(b_[0]), float(b_[1]))]),
                               L_, mx_, my_, nx_, ny_, side_vec(nx_, ny_)))

        def edge_contact(geom, gap):
            """Which parcel edge does this neighbour really border? Require a real coverage
            of the edge by the neighbour's buffer (corner touches don't count)."""
            best = None
            for (ln_, L_, mx_, my_, nx_, ny_, sk_) in edges_info:
                try:
                    cov = float(ln_.intersection(geom.buffer(gap + 0.8)).length)
                except Exception:
                    cov = 0.0
                if cov >= max(1.5, 0.28 * L_):
                    if best is None or cov / L_ > best[0]:
                        best = (cov / L_, sk_)
            return best[1] if best else None

        def nearest_edge_side(px, py):
            try:
                pt_ = Point(float(px), float(py))
                best_ = None
                for (ln_, L_, mx_, my_, nx_, ny_, sk_) in edges_info:
                    d_ = float(ln_.distance(pt_))
                    if best_ is None or d_ < best_[0]:
                        best_ = (d_, sk_)
                return best_[1] if best_ else side_of(px, py)
            except Exception:
                return side_of(px, py)

        def add_nbr(geom, gap, pri=1.0):
            sk_ = edge_contact(geom, gap)
            if sk_:
                cands[sk_].append((pri, gap, 1, "مسكن مجاور"))
                nbr_shapes.append(geom)
                return True
            return False

        # ---- 1) roads: pairs of long parallel open polylines (corridor) or long thin strips ----
        strips = []
        for idx, sh in enumerate(shapes):
            if sh["closed"] or sh["kind"] != "poly":
                continue
            x0, y0, x1, y1 = sh["bb"]
            w, h = x1 - x0, y1 - y0
            long_s, short_s = max(w, h), min(w, h)
            if long_s < max(20.0, p_span * 1.2) or short_s <= 0 or (long_s / short_s) < 3.0:
                continue
            bgx = max(gx0 - x1, x0 - gx1, 0.0); bgy = max(gy0 - y1, y0 - gy1, 0.0)
            gap = (bgx * bgx + bgy * bgy) ** 0.5
            if gap > 8.0:
                continue
            horiz = (w >= h)
            strips.append((idx, sh, horiz, gap, (x0 + x1) / 2.0, (y0 + y1) / 2.0, long_s, short_s))
        used = set()
        for a_i in range(len(strips)):
            ia, sa, ha, ga, cxa, cya, la, wa = strips[a_i]
            if ia in used:
                continue
            for b_i in range(a_i + 1, len(strips)):
                ib, sb, hb, gb2, cxb, cyb, lb, wb = strips[b_i]
                if ib in used or ha != hb:
                    continue
                if ha:
                    lo = max(sa["bb"][0], sb["bb"][0]); hi = min(sa["bb"][2], sb["bb"][2])
                    sep = abs(cya - cyb)
                else:
                    lo = max(sa["bb"][1], sb["bb"][1]); hi = min(sa["bb"][3], sb["bb"][3])
                    sep = abs(cxa - cxb)
                if hi - lo < 0.4 * min(la, lb) or sep < 1.5 or sep > 22.0:
                    continue
                mx = (cxa + cxb) / 2.0; my = (cya + cyb) / 2.0
                side = nearest_edge_side(mx, my)
                cands[side].append((0.5, min(ga, gb2), 0, "طريق"))
                used.add(ia); used.add(ib)
                break
        for idx, sh, horiz, gap, cx, cy, ls, ss in strips:
            if idx in used:
                continue
            side = nearest_edge_side(cx, cy)
            cands[side].append((0.8, gap, 0, "طريق"))
            used.add(idx)

        # ---- 2) neighbour buildings: adjacent footprints / polygonized faces / hatches ----
        nbr_shapes = []
        # polygonize closed/connected walls for proper faces
        lines = []
        for sh in shapes:
            try:
                pts = list(sh["pts"])
                if sh["closed"] and pts[0] != pts[-1]:
                    pts.append(pts[0])
                if len(pts) >= 2:
                    lines.append(LineString(pts))
            except Exception:
                pass
        faces = []
        if lines:
            try:
                faces = [f for f in polygonize(unary_union(lines)) if (not f.is_empty and f.geom_type == "Polygon")]
            except Exception:
                faces = []
        for f in faces:
            try:
                a = f.area
                if a < 8.0 or a > 4000.0:
                    continue
                if parcel.contains(f.centroid) or parcel.intersection(f).area > 0.4 * a:
                    continue
                gap = float(f.distance(parcel))
                if gap > 2.0:
                    continue
                add_nbr(f, gap, 1.0 if gap <= 0.5 else 1.2)
            except Exception:
                pass
        # building footprints drawn as open/closed polylines with a real area
        for sh in shapes:
            try:
                if sh.get("kind") != "poly":
                    continue
                a = float(sh.get("area") or 0.0)
                if a < 8.0 or a > 4000.0:
                    continue
                Q = Polygon(sh["pts"])
                if not Q.is_valid:
                    Q = Q.buffer(0)
                if Q.is_empty or parcel.contains(Q.centroid) or parcel.intersection(Q).area > 0.3 * a:
                    continue
                gap = float(Q.distance(parcel))
                if gap > 2.0:
                    continue
                add_nbr(Q, gap, 1.0 if gap <= 0.5 else 1.2)
            except Exception:
                pass
        for bb in hatches:
            try:
                hb = box(bb[0], bb[1], bb[2], bb[3])
                if parcel.contains(hb.centroid) or hb.intersection(parcel).area > 0.4 * max(hb.area, 0.01):
                    continue
                gap = float(hb.distance(parcel))
                if gap > 2.0:
                    continue
                # skip hatches already covered by a footprint face
                if any(f_.contains(hb.centroid) or f_.distance(hb) <= 1.0 for f_ in nbr_shapes):
                    continue
                add_nbr(hb, gap, 1.0 if gap <= 0.5 else 1.2)
            except Exception:
                pass
        # open wall polylines/lines adjacent to the parcel (must border a real length of an edge)
        for sh in shapes:
            try:
                if sh.get("kind") != "poly":
                    continue
                if sh["closed"]:
                    continue
                pts = list(sh["pts"])
                if len(pts) < 2 or max(sh["bb"][2] - sh["bb"][0], sh["bb"][3] - sh["bb"][1]) < 2.5:
                    continue
                ln_ = LineString(pts)
                if parcel.buffer(0.15).contains(ln_.centroid):
                    continue
                gap = float(ln_.distance(parcel))
                if gap > 1.5:
                    continue
                add_nbr(ln_, gap, 1.3)
            except Exception:
                pass
        for sh in shapes:
            try:
                if sh.get("kind") != "line":
                    continue
                ln_ = LineString(sh["pts"])
                if parcel.buffer(0.15).contains(ln_.centroid):
                    continue
                gap = float(ln_.distance(parcel))
                if gap > 1.2:
                    continue
                add_nbr(ln_, gap, 1.3)
            except Exception:
                pass

        # ---- 3) wadi: blue open banks touching/near the parcel ----
        near_blue = []
        for ln in blue_lines:
            try:
                d = float(ln.distance(parcel))
                if d <= 10.0:
                    near_blue.append((d, ln))
            except Exception:
                pass
        if len(near_blue) >= 2:
            pts = []
            dmin = 1e9
            for d, ln in near_blue:
                dmin = min(dmin, d)
                try:
                    p = nearest_points(ln, parcel)[0]
                    pts.append((p.x, p.y))
                except Exception:
                    pass
            if pts:
                ax = sum(p[0] for p in pts) / len(pts); ay = sum(p[1] for p in pts) / len(pts)
                side = nearest_edge_side(ax, ay)
                cands[side].append((0.0 if dmin <= 1.0 else 1.5, dmin, 0, "واد"))

        # ---- 3b) open street on a side with no building: light/gray street band in Google raster ----
        try:
            if sat_jpg and os.path.exists(sat_jpg) and edges_info and info.get("raster_bb"):
                from PIL import Image
                _im = Image.open(sat_jpg).convert("RGB")
                _W, _H = _im.size
                _rx0, _ry0, _rx1, _ry1 = [float(v) for v in info["raster_bb"]]
                for (ln_, L_, mx_, my_, nx_, ny_, sk_) in edges_info:
                    if L_ < 4.0:
                        continue
                    if cands[sk_] and min(t[0] for t in cands[sk_]) < 1.45:
                        continue
                    vals = []
                    for dd in (2.0, 3.0, 4.0, 5.0, 6.0, 8.0):
                        u = int(round((mx_ + nx_ * dd - _rx0) / (_rx1 - _rx0) * _W))
                        v = int(round((_ry1 - (my_ + ny_ * dd)) / (_ry1 - _ry0) * _H))
                        if 0 <= u < _W and 0 <= v < _H:
                            r_, g_, b_ = _im.getpixel((u, v))
                            vals.append(((r_ + g_ + b_) / 3.0, max(r_, g_, b_) - min(r_, g_, b_)))
                    if len(vals) < 3:
                        continue
                    br = sum(q[0] for q in vals) / len(vals)
                    sa = sum(q[1] for q in vals) / len(vals)
                    if br >= 140.0 and sa <= 24.0:
                        cands[sk_].append((1.5, L_, 1, "طريق"))
        except Exception:
            pass

        # ---- 4) Google context roads/paths (only if vision gives them; never overrides a closer feature) ----
        if sat_jpg and co:
            try:
                import locate
                labs = locate.detect_context_labels(info, sat_jpg, co) or []
            except Exception:
                labs = []
            for it in labs:
                try:
                    lab = str(it.get("label") or "").strip()
                    if lab not in ("طريق معبد", "طريق", "مسلك ريفي", "ممر"):
                        continue
                    px = float(it.get("x")); py = float(it.get("y"))
                    p = Point(px, py)
                    if parcel.distance(p) <= 0.3 or parcel.distance(p) > 65.0:
                        continue
                    bad = False
                    for f in nbr_shapes:
                        try:
                            if f.distance(p) <= 0.8:
                                bad = True; break
                        except Exception:
                            pass
                    if bad:
                        continue
                    side = nearest_edge_side(px, py)
                    dist = float(parcel.distance(p))
                    cands[side].append((2.0, dist, 2, lab))
                except Exception:
                    pass

        # ---- 5) open street on a side with no building: Google raster shows a light/gray band
        # outside the parcel edge + a wall/curb across the street (models: طريق / مسلك ريفي / ممر)
        try:
            if sat_jpg and os.path.exists(sat_jpg) and len(mpts) >= 3 and info.get("raster_bb"):
                from PIL import Image
                _im = Image.open(sat_jpg).convert("RGB")
                _W, _H = _im.size
                _rx0, _ry0, _rx1, _ry1 = [float(v) for v in info["raster_bb"]]
                _cx = sum(float(p[0]) for p in mpts) / len(mpts)
                _cy = sum(float(p[1]) for p in mpts) / len(mpts)
                for i in range(len(mpts)):
                    a = mpts[i]; b = mpts[(i + 1) % len(mpts)]
                    ex = float(b[0]) - float(a[0]); ey = float(b[1]) - float(a[1])
                    L = (ex * ex + ey * ey) ** 0.5
                    if L < 4.0:
                        continue
                    mx = (float(a[0]) + float(b[0])) / 2.0; my = (float(a[1]) + float(b[1])) / 2.0
                    nx, ny = ey / L, -ex / L
                    if (mx - _cx) * nx + (my - _cy) * ny < 0:
                        nx, ny = -nx, -ny
                    side = side_vec(nx, ny)
                    if cands[side] and min(t[0] for t in cands[side]) < 1.8:
                        continue
                    vals = []
                    for dd in (2.0, 3.0, 4.0, 5.0, 6.0, 7.0):
                        u = int(round((mx + nx * dd - _rx0) / (_rx1 - _rx0) * _W))
                        v = int(round((_ry1 - (my + ny * dd)) / (_ry1 - _ry0) * _H))
                        if 0 <= u < _W and 0 <= v < _H:
                            r, g, bb_ = _im.getpixel((u, v))
                            vals.append(((r + g + bb_) / 3.0, max(r, g, bb_) - min(r, g, bb_)))
                    if len(vals) < 3:
                        continue
                    br = sum(q[0] for q in vals) / len(vals)
                    sa = sum(q[1] for q in vals) / len(vals)
                    if br >= 140.0 and sa <= 24.0:
                        cands[side].append((1.6, L, 1, "طريق"))
        except Exception as ex:
            pass
        valid_sides = []
        for e_ in edges_info:
            if e_[6] not in valid_sides:
                valid_sides.append(e_[6])
        for side in valid_sides:
            lst = cands.get(side) or []
            if not lst:
                continue
            lst.sort(key=lambda t: (t[0], t[1]))
            out[side] = lst[0][3]
        # ---- 4c) Google Maps visual boundary fallback (when the levant alone is unclear/incomplete) ----
        # Draws the parcel outline on the Google satellite image, opens it for the vision model
        # and asks what borders N/E/S/W. Missing sides are filled from Google, weak guesses are
        # replaced, and Google showing a road/wadi beats a guessed «مسكن مجاور».
        try:
            if sat_jpg and co and os.path.exists(sat_jpg) and valid_sides:
                import locate
                google_b = locate.detect_boundaries_google(info, sat_jpg, co, unit_k=uk) or {}
                if google_b:
                    vacant_sides = set()

                    def _g_state(sd):
                        if sd in google_b:
                            return True, google_b[sd]
                        if len(sd) == 2 and sd[0] in "NS" and sd[1] in "EW":
                            for kk in (sd[0], sd[1]):
                                if kk in google_b:
                                    return True, google_b[kk]
                        return False, ""
                    for side in valid_sides:
                        present, gl = _g_state(side)
                        if not present:
                            continue
                        lst = cands.get(side) or []
                        bestp = None
                        if lst:
                            lst.sort(key=lambda t: (t[0], t[1]))
                            bestp = lst[0]
                        cur = out.get(side)
                        if not gl:
                            # Google says this side is vacant/empty → never write a fake label there;
                            # remove only weak/guessed plan candidates, keep strong physical ones
                            vacant_sides.add(side)
                            if cur and (bestp is None or float(bestp[0]) > 1.25):
                                out.pop(side, None)
                            continue
                        if not cur:
                            out[side] = gl
                        elif bestp is not None and float(bestp[0]) > 1.25:
                            out[side] = gl
                        elif cur == "مسكن مجاور" and gl in ("طريق معبد", "طريق", "مسلك ريفي", "ممر", "واد"):
                            out[side] = gl
                        elif cur == "طريق" and gl == "طريق معبد":
                            out[side] = gl
                    # if plan had no side at all yet Google understood it, keep Google's labels
                    if not out:
                        for side in valid_sides:
                            present, gl = _g_state(side)
                            if present and gl:
                                out[side] = gl
                    # when a rotated parcel has several diagonal sides that collapse to the same cardinal
                    # side with conflicting labels, let the Google view decide that cardinal side
                    _cmap0 = {"NE": "N", "NW": "N", "SE": "S", "SW": "S",
                              "N": "N", "S": "S", "E": "E", "W": "W"}
                    vacant_cards = {k for k, v in google_b.items() if k in ("N", "S", "E", "W") and not v}
                    for _card in ("N", "S", "E", "W"):
                        _dk = [k for k in list(out.keys()) if k != _card and _cmap0.get(k) == _card]
                        if len(_dk) >= 2 and len({out[k] for k in _dk}) > 1 and _card in google_b:
                            for k in _dk:
                                out.pop(k, None)
                            if google_b[_card]:
                                out[_card] = google_b[_card]
                            else:
                                vacant_cards.add(_card)
                    # make sure collapsing diagonal sides never leaves a cardinal side empty:
                    # fill any uncovered N/S/E/W from the Google view (the app maps NW/NE->N, SW/SE->S)
                    _cmap = _cmap0
                    _covered = {_cmap.get(k, k) for k in out.keys()}
                    for _gside in ("N", "S", "E", "W"):
                        if _gside not in _covered and google_b.get(_gside):
                            out[_gside] = google_b[_gside]
                    # never output the forbidden «أرض فضاء» wording (also filters old cache values)
                    for _k in list(out.keys()):
                        if str(out.get(_k) or "").strip() in ("أرض فضاء", "فضاء"):
                            out.pop(_k, None)
                else:
                    vacant_sides = set()
        except Exception as ex:
            print("google boundaries merge err", ex, flush=True)
        # dense urban fallback (models: adjacent house, never فائض): sides with no linework evidence
        # are the neighbouring house; dirt path in a built block is written طريق like the models.
        if out and len(valid_sides) >= 4:
            for side in valid_sides:
                if side not in out:
                    # a side Google clearly saw as vacant gets NO label at all
                    _card_s = {"NE": "N", "NW": "N", "SE": "S", "SW": "S"}.get(side, side)
                    if side in (locals().get("vacant_sides") or set()) or _card_s in (locals().get("vacant_cards") or set()):
                        continue
                    # never re-add a diagonal side whose cardinal direction was already settled (e.g. by Google)
                    if side in ("NW", "NE") and "N" in out:
                        continue
                    if side in ("SW", "SE") and "S" in out:
                        continue
                    out[side] = "مسكن مجاور"
            if any(v == "مسكن مجاور" for v in out.values()):
                for k_, v_ in list(out.items()):
                    if v_ == "مسلك ريفي":
                        out[k_] = "طريق"
        print("physical bounds:", out, flush=True)
    except Exception as ex:
        print("physical boundaries err", ex)
    return out

def suggest_physical_boundaries_file(raw_dwg, co, sat_jpg=None, unit_k=1.0):
    try:
        acad = attach()
        was = doc_exists(acad, raw_dwg)
        doc = open_or_get(acad, raw_dwg)
        time.sleep(0.4)
        info = _source_info(doc, unit_k=unit_k)
        res = suggest_physical_boundaries(doc, info, co, sat_jpg, unit_k=unit_k)
        if not was:
            try: doc.Close(False)
            except Exception: pass
        return res
    except Exception as ex:
        print("physical boundaries file err", ex)
        return {}

def _insert_block(doc, path_fwd, ins, scale):
    ms = doc.ModelSpace
    before_count = ms.Count
    before = set()
    for i in range(before_count):
        try: before.add(str(ms.Item(i).Handle))
        except Exception: pass
    lisp = '(command "_.-INSERT" "%s" "_non" \'(%.4f %.4f 0.0) "%s" "%s" "0")\n' % (
        path_fwd, ins[0], ins[1], ("%.6f" % scale), ("%.6f" % scale))
    _send(doc, lisp)
    inserted = False
    for _ in range(12):
        time.sleep(0.5)
        if ms.Count > before_count:
            inserted = True
            break
    if inserted:
        _send(doc, '(command "_.EXPLODE" (entlast))\n')
        for _ in range(8):
            time.sleep(0.4)
            if ms.Count > before_count + 1:
                break
    new = []
    for i in range(ms.Count):
        try:
            e = ms.Item(i)
            if str(e.Handle) not in before:
                new.append(e)
        except Exception:
            pass
    return new

_HATCH_ANG = {}

def _style_entities(ents, box, tol, color_code=3, drop_frame_area=None, parcel_area=None, frame_box_t=None):
    """Trim inserted levant to the map window: drop rasters & raw paper frame;
    keep outlines/texts in default colours; make parcel boundary thick (green/red)."""
    for e in ents:
        try:
            on = e.ObjectName
            if on == "AcDbRasterImage":
                e.Delete(); continue
            bb = _ent_bbox(e)
            if on in ("AcDbMText", "AcDbText") and bb and frame_box_t:
                # drop raw sheet-furniture texts sitting on the levant paper-frame margin
                if (bb[0] < frame_box_t[0] + 8 or bb[2] > frame_box_t[2] - 8 or
                        bb[1] < frame_box_t[1] + 8 or bb[3] > frame_box_t[3] - 8):
                    e.Delete(); continue
            if bb:
                x0, y0, x1, y1 = bb
                if x1 < box[0] - tol or x0 > box[2] + tol or y1 < box[1] - tol or y0 > box[3] + tol:
                    e.Delete(); continue
            if on == "AcDbPolyline":
                a = float(e.Area)
                if drop_frame_area and a > 100 and abs(a - drop_frame_area) / drop_frame_area < 0.08:
                    e.Delete(); continue
                # only the highlighted parcel (the green closed polyline) is thick/colored;
                # normalize distracting raw levant colors (cyan=4, yellow=2, magenta=6) to default white (256)
                col = int(e.Color)
                if col == 3 and a > 1:
                    try:
                        e.Closed = True
                        e.ConstantWidth = _lesson_green_width(0.7)
                        e.Color = color_code
                    except Exception:
                        pass
                elif col in (2, 4, 6):
                    try:
                        e.Color = 256
                    except Exception:
                        pass
            elif on in ("AcDbLine", "AcDb2dPolyline"):
                try:
                    if int(e.Color) in (2, 4, 6):
                        e.Color = 256
                except Exception:
                    pass
            elif on == "AcDbHatch":
                # capture the building footprint orientation BEFORE changing hatch properties
                try:
                    _HATCH_ANG[str(e.Handle)] = _hatch_angle(e)
                except Exception:
                    pass
                # achures are gray (251) like office models; scale 0.4 like model 6734 (finer pattern)
                try:
                    e.Color = 251
                except Exception:
                    pass
                try:
                    e.PatternScale = _lesson_hatch_scale(0.4)
                except Exception:
                    pass
            elif on in ("CvDbPLPoint", "AcDbPoint"):
                e.Delete(); continue
        except Exception:
            pass

def _area_parts(area):
    total_ca = int(round(max(0.0, float(area or 0))))
    ha, rem = divmod(total_ca, 10000)
    ar, ca = divmod(rem, 100)
    return ha, ar, ca

def _rewrite_value(ms, t, new_text, color_code=None, height=None):
    """Replace an MTEXT value keeping its original raw formatting when possible.
    AutoCAD COM can reject TextString writes while busy (RPC_E_CALL_REJECTED) — retry the
    write instead of deleting/recreating the object (which lost alignment and produced
    «Objet effacé» errors, leaving template values like «سلوم فرحات» / «قسم:20»)."""
    obj = t.get("obj")
    old = t.get("plain") or ""
    raw = t.get("raw") or ""
    newraw = raw.replace(old, str(new_text), 1) if (old and old in raw) else fmt_mtext(str(new_text))
    last = None
    for attempt in range(8):
        try:
            obj.TextString = newraw
            t["raw"] = newraw
            t["plain"] = plain(newraw)
            return True
        except Exception as ex:
            last = ex
            time.sleep(0.7)
    try:
        x, y = t["x"], t["y"]
        h = float(height or getattr(obj, "Height", 3.0) or 3.0)
        try: obj.Delete()
        except Exception: pass
        nt = _add_mtext(ms, x, y, str(new_text), h, 0.0, color_code=color_code, att=1)
        if nt:
            t["obj"] = nt; t["raw"] = str(new_text); t["plain"] = plain(str(new_text))
            return True
    except Exception as ex:
        print("rewrite err", repr(last or ex))
    return False

def _rewrite_cartouche_value(doc, ms, texts, value_t, label_rx, new_text, min_gap=3.5, height=None, color_code=None):
    """Rewrite a right-side cartouche value and keep it clear of its colon label.

    Template value MTEXTs carry a wide layout Width (~102 mm); GetBoundingBox reports
    that layout box rather than real glyph extent.  Reset Width=0, measure the real
    text, then pull the value left only if it would touch the colon label.
    """
    if not value_t or not str(new_text or "").strip():
        return False
    val = str(new_text).strip()
    if not _rewrite_value(ms, value_t, val, color_code=color_code, height=height):
        return False
    try:
        obj = value_t.get("obj")
        try:
            obj.Width = 0.0
        except Exception:
            pass
        vy = float(value_t["y"])
        lbl = None
        for t in texts:
            if t is value_t:
                continue
            if abs(float(t["y"]) - vy) <= 3.5 and float(t["x"]) >= 3060.0 and re.search(label_rx, t.get("plain") or ""):
                lbl = t
                break
        if lbl is not None:
            lmn, _lmx = lbl["obj"].GetBoundingBox()
            vmn, vmx = obj.GetBoundingBox()
            lbl_left = float(lmn[0])
            val_right = max(float(vmx[0]), float(vmx[1]))
            if val_right > lbl_left - min_gap:
                dx = (lbl_left - min_gap) - val_right
                _move_ent(doc, obj, dx, 0.0)
    except Exception as ex:
        print("cartouche align err", ex)
    return True

def _fit_ring(kring, rpts):
    """Register the cadastral KML polygon on the levant parcel using the parcel corners
    as control points and a least-squares 2D affine transformation (4 corners)."""
    try:
        lat0 = sum(float(p[1]) for p in kring) / len(kring)
        lon0 = sum(float(p[0]) for p in kring) / len(kring)
        kx = 111320.0 * math.cos(math.radians(lat0)); ky = 111320.0
        P = [((float(p[0]) - lon0) * kx, (float(p[1]) - lat0) * ky) for p in kring]
        R = [(float(p[0]), float(p[1])) for p in rpts]
        def dedupe(poly, eps=0.05):
            out = []
            for q in poly:
                if not out or math.hypot(q[0] - out[-1][0], q[1] - out[-1][1]) > eps:
                    out.append(q)
            if len(out) > 1 and math.hypot(out[0][0] - out[-1][0], out[0][1] - out[-1][1]) <= eps:
                out.pop()
            return out
        def simplify4(poly):
            poly = [list(q) for q in dedupe(poly)]
            if len(poly) < 3:
                return None
            while len(poly) > 4:
                best = None
                for i in range(len(poly)):
                    a = poly[i - 1]; b = poly[i]; c = poly[(i + 1) % len(poly)]
                    vx, vy = c[0] - a[0], c[1] - a[1]
                    L = math.hypot(vx, vy)
                    dev = 0.0 if L < 1e-9 else abs((b[0] - a[0]) * vy - (b[1] - a[1]) * vx) / L
                    if best is None or dev < best[0]:
                        best = (dev, i)
                poly.pop(best[1])
            return [(q[0], q[1]) for q in poly]
        def ccw(poly):
            sgn = 0.0
            for i in range(len(poly)):
                x1, y1 = poly[i]; x2, y2 = poly[(i + 1) % len(poly)]
                sgn += x1 * y2 - x2 * y1
            return poly if sgn > 0 else list(reversed(poly))
        def solve3(A, b):
            M = [row[:] + [bb] for row, bb in zip(A, b)]
            for i in range(3):
                piv = max(range(i, 3), key=lambda r: abs(M[r][i]))
                M[i], M[piv] = M[piv], M[i]
                for r in range(i + 1, 3):
                    f = M[r][i] / M[i][i]
                    for c in range(i, 4):
                        M[r][c] -= f * M[i][c]
            x = [0.0] * 3
            for i in range(2, -1, -1):
                x[i] = (M[i][3] - sum(M[i][j] * x[j] for j in range(i + 1, 3))) / M[i][i]
            return x
        def ls(pts, vals):
            A = [[0.0] * 3 for _ in range(3)]; b = [0.0] * 3
            for (x, y), v in zip(pts, vals):
                r = [x, y, 1.0]
                for i in range(3):
                    b[i] += r[i] * v
                    for j in range(3):
                        A[i][j] += r[i] * r[j]
            return solve3(A, b)
        K4 = simplify4(P); R4 = simplify4(R)
        if not K4 or not R4 or len(K4) != 4 or len(R4) != 4:
            return None
        K4 = ccw(K4); R4 = ccw(R4)
        best = None
        for sh in range(4):
            Ks = K4[sh:] + K4[:sh]
            # RIGID transform (rotation + translation, scale fixed = 1) so the cadastral plan
            # keeps its true metric scale (never stretched to fit the levant).
            cpx = sum(q[0] for q in Ks) / 4.0; cpy = sum(q[1] for q in Ks) / 4.0
            crx = sum(q[0] for q in R4) / 4.0; cry = sum(q[1] for q in R4) / 4.0
            dot = 0.0; cross = 0.0
            for (x, y), (rx, ry) in zip(Ks, R4):
                dx = x - cpx; dy = y - cpy; ex = rx - crx; ey = ry - cry
                dot += dx * ex + dy * ey
                cross += dx * ey - dy * ex
            th = math.atan2(cross, dot)
            co = math.cos(th); si = math.sin(th)
            tx = crx - (co * cpx - si * cpy)
            ty = cry - (si * cpx + co * cpy)
            T = (co, -si, tx, si, co, ty)
            err = 0.0
            for (x, y), (txp, typ) in zip(Ks, R4):
                px = T[0] * x + T[1] * y + T[2]; py = T[3] * x + T[4] * y + T[5]
                err += (px - txp) ** 2 + (py - typ) ** 2
            rms = math.sqrt(err / 4.0)
            if best is None or rms < best[0]:
                best = (rms, T)
        if not best or best[0] > 0.85:
            return None
        T = best[1]
        def fn(lon, lat):
            x = (float(lon) - lon0) * kx; y = (float(lat) - lat0) * ky
            return T[0] * x + T[1] * y + T[2], T[3] * x + T[4] * y + T[5]
        return fn
    except Exception as ex:
        print("fit err", ex)
        return None

def _clip_poly(poly, rect):
    """Sutherland-Hodgman clip of polygon [(x,y),...] to axis-aligned rect (x0,y0,x1,y1)."""
    x0, y0, x1, y1 = rect
    def clip_edge(pts, inside, inter):
        out = []
        if not pts: return out
        prev = pts[-1]
        for cur in pts:
            ci, pi = inside(cur), inside(prev)
            if ci:
                if not pi: out.append(inter(prev, cur))
                out.append(cur)
            elif pi:
                out.append(inter(prev, cur))
            prev = cur
        return out
    def ix(xc):
        return lambda a, b: (xc, a[1] + (b[1] - a[1]) * (xc - a[0]) / (b[0] - a[0]))
    def iy(yc):
        return lambda a, b: (a[0] + (b[0] - a[0]) * (yc - a[1]) / (b[1] - a[1]), yc)
    pts = list(poly)
    pts = clip_edge(pts, lambda q: q[0] >= x0, ix(x0))
    pts = clip_edge(pts, lambda q: q[0] <= x1, ix(x1))
    pts = clip_edge(pts, lambda q: q[1] >= y0, iy(y0))
    pts = clip_edge(pts, lambda q: q[1] <= y1, iy(y1))
    return pts

def _clip_segment(p1, p2, rect):
    """Liang-Barsky clip of segment p1-p2 to axis rect (x0,y0,x1,y1); returns (a,b) or None."""
    x0, y0, x1, y1 = rect
    ax, ay = float(p1[0]), float(p1[1])
    bx, by = float(p2[0]), float(p2[1])
    dx, dy = bx - ax, by - ay
    t0, t1 = 0.0, 1.0
    for p, q in ((-dx, ax - x0), (dx, x1 - ax), (-dy, ay - y0), (dy, y1 - ay)):
        if abs(p) < 1e-12:
            if q < 0:
                return None
        else:
            r = q / p
            if p < 0:
                if r > t1: return None
                if r > t0: t0 = r
            else:
                if r < t0: return None
                if r < t1: t1 = r
    if t0 > t1:
        return None
    return ((ax + t0 * dx, ay + t0 * dy), (ax + t1 * dx, ay + t1 * dy))


def _draw_survey_extract(ms, info, F, ins, scale, geo, co, color_code=1):
    """Crop the communal urban survey plan around the parcel and draw it INSIDE the plan frame,
    clipped to the map window at the same scale as the levant (models: full cadastral base map
    with group boundaries + the parcel divided between its groups)."""
    rings_out = []
    try:
        import core, locate
        from shapely.geometry import Polygon as SPoly, box as sbox, Point as SPoint
        src, polys = core._urban_polys_cache(co)
        if not polys:
            return rings_out
        rect = (WINDOW[0] + 2.0, 1850.0, WINDOW[2] - 2.0, WINDOW[3] - 2.0)
        # plan-window → raw bounding box (metres)
        rx0 = (rect[0] - float(ins[0])) / float(scale) - 2.0
        rx1 = (rect[2] - float(ins[0])) / float(scale) + 2.0
        ry0 = (rect[1] - float(ins[1])) / float(scale) - 2.0
        ry1 = (rect[3] - float(ins[1])) / float(scale) + 2.0
        win_raw = sbox(rx0, ry0, rx1, ry1)
        target = []
        for g in (F.get("groups") or []):
            try:
                target.append((int(g["sec"]), int(g["grp"])))
            except Exception:
                pass
        if not target:
            target = [(int(F.get("section") or 0), int(F.get("group") or 0))]
        target_set = set(target)
        # property polygon in raw metres for labels & sanity gate
        mpts = info.get("main_pts") or []
        try:
            prop_raw = SPoly([(float(x), float(y)) for x, y in mpts]) if len(mpts) >= 3 else None
            if prop_raw is not None and not prop_raw.is_valid:
                prop_raw = prop_raw.buffer(0)
        except Exception:
            prop_raw = None
        if prop_raw is None and info.get("green_bb"):
            try:
                _gb = info["green_bb"]
                prop_raw = sbox(float(_gb[0]), float(_gb[1]), float(_gb[2]), float(_gb[3]))
            except Exception:
                prop_raw = None
        base_anchor = (0.0, 0.0)
        try:
            sp0 = info.get("site_pts") or []
            if mpts and sp0:
                base_anchor = (sum(p[0] for p in mpts) / len(mpts) - sum(p[0] for p in sp0) / len(sp0),
                               sum(p[1] for p in mpts) / len(mpts) - sum(p[1] for p in sp0) / len(sp0))
        except Exception:
            base_anchor = (0.0, 0.0)
        # Candidate pure-rigid shift (dx_raw, dy_raw) from direct satellite road/building matching.
        # Only keep it if it improves (or preserves) target-group match with the levant parcel prop_raw!
        sat_shift = _LAST_SAT_SHIFT_RAW if isinstance(_LAST_SAT_SHIFT_RAW, (tuple, list)) and len(_LAST_SAT_SHIFT_RAW) == 2 else (0.0, 0.0)
        sat_anchor = (base_anchor[0] + float(sat_shift[0]), base_anchor[1] + float(sat_shift[1]))

        def _project_polys(anc):
            t_list = []
            o_list = []
            for p in polys:
                try:
                    pp = p.get("pts") or []
                    if len(pp) < 3:
                        continue
                    clon = float(p["clon"]); clat = float(p["clat"])
                    kx = 111320.0 * math.cos(math.radians(clat))
                    rc = locate.lonlat_to_raw(geo, clon, clat, anchor_offset=anc)
                    if not rc:
                        continue
                    xs = [q[0] for q in pp]; ys = [q[1] for q in pp]
                    if rc[0] + max(xs) < rx0 or rc[0] + min(xs) > rx1 or \
                       rc[1] + max(ys) < ry0 or rc[1] + min(ys) > ry1:
                        continue
                    rawpts = []
                    for dx_, dy_ in pp:
                        q = locate.lonlat_to_raw(geo, clon + dx_ / kx, clat + dy_ / 111320.0,
                                                 anchor_offset=anc)
                        if q:
                            rawpts.append(q)
                    if len(rawpts) < 3:
                        continue
                    gp = SPoly(rawpts)
                    if not gp.is_valid:
                        gp = gp.buffer(0)
                    if gp.is_empty or gp.area < 5.0:
                        continue
                    inter = gp.intersection(win_raw)
                    if inter.is_empty:
                        continue
                    is_t = (int(p.get("se") or 0), int(p.get("il") or 0)) in target_set
                    if is_t:
                        t_list.append((p, rawpts, gp, inter))
                    else:
                        o_list.append((p, rawpts, gp, inter))
                except Exception:
                    pass
            return t_list, o_list

        def _best_target_score(t_list):
            if not t_list or prop_raw is None or prop_raw.is_empty:
                return (0.0, -1e9, None)
            pc = prop_raw.centroid
            best_s = (0.0, -1e9, None)
            for item in t_list:
                gp = item[2]
                try:
                    ia = float(gp.intersection(prop_raw).area)
                    ua = float(gp.union(prop_raw).area)
                    iou = ia / max(ua, 1e-6)
                    d_c = float(gp.centroid.distance(pc))
                    sc = (iou, -d_c, item)
                    if sc[:2] > best_s[:2]:
                        best_s = sc
                except Exception:
                    pass
            return best_s

        anchor_off = base_anchor
        target_polys, other_polys = _project_polys(base_anchor)
        base_sc = _best_target_score(target_polys)
        if sat_shift[0] or sat_shift[1]:
            t_sat, o_sat = _project_polys(sat_anchor)
            sat_sc = _best_target_score(t_sat)
            # Reject satellite shift if it pulls the target group AWAY from the green parcel!
            if sat_sc[2] is not None and (sat_sc[0] > base_sc[0] + 0.02 or (sat_sc[0] >= base_sc[0] - 0.02 and sat_sc[1] > base_sc[1] + 0.5)):
                anchor_off = sat_anchor
                target_polys, other_polys = t_sat, o_sat
                base_sc = sat_sc

        # Pure RIGID sanity gate (NEVER rescale or distort!).
        # Deduplicate target polygons by (se, il) and strictly require proximity/overlap with prop_raw
        # — this completely eliminates detached floating duplicate groups (e.g. a stray "130"+"56" in empty space).
        # Large rural ownership groups must still show their clipped survey-plan boundary around
        # the parcel (models show the cadastral base map even when the group is tens of hectares).
        # Clipping to the map window keeps huge rings from running across the sheet.
        max_grp_area = 2_000_000.0
        max_neighbors = 4
        nb_margin_m = 3.0
        selected_targets = []
        if prop_raw is not None and not prop_raw.is_empty:
            best_by_key = {}
            for item in target_polys:
                p, rp, gp, it = item
                if gp.area > max_grp_area:
                    continue
                try:
                    d_p = float(gp.distance(prop_raw))
                    ia = float(gp.intersection(prop_raw).area)
                    ua = float(gp.union(prop_raw).area)
                    iou = ia / max(ua, 1e-6)
                except Exception:
                    continue
                if d_p > 5.0:
                    continue
                key = (int(p.get("se") or 0), int(p.get("il") or 0))
                score = (iou, ia, -d_p)
                if key not in best_by_key or score > best_by_key[key][0]:
                    best_by_key[key] = (score, item)
            selected_targets = [v[1] for v in best_by_key.values()]

            # Hard quality gate (supports single & multi-group parcels):
            # If the union of aligned target group(s) still cuts crookedly across roads/walls
            # (low IoU / coverage), do NOT dump distorted red rectangles on the A3 plan!
            # Cleanly return [] so the plan stays crisp like the كوسة صالح reference with red numbers outside.
            if not selected_targets:
                return rings_out
            try:
                from shapely.ops import unary_union as _uu_check
                tgt_union = _uu_check([gp for (_, _, gp, _) in selected_targets])
                u_ia = float(tgt_union.intersection(prop_raw).area)
                u_ua = float(tgt_union.union(prop_raw).area)
                u_iou = u_ia / max(u_ua, 1e-6)
                u_cov = u_ia / max(float(prop_raw.area), 1e-6)
            except Exception:
                u_iou = max(float(gp.intersection(prop_raw).area) / max(float(gp.union(prop_raw).area), 1e-6)
                            for (_, _, gp, _) in selected_targets)
                u_cov = max(float(gp.intersection(prop_raw).area) / max(float(prop_raw.area), 1e-6)
                            for (_, _, gp, _) in selected_targets)
            if u_iou < 0.55 and u_cov < 0.78:
                try:
                    dx_r = float(prop_raw.centroid.x - tgt_union.centroid.x)
                    dy_r = float(prop_raw.centroid.y - tgt_union.centroid.y)
                    if 0.2 <= math.hypot(dx_r, dy_r) <= 18.0:
                        rig_anc = (anchor_off[0] + dx_r, anchor_off[1] + dy_r)
                        t_rig, o_rig = _project_polys(rig_anc)
                        sel_rig = {}
                        for item in t_rig:
                            p_r, _rp, gp_r, _it = item
                            if gp_r.area > max_grp_area:
                                continue
                            if float(gp_r.distance(prop_raw)) > 5.0:
                                continue
                            k_r = (int(p_r.get("se") or 0), int(p_r.get("il") or 0))
                            ia_r = float(gp_r.intersection(prop_raw).area)
                            ua_r = float(gp_r.union(prop_raw).area)
                            sc_r = (ia_r / max(ua_r, 1e-6), ia_r, -float(gp_r.distance(prop_raw)))
                            if k_r not in sel_rig or sc_r > sel_rig[k_r][0]:
                                sel_rig[k_r] = (sc_r, item)
                        if sel_rig:
                            st_rig = [v[1] for v in sel_rig.values()]
                            tu_rig = _uu_check([gp for (_, _, gp, _) in st_rig])
                            ia_u = float(tu_rig.intersection(prop_raw).area)
                            ua_u = float(tu_rig.union(prop_raw).area)
                            iou_r = ia_u / max(ua_u, 1e-6)
                            cov_r = ia_u / max(float(prop_raw.area), 1e-6)
                            if iou_r >= 0.55 or cov_r >= 0.78:
                                anchor_off = rig_anc
                                target_polys, other_polys = t_rig, o_rig
                                selected_targets = st_rig
                                u_iou, u_cov = iou_r, cov_r
                except Exception:
                    pass
            if u_iou < 0.55 and u_cov < 0.78:
                print("survey extract skipped: poor parcel union IoU=", round(u_iou, 3), "cov=", round(u_cov, 3), flush=True)
                return rings_out
        else:
            return rings_out

        seen_segs = set()
        visible = []
        def _emit(rawpts, width):
            if len(rawpts) < 3:
                return
            n = len(rawpts)
            for i in range(n):
                a = rawpts[i]; b = rawpts[(i + 1) % n]
                pa = (float(ins[0]) + float(scale) * a[0], float(ins[1]) + float(scale) * a[1])
                pb = (float(ins[0]) + float(scale) * b[0], float(ins[1]) + float(scale) * b[1])
                seg = _clip_segment(pa, pb, rect)
                if not seg:
                    continue
                q1, q2 = seg
                if math.hypot(q2[0] - q1[0], q2[1] - q1[1]) < 0.6:
                    continue
                kk = tuple(sorted(((round(q1[0], 1), round(q1[1], 1)), (round(q2[0], 1), round(q2[1], 1)))))
                if kk in seen_segs:
                    continue
                seen_segs.add(kk)
                try:
                    pl = ms.AddLightWeightPolyline(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8,
                                                           [q1[0], q1[1], q2[0], q2[1]]))
                    pl.Closed = False
                    pl.ConstantWidth = width
                    pl.Color = color_code
                except Exception:
                    pass

        ref_geom = prop_raw
        try:
            from shapely.ops import unary_union
            u_parts = [gp for (_, _, gp, _) in selected_targets]
            if ref_geom is not None:
                u_parts.append(ref_geom)
            ref_geom = unary_union(u_parts)
        except Exception:
            pass
        selected_neighbors = []
        if ref_geom is not None and not ref_geom.is_empty:
            nb_by_key = {}
            for (p, rp, gp, it) in other_polys:
                if gp.area > max_grp_area:
                    continue
                try:
                    d_m = float(gp.distance(ref_geom))
                except Exception:
                    continue
                if d_m > nb_margin_m:
                    continue
                key = (int(p.get("se") or 0), int(p.get("il") or 0))
                cand = (d_m, gp.area, p, rp, gp, it)
                if key not in nb_by_key or cand[:2] < nb_by_key[key][:2]:
                    nb_by_key[key] = cand
            cands_nb = sorted(nb_by_key.values(), key=lambda z: (z[0], z[1]))
            selected_neighbors = [(p, rp, gp, it) for (_, _, p, rp, gp, it) in cands_nb[:max_neighbors]]

        # Use crisp survey width derived from the closest matched office model (capped at 0.35 mm)
        _sw_in = _lesson_survey_width(0.25)
        for (p, rawpts, gp, inter) in selected_targets:
            _emit(rawpts, _sw_in)
            rings_out.append((rawpts, int(p.get("il") or 0)))
            visible.append((0, p, gp, inter, False))
        for (p, rawpts, gp, inter) in selected_neighbors:
            _emit(rawpts, _sw_in)
            visible.append((1, p, gp, inter, False))

        # Place ONLY clean red neighbor group numbers strictly outside prop_raw
        # (never stamp "مساكن خاصة" here — _add_context_labels handles ALL Arabic labels with full collision avoidance!)
        placed_txt = []
        prop_p_buf = prop_raw.buffer(2.5) if prop_raw is not None else None
        def _add_lbl(txt, rawpt, h=2.5, col=1, margin=8):
            try:
                if prop_p_buf is not None and prop_p_buf.contains(SPoint(rawpt[0], rawpt[1])):
                    return
                px = float(ins[0]) + float(scale) * rawpt[0]
                py = float(ins[1]) + float(scale) * rawpt[1]
                if not (rect[0] + margin < px < rect[2] - margin and rect[1] + margin < py < rect[3] - margin):
                    return
                if any(math.hypot(px - q[0], py - q[1]) < 12.0 for q in placed_txt):
                    return
                t = _add_mtext(ms, px, py, txt, h, 0.0, color_code=col, att=5)
                if t:
                    placed_txt.append((px, py, txt))
            except Exception:
                pass
        mcx = sum(float(x) for x, y in mpts) / len(mpts) if mpts else (rx0 + rx1) / 2.0
        mcy = sum(float(y) for x, y in mpts) / len(mpts) if mpts else (ry0 + ry1) / 2.0
        cand_nb = []
        for prio, p, gp, inter, _hous in visible:
            if prio == 0:
                continue
            try:
                rp = inter.representative_point()
                d = math.hypot(rp.x - mcx, rp.y - mcy)
                cand_nb.append((d, p, (rp.x, rp.y)))
            except Exception:
                pass
        cand_nb.sort(key=lambda z: z[0])
        nlab = 0
        for d, p, pt in cand_nb:
            if nlab >= max_neighbors:
                break
            lab = _pad2(int(p.get("il") or 0))
            before = len(placed_txt)
            _add_lbl(lab, pt, h=2.5, col=1)
            if len(placed_txt) > before:
                nlab += 1
    except Exception as ex:
        print("survey extract err", ex)
    return rings_out


def _add_cadastral_overlay(doc, ms, ins, scale, info, F, satellite_jpg=None):
    """Draw cadastral plan in red (مخطط المسح العام):
    - small ownership group (area <= 3000 m2): match & draw its boundary + small adjacent groups;
    - large group (boundaries far from the parcel): draw only its number near the parcel."""
    rings_out = []
    try:
        import core
        co = int(F.get("co") or 0)
        sec = int(re.sub(r"\D", "", str(F.get("section") or "")) or 0)
        grp = int(re.sub(r"\D", "", str(F.get("group") or "")) or 0)
        if not (co and sec and grp):
            return rings_out
        km = core.kml_lookup_any(co, sec, grp)
        if not km:
            return rings_out
        # georeferenced urban survey-plan extract inside the map frame (crop clipped to window)
        try:
            if satellite_jpg:
                import locate as _loc
                geo = _loc.locate(info, satellite_jpg, co)
                if geo and geo.get("ok"):
                    res_ex = _draw_survey_extract(ms, info, F, ins, scale, geo, co)
                    # redraw the levant parcel boundary on top in thick green
                    rpts0 = info.get("main_pts")
                    if rpts0 and len(rpts0) >= 3:
                        flat = []
                        for (rx, ry) in rpts0:
                            flat.extend([ins[0] + scale * float(rx), ins[1] + scale * float(ry)])
                        try:
                            plg = ms.AddLightWeightPolyline(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, flat))
                            plg.Closed = True
                            plg.ConstantWidth = 0.7
                            plg.Color = COLORS.get((F.get("color") or "").strip(), 3)
                        except Exception:
                            pass
                    return res_ex
        except Exception as ex:
            print("geo overlay err", ex)
        rpts = info.get("main_pts")
        kring = km.get("ring")
        gbb = info.get("green_bb") or [0, 0, 0, 0]
        bx0 = ins[0] + scale * gbb[0]; bx1 = ins[0] + scale * gbb[2]
        by0 = ins[1] + scale * gbb[1]; by1 = ins[1] + scale * gbb[3]
        cx, cy = (bx0 + bx1) / 2.0, (by0 + by1) / 2.0
        small = bool(km.get("group_small"))
        if not small:
            # large group: red number(s) are placed later in free white space by _add_boundary_labels
            return rings_out
        if not rpts or not kring or len(kring) < 3 or len(rpts) < 3:
            return rings_out
        T = _fit_ring(kring, rpts)
        if not T:
            return rings_out
        def draw_ring(ring, il, width=0.15, draw_label=True):
            if len(ring) < 3:
                return
            raw_ring = []
            for lon, lat in ring:
                raw_ring.append(T(lon, lat))
            rings_out.append((raw_ring, il))
            flat = []
            for (rx, ry) in raw_ring:
                flat.extend([ins[0] + scale * rx, ins[1] + scale * ry])
            xs = flat[0::2]; ys = flat[1::2]
            if max(xs) < WINDOW[0] + 4 or min(xs) > WINDOW[2] - 4 or \
               max(ys) < WINDOW[1] + 4 or min(ys) > WINDOW[3] - 4:
                return
            try:
                pl = ms.AddLightWeightPolyline(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, flat))
                pl.Closed = True
                pl.ConstantWidth = width
                pl.Color = 1
            except Exception:
                pass
            if draw_label:
                try:
                    _add_mtext(ms, sum(xs) / len(xs), sum(ys) / len(ys), _pad2(il), 3.0, 0.0, color_code=1, att=5)
                except Exception:
                    pass
        # target group matched boundary in crisp thin red (no duplicate label over green "جزء")
        draw_ring(kring, grp, width=0.22, draw_label=False)
        # up to 4 immediate adjacent small neighbours only (<= 3.0 m away, deduplicated)
        try:
            from shapely.geometry import Polygon as _SPf
            _tgt_p = _SPf([T(float(lon), float(lat)) for lon, lat in kring])
            if not _tgt_p.is_valid:
                _tgt_p = _tgt_p.buffer(0)
        except Exception:
            _tgt_p = None
        seen_nb = {int(grp or 0)}
        nb_drawn = 0
        for nb in (km.get("neighbors") or []):
            if nb_drawn >= 4:
                break
            nb_il = int(nb.get("il") or 0)
            if nb_il in seen_nb:
                continue
            ring = nb.get("ring") or []
            if len(ring) < 3:
                continue
            try:
                lat0 = sum(float(p[1]) for p in ring) / len(ring)
                s2 = 0.0
                for i in range(len(ring)):
                    x1, y1 = ring[i]; x2, y2 = ring[(i + 1) % len(ring)]
                    s2 += float(x1) * float(y2) - float(x2) * float(y1)
                r_area = abs(s2) / 2.0 * 111320.0 * 111320.0 * math.cos(math.radians(lat0))
                if r_area > 4000.0:
                    continue
                if _tgt_p is not None:
                    _nb_p = _SPf([T(float(lon), float(lat)) for lon, lat in ring])
                    if not _nb_p.is_valid:
                        _nb_p = _nb_p.buffer(0)
                    if float(_nb_p.distance(_tgt_p)) > 3.0:
                        continue
            except Exception:
                continue
            seen_nb.add(nb_il)
            draw_ring(ring, nb_il, width=0.22, draw_label=True)
            nb_drawn += 1
        # re-draw the levant parcel boundary on top in thick green
        try:
            flat = []
            for (rx, ry) in rpts:
                flat.extend([ins[0] + scale * float(rx), ins[1] + scale * float(ry)])
            plg = ms.AddLightWeightPolyline(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, flat))
            plg.Closed = True
            plg.ConstantWidth = 0.7
            plg.Color = COLORS.get((F.get("color") or "").strip(), 3)
        except Exception:
            pass
    except Exception as ex:
        print("cadastral overlay err", ex)
    return rings_out

def _hide_point_layers(doc, ms, only_handles=None):
    """Hide survey/topo point layers (like models: TOPOJIS off) and remove point markers."""
    hidden = []
    try:
        for li in range(doc.Layers.Count):
            try:
                lay = doc.Layers.Item(li); nm = lay.Name; up = nm.upper()
            except Exception:
                continue
            if ("TOPO" in up or "POINT" in up or up.startswith("PT") or "PTS" in up or
                    "NOEUD" in up or "NŒUD" in up or up.startswith("CNT")):
                try: lay.LayerOn = False
                except Exception: pass
                hidden.append(nm)
    except Exception:
        pass
    try:
        for i in range(ms.Count - 1, -1, -1):
            e = ms.Item(i)
            try: on = e.ObjectName
            except Exception: continue
            try: ly = e.Layer
            except Exception: ly = ""
            if only_handles is not None and str(e.Handle) not in only_handles:
                continue
            if on in ("CvDbPLPoint", "AcDbPoint") or ly in hidden:
                try: e.Delete()
                except Exception: pass
    except Exception:
        pass
    return hidden

def _add_site_leader(ms, start, end):
    """Red curved leader from the «موقع العقار» title to the parcel on the Google inset (like models)."""
    try:
        sx, sy = start; ex, ey = end
        dx, dy = ex - sx, ey - sy
        L = math.hypot(dx, dy)
        if L < 1.0:
            return
        # bulge to the right side of the path (models curve clockwise)
        px, py = dy / L, -dx / L
        bulge = 0.10 * L
        cx, cy = (sx + ex) / 2.0 + px * bulge, (sy + ey) / 2.0 + py * bulge
        pts = []
        for i in range(13):
            t = i / 12.0
            bx = (1 - t) ** 2 * sx + 2 * (1 - t) * t * cx + t * t * ex
            by = (1 - t) ** 2 * sy + 2 * (1 - t) * t * cy + t * t * ey
            pts.extend([bx, by])
        pl = ms.AddLightWeightPolyline(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, pts))
        pl.Color = 1
        pl.ConstantWidth = 0.7
    except Exception as ex:
        print("leader err", ex)

def _plan_similarity(info, F):
    """Similarity transform KML local metres (east,north) -> raw levant coordinates, fitted by
    matching the selected cadastral polygon outline to the green parcel (Fourier-matched polygon)."""
    try:
        import core, numpy as np
        co = int(F.get("co") or 0)
        sec = int(re.sub(r"\D", "", str(F.get("section") or "")) or 0)
        grp = int(re.sub(r"\D", "", str(F.get("group") or "")) or 0)
        if not (co and sec and grp):
            return None
        km = core.kml_lookup_any(co, sec, grp)
        ring = (km or {}).get("ring") or []
        G = info.get("main_pts") or []
        if len(ring) < 3 or len(G) < 3:
            return None
        lat0 = sum(float(p[1]) for p in ring) / len(ring)
        lon0 = sum(float(p[0]) for p in ring) / len(ring)
        kx = 111320.0 * math.cos(math.radians(lat0)); ky = 111320.0
        P = [((float(p[0]) - lon0) * kx, (float(p[1]) - lat0) * ky) for p in ring]
        R = [(float(p[0]), float(p[1])) for p in G]
        rp = core._resample_poly(R, 128)
        qp = core._resample_poly(P, 128)
        if not rp or not qp:
            return None
        Rc = np.array(rp, dtype=float); Rc -= Rc.mean(axis=0)
        Qc = np.array(qp, dtype=float); Qc -= Qc.mean(axis=0)
        best = None
        for rev in (False, True):
            Q2 = Qc[::-1] if rev else Qc
            for sh in range(128):
                Qs = np.roll(Q2, sh, axis=0)
                zq = Qs[:, 0] + 1j * Qs[:, 1]
                zr = Rc[:, 0] + 1j * Rc[:, 1]
                den = np.vdot(zq, zq)
                if abs(den) <= 1e-12:
                    continue
                c = np.vdot(zq, zr) / den
                rms = float(np.sqrt(np.mean(np.abs(c * zq - zr) ** 2)))
                if best is None or rms < best[0]:
                    best = (rms, c)
        if not best:
            return None
        c = best[1]
        # NEVER rescale the survey plan: keep its true metric scale (|c| = 1) and apply
        # rotation + translation only. (Fitting the scale would deform the cadastral plan.)
        th = math.atan2(c.imag, c.real)
        c = complex(math.cos(th), math.sin(th))
        tc = complex(sum(p[0] for p in G) / len(G), sum(p[1] for p in G) / len(G)) - \
             c * complex(sum(p[0] for p in P) / len(P), sum(p[1] for p in P) / len(P))
        f = ""
        try:
            f = core._urban_kml_for(co) or ""
        except Exception:
            f = ""
        return {"lon0": lon0, "lat0": lat0, "kx": kx, "ky": ky, "c": c, "tc": tc,
                "file": f, "rms": best[0], "se": sec, "il": grp,
                "source": os.path.basename(f) if f else ""}
    except Exception as ex:
        print("plan similarity err", ex)
        return None

_LAST_SAT_SHIFT_RAW = (0.0, 0.0)

def _align_cadastral_to_sat_image(sat_img_path, img_x0, img_y0, ref_w, ref_h, ref_rings,
                                    max_shift_m=12.0, plan_scale=1.0):
    """Align projected cadastral lines directly onto roads & buildings visible in the Google
    satellite image using pure RIGID translation (dx, dy). NEVER rescales cadastral lines or levant!
    Returns (dx_plan_mm, dy_plan_mm, base_score, best_score)."""
    if not (sat_img_path and os.path.exists(sat_img_path) and ref_rings and ref_w > 5.0 and ref_h > 5.0):
        return (0.0, 0.0, 0.0, 0.0)
    try:
        import numpy as np, cv2
        from PIL import Image
        im = Image.open(sat_img_path).convert("L")
        max_dim = 1000
        pw0, ph0 = im.size
        if pw0 < 32 or ph0 < 32:
            return (0.0, 0.0, 0.0, 0.0)
        if max(pw0, ph0) > max_dim:
            sc_i = float(max_dim) / float(max(pw0, ph0))
            pw, ph = max(32, int(round(pw0 * sc_i))), max(32, int(round(ph0 * sc_i)))
            im = im.resize((pw, ph), Image.LANCZOS)
        else:
            pw, ph = pw0, ph0
        arr = np.array(im, dtype=np.uint8)
        # Extract roads, walls, and building roofs as crisp edge features
        blur = cv2.GaussianBlur(arr, (5, 5), 1.2)
        v_med = float(np.median(blur))
        lo = int(max(15, 0.66 * v_med))
        hi = int(min(240, 1.33 * v_med))
        edges = cv2.Canny(blur, lo, hi)
        # Smooth distance-field score tightly around crisp roads/walls/roofs
        score_map = cv2.GaussianBlur(edges.astype(np.float32), (7, 7), 1.5)
        mx_s = float(score_map.max())
        if mx_s <= 1e-6:
            return (0.0, 0.0, 0.0, 0.0)
        score_map /= mx_s

        # Rasterize cadastral survey edges strictly at fixed metric scale = 1.0 (no resizing!)
        mask = np.zeros((ph, pw), dtype=np.uint8)
        sx_px = float(pw) / float(ref_w)
        sy_px = float(ph) / float(ref_h)
        for ring in ref_rings:
            if len(ring) < 3:
                continue
            pts_px = []
            for (qx, qy) in ring:
                ux = int(round((float(qx) - float(img_x0)) * sx_px))
                uy = int(round((float(img_y0) + float(ref_h) - float(qy)) * sy_px))
                pts_px.append([ux, uy])
            if len(pts_px) >= 3:
                cv2.polylines(mask, [np.array(pts_px, dtype=np.int32)], True, 255, 1)
        ys_nz, xs_nz = np.where(mask > 0)
        if len(xs_nz) < 40:
            return (0.0, 0.0, 0.0, 0.0)
        # Subsample mask points for fast deterministic scoring
        step = max(1, len(xs_nz) // 6000)
        xs_s = xs_nz[::step].astype(np.int32)
        ys_s = ys_nz[::step].astype(np.int32)

        def _eval(dx_p, dy_p):
            x2 = xs_s + dx_p
            y2 = ys_s + dy_p
            ok = (x2 >= 0) & (x2 < pw) & (y2 >= 0) & (y2 < ph)
            if int(ok.sum()) < max(25, len(xs_s) // 4):
                return 0.0
            return float(score_map[y2[ok], x2[ok]].mean())

        base_sc = _eval(0, 0)
        px_per_mm = (sx_px + sy_px) / 2.0
        max_px = int(min(max(6.0, float(max_shift_m) * float(plan_scale) * px_per_mm), min(pw, ph) * 0.14))
        best = (base_sc, 0, 0)
        # Coarse search (4 px)
        for dy_p in range(-max_px, max_px + 1, 4):
            for dx_p in range(-max_px, max_px + 1, 4):
                sc = _eval(dx_p, dy_p)
                if sc > best[0]:
                    best = (sc, dx_p, dy_p)
        # Fine search (1 px) around best coarse translation
        _, bx_p, by_p = best
        for dy_p in range(by_p - 4, by_p + 5):
            for dx_p in range(bx_p - 4, bx_p + 5):
                if abs(dx_p) > max_px or abs(dy_p) > max_px:
                    continue
                sc = _eval(dx_p, dy_p)
                if sc > best[0]:
                    best = (sc, dx_p, dy_p)
        best_sc, fx_p, fy_p = best
        # Only accept translation when road/house edge correlation clearly improves over raw KMZ
        if best_sc < max(base_sc * 1.12, base_sc + 0.035):
            return (0.0, 0.0, round(base_sc, 4), round(best_sc, 4))
        # Convert image pixel shift back to plan mm (note image Y points down, CAD Y points up)
        dx_mm = float(fx_p) / sx_px
        dy_mm = -float(fy_p) / sy_px
        return (dx_mm, dy_mm, round(base_sc, 4), round(best_sc, 4))
    except Exception as ex:
        print("align_cadastral_to_sat_image err", ex)
        return (0.0, 0.0, 0.0, 0.0)


def _add_cadastral_reference(doc, ms, info, F, satellite_jpg, plan_scale=1.0, lev_ents=None, ins=None, lev_scale=None):
    """Beside the sheet: the Google image from the input file at true ground size (ONLY the Google
    image scale may be adjusted); the FULL levant and cadastral survey plan stay strictly at true
    1:1 metric scale (plan_scale forced to 1.0 — never touched by the printed sheet scale)."""
    # Hard domain rule: NEVER rescale the cadastral survey plan or levant on the big Google image!
    plan_scale = 1.0
    try:
        if not satellite_jpg or not os.path.exists(satellite_jpg):
            return
        rbb = info.get("raster_bb")
        if not rbb:
            return
        rx0, ry0, rx1, ry1 = rbb
        import core, locate
        co = int(F.get("co") or 0)
        geo = locate.locate(info, satellite_jpg, co) if co else None
        plan_sim = None
        # if the Google image cannot be geolocated (typical for urban levant rasters), fit the
        # matched cadastral plan directly on the levant parcel and use that to overlay it on the
        # big side image so the matching can be verified visually.
        if not (geo and geo.get("ok")):
            plan_sim = _plan_similarity(info, F)
            if plan_sim:
                geo = {"ok": True, "from": "plan_similarity", "source": plan_sim.get("source") or "",
                       "se": plan_sim.get("se"), "il": plan_sim.get("il")}
        disp_w, disp_h = rx1 - rx0, ry1 - ry0
        disp_rx0, disp_ry1 = rx0, ry1
        # The Google picture may have been enlarged by the user: scale ONLY the picture
        # (about its centre) to its measured true ground size; levant + survey plan metres
        # are never touched, so the survey plan matches the picture again.
        img_sfx = img_sfy = 1.0
        try:
            if geo and geo.get("ok") and not plan_sim and not F.get("raster_bb_override"):
                tr = geo.get("transform") or {}
                img_sfx = float(tr.get("img_scale_x", tr.get("img_scale", 1.0)) or 1.0)
                img_sfy = float(tr.get("img_scale_y", tr.get("img_scale", 1.0)) or 1.0)
        except Exception:
            img_sfx = img_sfy = 1.0
        if not plan_sim and not F.get("raster_bb_override") and (abs(img_sfx - 1.0) > 1e-4 or abs(img_sfy - 1.0) > 1e-4):
            cxr = (rx0 + rx1) / 2.0; cyr = (ry0 + ry1) / 2.0
            disp_w = (rx1 - rx0) * img_sfx
            disp_h = (ry1 - ry0) * img_sfy
            disp_rx0 = cxr - disp_w / 2.0
            disp_ry1 = cyr + disp_h / 2.0
        def geo_to_raw(lon, lat):
            if plan_sim:
                zq = complex((float(lon) - plan_sim["lon0"]) * plan_sim["kx"],
                             (float(lat) - plan_sim["lat0"]) * plan_sim["ky"])
                z = plan_sim["c"] * zq + plan_sim["tc"]
                return z.real, z.imag
            return locate.lonlat_to_raw(geo, lon, lat)
        # The Google picture may have been enlarged by the user: scale ONLY the picture
        # about the image centre; the levant and the survey plan are ALWAYS drawn at their
        # true original metric scale (plan_scale) — never rescaled to fit the picture.
        ref_w = disp_w * float(plan_scale)          # displayed picture size
        ref_h = disp_h * float(plan_scale)
        full_w = (rx1 - rx0) * float(plan_scale)    # true raw extent (levant/cadastral scale)
        full_h = (ry1 - ry0) * float(plan_scale)
        if ref_w < 5.0 or ref_h < 5.0:
            return
        gap = 120.0
        ref_y0 = (SHEET[1] + SHEET[3]) / 2.0 - full_h / 2.0
        ref_x0 = SHEET[0] - gap - full_w
        ref_cy = ref_y0 + full_h / 2.0
        ref_cx = ref_x0 + full_w / 2.0
        img_x0 = ref_cx - ref_w / 2.0
        img_y0 = ref_cy - ref_h / 2.0
        raw_cx = (rx0 + rx1) / 2.0
        raw_cy = (ry0 + ry1) / 2.0
        ref_img = satellite_jpg
        # if the drawing's raster_bb has a slightly different pixel aspect (user stretched the
        # Google image non-uniformly), make an aspect-matched copy so the overlay stays aligned
        try:
            from PIL import Image
            with Image.open(satellite_jpg) as _im:
                _pw, _ph = _im.size
                if _pw > 0 and _ph > 0:
                    _asp = float(_pw) / float(_ph)
                    _want = float(ref_w) / float(ref_h)
                    if abs(_asp / _want - 1.0) > 0.002:
                        _nh = max(8, int(round(_pw / _want)))
                        _dn = os.path.dirname(os.path.abspath(str(doc.FullName)))
                        _bn = os.path.splitext(os.path.basename(str(doc.FullName)))[0] + "_ref.jpg"
                        _outref = os.path.join(_dn, _bn)
                        _im.resize((_pw, _nh), Image.LANCZOS).save(_outref, quality=93)
                        ref_img = _outref
        except Exception as ex:
            print("ref aspect copy err", ex)
        try:
            ms.AddRaster(ref_img, VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [img_x0, img_y0, 0.0]), ref_w, 0.0)
        except Exception as ex:
            print("ref raster err", ex); return
        def to_ref(rx, ry):
            # TRUE metric scale (plan_scale) anchored at the image centre: the levant and the
            # survey plan are never deformed/shrunk with the Google picture.
            return (ref_cx + (rx - raw_cx) * float(plan_scale),
                    ref_cy + (ry - raw_cy) * float(plan_scale))
        # overlay the ENTIRE levant plan (all linework) on the image, true scale unchanged:
        # plan coords = ins + plan_scale * raw  ->  reference = raw mapped by to_ref
        n_lev = 0
        if lev_ents and ins:
            try:
                dxr = ref_cx - raw_cx * float(plan_scale) - float(ins[0])
                dyr = ref_cy - raw_cy * float(plan_scale) - float(ins[1])
                # the levant sits in its own coordinate block; the Google image block holds the
                # parcel's copy (site_pts) — shift the WHOLE levant by the main->site offset so it
                # overlays the Google image around the parcel (full plan match, not green only)
                off_x = off_y = 0.0
                try:
                    mp = info.get("main_pts") or []; sp = info.get("site_pts") or []
                    if mp and sp:
                        mcx = sum(p[0] for p in mp) / len(mp); mcy = sum(p[1] for p in mp) / len(mp)
                        scx = sum(p[0] for p in sp) / len(sp); scy = sum(p[1] for p in sp) / len(sp)
                        off_x = scx - mcx; off_y = scy - mcy
                    else:
                        gb = info.get("green_bb"); sg = info.get("site_green_bb")
                        if gb and sg:
                            off_x = (sg[0] + sg[2]) / 2.0 - (gb[0] + gb[2]) / 2.0
                            off_y = (sg[1] + sg[3]) / 2.0 - (gb[1] + gb[3]) / 2.0
                except Exception:
                    off_x = off_y = 0.0
                dxr += off_x * float(plan_scale); dyr += off_y * float(plan_scale)
                _ls = float(lev_scale if lev_scale is not None else 1.0)
                if _ls <= 1e-6:
                    _ls = 1.0
                _origin0 = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [0.0, 0.0, 0.0])
                _dx_to_ref = ref_cx - raw_cx + off_x
                _dy_to_ref = ref_cy - raw_cy + off_y
                for it in lev_ents:
                    try:
                        if isinstance(it, str):
                            e = doc.HandleToObject(it)
                        else:
                            e = it
                        on = e.ObjectName
                        if on not in ("AcDbPolyline", "AcDbLine", "AcDb2dPolyline", "AcDbHatch",
                                      "AcDbCircle", "AcDbArc", "AcDbSpline", "AcDbEllipse"):
                            continue
                        try:
                            lay = (e.Layer or "").upper()
                        except Exception:
                            lay = ""
                        if ("TOPO" in lay or "POINT" in lay or lay in ("COTATION", "BOR")):
                            continue
                        cp = e.Copy()
                        if cp is None:
                            continue
                        if abs(_ls - 1.0) > 1e-6:
                            # Restore copied reference entity from printed sheet scale back to true 1:1 metres
                            _move_ent(doc, cp, -float(ins[0]), -float(ins[1]))
                            cp.ScaleEntity(_origin0, 1.0 / _ls)
                            _move_ent(doc, cp, _dx_to_ref, _dy_to_ref)
                        else:
                            _move_ent(doc, cp, dxr, dyr)
                        n_lev += 1
                    except Exception:
                        pass
            except Exception as ex:
                print("ref lev err", ex)
        sec = int(re.sub(r"\D", "", str(F.get("section") or "")) or 0)
        grp = int(re.sub(r"\D", "", str(F.get("group") or "")) or 0)
        print("ref lev copied:", n_lev, "disp", round(disp_w,1), round(disp_h,1), flush=True)
        if geo and geo.get("ok"):
            # collect cadastral places from all KML layers of the commune that fall inside the image
            seen = set(); n_draw = 0
            margin = 25.0
            clip_rect = (img_x0 + 0.4, img_y0 + 0.4, img_x0 + ref_w - 0.4, img_y0 + ref_h - 0.4)
            all_kml = core._kml_files_for_commune(co)
            src_name = (geo or {}).get("source") or ""
            # IMPORTANT: draw the survey plan of the parcel's REAL cadastral layer (urban KMZ for
            # urban parcels), not the layer locate.py happened to pick for the rural point
            try:
                _sec_ = int(re.sub(r"\D", "", str(F.get("section") or "")) or 0)
                _grp_ = int(re.sub(r"\D", "", str(F.get("group") or "")) or 0)
                if _sec_ and _grp_:
                    _km_sel = core.kml_lookup_any(co, _sec_, _grp_) or {}
                    if _km_sel.get("source"):
                        src_name = os.path.basename(str(_km_sel.get("source")))
            except Exception:
                pass
            ref_rings = []
            primary = [f for f in all_kml if src_name and os.path.basename(f) == src_name]
            if plan_sim and plan_sim.get("file") and os.path.exists(plan_sim["file"]):
                primary = [plan_sim["file"]] + [f for f in primary if f != plan_sim["file"]]
            if not primary:
                primary = all_kml[:1]
            for f in primary:
                try: places = core.load_kml_file(f)
                except Exception: continue
                for key, pl in places.items():
                    ring = pl.get("ring")
                    if not ring or len(ring) < 3:
                        continue
                    sig = (pl.get("se"), pl.get("il"))
                    if sig in seen:
                        continue
                    # transform a sample first to test overlap, then full ring only if it intersects
                    step = max(1, len(ring) // 48)
                    sample = ring[::step]
                    xs = []; ys = []
                    for lon, lat in sample:
                        rr = geo_to_raw(lon, lat)
                        if rr:
                            q = to_ref(rr[0], rr[1]); xs.append(q[0]); ys.append(q[1])
                    if not xs:
                        continue
                    if max(xs) < clip_rect[0] or min(xs) > clip_rect[2] or max(ys) < clip_rect[1] or min(ys) > clip_rect[3]:
                        continue
                    seen.add(sig)
                    ref_ring = []
                    for lon, lat in ring:
                        rr = geo_to_raw(lon, lat)
                        if rr:
                            ref_ring.append(to_ref(rr[0], rr[1]))
                    if len(ref_ring) < 3:
                        continue
                    # keep the reference survey overlay clipped to the Google picture rectangle:
                    # huge rural parcels otherwise run across the whole drawing (giant red lines
                    # outside the frame) and destroy the sheet layout/extents.
                    ref_ring = _clip_poly(ref_ring, (clip_rect[0] - 2.0, clip_rect[1] - 2.0,
                                                     clip_rect[2] + 2.0, clip_rect[3] + 2.0))
                    if len(ref_ring) < 3:
                        continue
                    try:
                        _ax = sum(p[0] for p in ref_ring) / len(ref_ring)
                        _ay = sum(p[1] for p in ref_ring) / len(ref_ring)
                        _ar = abs(sum(ref_ring[i][0] * ref_ring[(i + 1) % len(ref_ring)][1] -
                                      ref_ring[(i + 1) % len(ref_ring)][0] * ref_ring[i][1]
                                      for i in range(len(ref_ring)))) / 2.0
                        if _ar < 0.5:
                            continue
                    except Exception:
                        pass
                    ref_rings.append(ref_ring)
                    n_draw += 1
                    if n_draw > 1200:
                        break
                if n_draw > 1200:
                    break
            pts_b = info.get("site_pts") or []
            if len(pts_b) > 2:
                qs_b = [to_ref(float(px), float(py)) for (px, py) in pts_b]
                bx = sum(q[0] for q in qs_b) / len(qs_b)
                by = sum(q[1] for q in qs_b) / len(qs_b)
            else:
                bx = ref_cx
                by = ref_cy
            # Align cadastral lines DIRECTLY onto roads & houses around the parcel in the Google photo
            # via pure rigid translation (dx, dy) — NEVER rescale the cadastral plan or levant!
            global _LAST_SAT_SHIFT_RAW
            _LAST_SAT_SHIFT_RAW = (0.0, 0.0)
            if ref_rings:
                near_rings = []
                for _rr in ref_rings:
                    if not _rr:
                        continue
                    _rcx = sum(p[0] for p in _rr) / len(_rr)
                    _rcy = sum(p[1] for p in _rr) / len(_rr)
                    if math.hypot(_rcx - bx, _rcy - by) <= 140.0 * float(plan_scale):
                        near_rings.append(_rr)
                _align_rings = near_rings if len(near_rings) >= 3 else ref_rings
                _dx_mm, _dy_mm, _sc0, _sc1 = _align_cadastral_to_sat_image(
                    ref_img, img_x0, img_y0, ref_w, ref_h, _align_rings,
                    max_shift_m=12.0, plan_scale=float(plan_scale)
                )
                if abs(_dx_mm) > 0.05 or abs(_dy_mm) > 0.05:
                    print("ref image-edge rigid shift (m):", round(_dx_mm, 2), round(_dy_mm, 2),
                          "score:", _sc0, "->", _sc1, "near_rings:", len(_align_rings), flush=True)
                    ref_rings = [[(qx + _dx_mm, qy + _dy_mm) for (qx, qy) in ring] for ring in ref_rings]
                    if float(plan_scale) > 1e-6:
                        _LAST_SAT_SHIFT_RAW = (float(_dx_mm) / float(plan_scale), float(_dy_mm) / float(plan_scale))
                # Vision-guided rigid alignment check directly on Google houses/roads/wadis/lands
                try:
                    _out_stem_a = os.path.splitext(os.path.abspath(str(doc.FullName)))[0]
                except Exception:
                    _out_stem_a = None
                _site_pts_ref = [to_ref(float(px), float(py)) for (px, py) in (info.get("site_pts") or [])]
                _vdx, _vdy, _vrep = _vision_align_cadastral_to_sat(
                    ref_img, img_x0, img_y0, ref_w, ref_h,
                    ref_rings, _site_pts_ref, bx, by, out_stem=_out_stem_a
                )
                if abs(_vdx) > 0.1 or abs(_vdy) > 0.1:
                    ref_rings = [[(qx + _vdx, qy + _vdy) for (qx, qy) in ring] for ring in ref_rings]
                    if float(plan_scale) > 1e-6:
                        _LAST_SAT_SHIFT_RAW = (
                            _LAST_SAT_SHIFT_RAW[0] + float(_vdx) / float(plan_scale),
                            _LAST_SAT_SHIFT_RAW[1] + float(_vdy) / float(plan_scale),
                        )
            # all cadastral rings of the big reference image go into ONE block so the user can
            # easily select / move / scale / erase the whole survey plan with one click
            if ref_rings:
                try:
                    blk_name = "CAD_PLAN_REF"
                    try:
                        doc.Blocks.Item(blk_name)
                        blk_name = "CAD_PLAN_REF_%d" % int(time.time() % 1000000)
                    except Exception:
                        pass
                    blk = doc.Blocks.Add(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, (bx, by, 0.0)), blk_name)
                    added = 0
                    for ref_ring in ref_rings:
                        flat = []
                        for (qx, qy) in ref_ring:
                            # Block Origin (base point) is already (bx,by): store absolute plan
                            # coordinates so inserting at (bx,by) keeps the survey plan exactly
                            # on top of the image/levant instead of shifting it aside.
                            flat.extend([qx, qy])
                        if len(flat) < 6:
                            continue
                        try:
                            pln = blk.AddLightWeightPolyline(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, flat))
                            pln.Closed = True
                            pln.Color = 1
                            pln.ConstantWidth = 0.15
                            added += 1
                        except Exception:
                            pass
                    # AutoCAD COM signature: InsertionPoint, Name, Xscale, Yscale, Zscale, Rotation
                    bref = ms.InsertBlock(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, (bx, by, 0.0)),
                                          blk_name, 1.0, 1.0, 1.0, 0.0)
                    print("reference survey plan block:", blk_name, "polylines:", added, flush=True)
                except Exception as ex:
                    print("reference block err, fallback to lines:", ex)
                    for ref_ring in ref_rings:
                        flat = []
                        for (qx, qy) in ref_ring:
                            flat.extend([qx, qy])
                        try:
                            pln = ms.AddLightWeightPolyline(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, flat))
                            pln.Closed = True
                            pln.Color = 1
                            pln.ConstantWidth = 0.15
                        except Exception:
                            pass
            # highlight our parcel outline in green on the reference image (site copy sits on g.jpg)
            pts = info.get("site_pts") or []
            if len(pts) > 2:
                flat = []
                for (px, py) in pts:
                    q = to_ref(float(px), float(py))
                    flat.extend([q[0], q[1]])
                try:
                    plg = ms.AddLightWeightPolyline(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, flat))
                    plg.Closed = True
                    plg.Color = 3
                    plg.ConstantWidth = 0.7
                except Exception:
                    pass
    except Exception as ex:
        print("cadastral reference err", ex)

def _fmt_table_area(v):
    try:
        v = float(v)
    except Exception:
        return "0.00"
    if v < 10000:
        return "%.2f" % v
    ha, ar, ca = _area_parts(v)
    return "%02d.%02d" % (ha, ar)


def _clone_tmpl_text(ms, tmpl_t, new_text, x, y, color_code=None):
    """Create an MTEXT with the same style as a template cell text, replacing its value."""
    try:
        raw = tmpl_t.get("raw") or ""
        old = tmpl_t.get("plain") or ""
        if old and old in raw:
            newraw = raw.replace(old, str(new_text), 1)
        else:
            newraw = fmt_mtext(str(new_text), color_code)
        h = float(tmpl_t.get("_h") or 3.0)
        e = ms.AddMText(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, (float(x), float(y), 0.0)), h, newraw)
        try:
            if tmpl_t.get("_att") is not None:
                e.AttachmentPoint = int(tmpl_t["_att"])
        except Exception:
            pass
        try:
            if tmpl_t.get("_w") is not None:
                e.Width = float(tmpl_t["_w"])
        except Exception:
            pass
        try:
            if tmpl_t.get("_rot") is not None:
                e.Rotation = float(tmpl_t["_rot"])
        except Exception:
            pass
        try:
            if color_code is not None:
                e.Color = color_code
        except Exception:
            pass
        return e
    except Exception as ex:
        print("clone text err", ex)
        return None


def _fill_multi_group_table(doc, ms, F, texts, color_code):
    """Rebuild the sheet table with one row per ownership group + المجموع row, exactly like
    two-group models (2609/2639/4028). Keeps the template header/text styles and column x's."""
    groups = []
    for g in (F.get("groups") or []):
        try:
            sec = int(g.get("sec") or F.get("section") or 0)
            grp = int(g.get("grp") or F.get("group") or 0)
            pa = float(g.get("part_area") or 0.0)
        except Exception:
            continue
        if grp:
            groups.append((sec, grp, pa))
    if len(groups) < 2:
        return False
    # template cells/geometry
    area_t = group_t = sec_t = None
    for t in texts:
        try:
            if abs(t["y"] - 1830.5) < 3.0 and 2912 <= t["x"] <= 2944 and re.match(r"^[\d.]+$", t["plain"]):
                area_t = t
            elif abs(t["y"] - 1831.4) < 3.0 and 2945 <= t["x"] <= 2962 and "جزء" in t["plain"]:
                group_t = t
            elif abs(t["y"] - 1830.9) < 3.0 and 2963 <= t["x"] <= 2977 and re.match(r"^\d+$", t["plain"]):
                sec_t = t
        except Exception:
            pass
    if not (area_t and group_t and sec_t):
        return False
    # capture style parameters BEFORE deleting the template objects
    def _snap(t):
        o = t["obj"]
        return {"raw": t["raw"], "plain": t["plain"], "x": t["x"], "y": t["y"],
                "_h": float(getattr(o, "Height", 3.0) or 3.0),
                "_att": int(getattr(o, "AttachmentPoint", 1) or 1),
                "_w": float(getattr(o, "Width", 0.0) or 0.0),
                "_rot": float(getattr(o, "Rotation", 0.0) or 0.0)}
    area_t = _snap(area_t); group_t = _snap(group_t); sec_t = _snap(sec_t)
    # remove old data-row texts
    for t in texts:
        try:
            if abs(t["y"] - 1830.5) < 3.0 and 2912 <= t["x"] <= 2944 and re.match(r"^[\d.]+$", t["plain"]):
                t["obj"].Delete()
            elif abs(t["y"] - 1831.4) < 3.0 and 2945 <= t["x"] <= 2962 and "جزء" in t["plain"]:
                t["obj"].Delete()
            elif abs(t["y"] - 1830.9) < 3.0 and 2963 <= t["x"] <= 2977 and re.match(r"^\d+$", t["plain"]):
                t["obj"].Delete()
        except Exception:
            pass
    # remove old table grid / borders / swatch inside the table box
    try:
        for i in range(ms.Count, 0, -1):
            e = ms.Item(i - 1)
            try:
                if e.ObjectName not in ("AcDbLine", "AcDbPolyline"):
                    continue
                bb = _ent_bbox(e)
                if not bb:
                    continue
                if bb[0] >= 2893.4 and bb[2] <= 2978.0 and bb[1] >= 1821.0 and bb[3] <= 1847.0 \
                        and (bb[2] - bb[0]) <= 90.0 and (bb[3] - bb[1]) <= 27.0:
                    e.Delete()
            except Exception:
                pass
    except Exception:
        pass
    xL, xA, xG, xS, xR = 2894.0, 2911.7, 2945.2, 2963.2, 2977.3
    yTop, yHead = 1846.6, 1836.6
    nrows = len(groups) + 1  # groups + total
    # Keep total row ("المجموع") cleanly inside the white sheet frame above WINDOW[1]
    yMin = 1813.5
    hrow = min(10.0, (yHead - yMin) / float(nrows))
    yBot = yHead - hrow * nrows
    # grid
    def _line(x0, y0, x1, y1):
        try:
            ln = ms.AddLine(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, (x0, y0, 0.0)),
                            VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, (x1, y1, 0.0)))
            ln.Layer = "0"
            try: ln.Color = 256
            except Exception: pass
            return ln
        except Exception:
            return None
    # verticals (xS skipped in the total row so المجموع spans group+section)
    y_total_top = yHead - hrow * len(groups)
    for x in (xL, xA, xG, xR):
        _line(x, yBot, x, yTop)
    _line(xS, y_total_top, xS, yTop)
    # horizontals: top, header bottom, each row boundary
    for j in range(nrows + 1):
        yy = yHead - hrow * j
        _line(xL, yy, xR, yy)
    _line(xL, yTop, xR, yTop)
    # rows
    for r, (sec, grp, pa) in enumerate(groups):
        ytop = yHead - hrow * r
        yc = ytop - hrow / 2.0
        _clone_tmpl_text(ms, area_t, _fmt_table_area(pa), area_t["x"], yc + 0.9, None)
        _clone_tmpl_text(ms, group_t, "%s جزء" % _pad2(grp), group_t["x"], yc + 1.5, 3)
        _clone_tmpl_text(ms, sec_t, "%s" % _pad2(sec), sec_t["x"], yc + 1.1, None)
        # colour swatch
        try:
            ys = yc - 0.2
            pl = ms.AddLightWeightPolyline(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8,
                                                   [2897.3, ys, 2909.0, ys]))
            pl.Closed = False
            pl.ConstantWidth = 1.0
            pl.Color = color_code
        except Exception:
            pass
    # total row
    yc = y_total_top - hrow / 2.0
    total = 0.0
    try:
        total = float(F.get("area") or 0.0)
    except Exception:
        total = 0.0
    if not total:
        total = sum(pa for _, _, pa in groups)
    _clone_tmpl_text(ms, area_t, _fmt_table_area(total), area_t["x"], yc + 0.9, None)
    try:
        lab = _add_mtext(ms, (xG + xR) / 2.0, yc + 0.7, "المجموع", 3.0, 0.0, color_code=None, att=5)
    except Exception:
        lab = None
    return True


def generate_plan(raw_dwg, out_dwg, F, satellite_jpg=None):
    """Create filled A3 plan from the model template: levant + red cadastral overlay + table + site photo."""
    global _LAST_SAT_SHIFT_RAW
    _LAST_SAT_SHIFT_RAW = (0.0, 0.0)
    if not os.path.exists(SHEET_BASE):
        raise RuntimeError("sheet template missing: " + SHEET_BASE)
    try:
        select_closest_model(F)
    except Exception as ex:
        print("select_closest_model failed:", repr(ex), flush=True)
    os.makedirs(os.path.dirname(out_dwg), exist_ok=True)
    acad = attach()
    target = os.path.normcase(os.path.abspath(out_dwg))
    try:
        for i in range(acad.Documents.Count, 0, -1):
            d = acad.Documents.Item(i - 1)
            try:
                if d.FullName and os.path.normcase(os.path.abspath(d.FullName)) == target:
                    try:
                        _saved = bool(d.Saved)
                    except Exception:
                        _saved = True
                    if not _saved:
                        alt = os.path.splitext(out_dwg)[0] + "_جديد.dwg"
                        print("PV.dwg modified & unsaved; using " + alt, flush=True)
                        out_dwg = alt
                        target = os.path.normcase(os.path.abspath(out_dwg))
                        break
                    d.Close(False)
            except Exception:
                pass
    except Exception:
        pass
    time.sleep(0.5)
    # if the output DWG is still locked (e.g. user has PV.dwg open/modified), write «PV_جديد.dwg»
    if os.path.exists(out_dwg):
        try:
            fh = open(out_dwg, "r+b"); fh.close()
        except PermissionError:
            alt = os.path.splitext(out_dwg)[0] + "_جديد.dwg"
            print("plan output locked; using " + alt, flush=True)
            out_dwg = alt
    for _ in range(5):
        try:
            shutil.copyfile(SHEET_BASE, out_dwg); break
        except PermissionError:
            time.sleep(1.0)
    else:
        raise PermissionError("الملف مفتوح في AutoCAD: " + out_dwg)

    src_was_open = doc_exists(acad, raw_dwg)
    src = open_or_get(acad, raw_dwg)
    time.sleep(0.7)
    try:
        uk = float(F.get("unit_k") or 1.0)
    except Exception:
        uk = 1.0
    info = _source_info(src, unit_k=uk)
    if F.get("raster_bb_override"):
        try:
            info["raster_bb"] = [float(v) for v in F["raster_bb_override"]]
        except Exception:
            pass
    if not src_was_open:
        try: src.Close(False)
        except Exception: pass
    if not info["frame"]:
        raise RuntimeError("لم أجد إطار مخطط الرفع في " + raw_dwg)
    (sx0, sy0, sx1, sy1) = info["frame"][1]
    sw, sh = sx1 - sx0, sy1 - sy0
    scx, scy = (sx0 + sx1) / 2, (sy0 + sy1) / 2
    # fit the levant inside the upper part of the map window (leave bottom strip for legend & table)
    tx0, ty0, tx1, ty1 = WINDOW[0] + 10, 1852.0, WINDOW[2] - 10, WINDOW[3] - 8
    # choose a standard drawing scale (1/500, 1/750, 1/1000, 1/1500, 1/2000...) that fits the frame;
    # the scale printed bottom-left of the plan is updated to this exact value.
    avail_w = tx1 - tx0; avail_h = ty1 - ty0
    scale = None; chosen_den = None
    for den in (500, 750, 1000, 1500, 2000, 2500, 3000, 5000):
        s_try = 1000.0 / den
        if sw * s_try <= avail_w + 1e-6 and sh * s_try <= avail_h + 1e-6:
            scale = s_try; chosen_den = den
            break
    if scale is None:
        scale = min(avail_w / sw, avail_h / sh)
        chosen_den = int(round(1000.0 / scale / 50.0) * 50)
    tcx, tcy = (tx0 + tx1) / 2, (ty0 + ty1) / 2
    ins = [tcx - scale * scx, tcy - scale * scy, 0.0]

    doc = open_or_get(acad, out_dwg)
    time.sleep(0.7)
    try: _HATCH_ANG.clear()
    except Exception: pass
    ms = doc.ModelSpace
    path_fwd = raw_dwg.replace("\\", "/")
    color_code = COLORS.get((F.get("color") or "").strip(), 3)

    # 1) main levant drawing inside map window
    frame_synth = bool(info.get("frame_synth"))
    frame_area_t = (info["frame"][0] * scale * scale) if (info.get("frame") and not frame_synth) else None
    parcel_area_t = (info["green_area"] * scale * scale) if info.get("green_area") else None
    new = _insert_block(doc, path_fwd, ins, scale / (uk if uk else 1.0))
    frame_box_t = (ins[0] + scale * sx0, ins[1] + scale * sy0,
                   ins[0] + scale * sx1, ins[1] + scale * sy1) if not frame_synth else None
    _style_entities(new, (WINDOW[0] + 2, 1850.0, WINDOW[2] - 2, WINDOW[3] - 2), 2.0,
                    color_code=color_code, drop_frame_area=frame_area_t,
                    parcel_area=parcel_area_t, frame_box_t=frame_box_t)
    _new_handles = set()
    for _ne in new:
        try: _new_handles.add(str(_ne.Handle))
        except Exception: pass
    _hide_point_layers(doc, ms, only_handles=_new_handles)
    # keep the surviving levant linework to overlay it on the big Google reference too
    lev_ents = []
    for e in new:
        try:
            on = e.ObjectName
            if on not in ("AcDbPolyline", "AcDbLine", "AcDb2dPolyline", "AcDbHatch",
                          "AcDbCircle", "AcDbArc", "AcDbSpline", "AcDbEllipse"):
                continue
            bb = _ent_bbox(e)
            if not bb:
                continue
            if bb[2] < WINDOW[0] - 2 or bb[0] > WINDOW[2] + 2 or bb[3] < 1850.0 or bb[1] > WINDOW[3] + 2:
                continue
            lev_ents.append(str(e.Handle))
        except Exception:
            pass
    print("lev_ents captured:", len(lev_ents), flush=True)
    # remove duplicate paper-sheet copy / old frame entities that lie outside the map window
    try:
        win_rect = (WINDOW[0] - 2.0, 1848.0, WINDOW[2] + 2.0, WINDOW[3] + 2.0)
        for _e in list(new):
            try:
                _bb = _ent_bbox(_e)
                if not _bb:
                    continue
                if _bb[2] < win_rect[0] or _bb[0] > win_rect[2] or _bb[3] < win_rect[1] or _bb[1] > win_rect[3]:
                    _e.Delete()
            except Exception:
                pass
    except Exception as ex:
        print("lev cleanup err", ex)

    # 1b) compute direct satellite road/building rigid alignment & build side Google reference FIRST
    # so _LAST_SAT_SHIFT_RAW applies identically to BOTH CAD_PLAN_REF and the in-frame survey extract.
    # On the big Google reference, plan_scale is ALWAYS 1.0 (true metres) — sheet scale ONLY applies inside A3!
    _add_cadastral_reference(doc, ms, info, F, satellite_jpg, plan_scale=1.0, lev_ents=lev_ents, ins=ins, lev_scale=scale)

    # 2) cadastral neighbours in red + boundary texts + group label
    cad_nb = _add_cadastral_overlay(doc, ms, ins, scale, info, F, satellite_jpg=satellite_jpg)
    _add_boundary_labels(doc, ms, ins, scale, info, F, cad_nb)
    _add_context_labels(doc, ms, ins, scale, info, F, satellite_jpg)
    if F.get("old_enabled"):
        _add_old_plan_layer(doc, ms, ins, scale, info, F)

    # 3) "موقع العقار": google image + parcel outline only
    if info.get("raster_bb") and satellite_jpg and os.path.exists(satellite_jpg):
        try:
            from PIL import Image
            rx0, ry0, rx1, ry1 = info["raster_bb"]
            rw0, rh0 = max(rx1 - rx0, 1e-6), max(ry1 - ry0, 1e-6)
            # true image footprint in raw/levant metres (picture may have been enlarged)
            isx = isy = 1.0
            try:
                co_ = int(F.get("co") or 0)
                if co_ and satellite_jpg and not F.get("raster_bb_override"):
                    import locate as _loc2
                    _g2 = _loc2.locate(info, satellite_jpg, co_) or {}
                    _tr2 = _g2.get("transform") or {}
                    isx = float(_tr2.get("img_scale_x", _tr2.get("img_scale", 1.0)) or 1.0)
                    isy = float(_tr2.get("img_scale_y", _tr2.get("img_scale", 1.0)) or 1.0)
            except Exception:
                isx = isy = 1.0
            cx0 = (rx0 + rx1) / 2.0; cy0 = (ry0 + ry1) / 2.0
            rx0 = cx0 - rw0 * isx / 2.0; rx1 = cx0 + rw0 * isx / 2.0
            ry0 = cy0 - rh0 * isy / 2.0; ry1 = cy0 + rh0 * isy / 2.0
            rw, rh = max(rx1 - rx0, 1e-6), max(ry1 - ry0, 1e-6)
            # Keep red "موقع العقار" title completely above the satellite raster (never clipped/occluded)
            inset_top = INSET[3]
            site_title_ent = None
            try:
                for _i in range(ms.Count):
                    _e = ms.Item(_i)
                    if _e.ObjectName in ("AcDbMText", "AcDbText"):
                        try:
                            if "موقع العقار" in plain(str(_e.TextString)):
                                site_title_ent = _e
                                _tmn, _tmx = _e.GetBoundingBox()
                                inset_top = min(INSET[3] - 2.0, float(_tmn[1]) - 3.2)
                                if inset_top < INSET[1] + 60.0:
                                    inset_top = INSET[3] - 6.5
                                break
                        except Exception:
                            pass
            except Exception:
                pass
            bw, bh = INSET[2] - INSET[0], max(60.0, inset_top - INSET[1])
            want = bw / bh
            gb = info.get("site_green_bb")
            if gb:
                gx, gy = (gb[0] + gb[2]) / 2, (gb[1] + gb[3]) / 2
                pw_, ph_ = max(gb[2] - gb[0], 1e-6), max(gb[3] - gb[1], 1e-6)
                vw = max(pw_ * 9.0, ph_ * 9.0 * want)
            else:
                gx, gy = rx0 + rw / 2, ry0 + rh / 2
                vw = rw * 0.5
            vw = min(vw, rw); vh = vw / want
            if vh > rh:
                vh = rh; vw = vh * want
            cx = min(max(gx, rx0 + vw / 2), rx1 - vw / 2)
            cy = min(max(gy, ry0 + vh / 2), ry1 - vh / 2)
            vx0, vy0 = cx - vw / 2, cy - vh / 2
            scale2 = bw / vw
            site_img = satellite_jpg
            try:
                with Image.open(satellite_jpg) as im:
                    pw, ph = im.size
                    u0 = max(0.0, (vx0 - rx0) / rw); u1 = min(1.0, (vx0 + vw - rx0) / rw)
                    f0 = max(0.0, (vy0 - ry0) / rh); f1 = min(1.0, (vy0 + vh - ry0) / rh)
                    box = (int(u0 * pw), int((1 - f1) * ph), int(u1 * pw), int((1 - f0) * ph))
                    if box[2] - box[0] > 20 and box[3] - box[1] > 20:
                        crop = im.crop(box)
                        try:
                            if crop.width > 1400 or crop.height > 1400:
                                crop.thumbnail((1400, 1400), Image.LANCZOS)
                        except Exception:
                            pass
                        stem = os.path.splitext(os.path.basename(out_dwg))[0]
                        site_img = os.path.join(os.path.dirname(out_dwg), stem + "_site.png")
                        saved = False
                        for _try in range(3):
                            try:
                                crop.save(site_img); saved = True; break
                            except Exception:
                                time.sleep(0.6)
                        if not saved:
                            site_img = satellite_jpg
            except Exception as ex:
                print("crop err", ex)
            r_ent = ms.AddRaster(site_img, VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [INSET[0], INSET[1], 0.0]), bw, 0.0)
            try:
                # Match actual placed image height if image aspect ratio differed slightly;
                # keep scale2 synced so the green parcel outline stays locked to pixels.
                _rmn, _rmx = r_ent.GetBoundingBox()
                _ah = float(_rmx[1]) - float(_rmn[1])
                if _ah > bh + 0.2 and _ah > 1e-6:
                    _fit = bh / _ah
                    try:
                        r_ent.ImageWidth = float(r_ent.ImageWidth) * _fit
                        scale2 = scale2 * _fit
                    except Exception:
                        pass
                    _rmn, _rmx = r_ent.GetBoundingBox()
                if float(_rmx[1]) > inset_top + 0.5 and site_title_ent is not None:
                    _dy = min(2.2, (float(_rmx[1]) + 1.8) - float(site_title_ent.GetBoundingBox()[0][1]))
                    if _dy > 0.0:
                        _move_ent(doc, site_title_ent, 0.0, _dy)
            except Exception:
                pass
            pts = info.get("site_pts")
            if pts and len(pts) > 2:
                flat = []
                plan_pts = []
                for (px, py) in pts:
                    qx = INSET[0] + scale2 * (px - vx0); qy = INSET[1] + scale2 * (py - vy0)
                    plan_pts.append((qx, qy))
                    flat.append(qx); flat.append(qy)
                try:
                    pl = ms.AddLightWeightPolyline(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, flat))
                    pl.Closed = True
                    pl.ConstantWidth = 0.7
                    pl.Color = color_code
                except Exception as ex:
                    print("site poly err", ex)
                # red curved leader from the «موقع العقار» title to the parcel (like models)
                try:
                    top = max(plan_pts, key=lambda q: q[1])
                    end = (top[0], top[1] + 0.5)
                    start = None
                    for _i in range(ms.Count):
                        _e = ms.Item(_i)
                        if _e.ObjectName in ("AcDbMText", "AcDbText"):
                            try:
                                if "موقع العقار" in plain(str(_e.TextString)):
                                    mn, mx = _e.GetBoundingBox()
                                    start = ((float(mn[0]) + float(mx[0])) / 2.0, float(mn[1]) - 0.8)
                                    break
                            except Exception:
                                pass
                    if start:
                        _add_site_leader(ms, start, end)
                except Exception as ex:
                    print("leader place err", ex)
            # «موقع العقار» inset shows ONLY the parcel itself (green/red) — no cadastral
            # neighbour rings, no survey-plan lines (user rule).
        except Exception as ex:
            print("raster err", ex)

    # 3b) large Google reference already generated in step 1b above (keeps rigid shift in sync)

    # 4) fill the model sheet cartouche (new geometry from the 6703 model)
    texts = _read_texts(ms)

    # update the printed scale (bottom-left) to the exact standard scale used for the levant
    if chosen_den:
        for t in texts:
            try:
                if "السلم" in (t.get("plain") or "") and re.search(r"1\s*/\s*\d+", t.get("plain") or ""):
                    raw_sc = t.get("raw") or t.get("plain") or ""
                    nm_raw = re.sub(r"1\s*/\s*\d+", "1/%d" % chosen_den, raw_sc, count=1)
                    if nm_raw == raw_sc:
                        cur = t.get("plain") or ""
                        nm = re.sub(r"1\s*/\s*\d+", "1/%d" % chosen_den, cur)
                        nm_raw = raw_sc.replace(cur, nm, 1)
                    t["obj"].TextString = nm_raw
                    break
            except Exception:
                pass

    # reference number  "2026 / 6703" with clean spacing from "المرجع:"
    tv = _find_text(texts, r"^\d{4}\s*/\s*\d{3,4}", xrel=3076, yrel=2041)
    if tv:
        _yr_s = str(F.get("year", "")).strip()
        _rf_s = str(F.get("ref", "")).strip()
        _rewrite_cartouche_value(doc, ms, texts, tv, r"المرجع", f"{_yr_s} / {_rf_s}".strip(" /"), min_gap=3.5)

    def _val_near(y, xmax=3105):
        cands = [t for t in texts if abs(t["y"] - y) < 2.0 and t["x"] < xmax
                 and ":" not in t["plain"] and not re.match(r"^\d{4}\s*/", t["plain"])]
        cands.sort(key=lambda t: -t["x"])
        return cands[0] if cands else None

    v = _val_near(2021.2)
    if v: _rewrite_cartouche_value(doc, ms, texts, v, r"الولاية", F.get("wilaya", ""), min_gap=3.5)
    v = _val_near(2001.7)
    if v: _rewrite_cartouche_value(doc, ms, texts, v, r"الدائرة", F.get("daira", ""), min_gap=3.5)
    v = _val_near(1983.6)
    if v: _rewrite_cartouche_value(doc, ms, texts, v, r"البلدية", F.get("commune", ""), min_gap=3.5)
    v = _val_near(1964.0)
    if v: _rewrite_cartouche_value(doc, ms, texts, v, r"الطالب", F.get("demandeur", ""), min_gap=3.8)
    # several ID cards → «الطالبان:» label like the office models
    if len(F.get("applicants") or []) >= 2:
        for _t in texts:
            try:
                if _t["x"] >= 3060.0 and abs(float(_t["y"]) - 1964.0) <= 3.5 and "الطالب" in (_t.get("plain") or ""):
                    _rewrite_value(ms, _t, "الطالبان:")
                    break
            except Exception:
                pass
    # date value "2026/01/20"
    dv = _find_text(texts, r"^\d{4}\s*/\s*\d{1,2}\s*/\s*\d{1,2}", xrel=3094, yrel=1802)
    if dv:
        toks = re.findall(r"\d+", str(F.get("date_str", "")))
        if len(toks) >= 3:
            _rewrite_cartouche_value(
                doc, ms, texts, dv, r"بتاريخ|تاريخ",
                "%s/%s/%s" % (toks[0], toks[1].zfill(2), toks[2].zfill(2)),
                min_gap=3.5, height=3.0,
            )
    # Fix missing-glyph superscript ² in table header ("المساحة(م²)" -> "المساحة(م2)")
    for t in texts:
        try:
            pl_t = t.get("plain") or ""
            raw_t = t.get("raw") or ""
            if "المساحة" in pl_t and (re.search(r"\\U\+00[Bb]2|\u00b2", raw_t) or "\u00b2" in pl_t or "□" in pl_t):
                fixed_raw = re.sub(r"\\U\+00[Bb]2|\u00b2", "2", raw_t).replace("□", "2")
                if fixed_raw != raw_t:
                    t["obj"].TextString = fixed_raw
        except Exception:
            pass
    # Drop orphan red legend ("حدود مسح الاراضي") AND its red swatch bar when no red cadastral parcel boundaries were drawn
    has_red_cad = bool(cad_nb)
    if not has_red_cad:
        try:
            for i in range(ms.Count):
                e = ms.Item(i)
                if e.ObjectName in ("AcDbPolyline", "AcDb2dPolyline"):
                    try:
                        if int(e.Color) == 1 and float(getattr(e, "ConstantWidth", 0.0) or 0.0) <= 0.6:
                            bb = _ent_bbox(e)
                            if bb and bb[0] >= WINDOW[0] + 2 and bb[2] <= WINDOW[2] - 2 and bb[1] >= 1850 and bb[3] <= WINDOW[3] - 2:
                                has_red_cad = True
                                break
                    except Exception:
                        pass
        except Exception:
            pass
    if not has_red_cad:
        try:
            leg_y = None
            for t in texts:
                pl_t = t.get("plain") or ""
                if "حدود مسح" in pl_t and float(t.get("x") or 0) < 2870 and float(t.get("y") or 0) < 1865:
                    leg_y = float(t["y"])
                    try: t["obj"].Delete()
                    except Exception: pass
                    break
            for i in range(ms.Count, 0, -1):
                e = ms.Item(i - 1)
                try:
                    if e.ObjectName not in ("AcDbPolyline", "AcDb2dPolyline", "AcDbLine", "AcDbHatch", "AcDbSolid"):
                        continue
                    if int(e.Color) != 1:
                        continue
                    bb = _ent_bbox(e)
                    if not bb:
                        continue
                    cy_e = (bb[1] + bb[3]) / 2.0
                    if not (bb[2] < 2880 and bb[0] > WINDOW[0] and (bb[3] - bb[1]) < 4.0 and (bb[2] - bb[0]) < 45.0):
                        continue
                    if (leg_y is not None and abs(cy_e - leg_y) < 7.5) or (leg_y is None and 1822.0 <= cy_e <= 1852.0 and bb[2] < 2860):
                        e.Delete()
                except Exception:
                    pass
        except Exception as ex:
            print("legend cleanup err", ex)
    # top-left "قسم:20"
    for t in texts:
        if re.match(r"^قسم\s*[:：]", t["plain"]):
            _replace_tokens(t, [_pad2(int(F.get("section") or 0))])
            break
    # title line: rebuild «مطابقة الرفع الطبوغرافي على مخطط المسح العام لبلدية <commune>»
    # (the template title is split into bidi runs so the old token replacement kept «عين ولمان»)
    for t in texts:
        if t["y"] > 2050 and "مطابقة" in t["plain"] and "المسح" in t["plain"]:
            newc = str(F.get("commune") or "").strip()
            if newc:
                base_title = "مطابقة الرفع الطبوغرافي على مخطط المسح العام لبلدية " + newc
                s_col = base_title.replace("الرفع الطبوغرافي",
                                           "\\C%d;الرفع الطبوغرافي\\C256;" % color_code, 1)
                s_col = s_col.replace("مخطط المسح العام", "\\C1;مخطط المسح العام\\C256;", 1)
                _rewrite_value(ms, t, base_title, height=3.0)
                try:
                    t["obj"].TextString = fmt_mtext(s_col)
                except Exception:
                    pass
            break

    # table values (area m2, group, section). Two+ ownership groups → rebuild the table
    # with one row per group + المجموع row like models 2609/2639/4028.
    _multi_tbl = _fill_multi_group_table(doc, ms, F, texts, color_code)
    area_val = float(F.get("area") or 0)
    ha, ar, ca = _area_parts(area_val)
    # area value cell: located around (2922.5, 1830.5)
    for t in ([] if _multi_tbl else texts):
        if abs(t["y"] - 1830.5) < 3.0 and 2912 <= t["x"] <= 2944 and re.match(r"^[\d.]+$", t["plain"]):
            if area_val < 10000:
                _rewrite_value(ms, t, "%.2f" % area_val, height=3.0)
            else:
                _rewrite_value(ms, t, "%02d.%02d" % (ha, ar), height=3.0)
            break
    # group label (green) "14 جزء"
    for t in ([] if _multi_tbl else texts):
        if abs(t["y"] - 1831.4) < 3.0 and 2945 <= t["x"] <= 2962 and "جزء" in t["plain"]:
            _rewrite_value(ms, t, "%s جزء" % _pad2(int(F.get("group") or 0)), color_code=3, height=3.0)
            break
    # section value "20"
    for t in ([] if _multi_tbl else texts):
        if abs(t["y"] - 1830.9) < 3.0 and 2963 <= t["x"] <= 2977 and re.match(r"^\d+$", t["plain"]):
            _rewrite_value(ms, t, "%s" % _pad2(int(F.get("section") or 0)), height=3.0)
            break
    # colour swatch in table (single-row template only; multi table draws its own swatches)
    for i in ([] if _multi_tbl else range(ms.Count)):
        e = ms.Item(i)
        try:
            if e.ObjectName == "AcDbPolyline":
                bb = _ent_bbox(e)
                if bb and 2894 <= bb[0] <= 2905 and 2900 <= bb[2] <= 2915 and abs(bb[1] - 1829.3) < 3:
                    e.Color = color_code
        except Exception:
            pass

    # checklist: neutralise leftover neon levant lines inside the sheet (legend/title cleaned above)
    _ensure_north_arrow(ms)
    _neutralise_neon_colors(ms)
    _sync_survey_legend_post(ms)
    # final hygiene: drop leftover template/source junk (Bor & cotation layers and stray
    # block references from the old sheet) and anything lying far outside the sheet/reference
    # area — these used to bloat model extents so ZOOM EXTENTS showed a tiny sheet with random
    # lines and "tilted" clutter far away.
    try:
        for i in range(ms.Count, 0, -1):
            try:
                e = ms.Item(i - 1)
                on = e.ObjectName
                ly = str(e.Layer or "").upper()
                if ly in ("BOR", "COTATION"):
                    e.Delete(); continue
                if on == "AcDbRasterImage":
                    # keep ONLY our own output rasters (reference Google / cropped site inset);
                    # drop the raw levant's raster placeholders (missing D:\TERRAIN\... paths)
                    try:
                        _rp = str(e.ImageFile or "")
                    except Exception:
                        _rp = ""
                    _rb = os.path.basename(_rp).lower()
                    _od = os.path.normcase(os.path.dirname(os.path.abspath(out_dwg)))
                    _rp_dir = os.path.normcase(os.path.dirname(os.path.abspath(_rp))) if _rp else ""
                    _sat_abs = os.path.normcase(os.path.abspath(satellite_jpg)) if satellite_jpg else ""
                    _rp_abs = os.path.normcase(os.path.abspath(_rp)) if _rp else ""
                    if (_rb not in ("pv_google.jpg", "pv_ref.jpg")
                            and not _rb.endswith("_site.png")
                            and not _rb.endswith("_ref.jpg")
                            and (_rp_abs != _sat_abs)):
                        e.Delete(); continue
                    if (not _rp or not os.path.exists(_rp)):
                        e.Delete(); continue
                    if _rp_abs != _sat_abs and _rp_dir != _od:
                        e.Delete(); continue
                if on == "AcDbBlockReference":
                    bn = str(getattr(e, "Name", "") or "").upper()
                    if not (bn.startswith("CAD_PLAN") or bn.startswith("CHEMAL")):
                        e.Delete(); continue
                bb = _ent_bbox(e)
                # preserve the sheet AND the wide side reference image/overlay to the left of SHEET[0]
                if bb and (bb[2] < -2500 or bb[0] > 3500 or bb[3] < 400 or bb[1] > 3200):
                    e.Delete(); continue
            except Exception:
                pass
    except Exception:
        pass
    try:
        doc.SendCommand('(command "_.ZOOM" "_E")\n')
    except Exception:
        pass
    # Visual model check: render A3 sheet preview PNG and compare side-by-side against the closest office model PNG
    try:
        _stem_out = os.path.splitext(out_dwg)[0]
        _site_prev = _stem_out + "_site.png"
        if not os.path.exists(_site_prev):
            _site_prev = satellite_jpg if (satellite_jpg and os.path.exists(satellite_jpg)) else None
        _prev_png = _render_plan_preview_png(ms, _stem_out + "_preview.png", site_img_path=_site_prev)
        if _prev_png and _ACTIVE_CASE:
            _visual_compare_with_model(_ACTIVE_CASE, _prev_png, _stem_out + "_visual_audit.json")
    except Exception as _vex:
        print("visual compare hook err", repr(_vex), flush=True)
    saved = False
    for attempt in range(6):
        try:
            doc.Save()
            saved = True
            break
        except Exception as ex:
            print("plan save retry", attempt, repr(ex), flush=True)
            time.sleep(1.5 + attempt)
    if not saved:
        alt = os.path.splitext(out_dwg)[0] + "_جديد.dwg"
        try:
            doc.SaveAs(alt)
            print("plan saved via SaveAs " + alt, flush=True)
            return alt
        except Exception:
            pass
        doc.Save()
    return out_dwg

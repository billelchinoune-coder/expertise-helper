# -*- coding: utf-8 -*-
"""Local web app: مساعد الخبرة — search cadastre + generate expertise report & AutoCAD plan."""
import os, sys, json, re, time, math, shutil, base64, threading, subprocess, webbrowser, urllib.request, hashlib
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs

APP_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, APP_DIR)
import core
import report as rep
import cadplan
import locate
import oldplan

PORT = 8766
URL = f"http://127.0.0.1:{PORT}/"
UI_FILE = os.path.join(APP_DIR, "ui.html")
OUT_ROOT = r"D:\arch"          # archive root
GEN_DIR = os.path.join(APP_DIR, "out")
LOG_FILE = os.path.join(APP_DIR, "data", "app.log")

def app_log(msg):
    try:
        os.makedirs(os.path.dirname(LOG_FILE), exist_ok=True)
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write(time.strftime("%Y-%m-%d %H:%M:%S ") + str(msg) + "\n")
    except Exception:
        pass


def backup_existing(path, tag="avant_generation"):
    """Before overwriting a user's PV.dwg / pv.docx, keep a timestamped copy next to it."""
    try:
        if path and os.path.isfile(path) and os.path.getsize(path) > 1000:
            base, ext = os.path.splitext(path)
            dst = base + "_" + tag + "_" + time.strftime("%Y%m%d_%H%M%S") + ext
            shutil.copy2(path, dst)
            app_log("backup existing " + path + " -> " + dst)
            return dst
    except Exception as ex:
        app_log("backup failed " + repr(ex))
    return None

def _json_clean(o):
    return json.loads(json.dumps(o, ensure_ascii=False, default=str))

def _unit_cache_load():
    try:
        return json.load(open(os.path.join(APP_DIR, "data", "unit_cache.json"), encoding="utf-8"))
    except Exception:
        return {}


def detect_unit_k(raw_dwg, sat_path, co, info=None):
    """Detect drawing units per metre: 1 for a normal metre levant, 2 for a working DWG drawn at
    1:500 paper scale (mm), by image-matching its raster against Google tiles (cached)."""
    try:
        if not (raw_dwg and sat_path and os.path.exists(sat_path) and co):
            return 1.0, None
        st1 = os.stat(raw_dwg); st2 = os.stat(sat_path)
        key = hashlib.sha1(("%s|%d|%d|%s|%d|%d|%d" % (
            os.path.abspath(raw_dwg), st1.st_size, int(st1.st_mtime), os.path.abspath(sat_path),
            st2.st_size, int(st2.st_mtime), int(co))).encode()).hexdigest()[:20]
        c = _unit_cache_load()
        if key in c:
            # Never trust a low-confidence cached unit factor: an old failed geolocation
            # could have stored k=4 (area /16), which silently turns 408 m² into 25 m².
            try:
                _csc = float(c[key].get("score") or 0.0)
            except Exception:
                _csc = 0.0
            if _csc >= 0.60:
                return float(c[key].get("k") or 1.0), c[key].get("geo")
        if info is None:
            info = cadplan.raw_source_info(raw_dwg)
        sc, k, geo = locate.detect_units(info, sat_path, co)
        if not sc or float(sc) < 0.60:
            # no reliable unit match → keep the normal metric levant (1 unit = 1 m)
            k = 1.0
            geo = None
        geo_min = None
        if isinstance(geo, dict) and geo.get("ok"):
            geo_min = {gk: geo.get(gk) for gk in ("ok", "lat", "lon", "score", "se", "il", "source", "from")}
        c[key] = {"k": k, "score": float(sc or 0.0), "geo": geo_min}
        try:
            os.makedirs(os.path.join(APP_DIR, "data"), exist_ok=True)
            json.dump(c, open(os.path.join(APP_DIR, "data", "unit_cache.json"), "w", encoding="utf-8"), ensure_ascii=False)
        except Exception:
            pass
        return float(k), geo
    except Exception as ex:
        app_log("unit detect err " + repr(ex))
        return 1.0, None


def pick_sat_image(folder, info):
    """Prefer the raster actually referenced by the drawing (aligned to its geometry), then the
    high-resolution Google Earth images the user may have placed in the folder."""
    rn = (info or {}).get("raster_name") or ""
    cands = []
    if rn:
        cands.append(rn)
    cands += ["gg.jpg", "GG.jpg", "g.jpg", "G.jpg", "g.jpeg", "gG.jpg"]
    for cand in cands:
        p = os.path.join(folder, cand)
        if os.path.isfile(p) and os.path.getsize(p) > 2000:
            return p
    try:
        for fn in os.listdir(folder):
            low = fn.lower()
            if low.endswith((".jpg", ".jpeg")) and os.path.getsize(os.path.join(folder, fn)) > 500000:
                if not any(k in low for k in ("carte", "id", "cni", "identit")):
                    return os.path.join(folder, fn)
    except Exception:
        pass
    return None


def fmt_area(v):
    """Round parcel area to nearest whole number and show two decimals: 407.74 -> 408.00."""
    try:
        s = str(v).strip().replace(",", ".")
        x = float(s)
        if not math.isfinite(x):
            return s
        return f"{int(math.floor(x + 0.5)):.2f}"
    except Exception:
        return v

def pad2_num(v):
    try:
        s = str(int(re.sub(r"\D", "", str(v)) or 0))
        return s.zfill(2) if len(s) < 2 else s
    except Exception:
        return str(v)

def pad_refs_text(t):
    """Pad ownership-group / section numbers in text: 6 -> 06, قسم 9 -> قسم 09."""
    try:
        t = str(t or "")
        t = re.sub(r"(مجموعة\s*(?:ملكية\s*|الملكية\s*)?(?:رقم\s*|عدد\s*)?)(\d+)",
                   lambda m: m.group(1) + pad2_num(m.group(2)), t)
        t = re.sub(r"(قسم\s*[:：]?\s*)(\d+)",
                   lambda m: m.group(1) + pad2_num(m.group(2)), t)
        return t
    except Exception:
        return t

def _truthy_old(v):
    if isinstance(v, bool): return v
    if isinstance(v, (int, float)): return v != 0
    return str(v or "").strip().lower() in ("1", "true", "on", "yes", "نعم")

def old_place_prefixed(v):
    s = str(v or "").strip().strip(".")
    if not s:
        return ""
    if s.startswith(("ل", "ب", "على ", "في ")):
        return s
    if s.startswith("ال"):
        return "ل" + s[1:]   # السبخة -> للسبخة
    return "ل" + s

def apply_old_plan_fields(F2):
    """Optional old-plan mention in the designation (models 5487/6009/6678/4032)."""
    if not F2.get("old_enabled"):
        return
    case = str(F2.get("old_case") or "numbered").strip()
    n1 = str(F2.get("old_num") or "").strip()
    n2 = str(F2.get("old_num2") or "").strip()
    inv = str(F2.get("old_inv") or "").strip()
    if inv.startswith("من "):
        inv = inv[3:].strip()
    invpart = (" من " + inv) if inv else ""
    place = old_place_prefixed(F2.get("old_place"))
    oldpart = ("على المخطط القديم " + place) if place else "على المخطط القديم"
    kind = str(F2.get("kind") or "").strip()
    fem = kind.startswith(("قطعة", "بناية"))
    des = str(F2.get("designation") or "").rstrip()
    if case == "two":
        nums = " و ".join([x for x in (n1, n2) if x])
        if nums:
            sent = "و " + oldpart + "، العقار يقع ضمن القطعتين رقم " + nums + invpart + "."
            parts = [x for x in (F2.get("parts") or []) if str(x).strip()]
            if not any("القطعتين" in str(x) for x in parts):
                F2["parts"] = [sent] + parts
        return
    if "المخطط القديم" in des:
        return  # already typed by the user
    if des.endswith("."):
        des = des[:-1]
    if case == "unnumbered":
        verb = "تقع" if fem else "يقع"
        ph = "، " + verb + " ضمن قطعة بدون ترقيم (عرش) " + oldpart + "."
    else:
        if not n1:
            return
        verb = "تقع" if fem else "يقع"
        # models 5842/6540/6703: property is PART of the old parcel -> «تقع/يقع ضمن القطعة الحاملة للرقم …»
        ph = "، و" + oldpart + " " + verb + " ضمن القطعة الحاملة للرقم " + n1 + invpart + "."
    F2["designation"] = des + ph

def build_multi_fields(F, co, commune_ar):
    """House split over 2+ ownership groups (models 3203/2609/2639/4028): build the designation
    with one bullet line per group + split part areas, and one legal sentence per group."""
    try:
        groups = []
        for g in (F.get("groups") or []):
            try:
                sec = int(g.get("sec") or F.get("section") or 0)
                grp = int(g.get("grp") or F.get("group") or 0)
                pa = float(g.get("part_area") or 0.0)
                ratio = float(g.get("ratio") or 0.0)
            except Exception:
                continue
            if grp:
                groups.append({"sec": sec, "grp": grp, "part_area": pa, "ratio": ratio,
                               "legal": g.get("legal") or ""})
        if len(groups) < 2:
            return False
        try:
            total = float(F.get("area") or 0.0)
        except Exception:
            total = 0.0
        if total <= 0:
            total = sum(g["part_area"] for g in groups)
        sratio = sum(g["ratio"] for g in groups)
        parts = []
        for g in groups:
            if g["ratio"] > 0 and sratio > 0:
                pa = round(total * (g["ratio"] / sratio), 2)
            else:
                pa = round(g["part_area"], 2)
            parts.append([g, pa])
        diff = round(total - sum(pa for _, pa in parts), 2)
        if parts and abs(diff) >= 0.005:
            parts[0][1] = round(parts[0][1] + diff, 2)
        parts.sort(key=lambda z: -z[1])
        for i, (g, pa) in enumerate(parts):
            g["part_area"] = pa
        F["groups"] = [g for g, _ in parts]
        kind = F.get("kind") or "مسكن"
        fem = any(k in kind for k in ("قطعة أرض", "قطعة ارض", "بناية", "شقة", "فيلا", "فيلة", "دار", "قطع"))
        verb = "تقع" if fem else "يقع"
        pron = "مساحتها" if fem else "مساحته"
        refp = "و المشار إليها" if fem else "و المشار إليه"
        area = fmt_area(F.get("area") or total)
        secs = [g["sec"] for g in F["groups"]]
        same_sec = len(set(secs)) == 1
        base = (f"يتمثل العقار في {kind}، {verb} ببلدية و دائرة {F.get('daira','')}، ولاية {F.get('wilaya','')}، "
                f"{pron} حسب الرفع الطبوغرافي {area} م2 {refp} باللون {F.get('color','الأخضر')} على المخطط المرفق، ")
        if same_sec:
            base += f"سجل على مخطط المسح العام في القسم {pad2_num(secs[0])} ضمن:"
            lines = [f"- مجموعة ملكية رقم {pad2_num(g['grp'])} جزء بمساحة {g['part_area']:.2f} م2."
                     for g in F["groups"]]
        else:
            base += "سجل على مخطط المسح العام كالتالي:"
            lines = [f"- مجموعة ملكية رقم {pad2_num(g['grp'])} جزء، قسم {pad2_num(g['sec'])} بمساحة {g['part_area']:.2f} م2."
                     for g in F["groups"]]
        F["section"] = pad2_num(secs[0])
        F["group"] = pad2_num(F["groups"][0]["grp"])
        F["designation"] = base
        F["_group_parts"] = lines
        legal_lines = []
        for g in F["groups"]:
            lg = g.get("legal") or ""
            if not lg:
                try:
                    md = core.mdb_lookup(co, g["sec"], g["grp"])
                    lg = core.legal_sentence(co, g["sec"], g["grp"], md, commune_ar) if md else ""
                except Exception:
                    lg = ""
            if lg:
                legal_lines.append(pad_refs_text(lg.strip()))
        if legal_lines:
            F["legal"] = "\n".join(legal_lines)
        F["multi_group"] = True
        return True
    except Exception as ex:
        app_log("build_multi err " + repr(ex))
        return False


def maybe_fetch_highres(F, info, co, sat_path, acad_dir):
    """If the embedded Google image is too small/low-res for the levant plan, download a larger
    high-resolution Google satellite mosaic covering the plan + margin (Earth-style)."""
    try:
        if not (info and sat_path and os.path.exists(sat_path) and co):
            return None
        from PIL import Image
        rbb = info.get("raster_bb")
        fr = info.get("frame")
        if not rbb:
            return None
        with Image.open(sat_path) as im:
            pxw, pxh = im.size
        gw = max(float(rbb[2] - rbb[0]), 1e-6)
        res = float(pxw) / gw
        if fr and fr[1]:
            fw = max(float(fr[1][2] - fr[1][0]), 1e-6); fh = max(float(fr[1][3] - fr[1][1]), 1e-6)
        elif info.get("green_bb"):
            gb = info["green_bb"]; fw = max(float(gb[2] - gb[0]), 1e-6) * 2.0; fh = max(float(gb[3] - gb[1]), 1e-6) * 2.0
        else:
            return None
        cov = min(gw / fw, max(float(rbb[3] - rbb[1]), 1e-6) / fh)
        print("sat quality: coverage=%.2f res=%.1f px/m" % (cov, res), flush=True)
        if cov >= 2.4 and res >= 7.0:
            return None  # the provided / embedded image is already big and sharp enough
        geo = locate.locate(info, sat_path, co)
        if not (geo and geo.get("ok")):
            print("hi-res skipped: image could not be geolocated", flush=True)
            return None
        out_hi = os.path.join(acad_dir, "PV_google.jpg")
        r = locate.fetch_hi_res(info, geo, out_hi, zoom=20, factor=3.5)
        if r:
            app_log("hi-res google downloaded: " + str(r[0]) + " rbb=" + str(r[1]))
            print("hi-res google downloaded", r[1], flush=True)
            return r
    except Exception as ex:
        app_log("hi-res err " + repr(ex))
        print("hi-res err", ex, flush=True)
    return None


def suggest_designation(F):
    kind = F.get("kind") or "قطعة أرض"
    area = fmt_area(F.get("area")) if F.get("area") else "00.00"
    fem = any(k in kind for k in ("قطعة أرض", "قطعة ارض", "بناية", "شقة", "فيلا", "فيلة", "دار", "قطع"))
    verb = "تقع" if fem else "يقع"
    pron = "مساحتها" if fem else "مساحته"
    refp = "و المشار إليها" if fem else "و المشار إليه"
    follow = "تابعة" if fem else "تابع"
    return (f"يتمثل العقار في {kind}، {verb} ببلدية و دائرة {F.get('daira','')}، ولاية {F.get('wilaya','')}، "
            f"{pron} حسب الرفع الطبوغرافي {area} م2 {refp} باللون {F.get('color','الأخضر')} على المخطط المرفق، "
            f"{follow} لقطعة أكبر تحمل مجموعة ملكية رقم {F.get('group','')}، قسم {F.get('section','')} على مخطط المسح العام "
            f"مساحتها الإجمالية {F.get('total_area','')}.")

def _when_phrase(day, month):
    day = (day or "").strip(); month = (month or "").strip()
    if day and month:
        return f"و في {day} من شهر {month}، "
    if day:
        return f"و في {day}، "
    if month:
        return f"و في شهر {month}، "
    return ""

def build_receive_par(F):
    hon = F.get("hon") or "السيد"
    female = hon == "السيدة"
    m = "المولودة" if female else "المولود"
    h = "الحاملة" if female else "الحامل"
    when = _when_phrase(F.get("receive_day_words", ""), F.get("receive_month", ""))
    id_type = str(F.get("id_type") or "بطاقة التعريف الوطنية").strip() or "بطاقة التعريف الوطنية"
    doc_adj = "الصادر" if "جواز" in id_type else "الصادرة"
    place = str(F.get("id_place") or "").strip()
    place_txt = (" عن " + ("بلدية " + place if ("بلدية" not in place and "دائرة" not in place and "مديرية" not in place and "مصلحة" not in place and "وزارة" not in place) else place)) if place else ""
    _yr = re.sub(r"\D", "", str(F.get("year") or ""))[:4] or "2026"
    _verb = "تقدمت" if female else "تقدم"
    return (f"عام ألفين و {core.year_words(_yr)} {when}{_verb} إلى مكتبنا {hon} {F.get('demandeur','')} "
            f"{m} بتاريخ {ar_date(F.get('birth_date',''))} بـ{F.get('birth_place','')}، {h} ل{id_type} رقم "
            f"{F.get('id_number','')} {doc_adj} بتاريخ {ar_date(F.get('id_date',''))}{place_txt} "
            f"و كلفنا بإعداد تقرير خبرة للعقار المبين أسفله.")

def _id_clause_fields(a):
    """One «- name، المولود بتاريخ …، الحامل ل… رقم …» bullet line like models 2646/3128."""
    hon = a.get("hon") or "السيد"
    female = hon == "السيدة"
    m = "المولودة" if female else "المولود"
    h = "الحاملة" if female else "الحامل"
    id_type = str(a.get("id_type") or "بطاقة التعريف الوطنية").strip() or "بطاقة التعريف الوطنية"
    doc_adj = "الصادر" if "جواز" in id_type else "الصادرة"
    place = str(a.get("id_place") or "").strip()
    place_txt = (" عن " + ("بلدية " + place if ("بلدية" not in place and "دائرة" not in place and "مديرية" not in place and "مصلحة" not in place and "وزارة" not in place) else place)) if place else ""
    return (f"- {str(a.get('name') or '').strip()}، {m} بتاريخ {ar_date(a.get('birth_date',''))} بـ{a.get('birth_place','')}، "
            f"{h} ل{id_type} رقم {a.get('id_number','')} {doc_adj} بتاريخ {ar_date(a.get('id_date',''))}{place_txt}.")

def build_receive_pars(F):
    """Multi-applicant receive section (models 2646/3128): intro «تقدم إلى مكتبنا كل من السيد:»،
    one bullet per ID holder, then «و كلفنا بإعداد تقرير خبرة…»."""
    apps = F.get("applicants") or []
    if len(apps) < 2:
        return [build_receive_par(F)]
    when = _when_phrase(F.get("receive_day_words", ""), F.get("receive_month", ""))
    _yr = re.sub(r"\D", "", str(F.get("year") or ""))[:4] or "2026"
    lines = [f"عام ألفين و {core.year_words(_yr)} {when}تقدم إلى مكتبنا كل من السيد:"]
    lines += [_id_clause_fields(a) for a in apps]
    lines.append("و كلفنا بإعداد تقرير خبرة للعقار المبين أسفله.")
    return lines

def build_inspect_par(F):
    day = (F.get('inspect_day_words') or '').strip(); month = (F.get('inspect_month') or '').strip()
    when = (f"في {day} من شهر {month}، " if day and month else (f"في {day}، " if day else (f"في شهر {month}، " if month else "")))
    who = "الطالبان" if len(F.get("applicants") or []) >= 2 else "الطالب"
    return (f"{when}انتقلنا رفقة {who} إلى العقار المعني "
            f"المتواجد ببلدية و دائرة {F.get('daira','')}، ولاية {F.get('wilaya','')} و قمنا بعملية الرفع الطبوغرافي.").replace("بعملة", "بعملية")

def _norm_txt(s):
    s = (s or "").replace("أ", "ا").replace("إ", "ا").replace("آ", "ا").replace("ى", "ي").replace("ة", "ه")
    return re.sub(r"[^\u0600-\u06FF0-9A-Za-z]+", "", s).lower()

def detect_commune(folder, extra=""):
    """Try to detect the commune from the folder name, a note/txt file, or drawing texts."""
    cs = core.load_communes()
    blob_parts = [extra, os.path.basename(folder.rstrip("\\/"))]
    try:
        for fn in os.listdir(folder):
            fp = os.path.join(folder, fn)
            if not os.path.isfile(fp): continue
            if os.path.splitext(fn)[1].lower() in (".txt", ".md", ".csv", ".cmd", ".ini", ".json"):
                try:
                    if os.path.getsize(fp) < 20000:
                        blob_parts.append(open(fp, encoding="utf-8", errors="ignore").read())
                except Exception:
                    pass
    except Exception:
        pass
    blob = _norm_txt(" ".join(blob_parts))
    best = None
    for c in cs:
        names = [c.get("display_ar"), c.get("name_ar"), c.get("arch_folder"), c.get("file_name"), c.get("name_fr")]
        for nm in names:
            n = _norm_txt(nm)
            if n and len(n) >= 4 and n in blob:
                # Prefer the commune named right after «بلدية/دائرة» and the most frequently
                # cited one (architect-stamp / office addresses mention other communes once);
                # length is only a last tie-breaker (never let a longer office town win).
                ctx = blob.count("بلديه" + n) + blob.count("دائره" + n)
                cnt = blob.count(n)
                # frequency first (architect-stamp town is cited once, the real commune several times);
                # «بلدية/دائرة × name» only breaks ties, then length
                score = (cnt, ctx > 0, len(n))
                if best is None or score > best[0]:
                    best = (score, c)
    if best:
        c = best[1]
        return {"co": c["co"], "name": c["display_ar"], "daira": c.get("daira_ar", ""), "wilaya": c.get("wilaya_ar", "") or "سطيف"}
    return None

def parse_sec_grp_texts(texts):
    """Extract (section, group) from explicit drawing texts like «مجموعة ملكية رقم 252 قسم 81»."""
    try:
        blob = " ".join(str(t or "") for t in texts)
        # convert Arabic-Indic digits if any
        tr = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")
        blob = blob.translate(tr)
        pats = [
            (r"مجموعة\s*ملكية\s*رقم\s*[:：]?\s*(\d+).{0,45}?قسم\s*[:：]?\s*(\d+)", "sg"),
            (r"قسم\s*[:：]?\s*(\d+).{0,45}?مجموعة\s*ملكية\s*رقم\s*[:：]?\s*(\d+)", "gs"),
            (r"il[oô]t\s*[:：]?\s*(\d+).{0,25}?sec(?:tion)?\s*[:：]?\s*(\d+)", "sg"),
        ]
        import re as _re
        for pat, order in pats:
            m = _re.search(pat, blob)
            if m:
                a, b = int(m.group(1)), int(m.group(2))
                if 1 <= a <= 9999 and 1 <= b <= 999:
                    return (b, a) if order == "sg" else (a, b)
    except Exception:
        pass
    return None


def _dwg_candidates(folder):
    """Any .dwg in the folder; generated outputs (PV*.dwg) are ignored when a real levant/
    working drawing exists. When PV.dwg is the ONLY DWG it is used as the levant source."""
    try:
        names = []; out = []
        for f in os.listdir(folder):
            if not f.lower().endswith(".dwg"):
                continue
            fp = os.path.join(folder, f)
            if not os.path.isfile(fp):
                continue
            try: mt = os.path.getmtime(fp)
            except Exception: mt = 0
            item = (mt, os.path.getsize(fp), fp)
            if f.lower().startswith("pv"):
                out.append(item)
            else:
                names.append(item)
        pool = names if names else out
        pool.sort(reverse=True)
        return [x[2] for x in pool]
    except Exception:
        return []

def find_levant_dwg(folder):
    """Find the raw levant drawing whatever its filename is (not only Dessin1.dwg).
    Validate by opening and checking for a survey frame + green parcel; fallback to first candidate."""
    cands = _dwg_candidates(folder)
    if not cands:
        return None
    fallback = cands[0]
    if len(cands) == 1:
        return fallback  # single DWG: no need to open/scan it twice (huge drawings are slow)
    try:
        acad = cadplan.attach()
    except Exception:
        return fallback
    for p in cands:
        try:
            was = cadplan.doc_exists(acad, p)
            doc = cadplan.open_or_get(acad, p)
            time.sleep(0.4)
            has_title = False
            try:
                info = cadplan._source_info(doc)
                try:
                    for i in range(doc.ModelSpace.Count):
                        e = doc.ModelSpace.Item(i)
                        if e.ObjectName in ("AcDbMText", "AcDbText"):
                            tx = cadplan.plain(str(e.TextString))
                            if "مطابقة الرفع" in tx or "بالخبرة مرفق" in tx:
                                has_title = True; break
                except Exception:
                    pass
            except Exception:
                info = {}
            if not was:
                try: doc.Close(False)
                except Exception: pass
            if has_title:
                continue  # a generated plan sheet (PV.dwg output), never a levant source
            if info.get("frame") and info.get("green_bb"):
                return p
        except Exception:
            continue
    return fallback

_ID_DOC_KW = ("carte", "identit", "identite", "cni", "idcard", "id_card", "badge", "بطاقة",
              "permis", "conduire", "رخصة", "سياقة", "جواز", "passeport", "passport", "passport")
_ID_DROP_KW = ("camscanner", "contract", "contrat", "acte", "عقد", "facture", "vente", "notaire")

def id_image_candidates(folder):
    """Pick likely identity documents (ID card / driver's licence / passport) in the folder.
    Accepts images AND PDF; excludes Google rasters, generated site/output images, contracts."""
    try:
        files = [f for f in os.listdir(folder) if os.path.isfile(os.path.join(folder, f))]
    except Exception:
        return []
    kw, other = [], []
    for fn in files:
        low = fn.lower()
        if not low.endswith((".jpg", ".jpeg", ".png", ".pdf")):
            continue
        if low in ("g.jpg", "gg.jpg", "g.jpeg", "gg.jpeg", "g.png", "gg.png", "pv_site.png") or low.startswith("pv_") or "google" in low or "sat" in low:
            continue
        is_kw = any(k in low for k in _ID_DOC_KW)
        if any(k in low for k in _ID_DROP_KW) and not is_kw:
            continue
        if is_kw:
            kw.append(fn)
        else:
            other.append(fn)
    kw.sort(key=lambda x: (0 if x.lower().endswith(".pdf") else 1, x))
    other.sort(key=lambda x: -os.path.getsize(os.path.join(folder, x)))
    return kw + other

def find_id_image(folder):
    c = id_image_candidates(folder)
    return os.path.join(folder, c[0]) if c else None

def _id_ocr_fields(fp):
    """OCR one identity document (image or PDF) and return normalized applicant dict or None."""
    try:
        if fp.lower().endswith(".pdf"):
            mime = "application/pdf"
        elif fp.lower().endswith(".png"):
            mime = "image/png"
        else:
            mime = "image/jpeg"
        b64 = base64.b64encode(open(fp, "rb").read()).decode()
        ocr = extract_id_card(b64, mime)
        if not ocr or ocr.get("error"):
            return None
        nm = ((ocr.get("nom") or "").strip() + " " + (ocr.get("prenom") or "").strip()).strip()
        nm = re.sub(r"\s+", " ", nm)
        if not nm or not re.search(r"[\u0621-\u064A]", nm):
            return None
        dt = str(ocr.get("id_type") or ocr.get("doc_type") or "").strip()
        if dt in ("", "غير محدد", "وثيقة"):
            dt = "بطاقة التعريف الوطنية"
        if not any(k in dt for k in ("بطاقة", "رخصة", "جواز", "تعريف", "سياقة", "سفر")):
            return None
        num = str(ocr.get("card_number") or ocr.get("id_number") or "").strip()
        if not num or len(re.sub(r"\D", "", num)) < 5:
            return None
        return {
            "name": nm, "hon": "السيد",
            "id_type": dt,
            "id_number": num,
            "id_date": str(ocr.get("id_date") or "").strip(),
            "id_place": str(ocr.get("id_place") or "").strip(),
            "birth_date": str(ocr.get("birth_date") or "").strip(),
            "birth_place": str(ocr.get("birth_place") or "").strip(),
            "source": os.path.basename(fp),
        }
    except Exception as ex:
        app_log("id ocr fields error " + repr(ex))
        return None

def collect_applicants(folder, limit=4):
    """OCR all identity-card files in the folder. More than one valid ID = more than one applicant
    (office models list them as «الطالبان:» with one receive bullet per applicant)."""
    out = []
    try:
        cands = id_image_candidates(folder)
    except Exception:
        return out
    # if there are keyword-named IDs, ignore generic unknown files (contracts/photos)
    kw = [f for f in cands if any(k in f.lower() for k in _ID_DOC_KW)]
    use = kw if kw else cands
    # natural file order: CARTE.pdf before CARTE 2.pdf (primary applicant first)
    def _id_key(s):
        stem = os.path.splitext(s.lower())[0]
        m = re.search(r"(\d+)\s*$", stem)
        base = re.sub(r"\s*\d+\s*$", "", stem).strip()
        return [base, int(m.group(1)) if m else 0]
    use = sorted(use, key=_id_key)
    for fn in use[:limit]:
        r = _id_ocr_fields(os.path.join(folder, fn))
        if not r:
            continue
        key = re.sub(r"\D", "", r.get("id_number") or "") or r.get("name")
        if any((re.sub(r"\D", "", x.get("id_number") or "") or x.get("name")) == key for x in out):
            continue
        out.append(r)
    # correct small OCR insertions by comparing with Latin owner tokens in the folder name
    # (e.g. DJABER -> جابر fixes OCR «جبابر»/«جابور»; keeps «جلال» when translit would spell «جالل»)
    try:
        lat_tokens = [t for t in re.findall(r"[A-Za-z]{3,}", os.path.basename(folder.rstrip("\\/"))) if t.upper() not in ("CARTE", "PHOTO", "SCAN", "IMAGE")]
        ar_hints = []
        for t in lat_tokens:
            ar = core.latin_to_arabic(t)
            if ar and len(ar) >= 3:
                ar_hints.append(ar)
        def _is_subseq(short, long_):
            it = iter(long_)
            return all(ch in it for ch in short)
        for r in out:
            toks = r["name"].split()
            changed = False
            for i, tk in enumerate(toks):
                for hint in ar_hints:
                    if tk != hint and len(tk) - len(hint) in (1, 2) and tk[0] == hint[0] and _is_subseq(hint, tk):
                        toks[i] = hint; changed = True; break
            if changed:
                r["name"] = " ".join(toks)
    except Exception:
        pass
    return out

_SCAN_CACHE = {}

def _fast_scan_dwg(doc, dwg_path=None):
    """Read only TEXT/MTEXT and green (color 3) LWPOLYLINE via AutoCAD selection filters.
    Huge architect drawings (9000+ entities) scan in seconds instead of minutes. Falls back to
    the plain full loop when the selection filter is unavailable."""
    texts = []; areas = []
    try:
        if dwg_path:
            st = os.stat(dwg_path)
            key = (os.path.abspath(dwg_path), int(st.st_mtime), int(st.st_size))
            if key in _SCAN_CACHE:
                c = _SCAN_CACHE[key]
                return list(c[0]), list(c[1]), True
        else:
            key = None
    except Exception:
        key = None
    try:
        import pythoncom
        from win32com.client import VARIANT
        try:
            doc.SelectionSets.Item("HS_INPUT_SCAN").Delete()
        except Exception:
            pass
        ss = doc.SelectionSets.Add("HS_INPUT_SCAN")
        try:
            # texts
            ss.Select(5, None, None,
                      VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_I2, [0]),
                      VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_VARIANT, ["MTEXT,TEXT"]))
            for i in range(ss.Count):
                try:
                    e = ss.Item(i)
                    t = cadplan.plain(str(e.TextString))
                    if t:
                        texts.append(t)
                except Exception:
                    pass
            # green polylines only (DXF 62 = color index 3)
            ss.Clear()
            try:
                ss.Select(5, None, None,
                          VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_I2, [0, 62]),
                          VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_VARIANT, ["LWPOLYLINE", 3]))
            except Exception:
                ss.Clear()
                ss.Select(5, None, None,
                          VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_I2, [0]),
                          VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_VARIANT, ["LWPOLYLINE"]))
            for i in range(ss.Count):
                try:
                    e = ss.Item(i)
                    a = float(e.Area)
                    if int(e.Color) == 3 and a > 5:
                        areas.append(round(a, 2))
                except Exception:
                    pass
        finally:
            try: ss.Delete()
            except Exception: pass
        if key is not None:
            _SCAN_CACHE[key] = (list(texts), list(areas))
        return texts, areas, True
    except Exception:
        return texts, areas, False


def parse_input_folder(folder, co_hint=None):
    """Read raw survey DWG (via AutoCAD COM) to detect highlighted (green) parcel area."""
    folder = folder.strip().strip('"')
    res = {"folder": folder, "files": [], "area": None, "exists": os.path.isdir(folder)}
    if not res["exists"]:
        return res
    res["files"] = [f for f in os.listdir(folder) if os.path.isfile(os.path.join(folder, f))]
    dwg = find_levant_dwg(folder)
    res["dwg"] = dwg
    dwg_texts = []
    info = None
    if dwg:
        try:
            acad = cadplan.attach()
            was = cadplan.doc_exists(acad, dwg)
            doc = cadplan.open_or_get(acad, dwg)
            time.sleep(0.6)
            ms = doc.ModelSpace
            areas = []
            _ftexts, areas, _fast_ok = _fast_scan_dwg(doc, dwg)
            if _fast_ok:
                dwg_texts.extend(_ftexts)
            else:
                for i in range(ms.Count):
                    try:
                        e = ms.Item(i)
                        if e.ObjectName == "AcDbPolyline":
                            col = int(e.Color)
                            a = float(e.Area)
                            if col == 3 and a > 5:
                                areas.append(round(a, 2))
                        elif e.ObjectName in ("AcDbMText", "AcDbText"):
                            t = cadplan.plain(str(e.TextString))
                            if t: dwg_texts.append(t)
                    except Exception:
                        pass
            _div_like0 = bool(
                any("تقسيم" in f for f in res["files"]) or
                any(("شهادة تقسيم" in t or "طلب شهادة تقسيم" in t or "الحالة الراهنة" in t) for t in dwg_texts)
            )
            _sg0 = parse_sec_grp_texts(dwg_texts)
            if _div_like0 and _sg0:
                # division dossier: explicit group/section in the drawing is authoritative and the
                # huge architect drawing need not be scanned by _source_info just to guess an area
                info = None
                res["detected_kind"] = "مسكن" if any(("مسكن" in t or "طابق" in t or "سكن" in t) for t in dwg_texts) else "قطعة أرض"
            else:
                try:
                    info = cadplan._source_info(doc)
                    if info.get("green_area"):
                        areas = [round(float(info["green_area"]), 2)]
                    res["detected_kind"] = info.get("parcel_kind") or ("مسكن في طور الإنجاز" if info.get("has_hatch") else "قطعة أرض")
                except Exception:
                    res["detected_kind"] = "قطعة أرض"
            if areas:
                res["area"] = fmt_area(max(areas))
            if not was:
                doc.Close(False)
        except Exception as ex:
            res["cad_error"] = str(ex)
    res["dwg_texts"] = dwg_texts[:40]
    try:
        res["division_like"] = bool(
            any("تقسيم" in f for f in res["files"]) or
            any(("شهادة تقسيم" in t or "طلب شهادة تقسيم" in t or "الحالة الراهنة" in t) for t in dwg_texts)
        )
    except Exception:
        res["division_like"] = False
    # commune: search folder name, note files, txt, and drawing texts — ignore architect/office
    # stamp lines that carry the architect's own town instead of the property's commune
    _stamp_kw = ("مكتب الدراسات", "المهندس المعماري", "مهندسة معمارية", "مهندس معماري",
                 "مسجل في الجدول الوطني", "Email:", "Tel:", "الهاتف", "هاتف:")
    _comm_texts = [t for t in dwg_texts if not any(k in t for k in _stamp_kw)]
    res["commune"] = detect_commune(folder, extra=" ".join(_comm_texts))
    if not res.get("commune") and co_hint:
        try:
            _c = core.get_commune(int(co_hint))
            if _c:
                res["commune"] = {"co": _c["co"], "name": _c.get("display_ar", ""),
                                  "daira": _c.get("daira_ar", ""), "wilaya": _c.get("wilaya_ar", "") or "سطيف"}
        except Exception:
            pass
    _sg = parse_sec_grp_texts(dwg_texts)
    if _sg:
        res["drawing_sec"], res["drawing_grp"] = _sg
    res["unit_k"] = 1.0
    if res.get("commune") and info and not _sg:
        # detect working-drawing units (normal levant 1 unit=1m; 1:500 paper DWG = 2 units/m)
        try:
            gp0 = pick_sat_image(folder, info)
            if gp0:
                k0, _g0 = detect_unit_k(dwg, gp0, res["commune"]["co"], info)
                res["unit_k"] = k0
                if abs(k0 - 1.0) > 1e-6:
                    info = cadplan._normalize_info(info, k0)
                    if info.get("green_area"):
                        res["area"] = fmt_area(float(info["green_area"]))
                    res["detected_kind"] = info.get("parcel_kind") or res.get("detected_kind")
        except Exception as ex:
            app_log("unit norm err " + repr(ex))
    try:
        fbase = os.path.basename(folder.rstrip("\\/"))
        fbase = re.sub(r"^\s*\d+\s*[-_.]\s*", "", fbase)
        res["demandeur_guess"] = core.latin_to_arabic(fbase)
    except Exception:
        res["demandeur_guess"] = ""
    # ID card image candidate inside the folder (never the generated site/Google rasters)
    res["id_images"] = id_image_candidates(folder)
    # auto search of the property using folder name + area
    res["candidates"] = []
    res["geo"] = None
    if res["commune"]:
        fname = os.path.basename(folder.rstrip("\\/"))
        fname = re.sub(r"^\s*\d+\s*[-_.]\s*", "", fname)  # drop leading reference number
        fast_c = None
        cands = None
        if _sg:
            try:
                fast_c = core.candidate_from_md(res["commune"]["co"], _sg[0], _sg[1], res.get("area"))
            except Exception:
                fast_c = None
            if fast_c:
                cands = [fast_c]
                res["match_method"] = "drawing_text"
                try:
                    _kl = core.kml_lookup_any(res["commune"]["co"], _sg[0], _sg[1])
                    if _kl:
                        _ctr = _kl.get("centroid") or [None, None]
                        res["geo"] = {"ok": True, "lat": _ctr[1], "lon": _ctr[0], "score": 1.0,
                                      "se": _sg[0], "il": _sg[1],
                                      "source": os.path.basename(_kl.get("source") or ""),
                                      "from": "drawing_text", "approx": True}
                except Exception:
                    pass
        if cands is None:
            cands = core.auto_find_property(res["commune"]["co"], fname, res.get("area"))
        # --- geolocate from the embedded Google image (authoritative) ---
        # (skipped when the drawing itself names an existing group/section: instant + exact)
        if not (fast_c and res.get("geo")):
            try:
                gp = pick_sat_image(folder, info)
                if gp and info:
                    g = locate.locate(info, gp, res["commune"]["co"])
                    res["geo"] = g
                    if g and g.get("ok") and g.get("se") and g.get("il"):
                        gc = core.candidate_from_md(res["commune"]["co"], g["se"], g["il"], res.get("area"))
                        if gc:
                            cands = [c for c in cands if not (int(c["sec"]) == int(g["se"]) and int(c["grp"]) == int(g["il"]))]
                            cands.insert(0, gc)
            except Exception as ex:
                res["geo"] = {"ok": False, "error": str(ex)}
        # --- urban survey-plan match: coordinates FIRST (point-in-polygon on the urban KMZ),
        # then shape+area fallback.  This is authoritative for urban properties whose owner name
        # is not in the MDB (or when the folder name only matches a distant namesake).
        try:
            if info:
                g0 = res.get("geo") if (res.get("geo") and res["geo"].get("ok")) else None
                geo_arg = g0 if g0 else None
                uc = core.match_urban_plan(res["commune"]["co"], info, res.get("area"), geo=geo_arg)
                if uc and uc[0].get("match_method") == "urban_plan_geo":
                    cands = uc
                    res["match_method"] = "urban_plan_geo"
                elif not cands and uc:
                    cands = uc
                    res["match_method"] = uc[0].get("match_method") or "urban_plan"
        except Exception as ex:
            app_log("urban geo match error: " + repr(ex))
        for cd in cands:
            try:
                kl = core.kml_lookup_any(res["commune"]["co"], cd["sec"], cd["grp"])
                cd["kml"] = {"found": True, "centroid": kl["centroid"], "google_url": kl["google_url"],
                             "google_sat": kl["google_sat"], "source": kl.get("source")} if kl else {"found": False}
            except Exception:
                cd["kml"] = {"found": False}
        # when the urban coordinate match replaced a rural namesake, report the urban section/group
        # in geo too (lat/lon/score remain the true geolocated point)
        try:
            if cands and cands[0].get("match_method") == "urban_plan_geo" and res.get("geo") and res["geo"].get("ok"):
                res["geo"]["se"] = cands[0].get("sec")
                res["geo"]["il"] = cands[0].get("grp")
                res["geo"]["source"] = (cands[0].get("kml") or {}).get("source") or os.path.basename((core._urban_kml_for(res["commune"]["co"]) or ""))
                res["geo"]["from"] = "google+urban_plan"
        except Exception:
            pass
        # fallback for urban properties whose owner name is not found in the MDB:
        # match the levant parcel against the urban survey plan (ain oulmene urbain) by shape + area
        if not cands and res.get("commune") and info and not res.get("match_method"):
            try:
                uc = core.match_urban_plan(res["commune"]["co"], info, res.get("area"))
                if uc:
                    cands = uc
                    res["match_method"] = "urban_plan"
                    # the urban survey-plan match also gives us the property's geographic location
                    # (parcel centroid) even when the Google image itself cannot be geolocated
                    if not (res.get("geo") and res["geo"].get("ok")):
                        c0 = uc[0]
                        try:
                            kl = core.kml_lookup_any(res["commune"]["co"], c0.get("sec"), c0.get("grp"))
                        except Exception:
                            kl = None
                        ctr = (kl or {}).get("centroid")
                        if ctr and len(ctr) >= 2:
                            lon0, lat0 = float(ctr[0]), float(ctr[1])
                            res["geo"] = {"ok": True, "lat": lat0, "lon": lon0,
                                          "score": float(c0.get("ratio") or 1.0),
                                          "se": c0.get("sec"), "il": c0.get("grp"),
                                          "source": os.path.basename((kl or {}).get("source") or ""),
                                          "from": "urban_plan", "approx": True}
            except Exception as ex:
                app_log("urban match error: " + repr(ex))
        res["candidates"] = cands
        # geographic fallback: if the Google image could not be geolocated, use the cadastral
        # group centroid so old-plan lookup works anyway (centroid is enough for the old sheets)
        if cands and not (res.get("geo") and res["geo"].get("ok")):
            try:
                c0 = cands[0]
                kl = core.kml_lookup_any(res["commune"]["co"], c0.get("sec"), c0.get("grp"))
                ctr = (kl or {}).get("centroid")
                if ctr and len(ctr) >= 2:
                    res["geo"] = {"ok": True, "lat": float(ctr[1]), "lon": float(ctr[0]),
                                  "score": float(c0.get("ratio") or 1.0),
                                  "se": c0.get("sec"), "il": c0.get("grp"),
                                  "source": os.path.basename((kl or {}).get("source") or ""),
                                  "from": "parcel_centroid", "approx": True}
            except Exception:
                pass
    # physical boundary labels read from the levant + Google context (neighbour house / wadi / road)
    res["boundary_suggest"] = {}
    try:
        if res.get("dwg") and res.get("commune") and not res.get("division_like"):
            sat = pick_sat_image(folder, info)
            res["boundary_suggest"] = cadplan.suggest_physical_boundaries_file(
                res["dwg"], res["commune"]["co"], sat, unit_k=res.get("unit_k", 1.0))
    except Exception as ex:
        res["boundary_suggest"] = {}
    return res

_AR_MONTHS = {1: "جانفي", 2: "فيفري", 3: "مارس", 4: "أفريل", 5: "ماي", 6: "جوان",
              7: "جويلية", 8: "أوت", 9: "سبتمبر", 10: "أكتوبر", 11: "نوفمبر", 12: "ديسمبر"}
_AR_MONTHS_LONG = {1: "جانفي", 2: "فيفري", 3: "مارس", 4: "أفريل", 5: "ماي", 6: "جوان",
                   7: "جويلية", 8: "أوت", 9: "سبتمبر", 10: "أكتوبر", 11: "نوفمبر", 12: "ديسمبر"}
_AR_DAY_WORDS = {1: "الأول", 2: "الثاني", 3: "الثالث", 4: "الرابع", 5: "الخامس", 6: "السادس",
                 7: "السابع", 8: "الثامن", 9: "التاسع", 10: "العاشر", 11: "الحادي عشر",
                 12: "الثاني عشر", 13: "الثالث عشر", 14: "الرابع عشر", 15: "الخامس عشر",
                 16: "السادس عشر", 17: "السابع عشر", 18: "الثامن عشر", 19: "التاسع عشر",
                 20: "العشرون", 21: "الحادي والعشرون", 22: "الثاني والعشرون", 23: "الثالث والعشرون",
                 24: "الرابع والعشرون", 25: "الخامس والعشرون", 26: "السادس والعشرون",
                 27: "السابع والعشرون", 28: "الثامن والعشرون", 29: "التاسع والعشرون",
                 30: "الثلاثون", 31: "الحادي والثلاثون"}
_DAY_NUM = {
    "الاول": 1, "اول": 1, "الحادي": 1, "الحاديه": 1, "واحد": 1, "واحده": 1,
    "الثاني": 2, "الثانيه": 2, "اثنان": 2, "اثنين": 2,
    "الثالث": 3, "الثالثه": 3, "ثلاثه": 3,
    "الرابع": 4, "الرابعه": 4, "اربعه": 4,
    "الخامس": 5, "الخامسه": 5, "خمسه": 5,
    "السادس": 6, "السادسه": 6, "سته": 6,
    "السابع": 7, "السابعه": 7, "سبعه": 7,
    "الثامن": 8, "الثامنه": 8, "ثمانيه": 8,
    "التاسع": 9, "التاسعه": 9, "تسعه": 9,
    "العاشر": 10, "العاشره": 10, "عشره": 10,
    "الحادي عشر": 11, "الحاديه عشر": 11, "الحادي عشرة": 11,
    "الثاني عشر": 12, "الثانيه عشر": 12, "الثاني عشرة": 12, "اثنا عشر": 12,
    "الثالث عشر": 13, "الثالثه عشر": 13, "ثلاثة عشر": 13,
    "الرابع عشر": 14, "الرابعه عشر": 14, "اربعة عشر": 14,
    "الخامس عشر": 15, "الخامسه عشر": 15, "خمسة عشر": 15,
    "السادس عشر": 16, "السادسه عشر": 16, "ستة عشر": 16,
    "السابع عشر": 17, "السابعه عشر": 17, "سبعة عشر": 17,
    "الثامن عشر": 18, "الثامنه عشر": 18, "ثمانية عشر": 18,
    "التاسع عشر": 19, "التاسعه عشر": 19, "تسعة عشر": 19,
    "العشرون": 20, "العشرين": 20, "عشرون": 20, "عشرين": 20,
    "الحادي والعشرون": 21, "الحادي والعشرين": 21,
    "الثاني والعشرون": 22, "الثاني والعشرين": 22,
    "الثالث والعشرون": 23, "الثالث والعشرين": 23,
    "الرابع والعشرون": 24, "الرابع والعشرين": 24,
    "الخامس والعشرون": 25, "الخامس والعشرين": 25,
    "السادس والعشرون": 26, "السادس والعشرين": 26,
    "السابع والعشرون": 27, "السابع والعشرين": 27,
    "الثامن والعشرون": 28, "الثامن والعشرين": 28,
    "التاسع والعشرون": 29, "التاسع والعشرين": 29,
    "الثلاثون": 30, "الثلاثين": 30, "ثلاثون": 30, "ثلاثين": 30,
    "الحادي والثلاثون": 31, "الحادي والثلاثين": 31,
}
_MONTH_NUM = {"جانفي": 1, "يناير": 1, "فيفري": 2, "فبراير": 2, "مارس": 3,
              "افريل": 4, "أفريل": 4, "ابريل": 4, "أبريل": 4, "ماي": 5, "مايو": 5,
              "جوان": 6, "يونيو": 6, "جويلية": 7, "يوليو": 7, "اوت": 8, "أوت": 8,
              "اغسطس": 8, "أغسطس": 8, "سبتمبر": 9, "اكتوبر": 10, "أكتوبر": 10,
              "نوفمبر": 11, "ديسمبر": 12}

def _ar_norm(t):
    t = str(t or "").strip()
    t = re.sub(r"[\u064B-\u065F\u0670\u0640]", "", t)
    t = t.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا").replace("ى", "ي").replace("ة", "ه")
    return re.sub(r"\s+", " ", t).strip()

def ar_day_num(v):
    s = _ar_norm(v)
    if not s:
        return None
    s2 = s.replace("وال", " و ال")
    if s in _DAY_NUM:
        return _DAY_NUM[s]
    # digits (latin or arabic-indic)
    sdig = s.translate(str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789"))
    if re.fullmatch(r"\d{1,2}", sdig):
        n = int(sdig)
        return n if 1 <= n <= 31 else None
    for k, n in _DAY_NUM.items():
        if k == s or k in s:
            return n
    return None

def ar_month_num(v):
    s = _ar_norm(v)
    if not s:
        return None
    sdig = s.translate(str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789"))
    if re.fullmatch(r"\d{1,2}", sdig):
        n = int(sdig)
        return n if 1 <= n <= 12 else None
    for k, n in _MONTH_NUM.items():
        if _ar_norm(k) == s or _ar_norm(k) in s:
            return n
    return None

def ar_day_words(n):
    try:
        return _AR_DAY_WORDS.get(int(n), str(n))
    except Exception:
        return str(n)


def ar_date(v):
    """Word dates: month ALWAYS in Arabic letters, never a number: 1988-09-11 -> 11 سبتمبر 1988."""
    s = str(v or "").strip()
    if not s:
        return s
    # yyyy-mm-dd / yyyy/mm/dd (also with spaces)
    m = re.match(r"^(\d{4})\s*[/\-.]\s*(\d{1,2})\s*[/\-.]\s*(\d{1,2})$", s)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 1 <= mo <= 12 and 1 <= d <= 31:
            return f"{d:02d} {_AR_MONTHS_LONG[mo]} {y}"
    # dd-mm-yyyy / dd/mm/yyyy
    m = re.match(r"^(\d{1,2})\s*[/\-.]\s*(\d{1,2})\s*[/\-.]\s*(\d{4})$", s)
    if m:
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 1 <= mo <= 12 and 1 <= d <= 31:
            return f"{d:02d} {_AR_MONTHS_LONG[mo]} {y}"
    return s

def ar_dates_text(t):
    """Replace any ISO yyyy-mm-dd date inside a text with day + Arabic month letters + year."""
    try:
        return re.sub(r"(\d{4})\s*[/\-.]\s*(\d{1,2})\s*[/\-.]\s*(\d{1,2})",
                      lambda m: ar_date(m.group(0)), str(t or ""))
    except Exception:
        return t

CONTRACT_CACHE = os.path.join(APP_DIR, "data", "contract_cache.json")
CONTRACT_TMP = os.path.join(APP_DIR, "data", "contract_tmp")

def _deepseek_key():
    env_path = os.path.expanduser(r"~/AppData/Local/hermes/.env")
    if os.path.exists(env_path):
        m = re.search(r"DEEPSEEK_API_KEY\s*=\s*\"?([^\"\s]+)", open(env_path, encoding="utf-8", errors="ignore").read())
        if m:
            return m.group(1)
    return None

def _deepseek_vision_multi_json(prompt, images, max_tokens=8000, timeout=180):
    """Send one prompt with multiple images [(b64, mime), ...] to DeepSeek vision and parse JSON."""
    key = _deepseek_key()
    if not key:
        return {"error": "مفتاح DEEPSEEK_API_KEY غير موجود"}
    content = [{"type": "text", "text": prompt}]
    for b64, mime in (images or []):
        if b64:
            content.append({"type": "image_url", "image_url": {"url": f"data:{mime};base64,{b64}"}})
    if len(content) < 2:
        return {"error": "لا توجد صور مرفقة للمقارنة البصرية"}
    body = {"model": "deepseek-flash", "reasoning_effort": "low", "max_tokens": max_tokens,
            "messages": [{"role": "user", "content": content}]}
    req = urllib.request.Request("https://api.deepseek.com/v1/chat/completions", data=json.dumps(body).encode(),
                                 headers={"Authorization": "Bearer " + key, "Content-Type": "application/json"})
    try:
        resp = json.load(urllib.request.urlopen(req, timeout=timeout))
        txt = resp["choices"][0]["message"]["content"] or ""
        m = re.search(r"\{.*\}", txt, re.S)
        if m:
            try:
                return json.loads(m.group(0))
            except Exception:
                s2 = re.sub(r"^```(?:json)?|```$", "", txt.strip(), flags=re.M).strip()
                try:
                    return json.loads(s2)
                except Exception:
                    pass
        return {"raw": txt}
    except Exception as ex:
        return {"error": str(ex)}

def _deepseek_vision_json(prompt, b64, mime="image/png", max_tokens=16000):
    return _deepseek_vision_multi_json(prompt, [(b64, mime)], max_tokens=max_tokens, timeout=180)

def _contract_candidates(folder):
    """Find a contract document in the dossier (PDF first, then page-like scan images)."""
    try:
        names = [f for f in os.listdir(folder) if os.path.isfile(os.path.join(folder, f))]
    except Exception:
        return []
    pdfs = []
    imgs = []
    for fn in names:
        low = fn.lower()
        fp = os.path.join(folder, fn)
        if low.endswith(".pdf"):
            if not any(k in low for k in _ID_DOC_KW):
                pdfs.append(fp)
            continue
        if low.endswith((".jpg", ".jpeg", ".png")):
            if low in ("g.jpg", "gg.jpg", "g.jpeg", "gg.jpeg") or "google" in low or "pv_site" in low or (low.startswith("pv") and "site" in low):
                continue
            kw = any(k in low for k in ("عقد", "contract", "contrat", "acte", "وعد", "هبة", "بيع", "notaire", "موثق", "camscanner"))
            if any(k in low for k in _ID_DOC_KW):
                continue
            portrait = False
            try:
                from PIL import Image
                with Image.open(fp) as im:
                    w, h = im.size
                    portrait = h >= w * 1.15 and max(w, h) >= 700
            except Exception:
                portrait = False
            if kw or portrait:
                try: sz = os.path.getsize(fp)
                except Exception: sz = 0
                # scanned contracts (CamScanner / phone photos) are often 80-300 KB: keep them all
                if sz >= 40000 and (kw or portrait):
                    imgs.append((0 if kw else 1, -sz, fp))
    # prefer keyword-named, then largest; PDFs first
    pdfs.sort(key=lambda x: (0 if any(k in os.path.basename(x).lower() for k in ("عقد", "contract", "acte", "وعد", "camscanner")) else 1, -os.path.getsize(x)))
    imgs.sort()
    return pdfs + [x[2] for x in imgs]

def _render_pdf_first_page(pdf_path):
    try:
        import fitz  # PyMuPDF
    except Exception:
        try:
            import pymupdf as fitz
        except Exception as ex:
            raise RuntimeError("PyMuPDF غير مثبت: " + str(ex))
    os.makedirs(CONTRACT_TMP, exist_ok=True)
    doc = fitz.open(pdf_path)
    try:
        if doc.page_count < 1:
            raise RuntimeError("PDF فارغ")
        pg = doc[0]
        out = os.path.join(CONTRACT_TMP, f"contract_{abs(hash(pdf_path)) % 100000000}.png")
        pix = pg.get_pixmap(dpi=170)
        pix.save(out)
        return out
    finally:
        try: doc.close()
        except Exception: pass

def _norm_contract(c):
    if not isinstance(c, dict):
        return None
    out = dict(c)
    ct = str(out.get("contract_type") or out.get("type") or "").strip()
    ct = re.sub(r"^عقد\s+", "", ct)
    ct = re.sub(r"\s+", " ", ct).strip(" .،:")
    if "وعد" in ct:
        ct = "وعد بالبيع"
    elif "هبة" in ct or "هبه" in ct:
        ct = "هبة"
    elif "بيع" in ct:
        ct = "بيع"
    out["contract_type"] = ct
    # date -> day month year
    date_text = ""
    ds = str(out.get("date") or "").strip()
    m = re.search(r"(\d{4})[/\-.](\d{1,2})[/\-.](\d{1,2})", ds)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 1 <= mo <= 12:
            date_text = f"{d:02d} {_AR_MONTHS[mo]} {y}"
    if not date_text:
        dt = str(out.get("date_text") or "").strip()
        dt = dt.replace("افريل", "أفريل").replace("اوت", "أوت").replace("اكتوبر", "أكتوبر").replace("سبتمبر", "سبتمبر")
        m2 = re.search(r"(\d{1,2})\s+([^\d]+?)\s+(\d{4})", dt)
        if m2:
            date_text = f"{int(m2.group(1)):02d} {m2.group(2).strip()} {m2.group(3)}"
        elif dt:
            date_text = dt
    out["date_text"] = date_text
    num = str(out.get("number") or "").strip()
    num = re.sub(r"\s*/\s*", "/", num)
    num = re.sub(r"\s+", "", num)
    # Algerian notary acts: «رقم العقد/الوثيقة» is sequence/year (e.g. 2627/2023); fix swapped OCR
    mswap = re.fullmatch(r"((?:19|20)\d{2})/(\d{1,6})", num)
    if mswap:
        num = mswap.group(2) + "/" + mswap.group(1)
    out["number"] = num.strip(".، ")
    nt = str(out.get("notary") or "").strip()
    nt = re.sub(r"^(?:للأستاذة|للأستاذ|الأستاذة|الأستاذ|السيدة|السيد)\s+", "", nt).strip()
    nt = re.sub(r"\s+", " ", nt)
    if nt.endswith("ه") and len(nt) > 3:
        nt = nt[:-1] + "ة" if not nt.endswith("اه") and not nt.endswith("يه") else nt
    out["notary"] = nt
    return out

def extract_contract(folder):
    """OCR candidate contract pages in the folder (cached per file) and return the first real contract.
    Tries every plausible scan, not only the first, because ID-card photos or other scans may come first."""
    cands = _contract_candidates(folder or "")
    if not cands:
        return None
    cache = {}
    try:
        if os.path.exists(CONTRACT_CACHE):
            cache = json.load(open(CONTRACT_CACHE, encoding="utf-8"))
    except Exception:
        cache = {}
    prompt = (
        "هذه صفحة قد تكون عقد توثيق جزائري (وعد بالبيع، بيع، هبة...) وقد تكون بطاقة تعريف أو وثيقة أخرى. اقرأها بدقة وأعد JSON فقط دون شرح:\n"
        "{\n"
        " \"contract_type\": نوع العقد كما هو مكتوب في خانة «طبيعة العقد» أو العنوان: وعد بالبيع / بيع / هبة، وإذا لم تكن الصفحة عقداً اتركها فارغة \"\",\n"
        " \"date\": تاريخ تحرير هذا العقد الموجود أعلى الصفحة (خانة التاريخ) بصيغة YYYY-MM-DD، وليس تاريخ بيع قديم مذكور داخل النص,\n"
        " \"date_text\": نفس التاريخ بالحروف مثل 02 ديسمبر 2026,\n"
        " \"number\": رقم العقد/الوثيقة كما هو مكتوب أعلى الصفحة (مثل 4108/2026),\n"
        " \"notary\": اسم الموثق/الأستاذة فقط بدون كلمة الأستاذ مثل قبال ثورية أو بن تركي بوادي,\n"
        " \"office\": نوع المكتب مثل المكتب العمومي للتوثيق,\n"
        " \"owner\": اسم مالك العقار أو الموعود له إن كان هو المقصود بالتمليك,\n"
        " \"parties\": \"الواعد والموعود له أو البائع والمشتري\"\n"
        "}\n"
        "أعد JSON فقط."
    )
    for fp in cands[:6]:
        try:
            st = os.stat(fp)
            key = f"{fp}|{int(st.st_mtime)}|{st.st_size}"
        except Exception:
            key = fp
        cached = cache.get(key)
        if isinstance(cached, dict):
            if cached.get("contract_type"):
                return _norm_contract(cached) or cached
            if cached.get("_no_contract"):
                continue
        try:
            low = fp.lower()
            if low.endswith(".pdf"):
                img = _render_pdf_first_page(fp)
                mime = "image/png"
                src = img
            else:
                mime = "image/png" if low.endswith(".png") else "image/jpeg"
                src = fp
            b64 = base64.b64encode(open(src, "rb").read()).decode()
        except Exception as ex:
            app_log("contract open error: " + repr(ex))
            continue
        raw = _deepseek_vision_json(prompt, b64, mime, max_tokens=16000)
        norm = _norm_contract(raw)
        if not norm:
            norm = {"error": "تعذر قراءة العقد"}
        norm["source"] = fp
        if norm.get("contract_type"):
            try:
                os.makedirs(os.path.dirname(CONTRACT_CACHE), exist_ok=True)
                cache[key] = norm
                json.dump(cache, open(CONTRACT_CACHE, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
            except Exception:
                pass
            app_log("contract found " + fp + " -> " + str(norm.get("contract_type")) +
                    " " + str(norm.get("number")) + " " + str(norm.get("date_text")))
            return norm
        #ليست عقداً (مثل بطاقة التعريف أو وثيقة أخرى): احفظها كسلبية وجرّب المرشح التالي
        if not norm.get("error"):
            try:
                cache[key] = {"_no_contract": True, "source": fp}
                json.dump(cache, open(CONTRACT_CACHE, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
            except Exception:
                pass
    return None

def build_contract_legal(demandeur, hon, c):
    """Build the legal-nature sentence from the contract fields (like office models)."""
    if not isinstance(c, dict):
        return ""
    typ = (c.get("contract_type") or "").strip()
    if not typ:
        return ""
    typ_phrase = typ if typ.startswith("عقد") else ("عقد " + typ)
    name = (demandeur or "").strip()
    if (not name) or re.fullmatch(r"\s*\d+\s*", name) or not re.search(r"[\u0621-\u064A]", name):
        name = (c.get("owner") or "").strip()
    name = re.sub(r"^(?:السيد|السيدة|الأستاذ|الأستاذة)\s+", "", name).strip()
    if not name:
        return ""
    title = "السيدة" if (hon or "").strip() == "السيدة" else "السيد"
    s = f"العقار ملك {title} {name} بموجب {typ_phrase} محرر من طرف المكتب العمومي للتوثيق"
    nt = (c.get("notary") or "").strip()
    if nt:
        raw_nt = str(c.get("notary") or "")
        tokens = nt.split()
        _fem_names = {"فاطمة", "زكية", "عائشة", "خديجة", "نورة", "نادية", "سميرة", "أميرة", "كريمة", "حليمة", "ثورية", "مريم", "زينب", "سعاد", "حسنة", "فريدة", "أمل", "إيمان", "سارة", "ليندة", "نسيمة", "يمينة", "صليحة", "وهيبة", "نبيلة", "لطيفة", "رقية", "جميلة", "حورية", "آسية", "سناء", "وسيلة", "مليكة", "صورية"}
        fem = ("الأستاذة" in raw_nt or "للأستاذة" in raw_nt or "السيدة" in raw_nt
               or (bool(tokens) and (tokens[-1] in _fem_names or (len(tokens) >= 2 and tokens[0] in _fem_names))))
        s += (" للأستاذة " if fem else " للأستاذ ") + nt
    if c.get("date_text"):
        s += " بتاريخ " + c["date_text"]
    if c.get("number"):
        s += "، رقم " + c["number"]
    s += "."
    return s

def _normalize_id_media(b64, mime="image/jpeg"):
    """Convert an uploaded identity document to a JPEG image. Supports PDF (first page) and images."""
    mt = (mime or "").lower()
    is_pdf = ("pdf" in mt) or (str(b64).lstrip().startswith("JVBERi"))
    if not is_pdf:
        return b64, mime
    try:
        import fitz  # PyMuPDF
    except Exception:
        import pymupdf as fitz
    import io
    raw = base64.b64decode(b64)
    doc = fitz.open(stream=raw, filetype="pdf")
    if doc.page_count < 1:
        raise RuntimeError("ملف PDF فارغ")
    page = doc[0]
    pix = page.get_pixmap(matrix=fitz.Matrix(2.6, 2.6), alpha=False)
    from PIL import Image as _PILImage
    im = _PILImage.frombytes("RGB", [pix.width, pix.height], pix.samples)
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=92)
    return base64.b64encode(buf.getvalue()).decode(), "image/jpeg"

def extract_id_card(b64, mime="image/jpeg"):
    try:
        b64, mime = _normalize_id_media(b64, mime)
    except Exception as ex:
        return {"error": "تعذر قراءة PDF: " + str(ex)}
    env_path = os.path.expanduser(r"~/AppData/Local/hermes/.env")
    key = None
    if os.path.exists(env_path):
        m = re.search(r"DEEPSEEK_API_KEY\s*=\s*\"?([^\"\s]+)", open(env_path, encoding="utf-8", errors="ignore").read())
        if m: key = m.group(1)
    if not key:
        return {"error": "مفتاح DEEPSEEK_API_KEY غير موجود"}
    prompt = ("اقرأ وثيقة الهوية الجزائرية في الصورة، وهي إما بطاقة التعريف الوطنية أو رخصة السياقة أو جواز السفر، "
              "وأرجع JSON فقط بالمفاتيح: "
              "doc_type (نوع الوثيقة بالضبط: «بطاقة التعريف الوطنية» أو «رخصة السياقة» أو «جواز السفر»), "
              "nom (اللقب بالعربية), prenom (الاسم بالعربية), nom_fr, prenom_fr, "
              "birth_date (YYYY-MM-DD), birth_place (مكان الميلاد), "
              "id_number (رقم الوثيقة كما هو مطبوع: الرقم القصير لبطاقة التعريف عادة 9 أرقام؛ أو رقم رخصة السياقة؛ أو رقم جواز السفر مع حروفه), "
              "card_number (نفس الرقم إن كانت بطاقة تعريف وطنية فقط), "
              "id_date (تاريخ إصدار/تسليم الوثيقة بصيغة YYYY-MM-DD وليس تاريخ انتهاء الصلاحية), "
              "id_expiry (تاريخ انتهاء الصلاحية إن وجد YYYY-MM-DD), "
              "id_place (مكان الإصدار: البلدية أو الجهة/المصلحة التي أصدرت الوثيقة). "
              "في بطاقة التعريف الوطنية ممنوع وضع رقم التعريف الوطني الطويل (18-20 رقماً) في id_number؛ أما في جواز السفر فرقم الجواز قد يحتوي حروفاً. "
              "إن لم يظهر حقل فاتركه نصاً فارغاً. أعد JSON فقط دون شرح.")
    # Some ID photos are taken rotated (portrait image with the card sideways): try upright
    # plus ±90° rotations; low reasoning + max_tokens 16000 is required by deepseek-flash
    # vision (4000 tokens returns an empty content after reasoning).
    variants = [(b64, mime)]
    try:
        import io as _io
        from PIL import Image as _PILImage
        _im = _PILImage.open(_io.BytesIO(base64.b64decode(b64))).convert("RGB")
        if _im.height > _im.width * 1.2:
            variants = []
            for _ang in (90, -90):
                _b = _io.BytesIO()
                _im.rotate(_ang, expand=True).save(_b, "JPEG", quality=90)
                variants.append((base64.b64encode(_b.getvalue()).decode(), "image/jpeg"))
            variants.append((b64, mime))
    except Exception:
        pass
    try:
        txt = ""
        for b64v, mimev in variants:
            body = {"model": "deepseek-flash", "reasoning_effort": "low", "max_tokens": 16000,
                    "messages": [{"role": "user", "content": [
                        {"type": "text", "text": prompt},
                        {"type": "image_url", "image_url": {"url": f"data:{mimev};base64,{b64v}"}}]}]}
            req = urllib.request.Request("https://api.deepseek.com/v1/chat/completions", data=json.dumps(body).encode(),
                                         headers={"Authorization": "Bearer " + key, "Content-Type": "application/json"})
            resp = json.load(urllib.request.urlopen(req, timeout=120))
            txt = (resp["choices"][0]["message"].get("content") or "").strip()
            if txt:
                break
        m = re.search(r"\{.*\}", txt, re.S)
        if m:
            res = json.loads(m.group(0))
            if isinstance(res, dict):
                _dt_raw = str(res.get("doc_type") or res.get("id_type") or "").strip().lower()
                if any(k in _dt_raw for k in ("passeport", "passport", "جواز")):
                    _dtype = "جواز السفر"
                elif any(k in _dt_raw for k in ("permis", "conduire", "رخصة", "سياق")):
                    _dtype = "رخصة السياقة"
                else:
                    _dtype = "بطاقة التعريف الوطنية"
                res["id_type"] = _dtype
                res["doc_type"] = _dtype
                for k in ("id_number", "card_number"):
                    if res.get(k):
                        res[k] = re.sub(r"\s+", "", str(res[k]))
                short_num = str(res.get("card_number") or "").strip()
                cur_num = str(res.get("id_number") or "").strip()
                if _dtype == "بطاقة التعريف الوطنية":
                    # Word must ALWAYS use the short top card number, never the long NIN
                    if short_num:
                        res["id_number"] = short_num
                    elif cur_num and len(re.sub(r"\D", "", cur_num)) > 12:
                        # model returned the long national number only — reject it
                        res["id_number"] = ""
                elif cur_num:
                    res["id_number"] = cur_num
                if res.get("id_place"):
                    res["id_place"] = re.sub(r"^\s*(?:بلدية|دائرة)\s+", "", str(res["id_place"])).strip()
                for k in ("birth_place", "id_place"):
                    if res.get(k):
                        res[k] = re.sub(r"عين\s*و\s*ل?معان", "عين ولمان", str(res[k])).strip()
            return res
        return {"raw": txt}
    except Exception as ex:
        return {"error": str(ex)}

def pick_folder_dialog():
    """Show the native Windows folder picker (tkinter) in a subprocess."""
    code = ("import tkinter as tk\n"
            "from tkinter import filedialog\n"
            "r = tk.Tk(); r.withdraw()\n"
            "try: r.wm_attributes('-topmost', True)\n"
            "except Exception: pass\n"
            "p = filedialog.askdirectory(title='اختر مجلد العقار (مخطط الرفع + صورة Google + وثيقة الهوية)')\n"
            "print(p or '')\n")
    try:
        si = subprocess.STARTUPINFO()
        si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        out = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, timeout=600,
                             startupinfo=si, encoding="utf-8", errors="ignore")
        return (out.stdout or "").strip().splitlines()[-1] if (out.stdout or "").strip() else ""
    except Exception:
        return ""

class Handler(BaseHTTPRequestHandler):
    server_version = "ExpertiseHelper/1.0"
    def log_message(self, fmt, *args): pass

    def _send(self, code, body, ctype):
        if isinstance(body, str): body = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _json(self, obj, code=200):
        self._send(code, json.dumps(_json_clean(obj), ensure_ascii=False), "application/json; charset=utf-8")

    def _read_json(self):
        n = int(self.headers.get("Content-Length") or 0)
        raw = self.rfile.read(n) if n else b"{}"
        return json.loads(raw.decode("utf-8"))

    def do_GET(self):
        u = urlparse(self.path); qs = parse_qs(u.query); path = u.path
        try:
            if path == "/api/health":
                return self._json({"ok": True, "pid": os.getpid()})
            if path in ("/", "/index.html"):
                return self._send(200, open(UI_FILE, "rb").read(), "text/html; charset=utf-8")
            if path == "/api/communes":
                cs = core.load_communes()
                return self._json([{"co": c["co"], "name": c["display_ar"], "fr": c["file_name"],
                                    "arch": c.get("arch_folder"), "kmz": bool(c.get("kmz")), "dwg": len(c.get("dwgs") or []),
                                    "daira": c.get("daira_ar", ""), "wilaya": c.get("wilaya_ar", "")} for c in cs])
            if path == "/api/sections":
                co = int(qs.get("co", ["0"])[0])
                m = core.load_mdb(co)
                secs = sorted(set(m.get("sections") or []))
                return self._json(secs)
            if path == "/api/search":
                co = int(qs.get("co", ["0"])[0]); sec = int(qs.get("sec", ["0"])[0]); grp = int(qs.get("grp", ["0"])[0])
                c = core.get_commune(co)
                md = core.mdb_lookup(co, sec, grp)
                kl = core.kml_lookup(co, sec, grp) or core.kml_lookup_any(co, sec, grp)
                out = {"commune": c, "code": md["code"] if md else "", "cadastre": md, "kml": kl,
                       "legal": core.legal_sentence(co, sec, grp, md, c["display_ar"]) if md else "",
                       "area_ha": core.area_text(((md.get("ilot") or {}).get("surf_cad") or 0)) if md else "",
                       "kind": core.guess_kind((md or {}).get("ilot"), (md or {}).get("parcelles")) if md else "قطعة أرض",
                       "templates": core.get_templates(co, "سكن")}
                return self._json(out)
            if path == "/api/input":
                _co_hint = qs.get("co", [""])[0] or None
                return self._json(parse_input_folder(qs.get("path", [""])[0], co_hint=_co_hint))
            if path == "/api/pick_folder":
                folder = pick_folder_dialog()
                return self._json({"path": folder or ""})
            if path == "/api/templates":
                co = int(qs.get("co", ["0"])[0]); typ = qs.get("type", ["سكن"])[0]
                return self._json(core.get_templates(co, typ))
        except Exception as ex:
            app_log("GET " + self.path + " ERROR: " + repr(ex))
            return self._json({"error": str(ex)}, 500)
        self._send(404, "not found", "text/plain; charset=utf-8")

    def do_POST(self):
        u = urlparse(self.path); path = u.path
        try:
            data = self._read_json()
            if path == "/api/ocr_id":
                return self._json(extract_id_card(data.get("b64", ""), data.get("mime", "image/jpeg")))
            if path == "/api/ocr_file":
                fp = data.get("path", "")
                if not fp or not os.path.isfile(fp):
                    return self._json({"error": "الملف غير موجود: " + fp}, 404)
                if fp.lower().endswith(".pdf"):
                    mime = "application/pdf"
                elif fp.lower().endswith(".png"):
                    mime = "image/png"
                else:
                    mime = "image/jpeg"
                b64 = base64.b64encode(open(fp, "rb").read()).decode()
                return self._json(extract_id_card(b64, mime))
            if path == "/api/old_lookup":
                lat = data.get("lat"); lon = data.get("lon")
                if (lat is None or lon is None) and data.get("folder"):
                    pin = parse_input_folder(data.get("folder"))
                    g = pin.get("geo") or {}
                    lat = g.get("lat"); lon = g.get("lon")
                if lat is None or lon is None:
                    return self._json({"found": False, "error": "لم يتعرف التطبيق على موقع العقار (صورة Google)"}, 400)
                return self._json(oldplan.lookup_old_number(lat, lon, force=bool(data.get("force"))))
            if path == "/api/division":
                import division
                fol = (data.get("path") or "").strip().strip('"')
                if not fol or not os.path.isdir(fol):
                    return self._json({"ok": False, "error": "مجلد غير موجود"}, 404)
                return self._json(division.process_folder(fol))
            if path == "/api/generate":
                return self._json(self.generate(data))
            if path == "/api/open":
                p = data.get("path", "")
                if p and os.path.exists(p):
                    os.startfile(p)
                    return self._json({"ok": True})
                return self._json({"ok": False, "error": "المسار غير موجود"}, 404)
            if path == "/api/shutdown":
                self._json({"ok": True})
                threading.Thread(target=self.server.shutdown, daemon=True).start()
                return
        except Exception as ex:
            import traceback
            app_log("POST " + self.path + " ERROR: " + traceback.format_exc()[-2000:])
            return self._json({"error": str(ex), "tb": traceback.format_exc()[-1500:]}, 500)
        self._send(404, "not found", "text/plain; charset=utf-8")

    def generate(self, D):
        _f0 = (D.get("fields") or {})
        app_log("generate START " + str(_f0.get("input_dir", "")) +
                " | old=" + str(_f0.get("old_enabled")) + "/" + str(_f0.get("old_case")) +
                " num=" + str(_f0.get("old_num")) + "/" + str(_f0.get("old_num2")) +
                " place=" + str(_f0.get("old_place")))
        F = dict(D.get("fields", {}) or {})
        if F.get("area"):
            F["area"] = fmt_area(F.get("area"))
        D["fields"] = F
        co = int(D.get("co") or 0)
        typ = F.get("type", "سكن")
        cat = core.category_for_type(typ)
        if not co and (F.get("input_dir") or "").strip():
            det = detect_commune(F.get("input_dir").strip().strip('"'))
            if det: co = det["co"]; D["co"] = co
        comm = core.get_commune(co)
        if not comm: raise ValueError("البلدية غير محددة")
        inp = (F.get("input_dir") or "").strip().strip('"')
        # auto-fill applicant identity from the ID-card image(s) when missing or placeholder
        # (folder with several IDs = several applicants: models write «الطالبان:» + one bullet each)
        applicants = []
        if inp and os.path.isdir(inp):
            try:
                applicants = collect_applicants(inp)
            except Exception as ex:
                app_log("collect applicants error " + repr(ex))
                applicants = []
            if len(applicants) >= 2:
                F["applicants"] = applicants
                F["demandeur"] = " و ".join(str(a.get("name") or "").strip() for a in applicants if a.get("name"))
                F["demandeur_label"] = "الطالبان"
                F["hon"] = F.get("hon") or "السيد"
                _a0 = applicants[0]
                for _fld in ("id_type", "id_number", "id_date", "id_place", "birth_date", "birth_place"):
                    if not str(F.get(_fld) or "").strip() and _a0.get(_fld):
                        F[_fld] = _a0[_fld]
                if not str(F.get("id_type") or "").strip():
                    F["id_type"] = "بطاقة التعريف الوطنية"
                app_log("multi applicants: " + " | ".join(
                    str(a.get("name") or "") + " (" + str(a.get("id_number") or "") + ")" for a in applicants))
            dn0 = str(F.get("demandeur") or "").strip()
            bad_name = (not dn0) or bool(re.fullmatch(r"\s*\d+\s*", dn0)) or (not re.search(r"[\u0621-\u064A]", dn0))
            need = bad_name or not F.get("birth_date") or not F.get("birth_place") or not F.get("id_number") or not F.get("id_date") or not F.get("id_place")
            if need and len(applicants) < 2:
                try:
                    fp_id = find_id_image(inp)
                    if fp_id:
                        if fp_id.lower().endswith(".pdf"):
                            mime = "application/pdf"
                        elif fp_id.lower().endswith(".png"):
                            mime = "image/png"
                        else:
                            mime = "image/jpeg"
                        b64 = base64.b64encode(open(fp_id, "rb").read()).decode()
                        ocr = extract_id_card(b64, mime)
                        if ocr and not ocr.get("error"):
                            _dt = str(ocr.get("id_type") or "").strip()
                            if _dt and (not F.get("id_type") or F.get("id_type") == "بطاقة التعريف الوطنية"):
                                F["id_type"] = _dt
                            nm = ((ocr.get("nom") or "").strip() + " " + (ocr.get("prenom") or "").strip()).strip()
                            if bad_name and nm:
                                # reconcile OCR name with the Latin folder-name transliteration when
                                # every differing token is a known dictionary name and close (fixes
                                # OCR slips like يحي/فوزي -> يحيى/فواز)
                                try:
                                    import difflib as _dl
                                    base_nm = re.sub(r"^\s*\d+\s*[-_.]\s*", "", os.path.basename(inp.rstrip("\/")))
                                    ar_f = core.latin_to_arabic(base_nm)
                                    ot = nm.split(); ft = ar_f.split()
                                    lat = [w for w in re.split(r"\s+", base_nm) if w]
                                    if len(ot) == len(ft) == len(lat):
                                        ok_rep = True; changed = False
                                        for a_, b_, lw_ in zip(ot, ft, lat):
                                            if a_ == b_: continue
                                            if lw_.upper() not in core._NAME_DICT or _dl.SequenceMatcher(None, a_, b_).ratio() < 0.45:
                                                ok_rep = False; break
                                            changed = True
                                        if ok_rep and changed:
                                            nm = ar_f
                                except Exception:
                                    pass
                                F["demandeur"] = nm; bad_name = False
                            for fld, ok in (("birth_date", "birth_date"), ("birth_place", "birth_place"),
                                            ("id_number", "id_number"), ("id_date", "id_date"), ("id_place", "id_place")):
                                val = (ocr.get("card_number") or ocr.get("id_number")) if ok == "id_number" else ocr.get(ok)
                                if not F.get(fld) and val:
                                    F[fld] = str(val).strip()
                            app_log("auto ID OCR " + str(fp_id) + " -> " + str(F.get("demandeur", "")))
                except Exception as ex:
                    app_log("auto ID OCR error: " + repr(ex))
            # reference fallback from folder name (e.g. folder "6710")
            if not (F.get("ref") or "").strip():
                base0 = os.path.basename(inp.rstrip("\\/"))
                mm = re.match(r"^\s*(\d{2,4})(?=\D|$)", base0) or re.search(r"(\d{2,4})(?!.*\d)", base0)
                if mm:
                    F["ref"] = mm.group(1)
        ref = (F.get("ref") or "").strip()
        folder_name = (F.get("folder_name") or "").strip()
        if not folder_name:
            base = os.path.basename(inp.rstrip("\\/")) if inp else "خبرة"
            base = re.sub(r"^\s*\d+\s*[-_.]\s*", "", base).strip() or "خبرة"
            folder_name = f"{ref}-{base}" if ref else base
        # Work directly inside the folder chosen by the user (never create a new parent folder,
        # never modify or copy the original DWG/input files — outputs are written beside them).
        copied = []
        if inp and os.path.isdir(inp):
            dossier = inp
        else:
            desktop = os.path.join(os.path.expanduser("~"), "Desktop")
            dossier = os.path.join(desktop, folder_name)
            os.makedirs(dossier, exist_ok=True)
        word_dir = dossier
        acad_dir = dossier

        # detect property kind from the parcel's achure/hatch in the raw drawing
        # (diagonal achure inside the green parcel = مسكن في طور الإنجاز, not vacant land)
        detected_kind = None
        raw_quick = find_levant_dwg(acad_dir) if os.path.isdir(acad_dir) else None
        raw_info_quick = None
        info_norm = None
        unit_k = 1.0
        sat0 = None
        if raw_quick:
            try:
                raw_info_quick = cadplan.raw_source_info(raw_quick)
                sat0 = pick_sat_image(acad_dir, raw_info_quick)
                if sat0:
                    unit_k, _g_unit = detect_unit_k(raw_quick, sat0, co, raw_info_quick)
                info_norm = cadplan._normalize_info(raw_info_quick, unit_k) if raw_info_quick else None
                if info_norm:
                    detected_kind = info_norm.get("parcel_kind")
            except Exception:
                raw_info_quick = None
            if not detected_kind:
                try:
                    detected_kind = cadplan.detect_parcel_kind(raw_quick)
                except Exception:
                    detected_kind = None
        F["unit_k"] = unit_k
        phys_bounds = {}
        if raw_quick:
            try:
                phys_bounds = cadplan.suggest_physical_boundaries_file(raw_quick, co, sat0, unit_k=unit_k)
            except Exception as ex:
                phys_bounds = {}
        _card_n = sum(1 for _ck in ("N", "S", "E", "W") if str((phys_bounds or {}).get(_ck) or "").strip())
        _diag_n = sum(1 for _dk in ("NW", "NE", "SE", "SW") if str((phys_bounds or {}).get(_dk) or "").strip())
        _use_diag_phys = (_card_n == 0 and _diag_n >= 3)
        _nb = {}
        for _k, _v in (phys_bounds or {}).items():
            _nk = _k if _use_diag_phys else {"NE": "N", "NW": "N", "SE": "S", "SW": "S"}.get(_k, _k)
            _v = str(_v or "").strip()
            if not _v:
                continue
            if _nk in _nb:
                if _v in _nb[_nk]:
                    continue
                if _nb[_nk] in _v:
                    _nb[_nk] = _v
                else:
                    _nb[_nk] = _nb[_nk] + " / " + _v
            else:
                _nb[_nk] = _v
        phys_bounds = _nb
        # ---- authoritative geolocation refresh + auto cadastral identity -------------
        # the browser may send a stale/approx pin; recompute from the raster, and if the
        # section/group fields were left empty fill them from the cadastral record found
        # there (also supplies the legal paragraph). Never leave 00/blank fields.
        try:
            if raw_quick and sat0 and co and info_norm:
                gnow = locate.locate(info_norm, sat0, co) or {}
                if gnow.get("ok") and gnow.get("transform"):
                    F["lat"] = gnow.get("lat"); F["lon"] = gnow.get("lon")
                    _sec0 = str(F.get("section") or "").strip()
                    _grp0 = str(F.get("group") or "").strip()
                    def _zero_ref(v):
                        dg = re.sub(r"\D", "", str(v or ""))
                        return (not dg) or int(dg) == 0
                    _se = gnow.get("se"); _il = gnow.get("il")
                    if (not _se or not _il) and _se is None:
                        # rural KML point may not fall in a group (6778-A): resolve section/group
                        # from the urban survey plan by point-in-polygon/shape like /api/input does
                        try:
                            _uc = core.match_urban_plan(co, info_norm, F.get("area"), geo=gnow)
                            if _uc and _uc[0].get("sec") and _uc[0].get("grp"):
                                _se = _uc[0].get("sec"); _il = _uc[0].get("grp")
                                app_log("geo urban-plan match: %s/%s" % (_se, _il))
                        except Exception as _ex:
                            app_log("geo urban-plan match err " + repr(_ex))
                    if (_zero_ref(_sec0) or _zero_ref(_grp0)) and _se and _il:
                        _gc = core.candidate_from_md(co, _se, _il, F.get("area"))
                        F["section"] = str((_gc or {}).get("sec") or _se)
                        F["group"] = str((_gc or {}).get("grp") or _il)
                        if _gc:
                            if not str(F.get("legal") or "").strip() and _gc.get("legal"):
                                F["legal"] = _gc["legal"]
                            if not str(F.get("owner") or "").strip() and _gc.get("owner_ar"):
                                F["owner"] = _gc.get("owner_ar")
                        app_log("geo autofill cadastre: %s/%s" % (F["section"], F["group"]))
                    elif not str(F.get("legal") or "").strip() and _sec0 and _grp0:
                        try:
                            _gc = core.candidate_from_md(co, int(re.sub(r"\D", "", _sec0)), int(re.sub(r"\D", "", _grp0)), F.get("area"))
                            if _gc and _gc.get("legal"):
                                F["legal"] = _gc["legal"]
                        except Exception:
                            pass
        except Exception as ex:
            app_log("geo/cad astro autofill err " + repr(ex))
        # never leave the report with an empty year / legal / total area when the cadastre record is known
        try:
            if not str(F.get("year") or "").strip():
                F["year"] = time.strftime("%Y")
            _sec1 = str(F.get("section") or "").strip()
            _grp1 = str(F.get("group") or "").strip()
            if _sec1 and _grp1 and not str(F.get("legal") or "").strip():
                _gc1 = core.candidate_from_md(co, int(re.sub(r"\D", "", _sec1) or 0),
                                              int(re.sub(r"\D", "", _grp1) or 0), F.get("area"))
                if _gc1:
                    if _gc1.get("legal"):
                        F["legal"] = _gc1["legal"]
            if F.get("legal") and not str(F.get("total_area") or "").strip():
                _mta = re.search(r"مساحتها الإجمالية\s+(.+?)\s*(?:و هي|وهي|و\s|\.$|$)", str(F.get("legal")), re.S)
                if _mta:
                    F["total_area"] = _mta.group(1).strip().rstrip(".")
        except Exception as ex:
            app_log("legal/year autofill err " + repr(ex))

        # ---- automatic old-plan number lookup (do not make the user type it)
        old_lookup_info = None
        try:
            old_req = _truthy_old(F.get("old_enabled")) or ("مطابقة المخطط القديم" in str(typ or ""))
            if old_req:
                F["old_enabled"] = True
                if not str(F.get("old_num") or "").strip() and str(F.get("old_case") or "") != "unnumbered":
                    geo_old = None
                    if F.get("lat") is not None and F.get("lon") is not None:
                        geo_old = {"ok": True, "lat": F.get("lat"), "lon": F.get("lon")}
                    elif inp and os.path.isdir(inp):
                        try:
                            pin = parse_input_folder(inp)
                            geo_old = pin.get("geo")
                        except Exception as ex:
                            app_log("old lookup geo error: " + repr(ex))
                    if geo_old and geo_old.get("ok") and geo_old.get("lat") is not None:
                        ores = oldplan.lookup_old_number(geo_old.get("lat"), geo_old.get("lon"))
                        old_lookup_info = ores
                        if ores.get("found") and ores.get("old_num"):
                            F["old_case"] = "numbered"
                            F["old_num"] = ores.get("old_num")
                            F["old_num2"] = ""
                            if not str(F.get("old_inv") or "").strip():
                                F["old_inv"] = ores.get("old_inv") or ""
                            if not str(F.get("old_place") or "").strip():
                                F["old_place"] = ores.get("old_place") or ""
                            app_log("auto old lookup: sheet=" + str(ores.get("sheet")) + " old=" + str(ores.get("old_num")) +
                                    " inv=" + str(ores.get("old_inv")))
        except Exception as ex:
            old_lookup_info = {"found": False, "error": str(ex)}
            app_log("auto old lookup error: " + repr(ex))

        # ---- report docx
        if "مطابقة المخطط القديم" in str(typ or ""):
            # the archive matching template (6399) has a special «مطابقة القطعة…» structure that
            # report.py does not fill; use the ordinary expertise template of the parcel kind instead
            alt_typ = detected_kind or F.get("kind") or "قطعة أرض"
            tpl = core.get_templates(co, alt_typ).get("docx")
        else:
            tpl = core.get_templates(co, typ).get("docx")
        template_warning = None
        if not tpl:
            # fallback: any category template from this commune / archive root
            tpl = core._latest_docx_in_category(co, "سكن") or core._latest_docx_in_category(co, "قطعة أرض")
            if tpl:
                template_warning = f"لم يوجد قالب للصنف «{typ}» في أرشيف البلدية؛ تم استعمال قالب بديل: {os.path.basename(tpl)}"
                app_log("template fallback: " + template_warning)
        out_docx = None
        if tpl:
            F2 = dict(F)
            if not str(F2.get("year") or "").strip():
                F2["year"] = time.strftime("%Y")
            # applicant name must always be Arabic in the report (convert Latin folder names)
            _dn = (F2.get("demandeur") or "").strip()
            if _dn and re.search(r"[A-Za-z]", _dn):
                _ar = core.latin_to_arabic(_dn)
                if _ar and not re.search(r"[A-Za-z]", _ar):
                    F2["demandeur"] = _ar
            _clean_ar = lambda s: re.sub(r"\s+", " ", str(s or "").replace("ـ", "")).strip()
            F2["commune"] = _clean_ar(F.get("commune") or comm["display_ar"])
            F2["daira"] = _clean_ar(F.get("daira") or comm.get("daira_ar", ""))
            F2["wilaya"] = _clean_ar(F.get("wilaya") or comm.get("wilaya_ar", "") or "سطيف")
            # house split over 2+ ownership groups: one bullet per group + split areas + 2 legal lines
            try:
                if isinstance(F2.get("groups"), list) and len(F2["groups"]) >= 2:
                    build_multi_fields(F2, co, F2["commune"])
                    F["groups"] = F2.get("groups") or F.get("groups")
                    if F2.get("section"): F["section"] = F2["section"]
                    if F2.get("group"): F["group"] = F2["group"]
            except Exception as ex:
                app_log("multi fields err " + repr(ex))
            if F2.get("group"):
                F2["group"] = pad2_num(F2.get("group"))
            if F2.get("section"):
                F2["section"] = pad2_num(F2.get("section"))
            if detected_kind == "مسكن في طور الإنجاز":
                cur_kind = (F2.get("kind") or "").strip()
                if cur_kind in ("", "قطعة أرض", "مسكن", "سكن"):
                    F2["kind"] = "مسكن في طور الإنجاز"
                    des0 = (F2.get("designation") or "").strip()
                    if not des0 or des0.startswith("يتمثل العقار في"):
                        F2["designation"] = ""
            if not F2.get("designation"):
                F2["designation"] = suggest_designation(F2)
            else:
                F2["designation"] = pad_refs_text(F2.get("designation"))
            contract_info = None
            if inp and os.path.isdir(inp):
                try:
                    contract_info = extract_contract(inp)
                except Exception as ex:
                    contract_info = {"error": str(ex)}
            if contract_info and contract_info.get("contract_type"):
                cl = build_contract_legal(F2.get("demandeur", ""), F2.get("hon", ""), contract_info)
                if cl:
                    cl_p = pad_refs_text(cl)
                    if F2.get("multi_group") and (F2.get("legal") or "").strip():
                        if cl_p not in F2["legal"]:
                            F2["legal"] = F2["legal"].strip() + "\n" + cl_p
                    else:
                        F2["legal"] = cl_p
                    F2["_contract_source"] = contract_info.get("source", "")
            elif isinstance(F2.get("legal"), str):
                F2["legal"] = "\n".join(pad_refs_text(x) for x in F2["legal"].splitlines() if x.strip())
            if isinstance(F2.get("boundaries"), dict) or phys_bounds:
                b2 = dict(F2.get("boundaries") or {})
                cur = {k: str(v or "").strip() for k, v in b2.items() if str(v or "").strip()}
                if phys_bounds and len(phys_bounds) >= 4:
                    # physical boundaries read from the levant + Google are authoritative:
                    # replace empty / فائض / stale cardinal values (e.g. parcel rotated → NW/NE/SE/SW)
                    bad = (not cur) or any(("فائض" in v) or ("مجموعة ملكية" in v) for v in cur.values()) \
                        or any(k not in cur for k in phys_bounds) or set(cur.keys()) != set(phys_bounds.keys())
                    if bad:
                        b2 = dict(phys_bounds)
                else:
                    for _sd in list(phys_bounds.keys()):
                        _v = str(b2.get(_sd) or "").strip()
                        if not _v or ("فائض" in _v) or ("مجموعة ملكية" in _v):
                            b2[_sd] = phys_bounds[_sd]
                # never keep stale «فائض / مجموعة ملكية» values from the template/UI
                b2 = {k: str(v or "").strip() for k, v in b2.items()
                      if str(v or "").strip() and ("فائض" not in str(v)) and ("مجموعة ملكية" not in str(v))
                      and ("فضاء" not in str(v))}
                if not b2 or any(k not in b2 for k in ("N", "S", "E", "W")):
                    if phys_bounds and len(phys_bounds) >= 2:
                        for _pk, _pv in phys_bounds.items():
                            if _pv and _pk not in b2:
                                b2[_pk] = _pv
                F2["boundaries"] = {k: pad_refs_text(v) for k, v in b2.items() if str(v or "").strip()}
                F["boundaries"] = F2["boundaries"]
            dn_chk = str(F2.get("demandeur") or "").strip()
            if (not dn_chk) or re.fullmatch(r"\s*\d+\s*", dn_chk) or not re.search(r"[\u0621-\u064A]", dn_chk):
                # last resort: contract owner, else transliterate the folder name (never print a bare reference number)
                dom = ""
                if inp:
                    try:
                        _b = os.path.basename(inp.rstrip("\\/"))
                        _b = re.sub(r"^\s*\d+\s*[-_.]?\s*", "", _b)
                        _b = re.sub(r"[-_.]\s*\d+\s*$", "", _b).strip()
                        if _b and re.search(r"[A-Za-z]", _b):
                            dom = core.latin_to_arabic(_b)
                    except Exception:
                        dom = ""
                if contract_info and (contract_info.get("owner") or "").strip():
                    F2["demandeur"] = contract_info["owner"].strip()
                elif dom and re.search(r"[\u0621-\u064A]", dom):
                    F2["demandeur"] = dom
                else:
                    F2["demandeur"] = ""
            if (not str(F2.get("receive_day_words") or "").strip()) or (not str(F2.get("receive_month") or "").strip()):
                if str(F2.get("inspect_day_words") or "").strip() and str(F2.get("inspect_month") or "").strip():
                    if not str(F2.get("receive_day_words") or "").strip():
                        F2["receive_day_words"] = F2.get("inspect_day_words")
                    if not str(F2.get("receive_month") or "").strip():
                        F2["receive_month"] = F2.get("inspect_month")
                else:
                    try:
                        from datetime import datetime
                        _now = datetime.now()
                        if not str(F2.get("receive_day_words") or "").strip():
                            F2["receive_day_words"] = ar_day_words(_now.day)
                        if not str(F2.get("receive_month") or "").strip():
                            F2["receive_month"] = _AR_MONTHS_LONG[_now.month]
                    except Exception:
                        pass
            if not F2.get("receive_par"):
                if len(F2.get("applicants") or []) >= 2:
                    F2["receive_pars"] = build_receive_pars(F2)
                    F2["receive_par"] = F2["receive_pars"][0]
                else:
                    F2["receive_par"] = build_receive_par(F2)
            if not F2.get("inspect_par"):
                F2["inspect_par"] = build_inspect_par(F2)
            for dk in ("birth_date", "id_date", "done_date"):
                if F2.get(dk):
                    F2[dk] = ar_date(F2.get(dk))
            for tk in ("designation", "legal", "receive_par", "inspect_par"):
                if isinstance(F2.get(tk), str):
                    F2[tk] = ar_dates_text(F2[tk])
            _extra_parts = [x.strip() for x in (F.get("extra_lines") or "").splitlines() if x.strip()]
            F2["parts"] = list(F2.get("_group_parts") or []) + _extra_parts
            F2["docs"] = [x.strip() for x in (F.get("docs") or "").splitlines() if x.strip()]
            F2["old_enabled"] = _truthy_old(F.get("old_enabled"))
            F2["old_case"] = (F.get("old_case") or "numbered")
            F2["old_num"] = (F.get("old_num") or "").strip()
            F2["old_num2"] = (F.get("old_num2") or "").strip()
            F2["old_inv"] = (F.get("old_inv") or "").strip()
            F2["old_place"] = old_place_prefixed(F.get("old_place"))
            apply_old_plan_fields(F2)
            out_docx = os.path.join(word_dir, "pv.docx")
            tmp_docx = os.path.join(word_dir, "~pv_tmp.docx")
            rep.generate_report(tpl, tmp_docx, F2)
            try:
                if os.path.exists(out_docx):
                    backup_existing(out_docx, "avant_generation")
                    os.remove(out_docx)
                os.replace(tmp_docx, out_docx)
            except PermissionError:
                # Word has pv.docx open: keep the result in a sibling file instead of crashing
                alt = os.path.join(word_dir, "pv_جديد.docx")
                try:
                    if os.path.exists(alt):
                        os.remove(alt)
                    os.replace(tmp_docx, alt)
                except Exception:
                    alt = tmp_docx
                out_docx = alt
                app_log("pv.docx locked; saved to " + alt)

        # ---- AutoCAD plan date must be the field inspection date (not today's date)
        plan_date_val = (F.get("plan_date") or "").strip()
        try:
            _idn = ar_day_num(F.get("inspect_day_words"))
            _imn = ar_month_num(F.get("inspect_month"))
            _yr = re.sub(r"\D", "", str(F.get("year") or ""))[:4] or "2026"
            if _idn and _imn:
                plan_date_val = f"{int(_yr):04d}/{int(_imn):02d}/{int(_idn):02d}"
                F["plan_date"] = plan_date_val
        except Exception:
            pass
        # ---- AutoCAD plan
        out_plan = None; plan_err = None
        raw_dwg = raw_quick if raw_quick else (find_levant_dwg(acad_dir) if os.path.isdir(acad_dir) else None)
        if raw_dwg:
            sat_jpg = pick_sat_image(acad_dir, info_norm or raw_info_quick)
            # large plan with a small/low-res Google image → download a bigger high-res Google mosaic
            if raw_dwg and sat_jpg and not F.get("_hi_sat"):
                try:
                    cur_info = info_norm or cadplan._normalize_info(
                        cadplan.raw_source_info(raw_dwg), F.get("unit_k", 1.0))
                    hr = maybe_fetch_highres(F, cur_info, co, sat_jpg, acad_dir)
                    if hr:
                        sat_jpg = hr[0]
                        F["_hi_sat"] = hr[0]
                        F["_raster_bb_override"] = hr[1]
                except Exception as ex:
                    app_log("hi-res plan err " + repr(ex))
            PF = {
                "ref": ref, "year": F.get("year", "2026"), "wilaya": F.get("wilaya") or comm.get("wilaya_ar", "") or "سطيف",
                "daira": F.get("daira") or comm.get("daira_ar", ""), "commune": F.get("commune") or comm["display_ar"],
                "demandeur": F.get("demandeur", ""), "section": F.get("section", ""), "group": F.get("group", ""),
                "part": F.get("part", ""), "area": F.get("area", 0), "date_str": plan_date_val,
                "plan_title": F.get("plan_title") or "", "color": F.get("color") or "الأخضر",
                "boundaries": F.get("boundaries") or {},
                "co": co,
                "unit_k": F.get("unit_k", 1.0),
                "groups": F.get("groups") or [],
                "raster_bb_override": F.get("_raster_bb_override"),
                "old_enabled": _truthy_old(F.get("old_enabled")),
                "old_case": (F.get("old_case") or "numbered"),
                "old_num": (F.get("old_num") or "").strip(),
                "old_num2": (F.get("old_num2") or "").strip(),
                "old_inv": (F.get("old_inv") or "").strip(),
                "old_place": old_place_prefixed(F.get("old_place")),
                "applicants": F.get("applicants") or [],
            }
            out_plan = os.path.join(acad_dir, "PV.dwg")
            # never overwrite the input levant/working drawing when it happens to be named PV.dwg
            try:
                if os.path.normcase(os.path.abspath(raw_dwg)) == os.path.normcase(os.path.abspath(out_plan)):
                    out_plan = os.path.join(acad_dir, "PV_جديد.dwg")
            except Exception:
                pass
            ok_plan = False
            attempt_path = out_plan
            # keep a timestamped copy of any existing plan before cadplan copies the template over it
            try:
                backup_existing(out_plan, "avant_generation")
            except Exception:
                pass
            for _pa in range(3):
                try:
                    res_plan = cadplan.generate_plan(raw_dwg, attempt_path, PF, sat_jpg)
                    if res_plan:
                        out_plan = res_plan
                    plan_err = None; ok_plan = True
                    break
                except Exception as ex:
                    plan_err = str(ex); out_plan = None
                    app_log("plan error (attempt " + str(_pa + 1) + "): " + repr(ex))
                    # AutoCAD COM busy / call rejected: close the half-written output, wait, retry
                    if ("-2147418111" in str(ex) or "rejet" in str(ex).lower() or "rejected" in str(ex).lower()) and _pa < 2:
                        try:
                            acad = cadplan.attach()
                            for _di in range(acad.Documents.Count - 1, -1, -1):
                                try:
                                    _dd = acad.Documents.Item(_di)
                                    if os.path.normcase(os.path.abspath(_dd.FullName)) == os.path.normcase(os.path.abspath(attempt_path or "")):
                                        _dd.Close(False)
                                except Exception:
                                    pass
                        except Exception:
                            pass
                        time.sleep(2.5)
                        continue
                    break
        visual_audit = None
        align_report = None
        model_case = PF.get("_model_case") if 'PF' in locals() else None
        if out_plan:
            try:
                _stem_p = os.path.splitext(out_plan)[0]
                _va_p = _stem_p + "_visual_audit.json"
                if os.path.exists(_va_p):
                    visual_audit = json.load(open(_va_p, encoding="utf-8"))
                    if not model_case and isinstance(visual_audit, dict):
                        model_case = visual_audit.get("model_case")
                _ar_p = _stem_p + "_align_report.json"
                if os.path.exists(_ar_p):
                    align_report = json.load(open(_ar_p, encoding="utf-8"))
            except Exception:
                pass
        app_log("generate DONE " + str(dossier) + " docx=" + str(bool(out_docx)) + " plan=" + str(bool(out_plan)))
        return {"ok": True, "dossier": dossier, "docx": out_docx, "plan": out_plan, "plan_error": plan_err,
                "model_case": model_case, "visual_audit": visual_audit, "align_report": align_report,
                "template": tpl, "template_warning": template_warning,
                "copied": copied, "contract": contract_info if 'contract_info' in locals() else None,
                "legal": (F2.get("legal") if 'F2' in locals() else F.get("legal", "")),
                "boundaries": (F2.get("boundaries") if 'F2' in locals() else F.get("boundaries", {})),
                "old_lookup": old_lookup_info if 'old_lookup_info' in locals() else None}

def main():
    os.makedirs(GEN_DIR, exist_ok=True)
    try:
        srv = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
        srv.daemon_threads = True
        if "--no-browser" not in sys.argv:
            threading.Timer(0.8, lambda: webbrowser.open(URL)).start()
        print(f"Expertise helper running at {URL}")
        app_log("server START on port " + str(PORT) + " pid " + str(os.getpid()))
        srv.serve_forever()
    except Exception as ex:
        import traceback
        app_log("server FATAL: " + traceback.format_exc())
        raise

if __name__ == "__main__":
    main()

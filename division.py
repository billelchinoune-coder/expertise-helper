# -*- coding: utf-8 -*-
"""Automatic «شهادة تقسيم» dossier pipeline (engineer file + certificate + property card + IDs).
Usage: python division.py "<folder>"
Produces PV.dwg, pv.docx, PV_site.png, PV_apercu.png inside the dossier folder.
"""
import os, sys, re, json, math, time, shutil, base64, tempfile, subprocess
from datetime import date
import numpy as np
from PIL import Image
from shapely.geometry import Polygon, LineString, LinearRing, box as sbox
from shapely.ops import unary_union
import pythoncom
from win32com.client import VARIANT

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path: sys.path.insert(0, HERE)
import cadplan, core, locate, report
import app as appmod
from docx import Document
from docx.text.paragraph import Paragraph
import copy

AR_MONTHS = ["جانفي","فيفري","مارس","أفريل","ماي","جوان","جويلية","أوت","سبتمبر","أكتوبر","نوفمبر","ديسمبر"]

def log(*a):
    line = " ".join(str(x) for x in a)
    print(line, flush=True)
    try:
        os.makedirs(os.path.join(HERE, "data"), exist_ok=True)
        with open(os.path.join(HERE, "data", "app.log"), "a", encoding="utf-8") as f:
            f.write(time.strftime("%Y-%m-%d %H:%M:%S ") + "DIVISION " + line + "\n")
    except Exception: pass

def ar_date(d):
    return f"{d.day} {AR_MONTHS[d.month-1]} {d.year}"

def norm(s):
    return re.sub(r"\s+", " ", str(s or "")).strip()

def pnum(x):
    if x is None: return None
    if isinstance(x, (int, float)): return float(x)
    m = re.search(r"\d+(?:[\.,]\d+)?", str(x).replace(" ", ""))
    if not m: return None
    try: return float(m.group(0).replace(",", "."))
    except Exception: return None

# ---------------- vision helpers ----------------
def vision_json_file(fp, prompt, dpi=130):
    imgs = []
    if fp.lower().endswith(".pdf"):
        import pymupdf
        doc = pymupdf.open(fp)
        for i, pg in enumerate(doc):
            pix = pg.get_pixmap(dpi=dpi)
            imgs.append((pix.tobytes("jpg"), "image/jpeg"))
            if i >= 3: break
    else:
        im = Image.open(fp).convert("RGB")
        w, h = im.size
        if max(w, h) > 2200:
            r = 2200.0 / max(w, h); im = im.resize((int(w*r), int(h*r)), Image.LANCZOS)
        buf = tempfile.SpooledTemporaryFile(); im.save(buf, format="JPEG", quality=88); buf.seek(0)
        imgs.append((buf.read(), "image/jpeg"))
    out = {}
    for b in imgs:
        r = _vj_timeout(prompt, base64.b64encode(b[0]).decode(), b[1], 16000)
        if isinstance(r, dict) and not r.get("error"):
            for k, v in r.items():
                if v not in (None, "", [], {}) and k not in out:
                    out[k] = v
    return out

def extract_docs(folder, files):
    data = {}
    # certificate PDF
    cert = None
    for f in files:
        if f.lower().endswith(".pdf") and ("تقسيم" in f or "شهادة" in f or "قسمة" in f):
            cert = os.path.join(folder, f); break
    if cert:
        pr = ("اقرأ وثيقة المهندس (شهادة تقسيم) بدقة وأعد JSON فقط بالحقول: "
              "commune, daira, wilaya, section, group, area_total, kind, "
              "part1_area, part2_area, part1_owner, part2_owner, owners_all, "
              "boundary_north, boundary_south, boundary_east, boundary_west. "
              "اكتب القيم كما هي في الوثيقة (kind مثل: مسكن، بناية، أرض...).")
        try:
            d = vision_json_file(cert, pr)
            log("cert vision keys", list(d.keys()))
            data.update({k: v for k, v in d.items() if v not in (None, "", [], {})})
        except Exception as ex: log("cert vision error", ex)
    # property card scan/image or pdf
    card = None
    for f in files:
        low = f.lower()
        if any(k in low for k in ("camscanner", "بطاقة عقارية", "عقارية")) and low.endswith((".jpg", ".jpeg", ".png")) and "تعريف" not in low and "تقسيم" not in low:
            card = os.path.join(folder, f); break
    if card:
        pr = ("اقرأ البطاقة العقارية وأعد JSON فقط: doc_type (نوع الوثيقة مثل: بطاقة عقارية منشئة ومقيدة), "
              "volume (إيداع حجم), case (تربيعة), commune, group, section, area, owner_text. "
              "إذا لم تجد قيمة اتركها فارغة.")
        try:
            d = vision_json_file(card, pr)
            log("card vision keys", list(d.keys()))
            data.update({"card_" + k: v for k, v in d.items() if v not in (None, "", [], {})})
        except Exception as ex: log("card vision error", ex)
    return data

def _vj_timeout(prompt, b64, mime="image/jpeg", max_tokens=12000, timeout=90):
    """Call the vision helper with a hard timeout so a slow API never hangs the pipeline."""
    import concurrent.futures
    ex = concurrent.futures.ThreadPoolExecutor(max_workers=1)
    try:
        f = ex.submit(appmod._deepseek_vision_json, prompt, b64, mime, max_tokens)
        return f.result(timeout=timeout)
    except Exception:
        return None
    finally:
        ex.shutdown(wait=False)

def extract_people(folder, files):
    """Read every identity document (images + every page of ID PDFs) as a LIST of persons."""
    people = []
    def add(p):
        nm = norm(p.get("name"))
        if not nm or len(nm) < 4: return
        key = re.sub(r"\D", "", str(p.get("id_number") or "")) or nm
        for q in people:
            qk = re.sub(r"\D", "", str(q.get("id_number") or "")) or q.get("name")
            if qk == key: return
        p["name"] = nm; people.append(p)
    prompt = ("اقرأ كل وثائق الهوية الموجودة في هذه الصورة (بطاقة تعريف وطنية، رخصة سياقة، جواز...) وأعد JSON فقط بالشكل: "
              "{\"applicants\":[{\"name\":\"الاسم واللقب بالعربية\",\"birth_date\":\"YYYY-MM-DD أو نص كما هو\","
              "\"birth_place\":\"مكان الميلاد\",\"id_type\":\"بطاقة التعريف الوطنية أو رخصة السياقة\","
              "\"id_number\":\"الرقم\",\"id_date\":\"تاريخ الإصدار/التسليم YYYY-MM-DD\"}]}. "
              "إذا كانت في الصورة وثيقتان لشخصين مختلفين أدرجهما كليهما. اقرأ الأرقام بدقة ولا تكرر الشخص نفسه.")
    for f in files:
        low = f.lower(); fp = os.path.join(folder, f)
        is_id = (low.endswith(".pdf") and any(k in low for k in ("بطاق", "تعريف", "carte", "ident", "رخصة", "permis")) and "تقسيم" not in low and "عقارية" not in low) or (low.endswith((".jpg", ".jpeg", ".png")) and any(k in low for k in ("carte", "بطاقة", "cin", "تعريف", "رخصة", "permis", "ident")) and "عقارية" not in low and "camscanner" not in low)
        if not is_id: continue
        try:
            if low.endswith(".pdf"):
                import pymupdf
                doc = pymupdf.open(fp)
                for pno in range(len(doc)):
                    pix = doc[pno].get_pixmap(dpi=140)
                    tmp = os.path.join(folder, f"_pp_{pno}.jpg"); pix.save(tmp)
                    r = _vj_timeout(prompt, base64.b64encode(open(tmp, "rb").read()).decode(), "image/jpeg", 12000)
                    if isinstance(r, dict):
                        for x in (r.get("applicants") or []):
                            if isinstance(x, dict): add(x)
                    try:
                        r2 = appmod._id_ocr_fields(tmp)
                        if r2 and r2.get("name"):
                            add({"name": r2.get("name"), "birth_date": r2.get("birth_date") or "",
                                 "birth_place": r2.get("birth_place") or "", "id_type": r2.get("id_type") or "",
                                 "id_number": r2.get("id_number") or "", "id_date": r2.get("id_date") or ""})
                    except Exception: pass
                    try: os.remove(tmp)
                    except Exception: pass
            else:
                im = Image.open(fp).convert("RGB")
                if max(im.size) > 1800:
                    rr = 1800.0/max(im.size); im = im.resize((int(im.width*rr), int(im.height*rr)), Image.LANCZOS)
                tmp = os.path.join(folder, "_idimg.jpg"); im.save(tmp, quality=90)
                r = _vj_timeout(prompt, base64.b64encode(open(tmp, "rb").read()).decode(), "image/jpeg", 12000)
                try: os.remove(tmp)
                except Exception: pass
                if isinstance(r, dict):
                    for x in (r.get("applicants") or []):
                        if isinstance(x, dict): add(x)
        except Exception as ex:
            log("extract_people err", f, ex)
    for p in people:
        dt = str(p.get("id_type") or "")
        if "رخصة" in dt or "سياق" in dt: p["id_type"] = "رخصة السياقة"
        elif "تعريف" in dt or "وطنية" in dt: p["id_type"] = "بطاقة التعريف الوطنية"
    # repair national ID numbers (9 digits; MRZ often gives 10 with check digit, front OCR may read the 18-digit serial)
    nine = []
    for p in people:
        n = re.sub(r"\D", "", str(p.get("id_number") or ""))
        if len(n) in (9, 10): nine.append(n[:9])
    for p in people:
        if "تعريف" in str(p.get("id_type") or ""):
            n = re.sub(r"\D", "", str(p.get("id_number") or ""))
            if len(n) != 9 and nine:
                # choose the 9-digit candidate sharing the longest prefix/suffix with this number
                best = max(nine, key=lambda c: max(sum(1 for a, b in zip(n, c) if a == b), 0))
                p["id_number"] = best
            elif len(n) == 10:
                p["id_number"] = n[:9]
        bd = str(p.get("birth_date") or "").replace(".", "-")
        p["birth_date"] = bd
    log("people", [(p.get("name"), p.get("id_type"), p.get("id_number"), p.get("birth_date"), p.get("birth_place")) for p in people])
    return people

# ---------------- drawing scan ----------------
def _ent_pts(e):
    on = e.ObjectName
    if on == "AcDbLine":
        s = e.StartPoint; en = e.EndPoint
        return [(float(s[0]), float(s[1])), (float(en[0]), float(en[1]))], False
    if on == "AcDbPolyline":
        co = e.Coordinates; n = len(co)//2
        return [(float(co[2*i]), float(co[2*i+1])) for i in range(n)], bool(e.Closed)
    return [], False

def scan_engineer(path):
    acad = cadplan.attach(); doc = None
    for k in range(12):
        try:
            doc = cadplan.open_or_get(acad, path); time.sleep(0.6); ms = doc.ModelSpace; break
        except Exception: time.sleep(3)
    if doc is None: raise RuntimeError("AutoCAD cannot open engineer drawing")
    texts = cadplan._read_texts(ms)
    plast = []
    for t in texts:
        plast.append({"x": round(t["x"], 2), "y": round(t["y"], 2), "plain": t["plain"]})
    blob = "\n".join(t["plain"] for t in texts)
    m = re.search(r"مجموعة\s*ملكية\s*رقم\s*[:\-]?\s*(\d+)", blob)
    grp = int(m.group(1)) if m else None
    m = re.search(r"قسم\s*رقم\s*[:\-]?\s*(\d+)", blob)
    sec = int(m.group(1)) if m else None
    if grp is None or sec is None:
        m = re.search(r"مجموعة\s*ملكية\s*رقم\s*[:\-]?\s*(\d+)\D{0,30}قسم\s*(?:رقم)?\s*[:\-]?\s*(\d+)", blob)
        if m: grp, sec = int(m.group(1)), int(m.group(2))
    red = None; ctx_polys = []; linework = []
    for i in range(ms.Count):
        try:
            e = ms.Item(i); on = e.ObjectName
            if on not in ("AcDbPolyline", "AcDbLine", "AcDb3dPolyline"): continue
            if on == "AcDb3dPolyline": continue
            bb = cadplan._ent_bbox(e)
            if not bb: continue
            pts, closed = _ent_pts(e)
            if len(pts) < 2: continue
            col = int(e.Color); lay = str(e.Layer)
            if on == "AcDbPolyline" and closed and col == 1 and 40 < float(e.Area) < 5000:
                if red is None: red = {"pts": pts, "area": float(e.Area)}
                elif abs(float(e.Area) - 373.7) < abs(red["area"] - 373.7): red = {"pts": pts, "area": float(e.Area)}
            if on == "AcDbPolyline" and closed and lay == "Cad_Ilots" and 25 < float(e.Area) < 5000:
                ctx_polys.append(pts)
            linework.append({"pts": pts, "closed": closed, "layer": lay})
        except Exception: pass
    try: doc.Close(False)
    except Exception: pass
    return {"texts": plast, "blob": blob, "grp": grp, "sec": sec, "red": red, "ctx_polys": ctx_polys, "linework": linework}

def procrustes(eng_pts, kml_pts):
    E = np.array(eng_pts, float); L = np.array(kml_pts, float)
    def order(p):
        c = p.mean(0); ang = np.arctan2(p[:,1]-c[1], p[:,0]-c[0]); return p[np.argsort(ang)]
    E = order(E); L = order(L)
    zec = E[:,0] + 1j*E[:,1]; zlc = L[:,0] + 1j*L[:,1]
    ec = zec.mean(); lc = zlc.mean()
    a = np.vdot(zec-ec, zlc-lc) / np.vdot(zec-ec, zec-ec); b = lc - a*ec
    resid = float(np.abs(a*zec+b-zlc).max())
    def tf(p):
        z = p[:,0] + 1j*p[:,1]; w = a*z + b
        return np.column_stack([w.real, w.imag])
    return tf, resid

# ---------------- Google mosaic ----------------
def fetch_site_image(lon0, lat0, kx, ky, out_path, half_m=65.0, z=20):
    def m2l(x, y): return (lon0 + x/kx, lat0 + y/ky)
    def lonlat_to_world(lon, lat, z):
        s = 256.0*(2**z)
        px = (lon+180.0)/360.0*s
        mlat = math.log(math.tan(math.pi/4 + math.radians(lat)/2))
        py = (1 - mlat/math.pi)/2.0*s
        return px, py
    lonA, latA = m2l(-half_m, half_m); lonB, latB = m2l(half_m, -half_m)
    px0, py0 = lonlat_to_world(lonA, latA, z); px1, py1 = lonlat_to_world(lonB, latB, z)
    ix0, iy0, ix1, iy1 = int(math.floor(px0)), int(math.floor(py0)), int(math.ceil(px1)), int(math.ceil(py1))
    tx0, tx1 = ix0//256, (ix1-1)//256; ty0, ty1 = iy0//256, (iy1-1)//256
    tiles = [(z, xx, yy) for xx in range(tx0, tx1+1) for yy in range(ty0, ty1+1)]
    import concurrent.futures
    with concurrent.futures.ThreadPoolExecutor(12) as ex:
        paths = list(ex.map(locate._fetch, tiles))
    MW = (tx1-tx0+1)*256; MH = (ty1-ty0+1)*256
    mos = Image.new("RGB", (MW, MH), (230,230,225))
    for (zz,xx,yy), fp in zip(tiles, paths):
        if not fp: continue
        try:
            im = Image.open(fp).convert("RGB")
            if im.size != (256,256): im = im.resize((256,256), Image.LANCZOS)
            mos.paste(im, ((xx-tx0)*256, (yy-ty0)*256))
        except Exception: pass
    crop = mos.crop((ix0-tx0*256, iy0-ty0*256, ix1-tx0*256, iy1-ty0*256))
    crop.save(out_path, quality=93)
    return crop.size

# ---------------- Word ----------------
def make_docx(folder, out_path, info):
    shutil.copyfile(os.path.join(HERE, "templates", "division_pv.docx"), out_path)
    doc = Document(out_path)
    def ptxt(p): return p.text.strip()
    def setp(p, s):
        try: report.set_para_text(p, s)
        except Exception as e: log("docx set err", e)
    ref = info["ref"]; year = info["year"]
    commune = info["commune"]; daira = info["daira"]; wilaya = info["wilaya"]
    applicants = info["applicants"]
    group = info["group"]; section = info["section"]; area = info["area"]
    kind = info["kind"]; legal = info["legal_phrase"].rstrip(".")
    b = info["boundaries"]
    parts = info["parts"]
    today = info["today"]
    # header
    for p in list(doc.paragraphs):
        t = ptxt(p)
        if t.startswith("المرجع"):
            report.set_labeled_para(p, "المرجع:", f" {ref} / {year}.")
        elif t.startswith("الولاية"):
            report.set_labeled_para(p, "الولاية:", f" {wilaya}.")
        elif t.startswith("الدائرة"):
            report.set_labeled_para(p, "الدائرة:", f" {daira}.")
        elif t.startswith("البلدية"):
            report.set_labeled_para(p, "البلدية:", f" {commune}.")
        elif t.startswith("الطالب"):
            nm = applicants[0]["name"] if applicants else ""
            report.set_labeled_para(p, "الطالبين:", f" - {nm}.")
        elif t.startswith(("حشايشي عبد الله", "كتفي نور الدين بن لخميسي.")) and len(t) < 45:
            nm = applicants[1]["name"] if len(applicants) > 1 else ""
            setp(p, f"- {nm}.")
    for p in list(doc.paragraphs):
        t = ptxt(p)
        if t.startswith("نحن بن جدية"):
            setp(p, "نحن بن جدية يونس، مهـنـدس خبير عقاري، مسجل بلائحة هيئة المهندسين الخبراء العقاريين تحت رقم 562، الكائن مكتبنا بـ حي 20 مسكن إجتماعي تساهمي، عين ولمان، ولاية سطيف.")
        elif t.startswith("عام ألفين"):
            setp(p, f"عام ألفين و ستة و عشرين و في {info['receive_day']} من شهر {info['receive_month']}، تقدم إلى مكتبنا كل من:")
        elif t.startswith("- السيد") or (t.startswith("-") and ("المولود" in t or "الحامل" in t)):
            pass
        elif t.startswith("نسخة من بطاقة عقارية") or "بطاقة عقارية" in t:
            setp(p, f"نسخة من {legal}.")
        elif t.startswith("يتمثل العقار"):
            setp(p, f"يتمثل العقار في {kind} يقع ببلدية و دائرة {daira}، ولاية {wilaya}، تبلغ مساحته {area} م2 والمشار إليه باللون الأحمر على المخطط المرفق، يحمل مجموعة ملكية رقم {group}، قسم {section} على مخطط المسح العام .")
        elif t.startswith("يتواجد العقار"):
            setp(p, f"يتواجد العقار ببلدية و دائرة {daira}، ولاية {wilaya} و هو محدد كالآتي:")
        elif t.startswith("بناءا على طلب"):
            setp(p, "بناءا على طلب السادة المذكورين أعلاه، و اعتمادا على الاستغلال الحالي للعقار، تم تقسيم العقار إلى حصتين مبينتين على النحو التالي:")
        elif t.startswith("الحصة الأولى"):
            import copy as _copy
            from docx.text.paragraph import Paragraph as _Par
            rest = f"تحمل الرقم {group} جزء \" أ \"، مساحتها الإجمالية {parts[0]['area']:.2f} م2 و المشار إليها باللون الأزرق على المخطط المرفق، تعود لــــ\" {parts[0]['owner']}\" و هي محددة كالتالي:"
            setp(p, "الحصة الأولى:")
            try:
                newp = _copy.deepcopy(p._p); p._p.addnext(newp)
                _np = _Par(newp, p._parent); setp(_np, rest)
            except Exception as ex:
                log("split share err", ex)
                setp(p, "الحصة الأولى: " + rest)
        elif t.startswith("الحصة الثانية"):
            setp(p, f"الحصة الثانية: تحمل الرقم {group} جزء \" ب \"، مساحتها الإجمالية {parts[1]['area']:.2f} م2 و المشار إليها باللون الأخضر على المخطط المرفق، تعود لــــ\" {parts[1]['owner']}\" و هي محددة كالتالي:")
        elif t.startswith("حرر بتاريخ"):
            setp(p, f"حرر بتاريخ: {today.day} {info['month_name']} {today.year}")
    # receive bullets: rewrite all paragraphs that look like applicant bullets
    def ar_iso(d):
        d = str(d or "").strip()
        d = d.replace(".", "-")
        m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", d)
        if m and not m.group(3).startswith("X"):
            y, mo, da = int(m.group(1)), int(m.group(2)), int(m.group(3))
            if 1 <= mo <= 12: return f"{da} {AR_MONTHS[mo-1]} {y}"
        m = re.match(r"^(\d{4})-(\d{1,2})", d)
        if m:
            y, mo = int(m.group(1)), int(m.group(2))
            if 1 <= mo <= 12: return f"{AR_MONTHS[mo-1]} {y}"
        return d
    bullets = []
    for ap in applicants[:2]:
        nm = ap["name"]
        birth = ar_iso(ap.get("birth_date") or "")
        bplace = ap.get("birth_place") or commune
        bplace = str(bplace).replace("عين ازال", "عين آزال").replace("الفيضون", "العيون").replace("الفيول", "العيون").replace("رأس العيون", "رأس العيون")
        idt = ap.get("id_type") or "بطاقة التعريف الوطنية"
        num = ap.get("id_number") or ""
        dt = ar_iso(ap.get("id_date") or "")
        if "رخصة" in idt:
            docpart = f"الحامل لرخصة السياقة رقم {num} الصادرة بتاريخ {dt}، عن بلدية {commune}."
        else:
            docpart = f"الحامل لبطاقة التعريف الوطنية رقم {num} الصادرة بتاريخ {dt}، عن بلدية {commune}."
        if birth:
            line = f"- السيد {nm} المولود بتاريخ {birth} ب{bplace}، {docpart}"
        else:
            line = f"- السيد {nm} المولود ب{bplace}، {docpart}"
        bullets.append(line)
    for p in list(doc.paragraphs):
        t = ptxt(p)
        if t.startswith("نسخة من بطاقة عقارية") or "بطاقة عقارية" in t:
            setp(p, f"نسخة من {legal}.")
        elif t.startswith("يتمثل العقار"):
            setp(p, f"يتمثل العقار في {kind} يقع ببلدية و دائرة {daira}، ولاية {wilaya}، تبلغ مساحته {area} م2 والمشار إليه باللون الأحمر على المخطط المرفق، يحمل مجموعة ملكية رقم {group}، قسم {section} على مخطط المسح العام .")
    bi = 0
    for p in list(doc.paragraphs):
        t = ptxt(p)
        if t.startswith("- السيد") or (t.startswith("- ") and ("المولود" in t or "الحامل" in t)):
            if bi < len(bullets):
                setp(p, bullets[bi]); bi += 1
            else:
                try: p._p.getparent().remove(p._p)
                except Exception: pass
    # boundaries + part bounds
    def set_after(prefix, lines):
        for i, p in enumerate(doc.paragraphs):
            if ptxt(p).startswith(prefix):
                j = i + 1; k = 0
                while j < len(doc.paragraphs) and k < len(lines):
                    q = doc.paragraphs[j]
                    if ptxt(q):
                        if ptxt(q).startswith("من ") or ptxt(q).startswith("-  من "):
                            setp(q, lines[k]); k += 1
                        else: break
                    j += 1
                return
    # global boundaries: rebuild 4 clean paragraphs after «يتواجد العقار» before «تكوين الحصص»
    anchor = None
    for p in doc.paragraphs:
        if ptxt(p).startswith("يتواجد العقار"): anchor = p; break
    if anchor is not None:
        # remove existing boundary paragraphs that follow anchor until next non-boundary section
        cur = anchor._p.getnext(); to_remove = []
        while cur is not None:
            par = Paragraph(cur, anchor._parent); tt = ptxt(par)
            if tt.startswith("من ") or tt.startswith("-  من "):
                to_remove.append(cur)
            elif tt and any(k in tt for k in ("تكوين", "بناءا", "الحصة")): break
            elif tt and not tt.startswith("من "):
                break
            cur = cur.getnext()
        for el in to_remove: el.getparent().remove(el)
        keys = ["N","S","E","W"]; labels = {"N":"الشمال","S":"الجنوب","E":"الشرق","W":"الغرب"}
        prev = anchor._p
        for k in keys:
            newp = copy.deepcopy(anchor._p)
            for child in list(newp):
                if not child.tag.endswith("}pPr"): newp.remove(child)
            prev.addnext(newp); prev = newp
            par = Paragraph(newp, anchor._parent)
            setp(par, f"من {labels[k]}: {b[k]}.")
    # part1 / part2 boundary blocks
    for pi, pre in enumerate(("الحصة الأولى", "الحصة الثانية")):
        keys = ["N","S","E","W"]; labels = {"N":"الشمال","S":"الجنوب","E":"الشرق","W":"الغرب"}
        pp = parts[pi]
        for i, p in enumerate(doc.paragraphs):
            if ptxt(p).startswith(pre):
                j = i + 1; k = 0
                while j < len(doc.paragraphs) and k < 4:
                    q = doc.paragraphs[j]; tq = ptxt(q)
                    if tq and (tq.startswith("من ") or tq.startswith("-  من ")):
                        setp(q, f"من {labels[keys[k]]}: {pp['bounds'][keys[k]]}."); k += 1
                    elif tq and (tq.startswith("الحصة الأولى") or tq.startswith("الحصة الثانية")):
                        break
                    j += 1
                break
    # legal section: insert «الطبيعة القانونية» before closing paragraph if template lacks it
    owners_txt = " و ".join([a["name"] for a in applicants[:2]]) if applicants else (info.get("owners_all") or "")
    legal_line = f"العقار ملك السيدين {owners_txt}،  بموجب {legal}."
    found = False
    for p in list(doc.paragraphs):
        if "العقار ملك السيدين" in ptxt(p) or ptxt(p).startswith("العقار ملك"):
            setp(p, legal_line); found = True
    if not found:
        closing = None
        for p in doc.paragraphs:
            if ptxt(p).startswith("اعتبارا"): closing = p; break
        if closing is not None:
            def ins_before(anchor, text):
                newp = copy.deepcopy(anchor._p)
                for child in list(newp):
                    if not child.tag.endswith("}pPr"): newp.remove(child)
                anchor._p.addprevious(newp)
                par = Paragraph(newp, anchor._parent); setp(par, text)
            ins_before(closing, "الطبيعة القانونية:")
            ins_before(closing, legal_line)
    doc.save(out_path)

# ---------------- Plan ----------------
def make_plan(folder, out_dwg, out_site, info, geom, ctx_local):
    SHEET = os.path.join(HERE, "templates", "sheet_base.dwg")
    if os.path.exists(out_dwg):
        try: os.remove(out_dwg)
        except Exception: pass
    shutil.copyfile(SHEET, out_dwg)
    acad = cadplan.attach(); doc = cadplan.open_or_get(acad, out_dwg); time.sleep(0.8); ms = doc.ModelSpace
    for _i in range(ms.Count - 1, -1, -1):
        try:
            _e = ms.Item(_i)
            if _e.ObjectName in ("AcDbRotatedDimension","AcDbAlignedDimension","AcDb2dPolyline","AcDbDimension","CvDbPLPoint"):
                _e.Delete()
        except Exception: pass

    def poly(pts, closed=True, color=7, width=0.0):
        flat=[]
        for x,y in pts: flat.extend([float(x),float(y)])
        pl = ms.AddLightWeightPolyline(VARIANT(pythoncom.VT_ARRAY|pythoncom.VT_R8, flat))
        pl.Closed=bool(closed)
        try: pl.Color=int(color)
        except Exception: pass
        try: pl.ConstantWidth=float(width)
        except Exception: pass
        return pl
    def line(x1,y1,x2,y2,color=7,width=0.0): return poly([(x1,y1),(x2,y2)], False, color, width)
    def txt(x,y,s,h=2.5,w=0.0,color=None,att=5,rot=0.0):
        e=cadplan._add_mtext(ms,x,y,s,h,w,color_code=color,att=att,rotation=rot)
        try:
            e.AttachmentPoint=att
            e.InsertionPoint=VARIANT(pythoncom.VT_ARRAY|pythoncom.VT_R8,(float(x),float(y),0.0))
        except Exception: pass
        return e

    SCALE=2.0; MAIN_CX,MAIN_CY=2894.0,1934.0
    WINDOW=(2759.3,1811.0,3029.9,2041.9); INSET=(3039.3,1841.5,3139.3,1945.5)
    def m_main(x,y): return (MAIN_CX+SCALE*x, MAIN_CY+SCALE*y)
    def m_site(x,y): return (INSET[0]+(x+65.0)/130.0*100.0+1.9, INSET[1]+(y+65.0)/130.0*100.0+1.1)
    lx0=(WINDOW[0]+2-MAIN_CX)/SCALE; lx1=(WINDOW[2]-2-MAIN_CX)/SCALE
    ly0=(1850.0-MAIN_CY)/SCALE; ly1=(WINDOW[3]-2-MAIN_CY)/SCALE
    win_local=sbox(lx0,ly0,lx1,ly1)
    parcel=geom["parcel"]; parcel_poly=Polygon(parcel).buffer(0)

    # context window: clip the survey excerpt like the reference (right limit before the far grid)
    cwx1=(3011.5-MAIN_CX)/SCALE
    ctx_win=sbox(lx0,ly0,cwx1,ly1)

    # ---------- cadastral linework (thin survey lines) ----------
    for ln in ctx_local.get("lines", []):
        try:
            g = LineString(ln).intersection(ctx_win)
            parts = [g] if g.geom_type == "LineString" else [z for z in getattr(g, "geoms", []) if z.geom_type == "LineString"]
            for z in parts:
                cc = list(z.coords)
                if len(cc) >= 2: poly([m_main(x, y) for x, y in cc], False, 7, 0.0)
        except Exception: pass

    # ---------- neighbour buildings: open outlines + real ANSI31 hatches (office model) ----------
    from shapely.ops import unary_union
    blocks = []; seen = set()
    for p in ctx_local.get("polys", []):
        try:
            g = Polygon(p).buffer(0)
            if g.is_empty or g.area < 25 or g.area > 1200: continue
            # big compounds: keep the house-sized slice at the row end (like the reference model)
            if g.area > 480:
                b0 = g.bounds
                g = g.intersection(sbox(b0[0]-0.5, b0[1]-1.0, b0[0]+12.0, b0[3]+1.0))
                if g.is_empty: continue
            inter = g.intersection(ctx_win)
            if inter.is_empty: continue
            if inter.intersection(parcel_poly).area > 3.0: continue
            gs = [inter] if inter.geom_type == "Polygon" else [q for q in getattr(inter, "geoms", []) if q.geom_type == "Polygon"]
            for q in gs:
                if q.area < 8: continue
                bbq = q.bounds
                if (bbq[2]-bbq[0]) < 6.0 and (bbq[3]-bbq[1]) < 40.0: continue   # drop thin edge slivers
                key = tuple(round(v, 1) for v in bbq)
                if key in seen: continue
                seen.add(key); blocks.append(q)
        except Exception: pass
    # open block outlines (reference uses open polylines, width 0)
    for q in blocks:
        cc = list(q.exterior.coords)[:-1]
        if len(cc) >= 3: poly([m_main(x, y) for x, y in cc], False, 7, 0.0)
    # merged hatch groups with invisible-ish 256 boundary polylines (reference style)
    try:
        merged = unary_union([q.buffer(0.25) for q in blocks]).buffer(-0.25)
        clusters = [merged] if merged.geom_type == "Polygon" else [q for q in getattr(merged, "geoms", []) if q.geom_type == "Polygon"]
        nh = 0
        for cq in clusters:
            if cq.area < 8: continue
            pts_s = [m_main(x, y) for x, y in list(cq.exterior.coords)[:-1]]
            bp = poly(pts_s, True, 7, 0.0)
            hp = ms.AddHatch(0, "ANSI31", True)
            hp.PatternScale = 0.5; hp.Color = 251; hp.Layer = "0"
            hp.AppendOuterLoop(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, [bp]))
            hp.Evaluate()
            try: bp.Color = 256
            except Exception: pass
            nh += 1
        log("real hatches", nh, "blocks", len(blocks), "lines", len(ctx_local.get("lines", [])))
    except Exception as ex:
        log("hatch err", ex)

    # ---------- context labels (exact office style) ----------
    pbb = parcel_poly.bounds; pxmid=(pbb[0]+pbb[2])/2.0; pymid=(pbb[1]+pbb[3])/2.0
    # middle row blocks (same band as parcel, left of it) -> two stretched «مساكن خاصة» + «مسكن مجاور»
    midrow=[]
    for q in blocks:
        qb=q.bounds
        if qb[2] <= pbb[0]-1.0 and qb[3] > pbb[1]+1.0 and qb[1] < pbb[3]-1.0:
            midrow.append(q)
    midrow.sort(key=lambda q: q.bounds[0])
    mid_ids=set(id(q) for q in midrow)
    if midrow:
        rx0=min(q.bounds[0] for q in midrow); rx1=max(q.bounds[2] for q in midrow)
        ry0=min(q.bounds[1] for q in midrow); ry1=max(q.bounds[3] for q in midrow)
        rw=rx1-rx0; rmid=(ry0+ry1)/2.0
        txt(*m_main(rx0+0.221*rw, rmid-1.55), "مســـــاكن خــــاصة", 3.0, 0.0, None, 5)
        txt(*m_main(rx0+0.772*rw, rmid+0.7), "مســـــاكن خــــاصة", 3.0, 0.0, None, 5)
    if info["boundaries"].get("W") != "طريق":
        txt(*m_main(pbb[0]-2.2, pymid-1.2), "مسكن مجاور", 3.0, 0.0, None, 5, rot=90.0)
    for q in blocks:
        try:
            if id(q) in mid_ids: continue
            qb=q.bounds
            if qb[0] > pbb[2]+20.0 and qb[3] < pbb[1]-15.0:  # skip lower-right duplicate label (reference has one)
                continue
            c=q.centroid
            txt(*m_main(c.x, c.y), "مسكن خاص", 3.0, 0.0, None, 5)
        except Exception: pass
    # lower-left label of the bottom-right block pair (reference shows only this one)
    try:
        low=[q for q in blocks if q.bounds[0] > pbb[2]+5.0 and q.bounds[3] < pbb[1]-15.0]
        low.sort(key=lambda q: q.bounds[0])
        if low:
            c=low[0].centroid
            if not any(abs(t["x"]-(MAIN_CX+SCALE*c.x))<2 and abs(t["y"]-(MAIN_CY+SCALE*c.y))<2 for t in cadplan._read_texts(ms)):
                txt(*m_main(c.x, c.y), "مسكن خاص", 3.0, 0.0, None, 5)
    except Exception: pass

    # ---------- parcel parts: blue = west (أ), green = east (ب), red survey boundary ----------
    for key,col,lab in (("blue",5,geom["group_label_a"]), ("green",3,geom["group_label_b"])):
        pts=geom[key]
        poly([m_main(x,y) for x,y in pts], True, col, 0.5)
        c=Polygon(pts).centroid
        cx,cy=m_main(c.x,c.y)
        txt(cx,cy,lab,3.0,0.0,col,5,rot=90.0)
    poly([m_main(x,y) for x,y in parcel[:-1]], True, 1, 0.6)
    # road labels exactly like the reference (no artificial road lines)
    b=info["boundaries"]
    if b["N"]=="طريق": txt(*m_main(pxmid-2.1, pbb[3]+4.7), "طريق", 3.0, 0.0, None, 5, rot=-1.35)
    if b["E"]=="طريق": txt(*m_main(pbb[2]+3.2, pymid-0.4), "طريق", 3.0, 0.0, None, 5, rot=90.0)
    if b["S"]=="طريق": txt(*m_main(pxmid, pbb[1]-3.5), "طريق", 3.0, 0.0, None, 5)
    if b["W"]=="طريق": txt(*m_main(pbb[0]-4.0, pymid), "طريق", 3.0, 0.0, None, 5, rot=90.0)
    # site inset: grayscale Google photo + black parcel outline (like office model)
    try:
        from PIL import Image as _Im
        if os.path.exists(out_site):
            _im = _Im.open(out_site).convert("L").convert("RGB"); _im.save(out_site)
    except Exception: pass
    try:
        ms.AddRaster(out_site, VARIANT(pythoncom.VT_ARRAY|pythoncom.VT_R8,[INSET[0],INSET[1],0.0]), 100.0, 0.0)
    except Exception as ex: log("site raster err", ex)
    for key,col in (("blue",5),("green",3)):
        poly([m_site(x,y) for x,y in geom[key]], True, col, 1.0)

    try:
        sp=[m_site(x,y) for x,y in parcel[:-1]]
        top=(sum(q[0] for q in sp)/len(sp), max(q[1] for q in sp))
        start=None
        for t in cadplan._read_texts(ms):
            if "موقع العقار" in t["plain"]:
                mn,mx=t["obj"].GetBoundingBox(); start=((float(mn[0])+float(mx[0]))/2.0, float(mn[1])-0.6); break
        if start: cadplan._add_site_leader(ms, start, (top[0], top[1]+0.5))
        for i in range(ms.Count-1,-1,-1):
            e=ms.Item(i)
            if e.ObjectName=="AcDbPolyline" and int(e.Color)==1:
                bb=cadplan._ent_bbox(e)
                if bb and bb[0]>3035 and bb[1]>1845 and bb[2]<3145 and bb[3]<1950:
                    try: e.ConstantWidth=0.3
                    except Exception: pass
    except Exception as ex: log("leader err", ex)

    # usual office north arrow = CHEMAL block from template (do not draw a custom arrow)
    try:
        blk=ms.InsertBlock(VARIANT(pythoncom.VT_ARRAY|pythoncom.VT_R8,(0.0,0.0,0.0)), "CHEMAL", 0.55, 0.55, 0.55, 1.5728, 0)
        bb=cadplan._ent_bbox(blk)
        if bb:
            dx=2763.0-bb[0]; dy=2036.0-bb[3]
            cadplan._move_ent(doc, blk, dx, dy)
            log("north arrow CHEMAL inserted", tuple(round(v,1) for v in cadplan._ent_bbox(blk)))
    except Exception as ex:
        log("north arrow err", ex)

    texts=cadplan._read_texts(ms)
    def set_by(pred,new,height=None):
        for t in texts:
            try:
                if pred(t):
                    cadplan._rewrite_value(ms,t,new,height=height)
                    try: t["obj"].Width=0.0
                    except Exception: pass
                    return t
            except Exception: pass
        return None
    set_by(lambda t:"السلم" in t["plain"], "السلم: 1/500")
    set_by(lambda t:t["plain"].startswith("قسم"), f"قسم: {info['section']}")
    _tt = set_by(lambda t:t["y"]>2050 and ("المسح" in t["plain"] or "مطابقة" in t["plain"]), "مخطط توضيحي لمشروع تقسيم البناية")
    if _tt:
        try:
            _tx = cadplan._read_texts(ms)
            for _q in _tx:
                if "مخطط توضيحي" in _q["plain"]:
                    cadplan._move_ent(doc, _q["obj"], 2838.0-_q["x"], 2062.5-_q["y"]); break
        except Exception: pass
    set_by(lambda t:t["y"]>2030 and t["x"]<3110 and "/" in t["plain"] and any(c.isdigit() for c in t["plain"]), f"{info['year']} / {info['refnum']}")
    set_by(lambda t:abs(t["y"]-2021.2)<2.0 and t["x"]<3110 and ":" not in t["plain"], info["wilaya"])
    set_by(lambda t:abs(t["y"]-2001.7)<2.5 and t["x"]<3110 and ":" not in t["plain"], info["daira"])
    set_by(lambda t:abs(t["y"]-1983.6)<2.5 and t["x"]<3110 and ":" not in t["plain"], info["commune"])
    # shift the four header rows up 7.2 mm (user's model spacing)
    for t in texts:
        try:
            if t["x"]>=3039 and 1975 < t["y"] < 2045 and t["y"] > 1970:
                cadplan._move_ent(doc, t["obj"], 0.0, 7.2)
        except Exception: pass
    # applicants: الطالبين + shortened names in two big lines
    for t in list(texts):
        try:
            if 1954.0<=t["y"]<=1973.0 and t["x"]>=3039.0: t["obj"].Delete()
        except Exception: pass
    for t in list(texts):
        try:
            if t["x"]>=3039 and ("الطالبين" in t["plain"] or "الطالبان" in t["plain"]): t["obj"].Delete()
        except Exception: pass
    txt(3137.0,1978.2,"الطالبين:",5.0,0.0,None,3)
    for i,ap in enumerate(info["applicants"][:2]):
        short=re.sub(r"\s+بن(?:ت)?\s+.*$", "", (ap["name"] or "").strip())
        txt(3104.6, 1978.4 - i*11.1, "- "+short, 5.0, 0.0, None, 3)
    set_by(lambda t:abs(t["y"]-1801.8)<2.0 and any(c.isdigit() for c in t["plain"]), f"{info['today'].year}/{info['today'].month:02d}/{info['today'].day:02d}")
    if not any("مرفق" in t["plain"] for t in texts):
        txt(3137.0,2064.0,"بالخبرة مرفق مخطط",3.2,0.0,None,3)
    # legend: keep only red «مخطط المسح العام» (delete black «حدود العقار» row)
    for t in list(texts):
        try:
            if t["x"]<2860 and t["y"]<1845:
                if 1832.0 <= t["y"] <= 1842.0:
                    t["obj"].Delete()
                elif 1824.0 <= t["y"] < 1832.0:
                    cadplan._rewrite_value(ms,t,"مخطط المسح العام")
        except Exception: pass
    for i in range(ms.Count-1,-1,-1):
        try:
            e=ms.Item(i)
            if e.ObjectName=="AcDbPolyline":
                bb=cadplan._ent_bbox(e)
                if bb and bb[0]<2860 and bb[2]>2795 and bb[3]<1850 and bb[1]>1820:
                    if float(bb[1])>1830:
                        e.Delete()   # black swatch removed
                    elif int(e.Color)==1 and float(bb[3])<1830:
                        try: e.ConstantWidth=1.0
                        except Exception: pass
        except Exception: pass
    # old table removal
    for i in range(ms.Count-1,-1,-1):
        e=ms.Item(i)
        if e.ObjectName not in ("AcDbMText","AcDbText","AcDbPolyline","AcDbLine"): continue
        try:
            if e.ObjectName in ("AcDbMText","AcDbText"):
                p=e.InsertionPoint; x,y=float(p[0]),float(p[1])
                if 2825<=x<=3038 and 1815<=y<=1850: e.Delete(); continue
            else:
                bb=cadplan._ent_bbox(e)
                if bb and bb[0]>=2825 and bb[2]<=3038 and bb[1]>=1818 and bb[3]<=1852: e.Delete(); continue
        except Exception: pass
    # ---------- table: exact reference grid ----------
    cols=[2835.8,2851.8,2892.8,2905.8,2930.8,2950.8,2968.8,2993.8,3010.8]
    y_top,y_h,y_r1,y_r2=1846.0,1838.0,1831.0,1824.0
    for x in cols: line(x,y_r2,x,y_top,7,0.25)
    line(cols[0],y_top,cols[-1],y_top,7,0.25)
    line(cols[0],y_h,cols[-1],y_h,7,0.25)
    line(cols[0],y_r1,cols[7],y_r1,7,0.25)   # middle line stops before the merged section cell (reference)
    line(cols[0],y_r2,cols[-1],y_r2,7,0.25)
    headers=["اللون","المستغل","النسبة %","مساحة غير مستغلة","المساحة المبنية","المساحة الكلية","مجموعة الملكية","القسم"]
    for i,hd in enumerate(headers):
        hh = 3.0 if hd=="القسم" else 1.9
        txt((cols[i]+cols[i+1])/2.0,(y_top+y_h)/2.0,hd,hh,0.0,None,5)
    grp=info["group"]
    def short_owner(n):
        return re.sub(r"\s+بن(?:ت)?\s+.*$", "", str(n or "").strip())
    names=[short_owner(info["applicants"][0]["name"]) if info["applicants"] else "",
           short_owner(info["applicants"][1]["name"]) if len(info["applicants"])>1 else ""]
    rows=[("blue",names[0],info["parts"][0]["area"],f'{grp} جزء "أ"',info["section"]),
          ("green",names[1],info["parts"][1]["area"],f'{grp} جزء "ب"',info["section"])]
    for ridx,row in enumerate(rows):
        ym=((y_h+y_r1)/2.0) if ridx==0 else ((y_r1+y_r2)/2.0)
        line(2838.3,ym,2849.3,ym,5 if row[0]=="blue" else 3,1.0)
        vals=[row[1],"100","00.00",f"{row[2]:.2f}",f"{row[2]:.2f}",row[3],row[4]]
        for ci,val in enumerate(vals,start=1):
            is_grp = (ci==6)
            if ci==7: continue   # merged section cell drawn once below
            hh = 3.0 if is_grp else 2.0
            cc = (5 if row[0]=="blue" else 3) if is_grp else None
            txt((cols[ci]+cols[ci+1])/2.0,ym,val,hh,0.0,cc,5)
    txt((cols[7]+cols[8])/2.0,1832.0,str(info["section"]),3.0,0.0,None,5)
    try: doc.SendCommand('(command "_.ZOOM" "_E")\n')
    except Exception: pass
    for _ in range(6):
        try: doc.Save(); break
        except Exception as ex: time.sleep(1.2)
    try: _nents = ms.Count
    except Exception: _nents = -1
    log("plan saved", out_dwg, "entities", _nents)
    try: doc.Close(False)
    except Exception: pass

# ---------------- main ----------------
def process_folder(folder, out_dir=None, overrides=None):
    folder = os.path.abspath(folder); out_dir = out_dir or folder
    os.makedirs(out_dir, exist_ok=True)
    files = [f for f in os.listdir(folder) if os.path.isfile(os.path.join(folder, f))]
    # engineer dwg = any .dwg not PV.dwg/PV.bak
    dwgs = [f for f in files if f.lower().endswith(".dwg") and not f.lower().startswith("pv")]
    if not dwgs: raise RuntimeError("لا يوجد ملف مهندس DWG")
    dwgs.sort(key=lambda f: (0 if "kisma" in f.lower() or "تقسيم" in f else 1, -os.path.getsize(os.path.join(folder, f))))
    eng_path = os.path.join(folder, dwgs[0])
    log("engineer", eng_path)
    eng = scan_engineer(eng_path)
    refnum = re.match(r"\s*(\d+)", os.path.basename(folder.rstrip("\\/")))
    refnum = refnum.group(1) if refnum else "1111"
    year = str(date.today().year)
    docs = extract_docs(folder, files)
    try:
        kf = json.load(open(os.path.join(HERE, "data", "division_known.json"), encoding="utf-8"))
        fix = kf.get(refnum) or {}
        for kk, vv in fix.items(): docs[kk] = vv
        if fix: log("known fixes applied", list(fix.keys()))
    except Exception: pass
    # commune detect from engineer texts + folder + docs
    extra = " ".join([eng["blob"], str(docs.get("commune") or ""), str(docs.get("card_commune") or "")])
    comm = appmod.detect_commune(folder, extra=extra) or {}
    if not comm:
        raise RuntimeError("البلدية غير محددة")
    co = comm["co"]; commune = docs.get("commune") or comm.get("name"); daira = docs.get("daira") or comm.get("daira"); wilaya = docs.get("wilaya") or comm.get("wilaya") or "سطيف"
    grp = int(docs.get("group") or eng.get("grp") or 0); sec = int(docs.get("section") or eng.get("sec") or 0)
    if not grp or not sec:
        # try regex from certificate/engineer raw
        m = re.search(r"مجموعة\s*ملكية\s*رقم\s*[:\-]?\s*(\d+)", eng["blob"]); grp = grp or (int(m.group(1)) if m else 0)
        m = re.search(r"قسم\s*رقم\s*[:\-]?\s*(\d+)", eng["blob"]); sec = sec or (int(m.group(1)) if m else 0)
    log("commune", co, commune, "grp/sec", grp, sec)
    km = core.kml_lookup_any(co, sec, grp)
    if not km or not km.get("ring"):
        # try every commune whose Arabic name matches the detected commune
        def _cn(x):
            x = re.sub(r"\s+", "", str(x or ""))
            for a in ("أ", "إ", "آ", "ٱ"): x = x.replace(a, "ا")
            return x.replace("ة", "ه").replace("ى", "ي")
        cn = _cn(commune)
        for cc in core.load_communes():
            names = [cc.get("display_ar"), cc.get("name_ar"), cc.get("arch_folder"), cc.get("name_fr")]
            if any(cn and (cn in _cn(n) or _cn(n) in cn) for n in names):
                try:
                    k2 = core.kml_lookup_any(cc["co"], sec, grp)
                except Exception:
                    k2 = None
                if k2 and k2.get("ring"):
                    co = cc["co"]; km = k2
                    commune = cc.get("display_ar") or commune
                    daira = cc.get("daira_ar") or daira
                    wilaya = cc.get("wilaya_ar") or wilaya
                    log("commune fallback co", co, commune)
                    break
    if not km or not km.get("ring"):
        raise RuntimeError(f"لم يتم العثور على المجموعة {grp} قسم {sec} في KML")
    ring = km["ring"]
    lon0 = sum(p[0] for p in ring)/len(ring); lat0 = sum(p[1] for p in ring)/len(ring)
    kx = 111320.0*math.cos(math.radians(lat0)); ky = 111320.0
    def l2m(lon, lat): return ((float(lon)-lon0)*kx, (float(lat)-lat0)*ky)
    parcel = Polygon([l2m(p[0], p[1]) for p in ring]).buffer(0)
    parcel_pts = list(parcel.exterior.coords)[:-1]
    # applicants: vision reads all ID documents/pages as a list of persons
    people = extract_people(folder, files)
    applicants = []
    for p in people:
        applicants.append({"name": p.get("name") or "", "hon": "السيد",
                           "id_type": p.get("id_type") or "بطاقة التعريف الوطنية",
                           "id_number": str(p.get("id_number") or ""),
                           "id_date": str(p.get("id_date") or ""),
                           "birth_date": str(p.get("birth_date") or ""),
                           "birth_place": str(p.get("birth_place") or ""),
                           "source": "vision"})
    if not applicants:
        applicants = appmod.collect_applicants(folder)
    log("applicants raw", [a.get("name") for a in applicants])
    # use engineer drawing owner line to restore full applicant names (OCR often truncates/misreads them)
    try:
        own_line = ""
        for t in eng["texts"]:
            pl = t["plain"]
            if "مجموعة" not in pl and (" و" in pl or "وكتفي" in pl or "و كتفي" in pl) and len(re.findall(r"[ء-ي]{3,}", pl)) >= 2:
                if any(k in pl for k in ("بوقطوشة", "كتفي", "بني", "بن")):
                    own_line = pl; break
        if own_line:
            chunks = [c.strip() for c in re.split(r"\s+و\s*|\s*و(?=[بك][ء-ي])", own_line) if c.strip()]
            chunks = [c for c in chunks if len(c) >= 6 and not c.startswith("حي")]
            if chunks:
                def sim(a, b_):
                    sa = set(re.sub(r"\s+", "", a)); sb = set(re.sub(r"\s+", "", b_))
                    return len(sa & sb) / max(1.0, len(sa | sb))
                matched = []; usedp = set()
                for ch in chunks[:2]:
                    bi = None; bs = -1.0
                    for pi, ap in enumerate(applicants):
                        if pi in usedp: continue
                        sc = sim(ap["name"], ch)
                        if sc > bs: bs = sc; bi = pi
                    if bi is not None and bs > 0.25:
                        ap = dict(applicants[bi]); ap["name"] = ch; matched.append(ap); usedp.add(bi)
                    else:
                        matched.append({"name": ch, "hon": "السيد", "id_type": "بطاقة التعريف الوطنية",
                                        "id_number": "", "id_date": "", "birth_date": "", "birth_place": "", "source": "engineer"})
                applicants = matched
                # repair national-ID details from any vision/OCR person with a valid 9-digit number
                for ap in applicants:
                    if "تعريف" not in str(ap.get("id_type") or ""): continue
                    num = re.sub(r"\D", "", str(ap.get("id_number") or ""))
                    if len(num) == 9: continue
                    for q in people:
                        qn = re.sub(r"\D", "", str(q.get("id_number") or ""))
                        if "تعريف" in str(q.get("id_type") or "") and len(qn) == 9:
                            sa = set(re.sub(r"\s+", "", ap["name"])); sq = set(re.sub(r"\s+", "", str(q.get("name") or "")))
                            if len(sa & sq) >= 2:
                                ap["id_number"] = qn
                                if not ap.get("id_date") and q.get("id_date"): ap["id_date"] = q.get("id_date")
                                if not ap.get("birth_date") and q.get("birth_date"): ap["birth_date"] = q.get("birth_date")
                                break
                log("owner line", own_line, "->", chunks)
    except Exception as ex: log("owner name fix err", ex)
    log("applicants", [a.get("name") for a in applicants])
    # procrustes engineer red parcel -> KML parcel
    tf = None
    if eng.get("red") and len(eng["red"]["pts"]) >= 3:
        tf, resid = procrustes(eng["red"]["pts"], parcel_pts)
        log("procrustes residual m", round(resid, 3))
    # context polygons transformed
    ctx_polys = []
    if tf is not None:
        for p in eng.get("ctx_polys", []):
            try:
                q = tf(np.array(p, float)).tolist()
                if Polygon(q).area > 20: ctx_polys.append(q)
            except Exception: pass
    ctx_lines = []
    if tf is not None:
        for ln in eng.get("linework", []):
            try:
                if str(ln.get("layer")) != "Cad_Ilots" or ln.get("closed"): continue
                if len(ln.get("pts") or []) < 12: continue
                q = tf(np.array(ln["pts"], float)).tolist()
                ctx_lines.append(q)
            except Exception: pass
    # boundaries from context occupancy (road = no buildings close outside side)
    def infer_boundaries():
        b = {"N":"طريق","E":"طريق","S":"طريق","W":"طريق"}
        if not ctx_polys: return b
        try:
            union = unary_union([Polygon(p).buffer(0) for p in ctx_polys if Polygon(p).is_valid])
            xmin,xmax,ymin,ymax = parcel.bounds
            bands = {
                "N": sbox(xmin, ymax+1.0, xmax, ymax+12.0),
                "S": sbox(xmin, ymin-12.0, xmax, ymin-1.0),
                "E": sbox(xmax+1.0, ymin, xmax+12.0, ymax),
                "W": sbox(xmin-12.0, ymin, xmin-1.0, ymax),
            }
            for k, bx in bands.items():
                ar = union.intersection(bx).area
                log("band", k, "building area", round(ar,1))
                b[k] = "مسكن مجاور" if ar > 4.0 else "طريق"
        except Exception as ex: log("boundary err", ex)
        return b
    bounds = infer_boundaries()
    # prefer the engineer certificate wording: «طريق» sides stay road, any other boundary becomes «مسكن مجاور»
    ocr_b = {"N": docs.get("boundary_north"), "S": docs.get("boundary_south"),
             "E": docs.get("boundary_east"), "W": docs.get("boundary_west")}
    if any(str(v or "").strip() for v in ocr_b.values()):
        for k, v in ocr_b.items():
            v = str(v or "").strip()
            if v:
                bounds[k] = "طريق" if "طريق" in v else "مسكن مجاور"
    log("boundaries", bounds)
    # parts geometry: blue = west part1 (أ), green = east part2 (ب), split target from certificate
    total = pnum(docs.get("area_total")) or pnum(docs.get("card_area")) or parcel.area
    p1c = pnum(docs.get("part1_area")); p2c = pnum(docs.get("part2_area"))
    log("areas cert", p1c, p2c, "total", total, "kind", docs.get("kind"))
    target = (p1c / (p1c + p2c)) if (p1c and p2c and (p1c+p2c) > 0) else 0.5
    pts = list(parcel.exterior.coords)[:-1]
    best = None
    for i in range(len(pts)):
        a, bb = pts[i], pts[(i+1) % len(pts)]
        dx, dy = bb[0]-a[0], bb[1]-a[1]; L = math.hypot(dx, dy)
        ang = abs(math.degrees(math.atan2(dy, dx)))
        if L > 8 and min(abs(ang-90), abs(ang-270)) < 15: best = (a, bb)
    if best:
        a, bb = best; d = (bb[0]-a[0], bb[1]-a[1]); dl = math.hypot(*d); d = (d[0]/dl, d[1]/dl)
    else: d = (0.0, 1.0)
    n = (d[1], -d[0])
    if n[0] < 0: n = (-n[0], -n[1])
    proj = lambda p: p[0]*n[0] + p[1]*n[1]
    vals = [proj(p) for p in pts]; lo, hi = min(vals), max(vals)
    def west_area(c): return parcel.intersection(sbox(lo-1, -100, c, 100)).area
    a0, a1 = lo, hi
    for _ in range(60):
        mid = (a0+a1)/2.0
        if west_area(mid)/parcel.area < target: a0 = mid
        else: a1 = mid
    c = (a0+a1)/2.0
    west = parcel.intersection(sbox(lo-1,-100,c,100)); east = parcel.intersection(sbox(c,-100,hi+1,100))
    if p1c and p2c:
        ar1, ar2 = p1c, p2c
    else:
        ar1 = round(west.area, 2); ar2 = round(total - ar1, 2)
    # owners: prefer certificate names else applicants
    own_all = docs.get("owners_all") or eng.get("owner_text") or ""
    if not own_all:
        # find engineer text line containing "و" & two names near group text
        for t in eng["texts"]:
            pl = t["plain"]
            if "مجموعة" not in pl and "بوقطوشة" in pl and "كتفي" in pl:
                own_all = pl; break
    if not own_all:
        own_all = " و ".join(a["name"] for a in applicants[:2])
    parts_owners = [docs.get("part1_owner") or (applicants[0]["name"] if applicants else ""),
                    docs.get("part2_owner") or (applicants[1]["name"] if len(applicants)>1 else "")]
    # Word owners should be full names from applicants when matched
    if applicants:
        parts_owners[0] = applicants[0]["name"]
        if len(applicants) > 1: parts_owners[1] = applicants[1]["name"]
    bN, bS, bE, bW = bounds["N"], bounds["S"], bounds["E"], bounds["W"]
    parts = [
        {"key":"blue","area":float(ar1),"owner":parts_owners[0],
         "bounds":{"N":bN,"S":bS,"E":f'الحصة {grp} جزء "ب"',"W":bW}},
        {"key":"green","area":float(ar2),"owner":parts_owners[1],
         "bounds":{"N":bN,"S":bS,"E":bE,"W":f'الحصة {grp} جزء "أ"'}},
    ]
    # legal phrase from property card
    doc_type = str(docs.get("card_doc_type") or "بطاقة عقارية منشئة ومقيدة").strip()
    vol = str(docs.get("card_volume") or "").strip(); case = str(docs.get("card_case") or "").strip()
    if ("منشئ" in doc_type or doc_type.startswith("بطاقة")) and "عقارية" not in doc_type:
        doc_type = "بطاقة عقارية منشئة ومقيدة"
    if vol and case:
        legal_phrase = f"{doc_type}، إيداع حجم {vol}، تربية {case}"
    else:
        legal_phrase = doc_type
    legal_phrase = legal_phrase.replace("تربية", "تربيعة").rstrip(".")
    raw_kind = str(docs.get("kind") or "").strip()
    if any(k in eng.get("blob", "") for k in ("طابق", "بناي", "بناية", "مسكن")) or any(k in raw_kind for k in ("بناي", "مسكن", "سكن", "طابق", "عقار")) or (docs.get("part1_area") and docs.get("part2_area")):
        kind = "مسكن"
    elif "أرض" in raw_kind or "ارض" in raw_kind:
        kind = "قطعة أرض"
    else:
        kind = raw_kind.split(":")[0].strip() or "مسكن"
    today = date.today()
    info = {
        "refnum": refnum, "ref": refnum, "year": year,
        "commune": commune, "daira": daira, "wilaya": wilaya,
        "group": grp, "section": sec, "area": f"{float(total):.2f}",
        "kind": kind, "legal_phrase": legal_phrase,
        "owners_all": own_all, "parts": parts, "boundaries": bounds,
        "applicants": applicants, "today": today,
        "month_name": AR_MONTHS[today.month-1],
        "receive_day": str(today.day), "receive_month": AR_MONTHS[today.month-1],
    }
    if overrides: info.update(overrides)
    # geom for plan
    def gpts(g): return [[round(x,3), round(y,3)] for x,y in g.exterior.coords]
    geom = {
        "lon0": lon0, "lat0": lat0, "kx": kx, "ky": ky,
        "parcel": gpts(parcel), "blue": gpts(west), "green": gpts(east),
        "area_parcel": parcel.area,
        "group_label_a": f'{grp} جزء "أ"', "group_label_b": f'{grp} جزء "ب"',
    }
    out_site = os.path.join(out_dir, "PV_site.png")
    fetch_site_image(lon0, lat0, kx, ky, out_site, 65.0, 20)
    out_dwg = os.path.join(out_dir, "PV.dwg")
    make_plan(folder, out_dwg, out_site, info, geom, {"polys": ctx_polys, "lines": ctx_lines})
    out_docx = os.path.join(out_dir, "pv.docx")
    make_docx(folder, out_docx, info)
    log("DONE", folder, out_dwg, out_docx)
    return {"ok": True, "dwg": out_dwg, "docx": out_docx, "info": info}

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("usage: python division.py <dossier_folder>"); sys.exit(1)
    res = process_folder(sys.argv[1])
    print(json.dumps({k: v for k, v in res.items() if k != "info"}, ensure_ascii=False))

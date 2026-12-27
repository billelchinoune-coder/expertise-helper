# -*- coding: utf-8 -*-
"""Automatic old-plan number lookup.

Uses the georeferenced old-plan rasters (UTM 31N Nord Sahara 1959 / Clarke 1880)
from D:/donné/Ancien Plan/_match_tools/matched_rasters.json, crops the matched
sheet around the property's geo-location and asks the vision model to read the
old parcel fraction (parcel number / investigation number), e.g. 3/6009.
"""
import os, math, json, time, base64, io, re
from PIL import Image, ImageDraw

Image.MAX_IMAGE_PIXELS = None

ROOT = r"D:/donné/Ancien Plan"
SPECS = os.path.join(ROOT, "_match_tools", "matched_rasters.json")
CACHE_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "old_lookup_cache.json")

A_NS = 6378249.145
F_NS = 1.0 / 293.465
A_WGS = 6378137.0
F_WGS = 1.0 / 298.257223563
# Nord Sahara 1959 -> WGS84 (EPSG:10296)
DATUM = (-267.407, -47.068, 446.357, -0.179423, 5.577661, -1.27762, 1.204866)


def _geod_to_ecef(lat, lon, h, a, f):
    e2 = f * (2 - f)
    N = a / math.sqrt(1 - e2 * math.sin(lat) ** 2)
    return ((N + h) * math.cos(lat) * math.cos(lon),
            (N + h) * math.cos(lat) * math.sin(lon),
            (N * (1 - e2) + h) * math.sin(lat))


def _ecef_to_geod(X, Y, Z, a, f):
    e2 = f * (2 - f)
    lon = math.atan2(Y, X)
    p = math.hypot(X, Y)
    lat = math.atan2(Z, p * (1 - e2))
    for _ in range(10):
        N = a / math.sqrt(1 - e2 * math.sin(lat) ** 2)
        h = p / math.cos(lat) - N
        lat = math.atan2(Z, p * (1 - e2 * N / (N + h)))
    return lat, lon


def _utm_fwd(latd, lond, a, f, zone=31):
    e2 = f * (2 - f)
    ep2 = e2 / (1 - e2)
    k0 = 0.9996
    lat = math.radians(latd)
    lon = math.radians(lond)
    lon0 = math.radians((zone - 1) * 6 - 180 + 3)
    N = a / math.sqrt(1 - e2 * math.sin(lat) ** 2)
    T = math.tan(lat) ** 2
    C = ep2 * math.cos(lat) ** 2
    A = math.cos(lat) * (lon - lon0)
    M = a * ((1 - e2 / 4 - 3 * e2 ** 2 / 64 - 5 * e2 ** 3 / 256) * lat
             - (3 * e2 / 8 + 3 * e2 ** 2 / 32 + 45 * e2 ** 3 / 1024) * math.sin(2 * lat)
             + (15 * e2 ** 2 / 256 + 45 * e2 ** 3 / 1024) * math.sin(4 * lat)
             - (35 * e2 ** 3 / 3072) * math.sin(6 * lat))
    E = 500000 + k0 * N * (A + (1 - T + C) * A ** 3 / 6 + (5 - 18 * T + T ** 2 + 72 * C - 58 * ep2) * A ** 5 / 120)
    Nn = k0 * (M + N * math.tan(lat) * (A ** 2 / 2 + (5 - T + 9 * C + 4 * C ** 2) * A ** 4 / 24
                                        + (61 - 58 * T + T ** 2 + 600 * C - 330 * ep2) * A ** 6 / 720))
    return E, Nn


def wgs84_to_grid_utm(latd, lond):
    """WGS84 lat/lon -> UTM 31N coordinates on Nord Sahara 1959 (Clarke 1880)."""
    lat = math.radians(latd); lon = math.radians(lond)
    X, Y, Z = _geod_to_ecef(lat, lon, 0.0, A_WGS, F_WGS)
    tx, ty, tz, rx, ry, rz, ds = DATUM
    rx = math.radians(rx / 3600.0); ry = math.radians(ry / 3600.0); rz = math.radians(rz / 3600.0)
    s = ds * 1e-6
    x = (X - tx) / (1 + s); y = (Y - ty) / (1 + s); z = (Z - tz) / (1 + s)
    X0 = x + rz * y - ry * z
    Y0 = -rz * x + y + rx * z
    Z0 = ry * x - rx * y + z
    la, lo = _ecef_to_geod(X0, Y0, Z0, A_NS, F_NS)
    return _utm_fwd(math.degrees(la), math.degrees(lo), A_NS, F_NS, 31)


def _load_catalog():
    try:
        specs = json.load(open(SPECS, encoding="utf-8"))
    except Exception:
        return []
    # map basename -> actual file under ROOT (handles stale absolute paths)
    files = {}
    for dp, dn, fn in os.walk(ROOT):
        for f in fn:
            if f.lower().endswith((".jpg", ".jpeg", ".png", ".bmp")):
                files.setdefault(f, os.path.join(dp, f))
    rows = []
    seen = set()
    for dwgkey, items in specs.items():
        for r in items:
            base = os.path.basename(str(r.get("image") or "").replace("\\", "/"))
            if not base or base in seen:
                continue
            path = files.get(base)
            if not path:
                continue
            seen.add(base)
            try:
                W = float(r["W"]); H = float(r["H"]); iw = float(r["iw"]); ih = float(r["ih"])
            except Exception:
                continue
            px_per_m = (W + H) / 2.0 / ((iw + ih) / 2.0)
            if px_per_m < 0.35:
                continue  # regional overview sheets (g.jpg) are too coarse for parcel numbers
            low = (base + " " + dwgkey).lower()
            if "sebkha" in low and base.lower() == "sebkha g.jpg" and abs(float(r.get("ox", 0)) - 730110.972) > 1000:
                continue
            rows.append({
                "base": base, "path": path, "dwg": dwgkey,
                "ox": float(r["ox"]), "oy": float(r["oy"]), "rot": float(r["rot"]),
                "iw": iw, "ih": ih, "W": W, "H": H, "px_per_m": px_per_m,
            })
    rows.sort(key=lambda q: -q["px_per_m"])
    return rows


_CATALOG = None


def catalog():
    global _CATALOG
    if _CATALOG is None:
        _CATALOG = _load_catalog()
    return _CATALOG


def _to_pixel(r, e, n):
    dx, dy = e - r["ox"], n - r["oy"]
    th = r["rot"]
    u = (math.cos(th), math.sin(th))
    v = (-math.sin(th), math.cos(th))
    a = dx * u[0] + dy * u[1]
    b = dx * v[0] + dy * v[1]
    if not (-5 <= a <= r["iw"] + 5 and -5 <= b <= r["ih"] + 5):
        return None
    px = a / r["iw"] * r["W"]
    py = b / r["ih"] * r["H"]          # from bottom
    row = r["H"] - py                   # from top
    return px, row


def _place_for(r):
    low = (r["base"] + " " + r["path"]).lower()
    if "sebkha" in low:
        return "لدوار السبخة"
    if "frikat" in low or "feuille" in low:
        return "لدوار لفريقات"
    if "chott el malah" in low:
        return "لدوار شط المالح"
    if "guebelt zdim" in low:
        return "لدوار قبلة زديم"
    if "khab" in low and "kser" in low:
        return "لدوار خربة قصر الطير"
    if "ampere" in low:
        return "لإقليم أمبير"
    return ""


def _inv_type_for(r):
    return "التحقيق الجماعي" if "sebkha" in (r["base"] + " " + r["path"]).lower() else "التحقيق الجزئي"


def _pad_old_num(v):
    s = str(v or "").strip()
    if not s:
        return ""
    if s.isdigit() and len(s) == 1:
        return "0" + s
    return s


def _vision_read(crop_img, r, px, row, half):
    """Mark the property point on the crop and ask DeepSeek vision for the old fraction."""
    vis = crop_img.convert("RGB")
    dr = ImageDraw.Draw(vis)
    cx = int(round(px)); cy = int(round(row))
    w = vis.size[0]; h = vis.size[1]
    if not (0 <= cx < w and 0 <= cy < h):
        cx = min(max(cx, 8), w - 9); cy = min(max(cy, 8), h - 9)
    # bright white halo + red cross: visible even on reddish scans and does not hide labels
    dr.ellipse((cx - 26, cy - 26, cx + 26, cy + 26), outline=(255, 255, 255), width=7)
    dr.ellipse((cx - 22, cy - 22, cx + 22, cy + 22), outline=(255, 0, 0), width=4)
    dr.line((cx - 44, cy, cx + 44, cy), fill=(255, 0, 0), width=3)
    dr.line((cx, cy - 44, cx, cy + 44), fill=(255, 0, 0), width=3)
    # keep the API image <= 1600 px so labels stay as sharp as the model allows
    if max(vis.size) > 1600:
        k = 1600.0 / max(vis.size)
        vis = vis.resize((max(1, int(vis.size[0] * k)), max(1, int(vis.size[1] * k))), Image.LANCZOS)
    buf = io.BytesIO()
    vis.save(buf, format="JPEG", quality=92)
    b64 = base64.b64encode(buf.getvalue()).decode()
    prompt = ("هذه قصاصة من مخطط قديم جزائري (Plan régulier) فيها علامة حمراء صغيرة عند موقع العقار. "
              "القطع القديمة تكتب أرقامها غالباً على شكل كسر: الرقم العلوي = رقم القطعة القديمة، "
              "والرقم السفلي = رقم التحقيق (التحقيق الجزئي/الجماعي) أو رقم المجال. "
              "اقرأ الرقم القديم للقطعة التي تقع فيها العلامة الحمراء. تنبيهات مهمة: "
              "1) القطعة قد تكون كبيرة جداً وكتابة الكسر بعيدة عن العلامة الحمراء بمئات البكسلات؛ ابحث داخل نفس القطعة المحاطة بالحدود (الخط الأحمر/الوردي السميك) وليس فقط قرب العلامة. "
              "2) الأرقام المكتوبة داخل دائرة صغيرة منفردة (مثل 33) أو الكتابات الخفيفة خارج القطع ليست بالضرورة رقم القطعة. "
              "3) تجاهل أرقام القطع المجاورة واقرأ فقط الكسر الواقع داخل القطعة المحيطة بالعلامة. "
              "أرجع JSON فقط بهذا الشكل: "
              "{\"found\": true/false, \"parcel_number\":\"...\", \"investigation\":\"...\", "
              "\"fraction_text\":\"...\", \"confidence\":0.0, \"notes\":\"...\"} "
              "لا تخترع رقماً إذا لم يظهر بوضوح.")
    try:
        import app as _app
        res = _app._deepseek_vision_json(prompt, b64, "image/jpeg")
    except Exception as ex:
        return {"found": False, "error": str(ex)}
    if not isinstance(res, dict):
        return {"found": False, "error": "vision response invalid"}
    if res.get("error"):
        return {"found": False, "error": str(res.get("error"))}
    return res


def lookup_old_number(lat, lon, force=False):
    """Find which matched old-plan sheet covers (lat, lon) and read its old parcel number."""
    try:
        lat = float(lat); lon = float(lon)
    except Exception:
        return {"found": False, "error": "إحداثيات الموقع غير صالحة"}
    key = f"{lat:.5f},{lon:.5f}"
    cache = {}
    try:
        if os.path.exists(CACHE_FILE):
            cache = json.load(open(CACHE_FILE, encoding="utf-8"))
    except Exception:
        cache = {}
    if not force and key in cache:
        _cv = cache[key]
        if _cv.get("found") or ("لم يُقرأ" not in str(_cv.get("error") or "")):
            return _cv
    e, n = wgs84_to_grid_utm(lat, lon)
    cats = catalog()
    covering = []
    for r in cats:
        pix = _to_pixel(r, e, n)
        if pix:
            covering.append((r, pix[0], pix[1]))
    if not covering:
        res = {"found": False, "error": "لا توجد ورقة مخطط قديم مطابقة على المسح/قوقل تغطي هذا الموقع",
               "lat": lat, "lon": lon, "e": round(e, 1), "n": round(n, 1)}
        cache[key] = res
        _save_cache(cache)
        return res
    last_err = None
    for r, px, row in covering[:3]:
        try:
            im = Image.open(r["path"])
            W, H = im.size
            # multi-scale crops: tight (sharp label near the mark), wide (labels far away inside
            # the same big parcel — very common on the old regular plan), then very tight.
            found_any = []
            for half in (650, 1400, 420):
                x0 = max(0, int(round(px)) - half); y0 = max(0, int(round(row)) - half)
                x1 = min(W, int(round(px)) + half); y1 = min(H, int(round(row)) + half)
                if x1 - x0 < 100 or y1 - y0 < 100:
                    continue
                crop = im.crop((x0, y0, x1, y1))
                res = _vision_read(crop, r, px - x0, row - y0, half)
                if res.get("found"):
                    pn = str(res.get("parcel_number") or "").strip()
                    inv = str(res.get("investigation") or "").strip()
                    frac = str(res.get("fraction_text") or "").strip()
                    if not pn and "/" in frac:
                        a, b = frac.split("/", 1); pn = a.strip(); inv = inv or b.strip()
                    pn = pn.replace("رقم", "").strip(" .:-")
                    if pn and not re.search(r"\d", pn):
                        pn = ""
                    if pn:
                        try:
                            conf = float(res.get("confidence") or 0.0)
                        except Exception:
                            conf = 0.0
                        found_any.append((conf, half, res, pn, inv, frac))
                        if conf >= 0.86:
                            break
                else:
                    last_err = res.get("error") or "لم يُقرأ الرقم القديم بوضوح"
            if not found_any:
                last_err = last_err or "لم يُقرأ الرقم القديم بوضوح"
                continue
            found_any.sort(key=lambda z: -z[0])
            conf, half, res, pn, inv, frac = found_any[0]
            # clean common OCR decorations
            inv = inv.replace("رقم", "").replace("التحقيق الجزئي", "").replace("التحقيق الجماعي", "").strip(" .:-")
            out = {
                "found": True,
                "old_case": "numbered",
                "old_num": _pad_old_num(pn),
                "old_num2": "",
                "old_inv": (_inv_type_for(r) + " " + inv) if inv else "",
                "old_place": _place_for(r),
                "fraction_text": frac,
                "confidence": res.get("confidence"),
                "notes": res.get("notes", ""),
                "sheet": r["base"],
                "dwg": r["dwg"],
                "lat": lat, "lon": lon,
                "e": round(e, 1), "n": round(n, 1),
                "crop_half": half,
            }
            cache[key] = out
            _save_cache(cache)
            return out
        except Exception as ex:
            last_err = str(ex)
            continue
    res = {"found": False, "error": last_err or "تعذر قراءة الرقم القديم من الورقة المطابقة",
           "lat": lat, "lon": lon, "e": round(e, 1), "n": round(n, 1)}
    cache[key] = res
    _save_cache(cache)
    return res


def _save_cache(cache):
    try:
        os.makedirs(os.path.dirname(CACHE_FILE), exist_ok=True)
        json.dump(cache, open(CACHE_FILE, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    except Exception:
        pass


if __name__ == "__main__":
    import sys
    lat = float(sys.argv[1]) if len(sys.argv) > 1 else 35.93483944447447
    lon = float(sys.argv[2]) if len(sys.argv) > 2 else 5.281373994816306
    print(json.dumps(lookup_old_number(lat, lon, force=True), ensure_ascii=False, indent=2))

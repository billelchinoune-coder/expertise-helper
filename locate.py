# -*- coding: utf-8 -*-
"""Geolocate a topographic levant using the Google Earth image embedded in its DWG.

The raw drawing contains a north-up Google image (g.jpg) placed as a raster.  We
match that image against live satellite tiles of the commune, then read the
parcel position in geographic coordinates and find the cadastral parcel that
contains it (the true section / ownership group).
"""
import os, sys, json, math, time, re, hashlib, urllib.request, concurrent.futures, threading

APP_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, APP_DIR)
import core

CACHE_DIR = os.path.join(APP_DIR, "data")
TILE_DIR = os.path.join(CACHE_DIR, "tiles")
os.makedirs(TILE_DIR, exist_ok=True)
_GEO_CACHE = os.path.join(CACHE_DIR, "geoloc_cache.json")
_lock = threading.Lock()

def _load_cache():
    try:
        return json.load(open(_GEO_CACHE, encoding="utf-8"))
    except Exception:
        return {}

def _save_cache(c):
    try:
        json.dump(c, open(_GEO_CACHE, "w", encoding="utf-8"), ensure_ascii=False)
    except Exception:
        pass

def _deg2num(lat, lon, z):
    n = 2 ** z
    x = (lon + 180.0) / 360.0 * n
    y = (1.0 - math.log(math.tan(math.radians(lat)) + 1.0 / math.cos(math.radians(lat))) / math.pi) / 2.0 * n
    return x, y

def _num2deg(x, y, z):
    n = 2 ** z
    lon = x / n * 360.0 - 180.0
    lat = math.degrees(math.atan(math.sinh(math.pi * (1.0 - 2.0 * y / n))))
    return lat, lon

def _fetch(t):
    z, tx, ty = t
    fp = os.path.join(TILE_DIR, f"{z}_{tx}_{ty}.jpg")
    if os.path.exists(fp) and os.path.getsize(fp) > 1000:
        return fp
    url = f"https://mt1.google.com/vt/lyrs=s&x={tx}&y={ty}&z={z}"
    for _ in range(2):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            data = urllib.request.urlopen(req, timeout=15).read()
            if len(data) > 500:
                open(fp, "wb").write(data)
                return fp
        except Exception:
            time.sleep(0.5)
    return None

def _bbox_margin(bbox, deg):
    return (bbox[0] - deg, bbox[1] - deg, bbox[2] + deg, bbox[3] + deg)

def _kml_centroid_bbox(files):
    lons, lats = [], []
    for f in files:
        try:
            ps = core.load_kml_file(f)
            for p in ps.values():
                c = p.get("centroid") or (0, 0)
                lons.append(c[0]); lats.append(c[1])
        except Exception:
            pass
    if not lons:
        return None
    return (min(lons), min(lats), max(lons), max(lats))

def _match_region(tmpl_gray, region_bbox, z, tw, th, max_tiles=900, img_w_m=618.88, img_h_m=437.94):
    """Download & stitch tiles covering region_bbox at zoom z and match the template."""
    import numpy as np, cv2
    from PIL import Image
    lon0, lat0, lon1, lat1 = region_bbox
    x0, y0 = _deg2num(lat1, lon0, z)
    x1, y1 = _deg2num(lat0, lon1, z)
    tx0, tx1, ty0, ty1 = int(x0), int(x1), int(y0), int(y1)
    nt = (tx1 - tx0 + 1) * (ty1 - ty0 + 1)
    if nt > max_tiles:
        return None
    # coarse mpp for scaling template
    mpp = 156543.03392 * math.cos(math.radians((lat0 + lat1) / 2.0)) / (2 ** z)
    # template ground size = the actual raster extent in THIS drawing (not a fixed 618.88m!)
    w = max(24, int(round(float(img_w_m) / mpp)))
    h = max(18, int(round(float(img_h_m) / mpp)))
    tmpl = cv2.resize(tmpl_gray, (w, h), interpolation=cv2.INTER_AREA)
    tiles = [(z, x, y) for x in range(tx0, tx1 + 1) for y in range(ty0, ty1 + 1)]
    with concurrent.futures.ThreadPoolExecutor(16) as ex:
        paths = list(ex.map(_fetch, tiles))
    W = (tx1 - tx0 + 1) * 256; H = (ty1 - ty0 + 1) * 256
    big = np.full((H, W), 127, dtype=np.uint8)
    got = 0
    for (zz, tx, ty), fp in zip(tiles, paths):
        if not fp:
            continue
        try:
            im = Image.open(fp).convert("L")
            arr = np.array(im)
            if arr.shape[:2] != (256, 256):
                arr = cv2.resize(arr, (256, 256))
            big[(ty - ty0) * 256:(ty - ty0) * 256 + 256, (tx - tx0) * 256:(tx - tx0) * 256 + 256] = arr
            got += 1
        except Exception:
            pass
    if got < len(tiles) * 0.6:
        return None
    A = cv2.GaussianBlur(big, (5, 5), 0)
    B = cv2.GaussianBlur(tmpl, (5, 5), 0)
    if A.shape[0] < B.shape[0] + 3 or A.shape[1] < B.shape[1] + 3:
        return None
    res = cv2.matchTemplate(A, B, cv2.TM_CCOEFF_NORMED)
    _, mx, _, loc = cv2.minMaxLoc(res)
    xx = float(loc[0]); yy = float(loc[1])
    # sub-pixel peak (parabolic fit) for sub-metre registration at zoom 17+
    try:
        ix, iy = int(loc[0]), int(loc[1])
        if 0 < ix < res.shape[1] - 1:
            c0 = float(res[iy, ix - 1]); c1 = float(res[iy, ix]); c2 = float(res[iy, ix + 1])
            den = (c0 - 2.0 * c1 + c2)
            if abs(den) > 1e-9:
                xx += max(-0.5, min(0.5, 0.5 * (c0 - c2) / den))
        if 0 < iy < res.shape[0] - 1:
            c0 = float(res[iy - 1, ix]); c1 = float(res[iy, ix]); c2 = float(res[iy + 1, ix])
            den = (c0 - 2.0 * c1 + c2)
            if abs(den) > 1e-9:
                yy += max(-0.5, min(0.5, 0.5 * (c0 - c2) / den))
    except Exception:
        pass
    return {"score": float(mx), "xx": xx, "yy": yy, "tw": w, "th": h,
            "tx0": tx0, "ty0": ty0, "z": z, "mpp": mpp}

def _candidate_files(co):
    """(urban_file_or_None, configured_file, all_files)"""
    c = core.get_commune(co) or {}
    files = core._kml_files_for_commune(co)
    cfg = c.get("kmz")
    urban = None
    for f in files:
        if "urbain" in os.path.basename(f).lower():
            urban = f; break
    return urban, cfg, files

def _find_parcel(co, lon, lat):
    """Find the cadastral parcel containing point (or nearest within 25 m)."""
    m = core.load_mdb(co)
    urban, cfg, files = _candidate_files(co)
    order = []
    if cfg and cfg in files:
        order.append(cfg)
    order += [f for f in files if f not in order]
    def pip(ring):
        inside = False; n = len(ring)
        for i in range(n):
            x1, y1 = ring[i]; x2, y2 = ring[(i + 1) % n]
            if (y1 > lat) != (y2 > lat):
                xi = x1 + (lat - y1) * (x2 - x1) / (y2 - y1)
                if lon < xi:
                    inside = not inside
        return inside
    def distb(ring):
        px = (lon - ring[0][0]) * 111320.0 * math.cos(math.radians(lat))
        py = (lat - ring[0][1]) * 111320.0
        def sd(ax, ay, bx, by):
            vx, vy = bx - ax, by - ay; L2 = vx * vx + vy * vy
            t = 0.0 if L2 == 0 else max(0.0, min(1.0, ((px - ax) * vx + (py - ay) * vy) / L2))
            return math.hypot(px - (ax + t * vx), py - (ay + t * vy))
        best = 1e9; lx = 111320.0 * math.cos(math.radians(lat)); ly = 111320.0
        lon0, lat0 = ring[0]
        for i in range(len(ring)):
            ax, ay = ring[i]; bx, by = ring[(i + 1) % len(ring)]
            best = min(best, sd((ax - lon0) * lx, (ay - lat0) * ly, (bx - lon0) * lx, (by - lat0) * ly))
        return best
    def ring_area(ring):
        s = 0.0
        for i in range(len(ring)):
            x1, y1 = ring[i]; x2, y2 = ring[(i + 1) % len(ring)]
            s += x1 * y2 - x2 * y1
        return abs(s) / 2.0 * 111320.0 * 111320.0 * math.cos(math.radians(lat))
    for f in order:
        try:
            ps = core.load_kml_file(f)
        except Exception:
            continue
        best = None
        for key, me in ps.items():
            ring = me.get("ring") or []
            if len(ring) < 3:
                continue
            if pip(ring):
                attrs = me.get("attrs") or {}
                code = attrs.get("il_no_nat") or me.get("code")
                has_md = code in m.get("ilots", {}) if code else False
                d = distb(ring)
                cand = {"has_md": has_md, "dist": d, "key": key, "se": me.get("se"), "il": me.get("il"),
                        "code": code, "attrs": attrs, "ring_area": ring_area(ring), "source": f}
                if best is None or (cand["has_md"] and not best["has_md"]):
                    best = cand
        if best:
            return best
    return None

def locate(info, g_path, co):
    """Geolocate using the drawing's Google raster and return cadastral match info."""
    if not (info and g_path and os.path.exists(g_path)):
        return None
    try:
        rbb = info.get("raster_bb")
        if not rbb:
            return None
        try:
            st = os.stat(g_path)
            sp_first = tuple(round(float(x), 2) for x in (info.get("site_pts") or [[0, 0]])[0])
            key_src = f"geov6|{os.path.basename(g_path)}|{st.st_size}|{int(st.st_mtime)}|{tuple(round(float(v), 2) for v in rbb)}|{sp_first}|{co}"
        except Exception:
            key_src = f"{g_path}|{co}"
        key = hashlib.sha1(key_src.encode()).hexdigest()[:16]
        cache = _load_cache()
        if key in cache and cache[key].get("ok"):
            return cache[key]
        import numpy as np, cv2
        from PIL import Image
        Image.MAX_IMAGE_PIXELS = None
        im = Image.open(g_path).convert("L")
        # full g.jpg resized later per zoom; keep a moderate base to save memory
        base_w = 3000
        base_h = max(8, int(round(im.size[1] * base_w / im.size[0])))
        g_base = np.array(im.resize((base_w, base_h), Image.LANCZOS))
        urban, cfg, files = _candidate_files(co)
        rx0, ry0, rx1, ry1 = rbb
        attempts = []
        if urban:
            bb = _kml_centroid_bbox([urban])
            if bb:
                attempts.append((_bbox_margin(bb, 0.006), 16))   # ~600 m margin
        # Always keep the full-commune fallback attempt (loop breaks early if urban score >= 0.55)
        bb_full = _kml_centroid_bbox([cfg] if cfg else files)
        if bb_full:
            attempts.append((_bbox_margin(bb_full, 0.004), 14))
        best = None
        for bbox, z in attempts:
            r = _match_region(g_base, bbox, z, 320, 226, img_w_m=rx1 - rx0, img_h_m=ry1 - ry0)
            if not r:
                continue
            # refine around the match at the next zoom
            latc, lonc = None, None
            pxc = r["tx0"] * 256 + r["xx"] + r["tw"] / 2.0
            pyc = r["ty0"] * 256 + r["yy"] + r["th"] / 2.0
            latc, lonc = _num2deg(pxc / 256.0, pyc / 256.0, r["z"])
            margin = 0.006 if r["score"] >= 0.45 else 0.012
            r2 = _match_region(g_base, _bbox_margin((lonc - margin, latc - margin, lonc + margin, latc + margin), 0), r["z"] + 2, 320, 226, img_w_m=rx1 - rx0, img_h_m=ry1 - ry0)
            cand = r2 if (r2 and r2["score"] >= r["score"] * 0.8) else r
            if best is None or cand["score"] > best["score"]:
                best = cand
            if best["score"] >= 0.55:
                break
        if not best or best["score"] < 0.42:
            out = {"ok": False, "score": best["score"] if best else 0, "error": "no reliable image match"}
            cache[key] = out; _save_cache(cache)
            return out
        # ---- true scale of the Google image vs the raw/levant metres ----
        # The user may enlarge the Google picture when placing it; survey plan + levant
        # scales must never change, so we MEASURE the picture's true ground scale by
        # multi-scale matching against Google tiles (factor=1 means raw raster_bb is right).
        rx0, ry0, rx1, ry1 = rbb
        rw_raw = max(rx1 - rx0, 1e-6); rh_raw = max(ry1 - ry0, 1e-6)
        img_sx = img_sy = 1.0
        lat_c = lon_c = None
        r = best
        try:
            latc0, lonc0 = _num2deg((r["tx0"] * 256 + r["xx"] + r["tw"] / 2.0) / 256.0,
                                    (r["ty0"] * 256 + r["yy"] + r["th"] / 2.0) / 256.0, r["z"])
            zf = 15 if r["z"] <= 15 else r["z"]
            bb_s = (lonc0 - 0.007, latc0 - 0.007, lonc0 + 0.007, latc0 + 0.007)
            def _try_scale(sf, latc=latc0, lonc=lonc0, z=zf, span=0.007):
                return _match_region(g_base, (lonc - span, latc - span, lonc + span, latc + span), z,
                                     0, 0, max_tiles=1200,
                                     img_w_m=rw_raw * sf, img_h_m=rh_raw * sf)
            _r1 = _try_scale(1.0)
            _s1 = _r1["score"] if _r1 else -1.0
            bsf = (_r1, 1.0, _s1)
            for sf in [0.85 + 0.025 * i for i in range(13)]:
                if abs(sf - 1.0) < 1e-4:
                    continue
                rsf = _try_scale(sf)
                if rsf and rsf["score"] > bsf[2] and (bsf[1] != 1.0 or rsf["score"] > _s1 + 0.02):
                    bsf = (rsf, sf, rsf["score"])
            if bsf[0] is not None:
                if abs(bsf[1] - 1.0) > 1e-4:
                    lo = max(0.80, bsf[1] - 0.025); hi = min(1.20, bsf[1] + 0.025)
                    sf2 = lo
                    while sf2 <= hi + 1e-9:
                        rsf = _try_scale(sf2)
                        if rsf and rsf["score"] > bsf[2]:
                            bsf = (rsf, sf2, rsf["score"])
                        sf2 += 0.005
                s0 = float(bsf[1]); img_sx = img_sy = s0
                rbest = bsf[0]
                latc1, lonc1 = _num2deg((rbest["tx0"] * 256 + rbest["xx"] + rbest["tw"] / 2.0) / 256.0,
                                        (rbest["ty0"] * 256 + rbest["yy"] + rbest["th"] / 2.0) / 256.0,
                                        rbest["z"])
                # ---- high-resolution separate X/Y scale + centre refinement (z17) ----
                # raster_bb can be stretched in Y when the image was enlarged by hand; Google
                # image pixels are square, so only accept non-uniform X/Y when score clearly improves.
                def _try_xy(fx, fy, latc, lonc, z=17, span=0.004):
                    return _match_region(g_base, (lonc - span, latc - span, lonc + span, latc + span),
                                         z, 0, 0, max_tiles=1600,
                                         img_w_m=rw_raw * fx, img_h_m=rh_raw * fy)
                try:
                    r17 = _try_xy(s0, s0, latc1, lonc1)
                except Exception:
                    r17 = None
                cur_r = r17 or rbest
                if r17 and r17["score"] >= 0.40:
                    latc1, lonc1 = _num2deg((r17["tx0"] * 256 + r17["xx"] + r17["tw"] / 2.0) / 256.0,
                                            (r17["ty0"] * 256 + r17["yy"] + r17["th"] / 2.0) / 256.0,
                                            r17["z"])
                cur_best = (cur_r["score"] if cur_r else -1.0, img_sx, img_sy,
                            latc1, lonc1, cur_r)
                # coordinate search: X then Y, fine steps, three passes (down to 0.001)
                for pass_i in range(3):
                    step = (0.005, 0.002, 0.001)[pass_i]
                    for axis in (0, 1):
                        base_v = img_sx if axis == 0 else img_sy
                        for i in range(-3, 4):
                            v = base_v + step * i
                            if v <= 0.5 or v >= 1.5:
                                continue
                            fx = v if axis == 0 else img_sx
                            fy = v if axis == 1 else img_sy
                            if abs(fx - fy) > 0.15:
                                continue
                            try:
                                rr = _try_xy(fx, fy, cur_best[3], cur_best[4], z=17, span=0.004)
                            except Exception:
                                rr = None
                            if rr and rr["score"] > cur_best[0] + 0.015:
                                lc, ln = _num2deg((rr["tx0"] * 256 + rr["xx"] + rr["tw"] / 2.0) / 256.0,
                                                  (rr["ty0"] * 256 + rr["yy"] + rr["th"] / 2.0) / 256.0,
                                                  rr["z"])
                                cur_best = (rr["score"], fx, fy, lc, ln, rr)
                        img_sx, img_sy = cur_best[1], cur_best[2]
                # final centre refinement at z18 with the measured separate scales
                try:
                    r18 = _try_xy(img_sx, img_sy, cur_best[3], cur_best[4], z=18, span=0.003)
                except Exception:
                    r18 = None
                if r18 and r18["score"] >= 0.50:
                    lc18, ln18 = _num2deg((r18["tx0"] * 256 + r18["xx"] + r18["tw"] / 2.0) / 256.0,
                                         (r18["ty0"] * 256 + r18["yy"] + r18["th"] / 2.0) / 256.0,
                                         r18["z"])
                    cur_best = (r18["score"], img_sx, img_sy, lc18, ln18, r18)
                r = cur_best[5] or rbest
                z, mpp, tw, th = r["z"], r["mpp"], r["tw"], r["th"]
                lat_c, lon_c = cur_best[3], cur_best[4]
        except Exception as ex:
            print("scale estimate err", ex)
        if lat_c is None:
            lat_c, lon_c = _num2deg((r["tx0"] * 256 + r["xx"] + r["tw"] / 2.0) / 256.0,
                                    (r["ty0"] * 256 + r["yy"] + r["th"] / 2.0) / 256.0, r["z"])
        z = r["z"]; mpp = r["mpp"]; tw = r["tw"]; th = r["th"]
        ax_raw = (rx0 + rx1) / 2.0; ay_raw = (ry0 + ry1) / 2.0
        # parcel copy (inside the site photo) center in raw coordinates
        main_pts = info.get("main_pts") or []
        site_pts = info.get("site_pts") or []
        if main_pts and site_pts:
            pcx = sum(p[0] for p in site_pts) / len(site_pts)
            pcy = sum(p[1] for p in site_pts) / len(site_pts)
        else:
            sg = info.get("site_green_bb") or info.get("green_bb")
            if sg:
                pcx = (sg[0] + sg[2]) / 2.0; pcy = (sg[1] + sg[3]) / 2.0
            else:
                pcx, pcy = ax_raw, ay_raw
        # raw coordinates are levante metres -> metric conversion from the matched image centre
        kx = 111320.0 * math.cos(math.radians(lat_c))
        lat = lat_c + (pcy - ay_raw) / 111320.0
        lon = lon_c + (pcx - ax_raw) / kx
        parcel = _find_parcel(co, lon, lat)
        trans = {"z": z, "tx0": r["tx0"], "ty0": r["ty0"], "xx": r["xx"], "yy": r["yy"],
                 "mpp": mpp, "rx0": rx0, "ry1": ry1, "tw": tw, "th": th,
                 "img_scale": img_sx, "img_scale_x": img_sx, "img_scale_y": img_sy,
                 "center_lat": lat_c, "center_lon": lon_c,
                 "anchor_raw": [ax_raw, ay_raw]}
        out = {"ok": True, "lat": lat, "lon": lon, "score": round(r["score"], 3),
               "se": parcel["se"] if parcel else None, "il": parcel["il"] if parcel else None,
               "code": parcel["code"] if parcel else None,
               "source": os.path.basename(parcel["source"]) if parcel else None,
               "ring_area": round(parcel["ring_area"], 1) if parcel else None,
               "dist_boundary": round(parcel["dist"], 1) if parcel else None,
               "transform": trans}
        cache[key] = out; _save_cache(cache)
        return out
    except Exception as ex:
        return {"ok": False, "error": str(ex)}

def info_div(info, k):
    """Return a copy of a cadplan._source_info dict with all coordinates divided by k
    (used when a working DWG was drawn at 1:500 paper size / scaled levant)."""
    import copy
    k = float(k or 1.0)
    if abs(k - 1.0) < 1e-9:
        return info
    inf = copy.deepcopy(info or {})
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


def detect_units(info, g_path, co, factors=(1.0, 2.0, 0.5, 4.0)):
    """Detect the drawing unit factor (drawing units per metre) by image-matching the raster
    with live satellite tiles. A normal levant is 1 unit = 1 m (k=1). A working drawing made at
    1:500 (paper mm) has k=2; factor 2 often succeeds where k=1 cannot match at all.
    Returns (best_score, best_k, best_geo)."""
    best = (0.0, 1.0, None)
    if not (info and g_path and os.path.exists(g_path)):
        return best
    for k in factors:
        try:
            inf = info_div(info, k)
            r = locate(inf, g_path, co) or {}
            sc = float(r.get("score") or 0.0)
            if r.get("ok") and sc > best[0]:
                best = (sc, k, r)
            if r.get("ok") and sc >= 0.62:
                break
        except Exception:
            continue
    return best


def fetch_hi_res(info, geo, out_path, zoom=20, factor=3.5):
    """Download a large high-resolution Google satellite image (Earth-style mosaic) covering the
    levant plan plus a margin, and return (out_path, new_raster_bb) in raw drawing coords.
    Used when the embedded Google image is too small / low resolution for a large plan."""
    try:
        from PIL import Image
        t = (geo or {}).get("transform")
        if not t:
            return None
        rbb = info.get("raster_bb")
        fr = info.get("frame")
        if fr and fr[1]:
            bx0, by0, bx1, by1 = fr[1]
            if (bx1 - bx0) > 1000 or (by1 - by0) > 1000 or fr[1] != fr[1]:
                rbb = info.get("green_bb") or rbb
        if not (fr and fr[1]) and info.get("green_bb"):
            bx0, by0, bx1, by1 = info["green_bb"]
        elif fr and fr[1]:
            bx0, by0, bx1, by1 = fr[1]
        else:
            bx0, by0, bx1, by1 = rbb
        fw, fh = max(bx1 - bx0, 20.0), max(by1 - by0, 20.0)
        # The geo transform's raw coordinates & anchor_raw refer to the Google raster block
        # (the site copy inside raster_bb), NOT to the levant paper frame.  Centring the mosaic
        # on the frame put the parcel outside the image on dossiers where frame and raster are
        # apart (6778-DJABER: frame x 90..523, raster x 523..1747, parcel x 1066..1102).
        # Centre on the geolocated anchor/the site copy, and make sure it is fully covered.
        rb0 = info.get("raster_bb")
        cx, cy = (bx0 + bx1) / 2.0, (by0 + by1) / 2.0
        try:
            ar = t.get("anchor_raw")
            if ar and len(ar) >= 2 and abs(float(ar[0])) + abs(float(ar[1])) > 1e-6:
                cx, cy = float(ar[0]), float(ar[1])
        except Exception:
            pass
        for _kbb in ("site_green_bb", "green_bb"):
            _bb = info.get(_kbb)
            if _bb and len(_bb) == 4:
                _gx, _gy = (float(_bb[0]) + float(_bb[2])) / 2.0, (float(_bb[1]) + float(_bb[3])) / 2.0
                if rb0 and (rb0[0] - 5 <= _gx <= rb0[2] + 5 and rb0[1] - 5 <= _gy <= rb0[3] + 5):
                    cx, cy = _gx, _gy
                    break
        want_w = max(fw * float(factor), 240.0)
        want_h = max(fh * float(factor), 180.0)
        # keep aspect of the frame if it is very elongated
        if fw / fh > 2.2:
            want_h = max(want_w * (fh / fw), 140.0)
        # guarantee the reference area (raster + parcel copy) and the frame are inside with margin
        for _bb in (rb0, info.get("site_green_bb"), info.get("green_bb")):
            if not _bb or len(_bb) != 4:
                continue
            _x0, _y0, _x1, _y1 = [float(v) for v in _bb]
            want_w = max(want_w, 2.0 * max(cx - _x0, _x1 - cx) + 40.0)
            want_h = max(want_h, 2.0 * max(cy - _y0, _y1 - cy) + 40.0)
        # keep original frame+site footprint aspect reasonable and cover the frame too
        if fr and fr[1]:
            _fx0, _fy0, _fx1, _fy1 = [float(v) for v in fr[1]]
            want_w = max(want_w, 2.0 * max(cx - _fx0, _fx1 - cx) + 40.0)
            want_h = max(want_h, 2.0 * max(cy - _fy0, _fy1 - cy) + 40.0)
        rx0n, rx1n = cx - want_w / 2.0, cx + want_w / 2.0
        ry0n, ry1n = cy - want_h / 2.0, cy + want_h / 2.0
        z0 = int(t.get("z") or 16)
        base_px = t["tx0"] * 256.0 + t["xx"]; base_py = t["ty0"] * 256.0 + t["yy"]
        def raw_to_pix(rx, ry, z):
            f = 2.0 ** (z - z0)
            px = ((rx - t["rx0"]) / t["mpp"]) * f + base_px * f
            py = ((t["ry1"] - ry) / t["mpp"]) * f + base_py * f
            return px, py
        for z in range(int(zoom), 15, -1):
            px0f, py0f = raw_to_pix(rx0n, ry1n, z)
            px1f, py1f = raw_to_pix(rx1n, ry0n, z)
            px0, py0 = int(math.floor(px0f)), int(math.floor(py0f))
            px1, py1 = int(math.ceil(px1f)), int(math.ceil(py1f))
            if px1 - px0 > 5200 or py1 - py0 > 5200:
                continue
            tx0, tx1 = px0 // 256, (px1 - 1) // 256
            ty0, ty1 = py0 // 256, (py1 - 1) // 256
            nt = (tx1 - tx0 + 1) * (ty1 - ty0 + 1)
            if nt > 500:
                continue
            tiles = [(z, xx, yy) for xx in range(tx0, tx1 + 1) for yy in range(ty0, ty1 + 1)]
            with concurrent.futures.ThreadPoolExecutor(16) as ex:
                paths = list(ex.map(_fetch, tiles))
            MW = (tx1 - tx0 + 1) * 256; MH = (ty1 - ty0 + 1) * 256
            mos = Image.new("RGB", (MW, MH), (235, 235, 230))
            ok = 0
            for (zz, xx, yy), fp in zip(tiles, paths):
                if not fp:
                    continue
                try:
                    im = Image.open(fp).convert("RGB")
                    if im.size != (256, 256):
                        im = im.resize((256, 256), Image.LANCZOS)
                    mos.paste(im, ((xx - tx0) * 256, (yy - ty0) * 256))
                    ok += 1
                except Exception:
                    pass
            if ok < max(1, len(tiles) * 0.7):
                continue
            bx = (px0 - tx0 * 256, py0 - ty0 * 256, px1 - tx0 * 256, py1 - ty0 * 256)
            crop = mos.crop(bx)
            crop.save(out_path, quality=92)
            # exact raw bbox covered by the integer pixel rectangle
            ft = 2.0 ** (z0 - z)
            def pix_to_raw(px, py):
                ppx = px * ft; ppy = py * ft
                x = t["rx0"] + (ppx - base_px) * t["mpp"]
                y = t["ry1"] - (ppy - base_py) * t["mpp"]
                return x, y
            xl, yt = pix_to_raw(px0, py0); xr, yb = pix_to_raw(px1, py1)
            return out_path, [xl, yb, xr, yt]
        return None
    except Exception as ex:
        try: print("fetch_hi_res err", ex)
        except Exception: pass
        return None


def raw_to_lonlat(geo, rx, ry, anchor_offset=None):
    """Map a raw levant point (metres) to (lon, lat) using the geolocation transform."""
    t = (geo or {}).get("transform")
    if not t:
        return None
    if "center_lat" in t and "center_lon" in t:
        ax, ay = (t.get("anchor_raw") or [0.0, 0.0])
        if anchor_offset:
            ax += float(anchor_offset[0]); ay += float(anchor_offset[1])
        kx = 111320.0 * math.cos(math.radians(float(t["center_lat"])))
        lon = float(t["center_lon"]) + (float(rx) - ax) / kx
        lat = float(t["center_lat"]) + (float(ry) - ay) / 111320.0
        return lon, lat
    z = t["z"]; mpp = t["mpp"]
    x0 = t["tx0"] * 256 + t["xx"]; y0 = t["ty0"] * 256 + t["yy"]
    px = (float(rx) - t["rx0"]) / mpp + x0
    py = (t["ry1"] - float(ry)) / mpp + y0
    lat, lon = _num2deg(px / 256.0, py / 256.0, z)
    return lon, lat


def lonlat_to_raw(geo, lon, lat, anchor_offset=None):
    """Map geographic point to raw levant coordinates (metres).
    Uses the measured true image centre + metric conversion so that the survey plan and
    levant keep their exact scale even when the Google picture was enlarged by the user."""
    t = (geo or {}).get("transform")
    if not t:
        return None
    if "center_lat" in t and "center_lon" in t:
        ax, ay = (t.get("anchor_raw") or [0.0, 0.0])
        if anchor_offset:
            ax += anchor_offset[0]; ay += anchor_offset[1]
        kx = 111320.0 * math.cos(math.radians(float(t["center_lat"])))
        return ax + (float(lon) - float(t["center_lon"])) * kx, \
               ay + (float(lat) - float(t["center_lat"])) * 111320.0
    z = t["z"]; mpp = t["mpp"]
    gx, gy = _deg2num(lat, lon, z)
    px = gx * 256.0; py = gy * 256.0
    x0 = t["tx0"] * 256 + t["xx"]; y0 = t["ty0"] * 256 + t["yy"]
    return t["rx0"] + (px - x0) * mpp, t["ry1"] - (py - y0) * mpp


# ---------------- context labels from the Google image (roads, open areas) ----------------
_CTX_CACHE = os.path.join(CACHE_DIR, "context_cache.json")
# strict vocabulary taken from archive models only (6703/6734/6636/6636) + user examples:
# مسكن مجاور/مسكن خاص/مسكن في طور الإنجاز/طريق معبد/طريق/مسلك ريفي/ممر/واد
_CTX_ALLOWED = ("مسلك ريفي", "طريق معبد", "طريق", "ممر", "واد")
_CTX_SYNONYMS = {"طريق غير معبد": "طريق", "طريق ترابي": "مسلك ريفي", "مسلك": "مسلك ريفي", "وادي": "واد"}

def _ctx_load():
    try:
        return json.load(open(_CTX_CACHE, encoding="utf-8"))
    except Exception:
        return {}

def _ctx_save(c):
    try:
        json.dump(c, open(_CTX_CACHE, "w", encoding="utf-8"), ensure_ascii=False)
    except Exception:
        pass

def _deepseek_key():
    try:
        for line in open(os.path.expanduser("~/AppData/Local/hermes/.env"), encoding="utf-8", errors="ignore"):
            m = re.match(r"\s*DEEPSEEK_API_KEY\s*=\s*\"?([^\"\s]+)", line)
            if m:
                return m.group(1)
    except Exception:
        pass
    return None

def detect_context_labels(info, g_path, co):
    """Ask the vision model to read roads/paths/open land around the parcel from g.jpg.
    Returns list of {label, x, y} in the RAW drawing coordinates (main copy)."""
    try:
        if not (info and g_path and os.path.exists(g_path)):
            return []
        geo = locate(info, g_path, co)
        if not geo or not geo.get("ok"):
            return []
        try:
            st = os.stat(g_path)
            key = hashlib.sha1(f"ctxv3|{st.st_size}|{geo.get('lat'):.7f}|{geo.get('lon'):.7f}".encode()).hexdigest()[:16]
            cache = _ctx_load()
            if key in cache:
                return cache[key]
        except Exception:
            key = None; cache = {}
        import base64
        from PIL import Image
        Image.MAX_IMAGE_PIXELS = None
        rbb = info.get("raster_bb")
        rx0, ry0, rx1, ry1 = rbb
        main_pts = info.get("main_pts") or []
        site_pts = info.get("site_pts") or []
        if main_pts and site_pts:
            dx = sum(p[0] for p in site_pts) / len(site_pts) - sum(p[0] for p in main_pts) / len(main_pts)
            dy = sum(p[1] for p in site_pts) / len(site_pts) - sum(p[1] for p in main_pts) / len(main_pts)
            pcx = sum(p[0] for p in site_pts) / len(site_pts)
            pcy = sum(p[1] for p in site_pts) / len(site_pts)
        else:
            dx = dy = 0.0
            sg = info.get("site_green_bb") or info.get("green_bb")
            pcx = (sg[0] + sg[2]) / 2.0; pcy = (sg[1] + sg[3]) / 2.0
        halfw, halfh = 95.0, 65.0
        im = Image.open(g_path)
        W, H = im.size
        def px(x, y):
            return ((x - rx0) / (rx1 - rx0) * W, (ry1 - y) / (ry1 - ry0) * H)
        a = px(pcx - halfw, pcy + halfh); b = px(pcx + halfw, pcy - halfh)
        crop = im.crop((int(a[0]), int(a[1]), int(b[0]), int(b[1]))).convert("RGB")
        crop = crop.resize((1000, 684), Image.LANCZOS)
        tmp = os.path.join(CACHE_DIR, "ctx_tmp.jpg")
        crop.save(tmp, quality=90)
        key_api = _deepseek_key()
        if not key_api:
            return []
        b64 = base64.b64encode(open(tmp, "rb").read()).decode()
        prompt = ("هذه صورة جوية شمالها أعلى، مركز الصورة (0.5, 0.5) هو العقار (مسكن صغير). "
                  "حدد فقط الطرق والمسالك والممرات والأودية الظاهرة (لا تحدد المنازل ولا الأراضي الفضاء). "
                  "أرجع JSON فقط على شكل مصفوفة: [{\"label\":\"...\",\"x\":0.0,\"y\":0.0,\"angle\":0.0}] حيث x من اليسار (0-1) و y من الأعلى (0-1) نقطة على الطريق/المسلك، "
                  "و angle اتجاه الطريق/المسلك عند تلك النقطة بالدرجات بين -90 و 90: 0 أفقي، موجب إذا كان يميل من أسفل-يسار إلى أعلى-يمين (/)، سالب إذا كان يميل من أعلى-يسار إلى أسفل-يمين (\\). "
                  "استعمل فقط هذه التسميات حصريا: طريق معبد، طريق، مسلك ريفي، ممر، واد. أعد 1 إلى 4 عناصر فقط، وإن لم يوجد شيء أرجع [].")
        body = {"model": "deepseek-flash", "reasoning_effort": "low", "max_tokens": 16000,
                "messages": [{"role": "user", "content": [
                    {"type": "text", "text": prompt},
                    {"type": "image_url", "image_url": {"url": "data:image/jpeg;base64," + b64}}]}]}
        req = urllib.request.Request("https://api.deepseek.com/v1/chat/completions",
                                     data=json.dumps(body).encode(),
                                     headers={"Authorization": "Bearer " + key_api, "Content-Type": "application/json"})
        resp = json.load(urllib.request.urlopen(req, timeout=120))
        txt = resp["choices"][0]["message"]["content"]
        m = re.search(r"\[.*\]", txt, re.S)
        items = json.loads(m.group(0)) if m else []
        out = []
        for it in items[:5]:
            lab = str(it.get("label") or "").strip()
            if lab in _CTX_SYNONYMS:
                lab = _CTX_SYNONYMS[lab]
            nx = float(it.get("x")); ny = float(it.get("y"))
            if lab not in _CTX_ALLOWED:
                continue
            try:
                deg = float(it.get("angle") or 0.0)
            except Exception:
                deg = 0.0
            while deg > 90.0: deg -= 180.0
            while deg <= -90.0: deg += 180.0
            nx = min(0.98, max(0.02, nx)); ny = min(0.98, max(0.02, ny))
            sx = pcx - halfw + nx * 2 * halfw
            sy = pcy + halfh - ny * 2 * halfh
            out.append({"label": lab, "x": sx - dx, "y": sy - dy, "angle": round(deg, 1)})
        if key:
            cache[key] = out; _ctx_save(cache)
        return out
    except Exception as ex:
        print("ctx err", ex)
        return []


# ---------------- per-side boundaries from Google Maps satellite (fallback when plan unclear) ----------------
_GBND_CACHE = os.path.join(CACHE_DIR, "google_bounds_cache.json")
_GBND_ALLOWED = ("طريق معبد", "طريق", "مسلك ريفي", "ممر", "واد", "مسكن مجاور")
_GBND_EMPTY = ("", "فراغ", "أرض فضاء", "ارض فضاء", "فضاء", "أرض فارغة", "ارض فارغة", "أرض بيضاء",
               "حقل", "فائض", "لا شيء", "بدون", "لا يوجد", "none", "empty", "null", "-")
_GBND_SYN = {
    "طريق معبدة": "طريق معبد", "طريق اسفلتي": "طريق معبد", "طريق أسفلت": "طريق معبد",
    "شارع": "طريق", "طريق ترابي": "مسلك ريفي", "مسار": "مسلك ريفي", "مسلك": "مسلك ريفي",
    "وادي": "واد", "مجاري مائية": "واد", "منزل": "مسكن مجاور", "بناء": "مسكن مجاور",
    "مبنى": "مسكن مجاور", "مسكن": "مسكن مجاور", "جدار": "مسكن مجاور",
}


def _gbnd_load():
    try:
        return json.load(open(_GBND_CACHE, encoding="utf-8"))
    except Exception:
        return {}


def _gbnd_save(c):
    try:
        json.dump(c, open(_GBND_CACHE, "w", encoding="utf-8"), ensure_ascii=False)
    except Exception:
        pass


def detect_boundaries_google(info, g_path, co, unit_k=1.0):
    """Open the Google satellite view around the parcel (outline drawn on it) and ask the
    vision model what borders each side N/E/S/W.  Used by cadplan when the levant drawing
    does not give a clear/complete boundary picture."""
    try:
        if not (info and g_path and os.path.exists(g_path) and co):
            return {}
        rbb = info.get("raster_bb")
        main_pts = info.get("main_pts") or []
        site_pts = info.get("site_pts") or []
        # the parcel outline drawn ON the Google raster is site_pts (its translated duplicate on the plot)
        mpts = site_pts if len(site_pts) >= 3 else main_pts
        if not rbb or len(mpts) < 3:
            return {}
        geo = locate(info, g_path, co)
        if not geo or not geo.get("ok"):
            return {}
        key = None
        cache = {}
        try:
            st = os.stat(g_path)
            ph = hashlib.sha1(json.dumps([[round(float(p[0]), 1), round(float(p[1]), 1)] for p in mpts[:24]]).encode()).hexdigest()[:12]
            key = hashlib.sha1(f"gbndv4|{st.st_size}|{int(st.st_mtime)}|{geo.get('lat'):.7f}|{geo.get('lon'):.7f}|{ph}|{co}".encode()).hexdigest()[:18]
            cache = _gbnd_load()
            if key in cache:
                return cache[key] or {}
        except Exception:
            key = None
        import base64
        from PIL import Image, ImageDraw
        Image.MAX_IMAGE_PIXELS = None
        try:
            uk = max(0.05, float(unit_k or 1.0))
        except Exception:
            uk = 1.0
        rx0, ry0, rx1, ry1 = [float(v) for v in rbb]
        xs = [float(p[0]) for p in mpts]; ys = [float(p[1]) for p in mpts]
        pcx = (min(xs) + max(xs)) / 2.0; pcy = (min(ys) + max(ys)) / 2.0
        span = max(max(xs) - min(xs), max(ys) - min(ys), 1.0)
        # tighter neighbourhood around the parcel (~45 m minimum radius) in raw drawing units
        half = max(42.0 * uk, span * 1.15)
        im = Image.open(g_path).convert("RGB")
        W, H = im.size
        mppx = (rx1 - rx0) / max(W, 1)
        mppy = (ry1 - ry0) / max(H, 1)

        def to_px(x, y):
            return ((x - rx0) / (rx1 - rx0) * W, (ry1 - y) / (ry1 - ry0) * H)
        cx, cy = to_px(pcx, pcy)
        rx_px = half / mppx; ry_px = half / mppy
        cx0 = int(max(0, cx - rx_px)); cy0 = int(max(0, cy - ry_px))
        cx1 = int(min(W, cx + rx_px)); cy1 = int(min(H, cy + ry_px))
        if cx1 - cx0 < 120 or cy1 - cy0 < 120:
            return {}
        crop = im.crop((cx0, cy0, cx1, cy1))
        ow = 1200
        oh = max(300, int(round(crop.height * ow / float(crop.width))))
        crop = crop.resize((ow, oh), Image.LANCZOS)
        sx = ow / float(cx1 - cx0); sy = oh / float(cy1 - cy0)
        dr = ImageDraw.Draw(crop)
        poly = []
        for p in mpts:
            u, v = to_px(float(p[0]), float(p[1]))
            poly.append(((u - cx0) * sx, (v - cy0) * sy))
        lw = max(5, ow // 170)
        if len(poly) >= 3:
            dr.line(poly + [poly[0]], fill=(255, 0, 255), width=lw)
            for (ux, vy) in poly:
                rr = lw * 1.3
                dr.ellipse((ux - rr, vy - rr, ux + rr, vy + rr), fill=(255, 255, 0), outline=(255, 0, 255))
            # four cardinal arrows starting at the parcel centre, exiting through its boundary outward
            try:
                from PIL import ImageFont
                fnt = ImageFont.truetype("C:/Windows/Fonts/arialbd.ttf", max(30, ow // 24))
            except Exception:
                fnt = None
            mx_c = sum(float(p[0]) for p in mpts) / len(mpts)
            my_c = sum(float(p[1]) for p in mpts) / len(mpts)
            for sd_l, (nx_, ny_) in (("N", (0.0, 1.0)), ("E", (1.0, 0.0)),
                                     ("S", (0.0, -1.0)), ("W", (-1.0, 0.0))):
                u0, v0 = to_px(mx_c, my_c)
                u0 = (u0 - cx0) * sx; v0 = (v0 - cy0) * sy
                u1, v1 = to_px(mx_c + nx_ * half * 0.56, my_c + ny_ * half * 0.56)
                u1 = (u1 - cx0) * sx; v1 = (v1 - cy0) * sy
                dr.line([(u0, v0), (u1, v1)], fill=(0, 255, 255), width=max(5, lw))
                hx_ = u1 - u0; hy_ = v1 - v0; hl_ = math.hypot(hx_, hy_) or 1.0
                ux_ = hx_ / hl_; uy_ = hy_ / hl_
                p1 = (u1 - ux_ * 20 - uy_ * 11, v1 - uy_ * 20 + ux_ * 11)
                p2 = (u1 - ux_ * 20 + uy_ * 11, v1 - uy_ * 20 - ux_ * 11)
                dr.polygon([(u1, v1), p1, p2], fill=(0, 255, 255))
                if fnt:
                    bb_ = dr.textbbox((0, 0), sd_l, font=fnt)
                    tw_ = bb_[2] - bb_[0]; th_ = bb_[3] - bb_[1]
                    tx_ = u1 + ux_ * 22 - tw_ / 2.0
                    ty_ = v1 + uy_ * 22 - th_ / 2.0 - 4
                    dr.rectangle((tx_ - 7, ty_ - 5, tx_ + tw_ + 7, ty_ + th_ + 9), fill=(0, 0, 0))
                    dr.text((tx_, ty_), sd_l, fill=(255, 255, 0), font=fnt)
        tmp = os.path.join(CACHE_DIR, "bounds_tmp.jpg")
        crop.save(tmp, quality=92)
        key_api = _deepseek_key()
        if not key_api:
            return {}
        b64 = base64.b64encode(open(tmp, "rb").read()).decode()
        prompt = (
            "هذه صورة Google Maps جوية (الأقمار الصناعية) لموقع العقار، والشمال أعلى الصورة. "
            "العقار المطلوب محدد بإطار بنفسجي/وردي سميك مع نقاط صفراء في زواياه. "
            "من كل ضلع من أضلاع العقار يوجد سهم سماوي يشير إلى الخارج ومعه حرف أسود في مربع (N = جهة الشمال، E = الشرق، S = الجنوب، W = الغرب). "
            "المطلوب: اتبع كل سهم وحدد ما يوجد مباشرة خارج العقار في اتجاه رأس السهم (الشيء الملاصق للحد أو تفصله مسافة صغيرة جدا فقط)، لا تنظر داخل الإطار البنفسجي. "
            "اختر لكل جهة اسما واحدا فقط حرفيا من هذه القائمة: "
            "'طريق معبد' (طريق أسفلتي واسع سيارات)، 'طريق' (طريق/شارع ممهد أو أسفلتي)، 'مسلك ريفي' (مسار ترابي ضيق)، 'ممر' (ممر ضيق بين الجدران)، "
            "'واد' (مجري مياه/وادي)، 'مسكن مجاور' (بناء/جدار منزل ملاصق). "
            "قواعد: إذا كان الطريق ملاصقا للحد فأجب 'طريق' أو 'طريق معبد' وليس 'مسكن مجاور' حتى لو وجد منزل خلف الطريق. "
            "إذا كان بناء أو جدار منزل ملاصقا للحد فأجب 'مسكن مجاور'. "
            "إذا كانت الجهة فراغا/أرضا فارغة/حقلا بدون طريق ولا بناء ملاصق فلا تكتب أي تسمية وأجب بقيمة فارغة \"\" (ولا تكتب أرض فضاء ولا فائض نهائيا). "
            "أعد JSON فقط بهذا الشكل دون أي كلام آخر: {\"N\":\"...\",\"E\":\"...\",\"S\":\"...\",\"W\":\"...\"}"
        )
        body = {"model": "deepseek-flash", "reasoning_effort": "low", "max_tokens": 16000,
                "messages": [{"role": "user", "content": [
                    {"type": "text", "text": prompt},
                    {"type": "image_url", "image_url": {"url": "data:image/jpeg;base64," + b64}}]}]}
        m = None
        txt = ""
        for attempt in range(2):
            req = urllib.request.Request("https://api.deepseek.com/v1/chat/completions",
                                         data=json.dumps(body).encode(),
                                         headers={"Authorization": "Bearer " + key_api, "Content-Type": "application/json"})
            resp = json.load(urllib.request.urlopen(req, timeout=150))
            try:
                _ch = resp.get("choices") if isinstance(resp, dict) else None
                _first = _ch[0] if (_ch and isinstance(_ch[0], dict)) else {}
                msg = _first.get("message") if isinstance(_first.get("message"), dict) else {}
            except Exception:
                _first = {}; msg = {}
            txt = msg.get("content") or ""
            if not isinstance(txt, str):
                txt = str(txt)
            m = re.search(r"\{.*\}", txt, re.S)
            if m:
                break
            print("google bounds retry, finish=", _first.get("finish_reason"),
                  "len=", len(txt), "resp=", str(resp)[:200], flush=True)
        if not m:
            print("google bounds: no JSON", txt[:160], flush=True)
            return {}
        raw = json.loads(m.group(0))
        # accept Arabic key variants
        kmap = {"N": "N", "E": "E", "S": "S", "W": "W", "شمال": "N", "شرق": "E", "جنوب": "S", "غرب": "W",
                "north": "N", "east": "E", "south": "S", "west": "W"}
        out = {}
        for k, v in (raw or {}).items():
            kk = kmap.get(str(k).strip().upper(), kmap.get(str(k).strip()))
            if not kk:
                continue
            vv = re.sub(r"\s+", " ", str(v or "")).strip().strip(".,،")
            if vv in _GBND_EMPTY:
                out[kk] = ""
                continue
            if vv in _GBND_SYN:
                vv = _GBND_SYN[vv]
            if vv in _GBND_ALLOWED:
                out[kk] = vv
        print("google map boundaries:", out, flush=True)
        if key:
            cache[key] = out; _gbnd_save(cache)
        return out
    except Exception as ex:
        print("google bounds err", repr(ex), flush=True)
        try:
            import traceback; traceback.print_exc()
        except Exception:
            pass
        return {}

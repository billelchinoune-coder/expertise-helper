# -*- coding: utf-8 -*-
"""Core data layer: communes, MDB cadastre, KMZ google maps, search, archives."""
import os, re, json, gzip, glob, math, zipfile, html, shutil, time

APP_DIR = os.path.dirname(os.path.abspath(__file__))
ARCH = r"D:\arch"
DATA_DIR = os.path.join(APP_DIR, "data")
CACHE_DIR = os.path.join(APP_DIR, "cache")
os.makedirs(DATA_DIR, exist_ok=True)
os.makedirs(CACHE_DIR, exist_ok=True)

def load_communes():
    p = os.path.join(DATA_DIR, "communes.json")
    if ok_exists(p):
        return json.load(open(p, encoding="utf-8"))
    return []

def ok_exists(p):
    try:
        return os.path.exists(p)
    except Exception:
        return False

def get_commune(co):
    for c in load_communes():
        if int(c["co"]) == int(co):
            return c
    return None

# ---------------- MDB (cadastre) ----------------
def _mdb_cache_path(co):
    return os.path.join(DATA_DIR, f"mdb_{int(co)}.json")

def load_mdb(co):
    c = get_commune(co)
    cp = _mdb_cache_path(co)
    if os.path.exists(cp):
        try:
            src_mdb = (c or {}).get("mdb")
            if not src_mdb or not os.path.exists(src_mdb) or os.path.getmtime(cp) >= os.path.getmtime(src_mdb):
                return json.load(open(cp, encoding="utf-8"))
        except Exception:
            pass
    if not c: return None
    from access_parser import AccessParser
    ap = AccessParser(c["mdb"])
    def tab(name):
        try:
            d = ap.parse_table(name)
        except Exception:
            return []
        cols = list(d.keys())
        if not cols: return []
        n = len(d[cols[0]])
        return [{col: d[col][i] for col in cols} for i in range(n)]
    ilots, owners, parcs, lots, actes = {}, {}, {}, {}, {}
    for r in tab("Ilot"):
        code = str(r.get("il_no_nat") or "").strip()
        if not code: continue
        ilots[code] = {"surf_cad": r.get("il_surf_cadastree"), "surf_decl": r.get("il_surf_declare"),
                       "surf_calc": r.get("il_surf_calcule"), "droit": r.get("droit"), "mode": r.get("mode_approp"),
                       "droit_charge": r.get("droit_charge"), "nb_parc": r.get("nb_parcelle"), "nb_bat": r.get("nb_batis"),
                       "nb_lot": r.get("nb_lot"), "copro": r.get("copropriete"), "conteste": r.get("conteste"),
                       "contestataire": r.get("contestataire"), "objet_contest": r.get("objet_contest"),
                       "obs": r.get("Observation_enqueteur"), "origine": r.get("ilot_origine"), "date_sais": r.get("date_sais")}
    personnes = {}
    for r in tab("Personne"):
        personnes[str(r.get("pe_num_nat") or "").strip()] = r
    for r in tab("appartient_ilot"):
        code = str(r.get("il_no_nat") or "").strip()
        pe = str(r.get("pe_num_nat") or "").strip()
        p = personnes.get(pe, {})
        owners.setdefault(code, []).append({"pe": pe, "nom_ar": p.get("nom_ar"), "prenom_ar": p.get("prenom_ar"),
            "nom_fr": p.get("nom_fr"), "prenom_fr": p.get("prenom_fr"), "quote_part": r.get("quote_part"),
            "presume": p.get("presume"), "nature": p.get("nature"), "type_jur": p.get("type_juridique")})
    for r in tab("Parcelle"):
        code = str(r.get("il_no_nat") or "").strip()
        parcs.setdefault(code, []).append({"no": r.get("pa_no_nat"), "surf_cad": r.get("pa_surf_cadastree"),
            "surf_calc": r.get("pa_surf_calculee"), "surf_decl": r.get("pa_surf_declaree"), "code": r.get("pa_code"),
            "nat_sol": r.get("pa_nat_sol"), "occ_sol": r.get("pa_occ_sol"), "objet": r.get("pa_objet_supp"),
            "exploit": r.get("pa_nat_exploit")})
    for r in tab("Lot"):
        code = str(r.get("il_no_nat") or "").strip()
        lots.setdefault(code, []).append({"lot": r.get("lot_no_nat"), "surf": r.get("lot_surface"),
            "bat": r.get("lot_bat"), "droit": r.get("droit"), "mode": r.get("mode_approp"), "etage": r.get("etage"), "porte": r.get("porte")})
    for r in tab("Reference_Acte"):
        code = str(r.get("il_no_nat") or "").strip()
        actes.setdefault(code, []).append({"volume": r.get("volume1"), "case": r.get("case11"),
            "date_pub": r.get("date_pub"), "nature": r.get("nature_acte"), "prop": r.get("nom_prenom_prop"),
            "objet": r.get("objet_acte"), "intitule": r.get("Intitule"), "debut": r.get("debut_possession"),
            "obs": r.get("Observation")})
    fime = {}
    for r in tab("f_imeuble"):
        code = str(r.get("il_no_nat") or "").strip()
        fime[code] = {"droit": r.get("droit"), "mode": r.get("mode_approp"), "conteste": r.get("conteste"),
                      "contestataire": r.get("contestataire"), "surf_decl": r.get("il_surf_declare"),
                      "surf_cad": r.get("il_surf_cadastree")}
    sections = sorted(set(int(x) for x in (ap.parse_table("Section").get("se_no") or []) if x is not None))
    out = {"co": int(co), "ilots": ilots, "owners": owners, "parcelles": parcs, "lots": lots,
           "actes": actes, "fimeuble": fime, "sections": sections}
    json.dump(out, open(cp, "w", encoding="utf-8"), ensure_ascii=False)
    return out

def il_code(wi, co, sec, grp):
    return f"{int(wi):02d}{int(co):02d}{int(sec):03d}{int(grp):04d}"

def mdb_lookup(co, sec, grp):
    c = get_commune(co); m = load_mdb(co)
    if not c or not m: return None
    code = il_code(c["wi"], co, sec, grp)
    return {"code": code, "ilot": m["ilots"].get(code), "owners": m["owners"].get(code, []),
            "parcelles": m["parcelles"].get(code, []), "lots": m["lots"].get(code, []),
            "actes": m["actes"].get(code, []), "fimeuble": m["fimeuble"].get(code)}

# ---------------- KMZ (google maps) ----------------
def _kml_cache_path(co):
    return os.path.join(CACHE_DIR, f"kml_{int(co)}.json.gz")

def _parse_kmz(path):
    z = zipfile.ZipFile(path)
    kn = [n for n in z.namelist() if n.lower().endswith(".kml")][0]
    k = z.read(kn).decode("utf-8", "ignore")
    pms = k.split("<Placemark")
    places = {}
    for pm in pms[1:]:
        try:
            name = re.search(r"<name>([^<]*)</name>", pm)
            desc = re.search(r"<description>(?:<!\[CDATA\[(.*?)\]\]>|(.*?))</description>", pm, re.S)
            coords = re.search(r"<coordinates>([^<]+)</coordinates>", pm)
            if not coords: continue
            attrs = {}
            wanted = ("se_no", "il_no", "il_no_nat", "wi_no", "co_no", "il_surf_cadastree", "il_surf_declare", "droit", "mode_approp", "copro")
            if desc:
                dbody = desc.group(1) if desc.group(1) is not None else (desc.group(2) or "")
                dbody = html.unescape(dbody)
                for a, b in re.findall(r"<td[^>]*>\s*([^<]+?)\s*</td>\s*<td[^>]*>\s*([^<]*?)\s*</td>", dbody, re.S):
                    a = a.strip()
                    if a in wanted:
                        attrs[a] = html.unescape(b).strip()
            if "se_no" not in attrs:
                for a, b in re.findall(r'''<SimpleData\s+name=["']([^"']+)["'][^>]*>([^<]*)</SimpleData>''', pm):
                    if a.strip() in wanted:
                        attrs[a.strip()] = html.unescape(b).strip()
            if "se_no" not in attrs:
                for a, b in re.findall(r'''<Data\s+name=["']([^"']+)["'][^>]*>\s*<value>([^<]*)</value>''', pm, re.S):
                    if a.strip() in wanted:
                        attrs[a.strip()] = html.unescape(b).strip()
            if "se_no" not in attrs: continue
            ring = []
            for t in coords.group(1).strip().split():
                parts = t.split(",")
                if len(parts) >= 2:
                    ring.append([round(float(parts[0]), 7), round(float(parts[1]), 7)])
            # drop duplicate closing point
            if len(ring) > 1 and ring[0] == ring[-1]: ring = ring[:-1]
            if not ring: continue
            se = int(float(attrs.get("se_no") or 0)); il = int(float(attrs.get("il_no") or 0))
            lons = [p[0] for p in ring]; lats = [p[1] for p in ring]
            cx = sum(lons) / len(lons); cy = sum(lats) / len(lats)
            places[f"{se}:{il}"] = {"se": se, "il": il, "name": name.group(1) if name else "", "code": attrs.get("il_no_nat", ""),
                "attrs": attrs, "ring": ring, "bbox": [min(lons), min(lats), max(lons), max(lats)], "centroid": [cx, cy]}
        except Exception:
            continue
    return places

def load_kml_file(path):
    key = "".join(ch for ch in os.path.splitext(os.path.basename(path))[0].lower() if ch.isalnum())[:40]
    cp = os.path.join(CACHE_DIR, f"kmlf_{key}.json.gz")
    if os.path.exists(cp):
        try:
            if not os.path.exists(path) or os.path.getmtime(cp) >= os.path.getmtime(path):
                return json.load(gzip.open(cp, "rt", encoding="utf-8"))
        except Exception:
            pass
    if not os.path.exists(path): return {}
    places = _parse_kmz(path)
    try:
        json.dump(places, gzip.open(cp, "wt", encoding="utf-8"))
    except Exception:
        pass
    return places

def _kml_files_for_commune(co):
    c = get_commune(co)
    files = []
    if c and c.get("kmz"): files.append(c["kmz"])
    if c:
        import difflib
        keys = [c.get("file_name", ""), c.get("name_fr", ""), c.get("arch_folder", "")]
        for f in glob.glob(os.path.join(r"D:\donné\GOOGLE KML", "*.kmz")) + glob.glob(os.path.join(r"D:\donné\GOOGLE KML", "*.KMZ")):
            if f in files: continue
            nm = os.path.splitext(os.path.basename(f))[0]
            nk = re.sub(r'[^a-z0-9]', '', nm.lower())
            best_s = 0
            for k in keys:
                kk = re.sub(r'[^a-z0-9]', '', k.lower())
                if not kk: continue
                if kk in nk or (len(nk) >= 6 and nk in kk): best_s = 2
                best_s = max(best_s, difflib.SequenceMatcher(None, kk, nk).ratio())
            if best_s >= 0.75: files.append(f)
    return files

def load_kml(co):
    p = _kml_cache_path(co)
    if os.path.exists(p):
        try:
            return json.load(gzip.open(p, "rt", encoding="utf-8"))
        except Exception:
            pass
    c = get_commune(co)
    if not c or not c.get("kmz") or not os.path.exists(c["kmz"]): return {}
    places = load_kml_file(c["kmz"])
    json.dump(places, gzip.open(p, "wt", encoding="utf-8"))
    return places

def kml_lookup_any(co, sec, grp):
    """Look up section/group in any KML file of that commune (primary first)."""
    key = f"{int(sec)}:{int(grp)}"
    for f in _kml_files_for_commune(co):
        try:
            places = load_kml_file(f)
        except Exception:
            continue
        if key in places:
            res = kml_lookup(co, sec, grp, places=places)
            if res:
                res["source"] = os.path.basename(f)
                return res
    return None

def _norm_name(s):
    s = (s or "").upper()
    s = s.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا").replace("ة", "ه").replace("ى", "ي")
    return re.sub(r"[^\u0600-\u06FFA-Z]+", " ", s).strip()

def _urban_kml_for(co):
    """The urban survey plan KML for a commune (e.g. ain oulmene urbain finale.kmz), not the rural one."""
    try:
        files = _kml_files_for_commune(co)
    except Exception:
        files = []
    for f in files:
        n = os.path.basename(f).lower()
        if ("urbain" in n) or ("urbaine" in n) or (" urb" in n) or ("_urb" in n):
            return f
    c = get_commune(co) or {}
    return c.get("kmz")

def _urban_polys_cache(co):
    """Parse + cache all urban survey polygons (projected local metres + section/group attrs)."""
    src = _urban_kml_for(co)
    if not src or not os.path.exists(src):
        return None, []
    cache_path = os.path.join(APP_DIR, "data", "urban_polys_%s.json" % co)
    try:
        mt = os.path.getmtime(src); sz = os.path.getsize(src)
        if os.path.exists(cache_path):
            cc = json.load(open(cache_path, encoding="utf-8"))
            if cc.get("mtime") == mt and cc.get("size") == sz and cc.get("src") == src:
                pp = cc.get("polys") or []
                if pp and "clon" in pp[0]:
                    return src, pp
    except Exception:
        pass
    import zipfile, math as _m
    try:
        z = zipfile.ZipFile(src)
        knames = [n for n in z.namelist() if n.lower().endswith(".kml")]
        kml = z.read(knames[0] if knames else z.namelist()[0]).decode("utf-8", "replace")
    except Exception:
        kml = open(src, encoding="utf-8", errors="ignore").read()
    parts = kml.split("<Placemark")[1:]
    polys = []
    def attr(pm, k):
        mm = re.search(r"<td>" + k + r"</td>\s*<td>(.*?)</td>", pm, re.S)
        return re.sub(r"<.*?>", "", mm.group(1)).strip() if mm else ""
    for pm in parts:
        m = re.search(r"<coordinates>(.*?)</coordinates>", pm, re.S)
        if not m:
            continue
        coords = []
        for tok in m.group(1).strip().split():
            q = tok.split(",")
            if len(q) >= 2:
                try: coords.append((float(q[0]), float(q[1])))
                except Exception: pass
        if len(coords) < 3:
            continue
        lat0 = sum(c[1] for c in coords) / len(coords)
        kx = 111320.0 * _m.cos(_m.radians(lat0)); ky = 111320.0
        pts = [(c[0] * kx, c[1] * ky) for c in coords]
        cx = sum(p[0] for p in pts) / len(pts); cy = sum(p[1] for p in pts) / len(pts)
        loc = [(p[0] - cx, p[1] - cy) for p in pts]
        ar = abs(sum(loc[i][0] * loc[(i + 1) % len(loc)][1] - loc[(i + 1) % len(loc)][0] * loc[i][1] for i in range(len(loc)))) / 2.0
        se = attr(pm, "se_no"); il = attr(pm, "il_no")
        try: se = int(float(se)); il = int(float(il))
        except Exception: continue
        clon = sum(c[0] for c in coords) / len(coords)
        clat = sum(c[1] for c in coords) / len(coords)
        polys.append({"se": se, "il": il, "nat": attr(pm, "il_no_nat"), "area": round(ar, 1),
                      "clon": round(clon, 8), "clat": round(clat, 8),
                      "pts": [[round(x, 2), round(y, 2)] for x, y in loc]})
    try:
        json.dump({"src": src, "mtime": os.path.getmtime(src), "size": os.path.getsize(src), "polys": polys},
                  open(cache_path, "w", encoding="utf-8"), ensure_ascii=False)
    except Exception:
        pass
    return src, polys

def _resample_poly(P, N=128):
    import math as _m
    pts = []
    n = len(P)
    for i in range(n):
        x1, y1 = float(P[i][0]), float(P[i][1])
        x2, y2 = float(P[(i + 1) % n][0]), float(P[(i + 1) % n][1])
        pts.append((x1, y1, ((x2 - x1) ** 2 + (y2 - y1) ** 2) ** 0.5, x2, y2))
    tot = sum(q[2] for q in pts)
    if tot <= 0:
        return None
    step = tot / N; out = []; dist = 0.0; target = 0.0
    for (x1, y1, L, x2, y2) in pts:
        if L <= 0:
            continue
        while target <= dist + L and len(out) < N:
            t = (target - dist) / L
            out.append((x1 + (x2 - x1) * t, y1 + (y2 - y1) * t))
            target += step
        dist += L
    if len(out) < 8:
        return None
    return out[:N]

def _fourier_shape(P):
    """Rotation/translation/scale-invariant Fourier descriptor of a polygon boundary."""
    import numpy as np
    Q = _resample_poly(P, 128)
    if not Q:
        return None
    arr = np.array(Q, dtype=float); arr -= arr.mean(axis=0)
    C = arr[:, 0] + 1j * arr[:, 1]
    F = np.fft.fft(C)
    mag = np.abs(F[1:17])
    sm = mag.sum()
    if sm <= 0:
        return None
    return mag / sm

def _pip(pt, poly):
    x, y = pt; inside = False; n = len(poly)
    for i in range(n):
        x1, y1 = poly[i]; x2, y2 = poly[(i + 1) % n]
        if ((y1 > y) != (y2 > y)) and (x < (x2 - x1) * (y - y1) / (y2 - y1 + 1e-18) + x1):
            inside = not inside
    return inside

def parcel_group_overlaps(info, geo, min_ratio=0.12):
    """Split the levant parcel between ownership groups it genuinely overlaps on the urban survey plan.
    Returns [{p, ratio}] sorted by descending share, using the geolocated transform of the raster."""
    out = []
    try:
        if not (info and geo and geo.get("ok") and geo.get("transform")):
            return out
        import locate
        from shapely.geometry import Polygon
        pts = (info or {}).get("main_pts") or []
        if len(pts) < 3:
            return out
        anchor_off = (0.0, 0.0)
        sp0 = (info or {}).get("site_pts") or []
        if pts and sp0:
            mcx = sum(float(p[0]) for p in pts) / len(pts)
            mcy = sum(float(p[1]) for p in pts) / len(pts)
            scx = sum(float(p[0]) for p in sp0) / len(sp0)
            scy = sum(float(p[1]) for p in sp0) / len(sp0)
            anchor_off = (mcx - scx, mcy - scy)
        else:
            gb = (info or {}).get("green_bb")
            sg = (info or {}).get("site_green_bb")
            if gb and sg:
                anchor_off = ((gb[0] + gb[2]) / 2.0 - (sg[0] + sg[2]) / 2.0,
                              (gb[1] + gb[3]) / 2.0 - (sg[1] + sg[3]) / 2.0)
        prop_ll = [locate.raw_to_lonlat(geo, x, y, anchor_offset=anchor_off) for x, y in pts]
        prop_ll = [q for q in prop_ll if q]
        if len(prop_ll) < 3:
            return out
        clon = sum(q[0] for q in prop_ll) / len(prop_ll)
        clat = sum(q[1] for q in prop_ll) / len(prop_ll)
        kx = 111320.0 * math.cos(math.radians(clat)); ky = 111320.0
        prop = Polygon([((q[0] - clon) * kx, (q[1] - clat) * ky) for q in prop_ll])
        if not prop.is_valid:
            prop = prop.buffer(0)
        if prop.area <= 0:
            return out
        src, polys = _urban_polys_cache(geo.get("_co") or 0)
        if not polys:
            return out
        minx, miny, maxx, maxy = prop.bounds
        best_by_key = {}
        for p in polys:
            pp = p.get("pts") or []
            if len(pp) < 3:
                continue
            pclon = p.get("clon"); pclat = p.get("clat")
            if pclon is None or pclat is None:
                continue
            pk = 111320.0 * math.cos(math.radians(pclat))
            g = [((pclon + x / pk - clon) * kx, (pclat + y / 111320.0 - clat) * ky) for x, y in pp]
            xs = [q[0] for q in g]; ys = [q[1] for q in g]
            if max(xs) < minx or min(xs) > maxx or max(ys) < miny or min(ys) > maxy:
                continue
            gp = Polygon(g)
            if not gp.is_valid:
                gp = gp.buffer(0)
            inter = gp.intersection(prop)
            ia = inter.area if not inter.is_empty else 0.0
            if ia > 0:
                r = ia / prop.area
                if r >= min_ratio:
                    key = (int(p.get("se") or 0), int(p.get("il") or 0))
                    cand = {"p": p, "ratio": r, "inter_area": ia}
                    if key not in best_by_key or r > best_by_key[key]["ratio"]:
                        best_by_key[key] = cand
        out = sorted(best_by_key.values(), key=lambda z: -z["ratio"])[:4]
        if len(out) >= 2 and out[0]["ratio"] >= 0.78:
            out[0] = {"p": out[0]["p"], "ratio": 1.0, "inter_area": prop.area}
            out = [out[0]]
        elif len(out) >= 2 and prop.area <= 350.0:
            kept = [o for o in out if o["ratio"] >= 0.20]
            if kept:
                tot_r = sum(o["ratio"] for o in kept)
                out = [{"p": o["p"], "ratio": o["ratio"] / tot_r, "inter_area": o["inter_area"]} for o in kept]
        return out
    except Exception as ex:
        try: print("parcel overlap err", ex)
        except Exception: pass
        return out


def match_urban_plan(co, info, area=None, max_results=5, geo=None):
    """Fallback when the folder name is not in the MDB: match the levant green parcel against the
    COMMUNAL URBAN SURVEY PLAN (for Ain Oulmene: ain oulmene urbain) by area proximity + Fourier
    outline shape. If the best area is close and the shape match is clear, accept it directly.
    When geo={lat,lon} is available (geolocated Google raster), use the coordinates FIRST:
    point-in-polygon on the urban KMZ gives the exact parcel even if its outline/area is distorted."""
    out = []
    try:
        gb = (info or {}).get("green_bb")
        pts = (info or {}).get("main_pts") or []
        ga = float(area or (info or {}).get("green_area") or 0.0)
        if not pts and gb:
            x0, y0, x1, y1 = gb
            pts = [(x0, y0), (x1, y0), (x1, y1), (x0, y1)]
        if len(pts) < 3:
            return out
        import math as _m, numpy as np
        cx = sum(float(p[0]) for p in pts) / len(pts); cy = sum(float(p[1]) for p in pts) / len(pts)
        loc = [(float(p[0]) - cx, float(p[1]) - cy) for p in pts]
        if not ga:
            ga = abs(sum(loc[i][0] * loc[(i + 1) % len(loc)][1] - loc[(i + 1) % len(loc)][0] * loc[i][1] for i in range(len(loc)))) / 2.0
        if ga <= 0:
            return out
        gd = _fourier_shape(loc)
        if gd is None:
            return out
        src, polys = _urban_polys_cache(co)
        if not polys:
            return out
        # 1) coordinate-based exact match (best evidence: the geolocated parcel contains the point)
        if geo and geo.get("lat") is not None and geo.get("lon") is not None:
            glat = float(geo["lat"]); glon = float(geo["lon"])
            # --- split the parcel between ALL ownership groups it overlaps (house in 2 groups) ---
            try:
                gcop = dict(geo); gcop["_co"] = co
                ovs = parcel_group_overlaps(info, gcop, 0.12)
                if ovs:
                    # main group = biggest share; keep overlapping groups for review
                    pa, db, p = 0.0, 0.0, ovs[0]["p"]
                    ga_full = float(ga) if ga else 0.0
                    try: c = candidate_from_md(co, p["se"], p["il"], ga_full)
                    except Exception: c = None
                    if not c:
                        c = {"code": p.get("nat") or "", "sec": p["se"], "grp": p["il"], "ilot": {}, "owner": {},
                             "owners": [], "parcelles": [], "actes": [], "ratio": 0, "compatible": True,
                             "name_score": 0, "rank": 0, "owner_ar": "", "legal": "", "geolocated": True}
                    groups = []
                    for ov in ovs:
                        gp = ov["p"]
                        try: cg = candidate_from_md(co, gp["se"], gp["il"], ga_full)
                        except Exception: cg = None
                        if not cg:
                            cg = {"code": gp.get("nat") or "", "sec": gp["se"], "grp": gp["il"], "ilot": {},
                                  "owner": {}, "owners": [], "parcelles": [], "actes": [], "ratio": 0,
                                  "owner_ar": "", "legal": "", "geolocated": True}
                        groups.append({"sec": int(gp["se"]), "grp": int(gp["il"]),
                                       "ratio": round(float(ov["ratio"]), 4),
                                       "part_area": round(ga_full * float(ov["ratio"]), 2),
                                       "group_area": float(gp.get("area") or 0),
                                       "code": cg.get("code") or gp.get("nat") or "",
                                       "legal": cg.get("legal") or "",
                                       "owner_ar": cg.get("owner_ar") or "",
                                       "ilot": cg.get("ilot") or {}})
                    suspicious_split = (len(groups) >= 3) or (len(groups) >= 2 and ga_full <= 350.0)
                    c["ratio"] = (float(p.get("area") or 0) / ga_full) if ga_full else 0
                    c["match_method"] = "urban_plan_geo"
                    c["plan_area"] = round(float(p.get("area") or 0), 1)
                    c["geo_inside"] = True
                    c["geo_boundary_dist"] = 0.0
                    c["geo_lat"] = glat; c["geo_lon"] = glon
                    c["geolocated"] = True
                    c["match_confident"] = not suspicious_split
                    c["needs_group_confirm"] = suspicious_split
                    c["rank"] = 200.0
                    c["shape_score"] = 0.0
                    c["groups"] = groups
                    c["multi_group"] = len(groups) > 1
                    out.append(c)
                    return out
            except Exception as ex:
                try: print("overlap match err", ex)
                except Exception: pass
            hits = []
            for p in polys:
                clon = p.get("clon"); clat = p.get("clat")
                if clon is None or clat is None:
                    continue
                kx = 111320.0 * _m.cos(_m.radians(clat))
                q = ((glon - clon) * kx, (glat - clat) * 111320.0)
                pp = p.get("pts") or []
                if len(pp) >= 3 and _pip(q, pp):
                    # distance to boundary (approx) to reject grazing hits
                    dmin = 1e9
                    for i in range(len(pp)):
                        x1, y1 = pp[i]; x2, y2 = pp[(i + 1) % len(pp)]
                        vx, vy = x2 - x1, y2 - y1
                        L2 = vx * vx + vy * vy or 1e-12
                        t = max(0.0, min(1.0, ((q[0] - x1) * vx + (q[1] - y1) * vy) / L2))
                        d = ((q[0] - (x1 + vx * t)) ** 2 + (q[1] - (y1 + vy * t)) ** 2) ** 0.5
                        if d < dmin: dmin = d
                    hits.append((float(p.get("area") or 0), dmin, p))
            if hits:
                hits.sort(key=lambda t: (t[0] if t[0] > 0 else 1e18))
                pa, db, p = hits[0]
                try: c = candidate_from_md(co, p["se"], p["il"], ga)
                except Exception: c = None
                if not c:
                    c = {"code": p.get("nat") or "", "sec": p["se"], "grp": p["il"], "ilot": {}, "owner": {},
                         "owners": [], "parcelles": [], "actes": [], "ratio": pa / ga if ga else 0,
                         "compatible": True, "name_score": 0, "rank": 0, "owner_ar": "", "legal": "",
                         "geolocated": True}
                c["ratio"] = (pa / ga) if ga else 0
                c["match_method"] = "urban_plan_geo"
                c["plan_area"] = round(pa, 1)
                c["geo_inside"] = True
                c["geo_boundary_dist"] = round(db, 2)
                c["geo_lat"] = glat; c["geo_lon"] = glon
                c["geolocated"] = True
                c["match_confident"] = True
                c["rank"] = 200.0
                c["shape_score"] = 0.0
                out.append(c)
                return out
        scored = []
        for p in polys:
            pa = float(p.get("area") or 0.0)
            if not (ga * 0.78 <= pa <= ga * 1.24):
                continue
            fd = _fourier_shape(p.get("pts") or [])
            if fd is None:
                continue
            dist = float(np.linalg.norm(gd - fd))
            ratio = pa / ga
            score = dist + 0.08 * abs(_m.log(ratio))
            scored.append((score, dist, ratio, pa, p))
        if not scored:
            return out
        scored.sort(key=lambda t: t[0])
        best = scored[0]
        second = scored[1] if len(scored) > 1 else None
        confident = bool(best[1] <= 0.02 and (second is None or second[1] >= best[1] * 1.7))
        take = scored[:1] if confident else scored[:max_results]
        for score, dist, ratio, pa, p in take:
            try:
                c = candidate_from_md(co, p["se"], p["il"], ga)
            except Exception:
                c = None
            if not c:
                c = {"code": p.get("nat") or "", "sec": p["se"], "grp": p["il"], "ilot": {}, "owner": {},
                     "owners": [], "parcelles": [], "actes": [], "ratio": ratio, "compatible": True,
                     "name_score": 0, "rank": 0, "owner_ar": "", "legal": "", "geolocated": True}
            try:
                c["ratio"] = ratio
                c["match_method"] = "urban_plan"
                c["shape_score"] = round(dist, 4)
                c["plan_area"] = round(pa, 1)
                c["match_confident"] = confident
                c["geolocated"] = False
                c["rank"] = 100.0 - dist * 1000.0
            except Exception:
                pass
            out.append(c)
    except Exception as ex:
        try: print("urban match err", ex)
        except Exception: pass
    return out

def auto_find_property(co, name_query, area=None):
    """Search MDB owners by the name in the folder and return candidate properties,
    ranked by name match and area compatibility with the survey area."""
    c = get_commune(co)
    if not c: return []
    m = load_mdb(co)
    tokens = [t for t in re.split(r"[\s]+", _norm_name(name_query)) if len(t) >= 3]
    if not tokens: return []
    ign = {"BIN", "BEN", "MOHAMED", "AHMED", "ABDEL", "ABD", "EL", "AL", "AND"}
    toks = [t for t in tokens if t not in ign] or tokens
    try: area = float(area) if area else None
    except Exception: area = None
    best = {}
    for il, ows in m["owners"].items():
        for o in ows:
            full = _norm_name((o.get("nom_fr") or "") + " " + (o.get("prenom_fr") or "") + " " +
                              (o.get("nom_ar") or "") + " " + (o.get("prenom_ar") or ""))
            hits = sum(1 for t in toks if t in full)
            if hits == 0: continue
            sc = hits * 10 + (2 if hits == len(toks) else 0)
            if il not in best or sc > best[il]["name_score"]:
                best[il] = {"name_score": sc, "owner": o}
    out = []
    for il, info in best.items():
        it = m["ilots"].get(il) or {}
        surf = it.get("surf_cad") or 0
        code = str(il)
        try:
            sec = int(code[4:7]); grp = int(code[7:11])
        except Exception:
            continue
        ratio = None; compatible = True; score = float(info["name_score"])
        if area and surf:
            ratio = float(surf) / area
            if ratio < 0.65:
                compatible = False
            else:
                # prefer area close to parcel area (parcel is part of the group)
                score -= min(6.0, abs(math.log(ratio)) * 4.0)
        out.append({"code": code, "sec": sec, "grp": grp, "ilot": it, "owner": info["owner"],
                    "owners": m["owners"].get(il, []), "parcelles": m["parcelles"].get(il, []),
                    "actes": m["actes"].get(il, []), "ratio": ratio, "compatible": compatible,
                    "name_score": info["name_score"], "rank": round(score, 2), "owner_ar": owner_arabic(info["owner"]),
                    "legal": legal_sentence(co, sec, grp, {"ilot": it, "owners": m["owners"].get(il, [])}, c["display_ar"]),
                    "geolocated": False})
    out.sort(key=lambda x: (-x["name_score"], -(x["rank"])))
    compat = [o for o in out if o["compatible"]]
    out = compat if compat else out
    out.sort(key=lambda x: (-x["rank"],))
    narrow = [o for o in out if not o["ratio"] or o["ratio"] <= 30]
    return (narrow or out)[:12]

def candidate_from_md(co, sec, grp, area=None):
    """Build an auto_find_property-style candidate from an explicit section/group (e.g. geolocated)."""
    c = get_commune(co)
    if not c: return None
    md = mdb_lookup(co, sec, grp)
    if not md: return None
    it = md.get("ilot") or {}
    surf = it.get("surf_cad") or 0
    ratio = None; compatible = True; score = 50.0
    try:
        if area and surf:
            ratio = float(surf) / float(area)
            compatible = True
            score -= min(6.0, abs(math.log(ratio)) * 4.0) if ratio > 0 else 0
    except Exception:
        pass
    ows = md.get("owners") or []
    ow = ows[0] if ows else {}
    wi = int(c.get("wi") or 19)
    return {"code": md.get("code") or f"{wi:02d}{int(co):02d}{int(sec):03d}{int(grp):04d}", "sec": int(sec), "grp": int(grp),
            "ilot": it, "owner": ow, "owners": ows, "parcelles": md.get("parcelles") or [],
            "actes": md.get("actes") or [],
            "ratio": ratio, "compatible": compatible, "name_score": 40, "rank": round(score, 2),
            "owner_ar": owner_arabic(ow) if ow else "",
            "legal": legal_sentence(co, sec, grp, md, c["display_ar"]),
            "geolocated": True}

def _seg_dist(px, py, ax, ay, bx, by):
    dx, dy = bx - ax, by - ay
    if dx == 0 and dy == 0: return math.hypot(px - ax, py - ay)
    t = max(0, min(1, ((px - ax) * dx + (py - ay) * dy) / (dx * dx + dy * dy)))
    return math.hypot(px - (ax + t * dx), py - (ay + t * dy))

def kml_lookup(co, sec, grp, with_neighbors=True, places=None):
    if places is None:
        places = load_kml(co)
    key = f"{int(sec)}:{int(grp)}"
    me = places.get(key)
    if not me:
        return None
    res = {"found": True, "se": me["se"], "il": me["il"], "code": me["code"], "attrs": me["attrs"],
           "ring": me["ring"], "centroid": me["centroid"], "bbox": me["bbox"], "neighbors": [], "suggested": {}}
    lon, lat = me["centroid"]
    try:
        ring = me["ring"]
        s2 = 0.0
        for i in range(len(ring)):
            x1, y1 = ring[i]; x2, y2 = ring[(i + 1) % len(ring)]
            s2 += x1 * y2 - x2 * y1
        res["ring_area"] = round(abs(s2) / 2.0 * 111320.0 * 111320.0 * math.cos(math.radians(lat)), 1)
    except Exception:
        res["ring_area"] = None
    res["group_small"] = bool(res.get("ring_area") and res["ring_area"] <= 3000.0)
    res["google_url"] = f"https://www.google.com/maps?q={lat:.6f},{lon:.6f}"
    res["google_sat"] = f"https://www.google.com/maps/@?api=1&map_action=map&center={lat:.6f},{lon:.6f}&zoom=19&basemap=satellite"
    if with_neighbors and not res["group_small"]:
        # boundaries of a large group are far from the parcel: only its number is used
        res["neighbors"] = []
        for side in ("N", "S", "E", "W"):
            res["suggested"][side] = f"فائض من مجموعة ملكية رقم {me['il']}، قسم {me['se']}"
        return res
    if with_neighbors:
        bx = me["bbox"]; pad = 0.00025
        cand = []
        for p in places.values():
            if p["se"] == me["se"] and p["il"] == me["il"]: continue
            b = p["bbox"]
            if b[0] > bx[2] + pad or b[2] < bx[0] - pad or b[1] > bx[3] + pad or b[3] < bx[1] - pad: continue
            # min vertex-to-edge distance both ways
            def mind(A, B):
                d = 1e9
                for i in range(len(A)):
                    px, py = A[i]
                    for j in range(len(B)):
                        d = min(d, _seg_dist(px, py, B[j][0], B[j][1], B[(j + 1) % len(B)][0], B[(j + 1) % len(B)][1]))
                return d
            d = min(mind(me["ring"], p["ring"]), mind(p["ring"], me["ring"]))
            if d < 0.00006:  # ~6 m
                cand.append((d, p))
        cand.sort(key=lambda t: t[0])
        ns = {"N": [], "S": [], "E": [], "W": []}
        for d, p in cand[:16]:
            ddx = (p["centroid"][0] - lon) * math.cos(math.radians(lat)) * 111320
            ddy = (p["centroid"][1] - lat) * 111320.0
            ang = math.degrees(math.atan2(ddx, ddy))  # 0=N, 90=E
            side = "N" if -45 <= ang < 45 else ("E" if 45 <= ang < 135 else ("S" if ang >= 135 or ang < -135 else "W"))
            if len(ns[side]) < 2:
                ns[side].append({"se": p["se"], "il": p["il"], "d": round(d * 111000, 1)})
            res["neighbors"].append({"se": p["se"], "il": p["il"], "side": side, "ring": p["ring"],
                                     "bbox": p["bbox"], "dist_m": round(d * 111000, 1)})
        for side, items in ns.items():
            if items:
                labels = [f"مجموعة ملكية رقم {it['il']}، قسم {it['se']}" for it in items]
                res["suggested"][side] = " و ".join(labels)
        for side in ("N", "S", "E", "W"):
            if side not in res["suggested"]:
                res["suggested"][side] = f"فائض من مجموعة ملكية رقم {me['il']}، قسم {me['se']}"
    return res

# ---------------- archive / templates ----------------
CATEGORIES = ["سكن", "قطعة أرض", "مطابقة المخطط القديم على الجديد", "قسمة", "وثيقة القياس",
              "قطعة أرض بها أكثر من مجموعة ملكية", "سكن مقسم إلى أكثر من مجموعة ملكية", "حساب منابات من اجل عدل"]

def archive_folder(co):
    c = get_commune(co)
    if not c or not c.get("arch_folder"): return None
    p = os.path.join(ARCH, c["arch_folder"])
    return p if os.path.isdir(p) else None

def category_for_type(t):
    t = (t or "").strip()
    if t in CATEGORIES: return t
    if "مطابق" in t: return "مطابقة المخطط القديم على الجديد"
    if "وثيق" in t: return "وثيقة القياس"
    if "قسم" in t: return "قسمة"
    if "مناب" in t: return "حساب منابات من اجل عدل"
    if "أكثر من مجموعة" in t:
        return "سكن مقسم إلى أكثر من مجموعة ملكية" if "سكن" in t else "قطعة أرض بها أكثر من مجموعة ملكية"
    if "سكن" in t or "مسكن" in t: return "سكن"
    return "قطعة أرض"

def _docx_letterhead_ok(fp):
    try:
        import zipfile
        z = zipfile.ZipFile(fp)
        parts = []
        for nm in z.namelist():
            if nm == "word/document.xml" or re.match(r"word/header\d*\.xml$", nm):
                parts.append(z.read(nm).decode("utf-8", "ignore"))
        x = "\n".join(parts)
        return ("حي 20" in x) or ("مسكن اجتماعي" in x) or ("مسكن إجتماعي" in x) or ("مسكن تساهمي" in x)
    except Exception:
        return False

def _latest_docx_in_category(co, cat):
    root = archive_folder(co)
    if not root: return None
    cp = os.path.join(root, cat)
    if not os.path.isdir(cp): return None
    cands = []
    for r, ds, fs in os.walk(cp):
        lowr = (r or "").lower()
        if "test" in os.path.basename(r).lower() or os.path.basename(r).startswith("9999"):
            continue
        for fn in fs:
            if fn.lower().endswith(".docx") and not fn.startswith("~$"):
                fp = os.path.join(r, fn)
                try:
                    st = os.path.getmtime(fp)
                except OSError:
                    continue
                cands.append((st, fp))
    if not cands: return None
    cands.sort(reverse=True)
    for st, fp in cands[:8]:
        if _docx_letterhead_ok(fp):
            return fp
    return cands[0][1]

def _latest_dwg_in_category(co, cat):
    root = archive_folder(co)
    if not root: return None
    cp = os.path.join(root, cat)
    if not os.path.isdir(cp): return None
    best = None
    for r, ds, fs in os.walk(cp):
        for fn in fs:
            if fn.lower().endswith(".dwg"):
                fp = os.path.join(r, fn)
                try: st = os.path.getmtime(fp)
                except OSError: continue
                # prefer plans with cartouche (sheet)
                if best is None or st > best[0]: best = (st, fp)
    return best[1] if best else None

def get_templates(co, typ):
    cat = category_for_type(typ)
    return {"category": cat,
            "docx": _latest_docx_in_category(co, cat),
            "dwg": _latest_dwg_in_category(co, cat)}

# ---------------- text helpers ----------------
MONTHS = ["جانفي", "فيفري", "مارس", "أفريل", "ماي", "جوان", "جويلية", "أوت", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"]

def ar_digits(n):
    return str(n).translate(str.maketrans("0123456789", "٠١٢٣٤٥٦٧٨٩"))

def num_ar_words(n):
    """Arabic cardinal words for 1..31 and years handled separately."""
    ones = {0: "صفر", 1: "الأول", 2: "الثاني", 3: "الثالث", 4: "الرابع", 5: "الخامس", 6: "السادس", 7: "السابع",
            8: "الثامن", 9: "التاسع", 10: "العاشر", 11: "الحادي عشر", 12: "الثاني عشر", 13: "الثالث عشر",
            14: "الرابع عشر", 15: "الخامس عشر", 16: "السادس عشر", 17: "السابع عشر", 18: "الثامن عشر",
            19: "التاسع عشر", 20: "العشرون", 21: "الحادي والعشرون", 22: "الثاني والعشرون", 23: "الثالث والعشرون",
            24: "الرابع والعشرون", 25: "الخامس والعشرون", 26: "السادس والعشرون", 27: "السابع والعشرون",
            28: "الثامن والعشرون", 29: "التاسع والعشرون", 30: "الثلاثون", 31: "الحادي والثلاثون"}
    return ones.get(int(n), str(n))

def year_words(y):
    y = int(y)
    w = {2020: "عشرين", 2021: "واحد وعشرين", 2022: "إثنين و عشرين", 2023: "ثلاثة و عشرين", 2024: "أربعة و عشرين",
         2025: "خمسة و عشرين", 2026: "ستة و عشرين", 2027: "سبعة و عشرين", 2028: "ثمانية و عشرين",
         2029: "تسعة و عشرين", 2030: "ثلاثين"}
    return w.get(y, str(y))

_AR_MAP = [
    ("tch", "تش"), ("ch", "ش"), ("kh", "خ"), ("gh", "غ"), ("ph", "ف"), ("th", "ت"),
    ("eau", "و"), ("au", "و"), ("ou", "و"), ("oi", "وا"), ("ai", "اي"), ("ei", "اي"),
    ("dj", "ج"), ("ss", "س"), ("tt", "ت"), ("ll", "ل"), ("mm", "م"), ("nn", "ن"), ("rr", "ر"), ("dd", "د"), ("bb", "ب"),
    ("é", "ي"), ("è", "ي"), ("ê", "ي"), ("â", "ا"), ("î", "ي"), ("û", "و"), ("ç", "س"),
    ("a", "ا"), ("b", "ب"), ("c", "ك"), ("d", "د"), ("e", ""), ("f", "ف"), ("g", "غ"), ("h", "ه"),
    ("i", "ي"), ("j", "ج"), ("k", "ك"), ("l", "ل"), ("m", "م"), ("n", "ن"), ("o", "و"), ("p", "ب"),
    ("q", "ق"), ("r", "ر"), ("s", "س"), ("t", "ت"), ("u", "و"), ("v", "ف"), ("w", "و"), ("x", "كس"),
    ("y", "ي"), ("z", "ز"),
]

_NAME_DICT = {
    "KOUSSA": "كوسة", "AMIRE": "أمير", "AMIR": "أمير", "AMER": "عامر", "AMAR": "عمار", "AMMAR": "عمار",
    "SOUAD": "سعاد", "SAIF": "سيف", "ISLAM": "إسلام", "ABDEL": "عبد", "ABD": "عبد", "EDDINE": "الدين",
    "MOHAMED": "محمد", "MOHAMMED": "محمد", "AHMED": "أحمد", "ALI": "علي", "OMAR": "عمر",
    "BENDJIDIA": "بنجدية", "MESSAHEL": "مساهل", "HOCINE": "حسين", "FATIMA": "فاطمة", "KHALED": "خالد",
    "RACHID": "رشيد", "MUSTAPHA": "مصطفى", "YOUSSEF": "يوسف", "BRAHIM": "براهيم", "ZAKIA": "زكية",
    "AICHA": "عائشة", "HASSNA": "حسنة", "FARIDA": "فريدة", "MALEK": "مالك", "NASSIM": "نسيم",
    "YAHYA": "يحيى", "FOUWAZ": "فواز",
}

def _translit_word(w):
    if not w: return ""
    up = w.upper()
    if up in _NAME_DICT: return _NAME_DICT[up]
    s = w.lower()
    out = []
    i = 0
    while i < len(s):
        ch = s[i]
        if ch in " -_'+.,()":
            i += 1; continue
        done = False
        for lat, ar in _AR_MAP:
            if s.startswith(lat, i):
                out.append(ar); i += len(lat); done = True; break
        if not done:
            i += 1
    txt = "".join(out)
    if len(txt) > 2 and txt.endswith("ا"):
        txt = txt[:-1] + "ة"
    if txt.startswith("ا"): txt = "أ" + txt[1:]
    elif txt.startswith("ي"): txt = "إ" + txt[1:]
    return txt

def latin_to_arabic(name):
    """Rough French/Algerian-Latin name transliteration to Arabic (editable suggestion)."""
    if not name: return ""
    s = (name or "").strip()
    if re.search(r"[\u0600-\u06FF]", s): return s
    parts = re.split(r"\s+", s)
    return " ".join(_translit_word(p) for p in parts if p)

_DROIT_AR = {
    "propriete privee individuelle": "ملكية خاصة فردية",
    "propriete privee en indivision": "ملكية خاصة على الشياع",
    "propriete privee": "ملكية خاصة",
    "domaine prive de l-etat": "أملاك خاصة للدولة",
    "domaine prive de l'etat": "أملاك خاصة للدولة",
    "domaine public de l-etat": "أملاك عمومية للدولة",
    "domaine public de l'etat": "أملاك عمومية للدولة",
    "domaine public": "ملك عمومي",
    "domaine prive": "أملاك خاصة",
    "domaine de l'etat": "أملاك الدولة",
    "domaine national": "أملاك وطنية",
    "terrains agricoles": "أراضي فلاحية",
    "propriete de l-etat": "ملك الدولة",
    "propriete de l'etat": "ملك الدولة",
    "autre": "آخر",
}

def droit_ar(droit):
    d = (droit or "").strip()
    if not d: return ""
    key = re.sub(r"^\d+[_\.]?", "", d).strip().lower()
    key = key.replace("é", "e").replace("è", "e").replace("à", "a")
    return _DROIT_AR.get(key, d if re.search(r"[\u0600-\u06FF]", d) else latin_to_arabic(d))

def owner_arabic(o):
    ar = ((o.get("nom_ar") or "") + " " + (o.get("prenom_ar") or "")).strip()
    if ar: return re.sub(r"\s+", " ", ar)
    fr = ((o.get("nom_fr") or "") + " " + (o.get("prenom_fr") or "")).strip()
    up = fr.upper().strip()
    if (not fr) or ("PRESUME" in up) or ("INCONNU" in up) or up in ("ETAT", "ETAT ALGERIEN", "ETAT DE", "L'ETAT", "L ETAT") or up.startswith("ETAT ") or "DOMAINE PUBLIC" in up or "DOMAINE PRIVE" in up:
        return ""
    return latin_to_arabic(fr)

def area_text(m2):
    """Area formatted like office documents: m² for small plots (< 1 ha), else ha/ar/ca."""
    m2 = float(m2 or 0)
    if m2 < 10000:
        return f"{m2:.2f} م2"
    return area_ha_ar(m2)

def area_ha_ar(m2):
    total_ca = int(round(max(0.0, float(m2 or 0))))
    ha, rem = divmod(total_ca, 10000)
    a, ca = divmod(rem, 100)
    return f"{ha:02d} هكتار {a:02d} آر {ca:02d} سآر"

def guess_kind(ilot, parcelles):
    """Suggest property description from MDB data."""
    txt = " ".join(str(p.get("objet") or "") + " " + str(p.get("occ_sol") or "") + " " + str(p.get("exploit") or "") for p in (parcelles or []))
    t = txt.lower()
    if "habitation" in t or "logement" in t or "batiment" in t or "construction" in t:
        return "مسكن"
    if parcelles: return "قطعة أرض"
    return "قطعة أرض"

def legal_sentence(co, sec, grp, data, commune_ar):
    c = get_commune(co)
    il = data.get("ilot") or {}
    surf = il.get("surf_cad") or 0
    owners = data.get("owners") or []
    names = []
    for o in owners:
        nm = owner_arabic(o)
        if nm and nm not in names: names.append(nm)
    base = f"مجموعة ملكية رقم {int(grp)}، قسم {int(sec)} لبلدية {commune_ar} مساحتها الإجمالية {area_text(surf)}"
    droit = droit_ar(il.get("droit"))
    # state-owned property (models 4506): «ضمن الأملاك الخاصة للدولة»
    raw_names = " ".join(str(o.get("nom") or o.get("nom_ar") or o.get("nom_fr") or "") for o in owners)
    raw_names += " " + " ".join(names)
    rn = _norm_name(raw_names)
    if ("املاك خاصه" in rn) or ("املاك خاصة" in rn) or ("domaine prive" in rn and "etat" in rn) or ("propriete privee de l etat" in rn) or ("propriete privee de letat" in rn):
        return base + " و هي مدونة لدى مصالح مسح الأراضي ضمن الأملاك الخاصة للدولة."
    if not names or any(n.strip().lower() in ("inconnu", "غير معروف", "انكون") for n in names):
        if droit: return base + f" و هي مدونة لدى مصالح مسح الأراضي ضمن الأملاك الغير مطالب بها ({droit})."
        return base + " و هي مدونة لدى مصالح مسح الأراضي ضمن الأملاك الغير مطالب بها."
    nm = " و ".join(names[:3])
    return base + f" و هي مدونة لدى مصالح مسح الأراضي باسم السيد {nm}" + (f" ({droit})." if droit else ".")

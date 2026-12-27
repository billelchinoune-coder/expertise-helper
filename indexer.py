# -*- coding: utf-8 -*-
"""Build commune index: joins MDB (cadastre), KMZ (google), DWG plans, archive folders."""
import os, re, json, glob, unicodedata, difflib, zipfile, html

MDB_DIR = r"D:\donné\CADASTRE cnsultation\ALL"
KML_DIR = r"D:\donné\GOOGLE KML"
DWG_DIR = r"D:\donné\APPLICATION"
ARCH = r"D:\arch"
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "communes.json")

def norm(s):
    s = unicodedata.normalize("NFKD", s or "").encode("ascii", "ignore").decode().lower()
    s = re.sub(r"[^a-z0-9]+", "", s)
    return s

def ar_norm(s):
    s = (s or "").replace("أ", "ا").replace("إ", "ا").replace("آ", "ا").replace("ى", "ي").replace("ة", "ه")
    s = re.sub(r"[^\u0600-\u06FF0-9a-zA-Z]+", "", s)
    return s

def docx_text(path):
    try:
        z = zipfile.ZipFile(path)
        x = z.read("word/document.xml").decode("utf-8", "ignore")
        x = x.replace("</w:p>", "\n")
        return html.unescape(re.sub(r"<[^>]+>", "", x))
    except Exception:
        return ""

def field(text, label):
    m = re.search(label + r"\s*[:：]?\s*([^\n\.]{1,40})", text)
    return m.group(1).strip() if m else ""

def main():
    from access_parser import AccessParser
    comms = []
    for f in sorted(glob.glob(os.path.join(MDB_DIR, "*.mdb"))):
        m = re.search(r"_(\d+)\.mdb$", f, re.I)
        if not m: continue
        try:
            p = AccessParser(f)
            sec = p.parse_table("Section")
            co_tab = p.parse_table("Commune")
            co = int(sec["co_no"][0]); wi = int(sec["wi_no"][0])
            idwc = sec.get("ID_WC", [None])[0]
            ar_name, fr_name = "", ""
            for i, c in enumerate(co_tab["co_no"]):
                if str(co_tab.get("ID_WC", [None]*len(co_tab["co_no"]))[i]) == str(idwc) or (int(c) == co and co_tab["wi"][i] == wi):
                    ar_name = co_tab["co_nom_ar"][i]; fr_name = co_tab["co_nom_fr"][i]
                    break
            comms.append({"co": co, "wi": wi, "name_ar": ar_name, "name_fr": fr_name, "mdb": f,
                          "file": os.path.basename(f), "file_name": re.sub(r"_?\d+\.mdb$", "", os.path.basename(f), flags=re.I).strip()})
        except Exception as e:
            print("MDB ERR", f, e)

    # dedupe by (wi, co) — prefer normal file
    seen = {}
    for c in comms:
        k = (c["wi"], c["co"])
        if k not in seen or "pro_maj" in os.path.basename(seen[k]["mdb"]).lower():
            seen[k] = c
    comms = list(seen.values())

    # archive folders
    arch_dirs = [d for d in os.listdir(ARCH) if os.path.isdir(os.path.join(ARCH, d)) and not d.startswith("_")]
    arch_norm = {d: norm(d) for d in arch_dirs}
    # kmz files
    kmz = [f for f in glob.glob(os.path.join(KML_DIR, "*.kmz")) + glob.glob(os.path.join(KML_DIR, "*.KMZ"))]
    kmz_norm = {f: norm(os.path.splitext(os.path.basename(f))[0]) for f in kmz}
    # dwg files
    dwgs = []
    for root, dirs, files in os.walk(DWG_DIR):
        for fn in files:
            if fn.lower().endswith(".dwg"):
                dwgs.append(os.path.join(root, fn))

    def best(key_norms, candidates):
        scored = sorted(((difflib.SequenceMatcher(None, key_norms, c).ratio(), c) for c in candidates), reverse=True)
        return scored[0] if scored else (0, None)

    for c in comms:
        keys = [norm(c["file_name"]), norm(c["name_fr"])]
        # archive folder match
        best_a = (-1, None)
        for d, nd in arch_norm.items():
            for k in keys:
                r = difflib.SequenceMatcher(None, k, nd).ratio()
                if r > best_a[0]: best_a = (r, d)
        c["arch_folder"] = best_a[1] if best_a[0] >= 0.72 else None
        c["arch_score"] = round(best_a[0], 2)
        # kmz match
        best_k = (-1, None)
        for f, nf in kmz_norm.items():
            for k in keys:
                r = max(difflib.SequenceMatcher(None, k, nf).ratio(),
                        difflib.SequenceMatcher(None, nf[:10], k[:10]).ratio())
                if r > best_k[0]: best_k = (r, f)
        c["kmz"] = best_k[1] if best_k[0] >= 0.62 else None
        c["kmz_score"] = round(best_k[0], 2)
        # dwg match
        best_d = (-1, [])
        for f in dwgs:
            nf = norm(os.path.splitext(os.path.basename(f))[0])
            for k in keys:
                r = difflib.SequenceMatcher(None, k, nf[:len(k)+4]).ratio()
                if r > best_d[0]: best_d = (r, [f])
                elif abs(r - best_d[0]) < 0.001 and f not in best_d[1]: best_d[1].append(f)
        c["dwgs"] = best_d[1] if best_d[0] >= 0.72 else []
        c["dwg_score"] = round(best_d[0], 2)

    # derive Arabic name / daira / wilaya from archive reports
    def scan_reports(folder):
        da, wl, ar = {}, {}, {}
        base = os.path.join(ARCH, folder)
        n = 0
        for root, dirs, files in os.walk(base):
            for fn in files:
                if fn.lower().endswith(".docx") and not fn.startswith("~$"):
                    n += 1
                    t = docx_text(os.path.join(root, fn))
                    d = field(t, "الدائرة"); w = field(t, "الولاية"); b = field(t, "البلدية")
                    if d: da[d] = da.get(d, 0) + 1
                    if w: wl[w] = wl.get(w, 0) + 1
                    if b: ar[b] = ar.get(b, 0) + 1
                if n > 400: break
        top = lambda d: max(d, key=d.get) if d else ""
        return top(ar), top(da), top(wl)

    for c in comms:
        c["arch_name_ar"], c["daira_ar"], c["wilaya_ar"] = "", "", ""
        if c["arch_folder"]:
            try:
                ar, da, wl = scan_reports(c["arch_folder"])
                c["arch_name_ar"], c["daira_ar"], c["wilaya_ar"] = ar, da, wl
            except Exception as e:
                print("scan err", c["arch_folder"], e)
        if not c["name_ar"]: c["name_ar"] = c["arch_name_ar"]
        c["display_ar"] = c["arch_name_ar"] or c["name_ar"] or c["name_fr"]

    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    json.dump(comms, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("saved", len(comms))
    for c in comms:
        print(c["co"], c["display_ar"], "|", c["file_name"], "| arch:", c["arch_folder"], c["arch_score"], "| kmz:", bool(c["kmz"]), c["kmz_score"], "| dwg:", len(c["dwgs"]), "| daira:", c["daira_ar"], "| wilaya:", c["wilaya_ar"])

if __name__ == "__main__":
    main()

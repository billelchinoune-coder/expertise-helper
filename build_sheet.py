# -*- coding: utf-8 -*-
"""Build the A3 sheet template from the latest reference plan (4843 PV.dwg layout)."""
import os, shutil, time, re
import cadplan

SRC = r"C:\Users\Bill\Desktop\4843-BENDJIDIA SAIF ISLAM\AUTOCAD\PV.dwg"
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates", "sheet_base.dwg")
BAK = os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates", "sheet_base_6549.dwg")

SHEET = (1833.0, 2736.0, 2223.0, 3013.0)      # inner frame
OUTER = (1809.0, 2710.0, 2262.0, 3035.0)
MAPWIN = (1843.0, 2751.0, 2113.0, 2982.0)
INSET = (2123.3, 2780.8, 2223.3, 2877.6)      # "موقع العقار" google image box

def main():
    acad = cadplan.attach()
    # close previous copy if open
    for i in range(acad.Documents.Count - 1, -1, -1):
        try:
            d = acad.Documents.Item(i)
            if d.FullName and os.path.normcase(os.path.abspath(d.FullName)) == os.path.normcase(os.path.abspath(OUT)):
                d.Close(False)
        except Exception:
            pass
    if os.path.exists(OUT) and not os.path.exists(BAK):
        shutil.copyfile(OUT, BAK)
    for _ in range(5):
        try:
            shutil.copyfile(SRC, OUT); break
        except PermissionError:
            time.sleep(1)
    doc = cadplan.open_or_get(acad, OUT)
    time.sleep(1.0)
    ms = doc.ModelSpace
    to_del = []
    for i in range(ms.Count):
        e = ms.Item(i)
        try:
            on = e.ObjectName
            if on == "AcDbRasterImage":
                to_del.append(e); continue
            bb = cadplan._ent_bbox(e)
            if not bb:
                # points / objects without bbox: delete unless inside sheet
                try:
                    p = e.Coordinates if on == "CvDbPLPoint" else None
                except Exception:
                    p = None
                if on == "CvDbPLPoint":
                    to_del.append(e)
                continue
            x0, y0, x1, y1 = bb
            cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
            # delete everything outside the sheet
            if x1 < OUTER[0] - 2 or x0 > OUTER[2] + 2 or y1 < OUTER[1] - 2 or y0 > OUTER[3] + 2:
                to_del.append(e); continue
            # clear everything of the old drawing inside the map area (above the table strip),
            # except the map-window border rectangle and the north-arrow block CHEMAL
            if on in ("AcDbMText", "AcDbText"):
                try:
                    px, py = e.InsertionPoint[0], e.InsertionPoint[1]
                except Exception:
                    px, py = cx, cy
                if 1843 <= px <= 2113 and 2790 <= py <= 2982:
                    to_del.append(e); continue
            elif on == "AcDbBlockReference" and str(e.Name).upper().startswith("CHEMAL"):
                pass
            elif on in ("AcDbPolyline", "AcDbHatch", "AcDbCircle", "AcDbLine", "AcDbBlockReference", "CvDbPLPoint"):
                if 1845 <= cx <= 2111 and 2792 <= cy <= 2980:
                    is_border = False
                    if on == "AcDbPolyline":
                        try:
                            if bool(e.Closed) and abs(float(e.Area) - 62337) < 500:
                                is_border = True
                        except Exception:
                            pass
                    if not is_border:
                        to_del.append(e); continue
            # clear the "موقع العقار" inset box content (old markers etc.) but keep the image box border
            if INSET[0] - 6 <= cx <= INSET[2] + 6 and INSET[1] - 6 <= cy <= INSET[3] + 6:
                if on in ("AcDbPolyline", "AcDbCircle", "AcDbHatch", "AcDbBlockReference", "CvDbPLPoint"):
                    to_del.append(e); continue
        except Exception:
            pass
    for e in to_del:
        try: e.Delete()
        except Exception: pass
    doc.Save()
    from collections import Counter
    c = Counter()
    for i in range(doc.ModelSpace.Count):
        c[doc.ModelSpace.Item(i).ObjectName] += 1
    print("sheet_base rebuilt; deleted", len(to_del), "remaining", dict(c))
    doc.Close(False)

if __name__ == "__main__":
    import sys
    if "--force-legacy-4843" not in sys.argv:
        raise SystemExit(
            "تحذير: إحداثيات build_sheet.py مأخوذة من نموذج قديم (4843) ولا تطابق cadplan.py (نموذج 6703). "
            "أوقف التنفيذ لحماية templates/sheet_base.dwg. إن كنت متأكداً مرّر --force-legacy-4843."
        )
    main()

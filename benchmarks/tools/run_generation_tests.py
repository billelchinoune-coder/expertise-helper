# -*- coding: utf-8 -*-
import json, urllib.request, time, os
B = r"C:/Users/Bill/Desktop/_expertise_app/benchmarks"
payloads = [
    ("belaaib_farid", {
        "co": 28,
        "fields": {
            "input_dir": B + "/tests/belaaib_farid",
            "ref": "6766",
            "demandeur": "بلعايب فريد",
            "type": "سكن",
            "kind": "مسكن",
            "area": "408.00",
            "section": "13",
            "group": "06",
            "boundaries": {"N": "طريق معبد", "S": "طريق", "E": "مسكن مجاور", "W": "طريق"},
            "old_enabled": False,
        },
    }),
    ("koussa_saleh", {
        "co": 28,
        "fields": {
            "input_dir": B + "/tests/koussa_saleh",
            "ref": "6765",
            "demandeur": "كوسة صالح",
            "type": "سكن",
            "kind": "مسكن",
            "area": "155.00",
            "section": "16",
            "group": "50",
            "boundaries": {"N": "ممر", "S": "مسكن مجاور", "E": "مسكن مجاور", "W": "مسكن مجاور"},
            "old_enabled": True,
            "old_case": "numbered",
            "old_num": "03",
            "old_inv": "التحقيق الجزئي 6009",
            "old_place": "لدوار لفريقات",
            "id_type": "جواز السفر",
            "birth_date": "1992-08-17",
            "birth_place": "سطيف",
            "id_number": "319002088",
            "id_date": "2025-05-18",
            "id_place": "عين ولمان",
        },
    }),
]
log = []
for name, p in payloads:
    t = time.time()
    try:
        data = json.dumps(p, ensure_ascii=False).encode("utf-8")
        req = urllib.request.Request("http://127.0.0.1:8766/api/generate", data=data, headers={"Content-Type": "application/json"})
        r = json.load(urllib.request.urlopen(req, timeout=900))
        log.append({"name": name, "t": round(time.time() - t, 1), "ok": r.get("ok"), "docx": r.get("docx"), "plan": r.get("plan"),
                    "plan_error": r.get("plan_error"), "error": r.get("error")})
    except Exception as ex:
        log.append({"name": name, "t": round(time.time() - t, 1), "error": repr(ex)})
    print(log[-1], flush=True)
    json.dump(log, open(B + "/tests/generate_log.json", "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ALL DONE")

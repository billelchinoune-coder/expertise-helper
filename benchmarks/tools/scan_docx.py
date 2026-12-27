# -*- coding: utf-8 -*-
"""Extract Word report structure (paragraphs/runs/tables/headers) to JSON."""
import sys, os, json, zipfile, re
from docx import Document
from docx.oxml.ns import qn


def run_props(r):
    return {"text": r.text, "bold": r.bold, "italic": r.italic, "underline": bool(r.underline),
            "size": (r.font.size.pt if r.font.size else None), "name": r.font.name,
            "color": (str(r.font.color.rgb) if (r.font.color and r.font.color.type is not None and r.font.color.rgb) else None)}


def para_info(p):
    return {"text": p.text, "style": (p.style.name if p.style else None),
            "alignment": (str(p.alignment) if p.alignment is not None else None),
            "runs": [run_props(r) for r in p.runs if r.text]}


def scan_docx(path, out):
    doc = Document(path)
    res = {"path": path, "paragraphs": [], "tables": [], "sections": [],
           "headers": [], "footers": [], "inline_shapes": len(doc.inline_shapes)}
    for p in doc.paragraphs:
        pi = para_info(p)
        if pi["text"].strip():
            res["paragraphs"].append(pi)
    for ti, t in enumerate(doc.tables):
        rows = []
        for row in t.rows:
            rows.append([{"text": c.text,
                          "paragraphs": [{"text": p.text, "bold": [r.bold for r in p.runs if r.text],
                                          "align": (str(p.alignment) if p.alignment is not None else None)}
                                         for p in c.paragraphs if p.text.strip()]} for c in row.cells])
        res["tables"].append({"index": ti, "rows": len(t.rows), "cols": len(t.columns), "data": rows})
    for s in doc.sections:
        res["sections"].append({"width_mm": round(s.page_width.mm, 1), "height_mm": round(s.page_height.mm, 1),
                                "orientation": str(s.orientation), "margins_mm": [round(s.left_margin.mm, 1), round(s.right_margin.mm, 1),
                                                                                  round(s.top_margin.mm, 1), round(s.bottom_margin.mm, 1)]})
        for p in s.header.paragraphs:
            if p.text.strip():
                res["headers"].append(para_info(p))
        for p in s.footer.paragraphs:
            if p.text.strip():
                res["footers"].append(para_info(p))
    # detected shapes
    texts = "\n".join(p["text"] for p in res["paragraphs"])
    res["detected"] = {
        "has_docs_heading": ("الوثائق المقدمة" in texts),
        "boundary_lines": [p["text"].strip() for p in res["paragraphs"] if re.match(r"^\s*من\s+(الشمال|الجنوب|الشرق|الغرب|الشمال الشرقي|الشمال الغربي|الجنوب الشرقي|الجنوب الغربي)", p["text"])],
        "legal_lines": [p["text"].strip() for p in res["paragraphs"] if p["text"].strip().startswith("الطبيعة القانونية")],
        "designation": next((p["text"].strip() for p in res["paragraphs"] if "يتمثل العقار" in p["text"]), ""),
        "old_marks": [p["text"].strip() for p in res["paragraphs"] if any(k in p["text"] for k in ("المخطط القديم", "التحقيق الجزئي", "بدون ترقيم", "القطعتين", "القطعة الحاملة"))],
        "group_bullets": [p["text"].strip() for p in res["paragraphs"] if re.match(r"^\s*[-–•]?\s*مجموعة ملكية رقم", p["text"])],
    }
    json.dump(res, open(out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("OK", os.path.basename(os.path.dirname(path)), "paras", len(res["paragraphs"]), "tables", len(res["tables"]),
          "bounds", len(res["detected"]["boundary_lines"]), "old", len(res["detected"]["old_marks"]))


if __name__ == "__main__":
    scan_docx(sys.argv[1], sys.argv[2])

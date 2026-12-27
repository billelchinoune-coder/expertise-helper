# -*- coding: utf-8 -*-
"""Build the multi-case data/plan_lessons.json from the benchmark reference cards."""
import json, os, re
from pathlib import Path

B = Path(r"C:/Users/Bill/Desktop/_expertise_app/benchmarks")
APP = B.parent
idx = json.load(open(B / 'INDEX.json', encoding='utf-8'))

rules_common = [
    "Inside the map frame: survey / cadastral lines ConstantWidth 0.5, parcel outline (green or red) 0.7; big reference block CAD_PLAN_REF stays 0.15; never thicken neighbouring groups.",
    "Never write «فائض من مجموعة ملكية…» or «من الشمال/الجنوب…» sentences on the AutoCAD plan; those belong to Word only.",
    "Site inset «موقع العقار» contains the parcel outline only (green/red 0.7) + leader; no survey rings.",
    "Levant and survey plan keep their true metric scale; only the Google picture may be rescaled (x/y separately).",
    "Plan numbers and table numbers are padded to two digits (03, 06); areas rounded half-up floor(x+0.5):.2f.",
    "Hatches are gray 251 (buildings ANSI31, in-progress building ANGLE); no cyan/yellow/magenta stray layers from the raw levant.",
    "Red group numbers: one per group inside its share and distributed 3× around large single-group parcel in free white space; never on hatches/labels.",
    "Legend mirrors reality: show «حدود مخطط المسح العام» only when red survey lines were actually drawn inside the frame.",
]

cases = []
for c in idx:
    cid = c['id']
    m = json.load(open(B / c.get('model_json', f'json/{cid}_model.json'), encoding='utf-8'))
    sh = m['sheet']; tr = m['traits']; wd = m['word']
    # fix contradictory traits for the unnumbered old plan
    if tr.get('old_unnumbered'):
        tr['old_numbered'] = False
    # group count from word bullets or designation
    gcount = tr.get('group_count') or 1
    red_widths = sorted(set(
        str(e.get('constwidth')) for e in sh.get('hatches', []) if False))
    red_w = sh.get('red_polylines', {}).get('widths', {})
    green_w = 0.7
    gps = sh.get('green_parcels') or []
    if gps:
        try:
            green_w = float(gps[0].get('constwidth') or 0.7)
        except Exception:
            green_w = 0.7
    cart_dist = {k: (v or {}).get('distance_mm') for k, v in (sh.get('cartouche') or {}).items()}
    kind = ''
    des = wd.get('designation', '')
    for k in ('مسكن في طور الإنجاز', 'مسكن بطابق ثاني', 'مسكن', 'قطعة أرض', 'بناية'):
        if k in des:
            kind = k
            break
    case_rules = []
    if tr.get('multi_group') or gcount >= 2:
        case_rules.append("Multi-group parcel: table rebuilt with one row per group (group / part area / section / colour) + «المجموع» row with total area; designation ends with «ضمن:» and one bullet per group; legal one paragraph per group.")
    if tr.get('old_number_columns') or tr.get('has_blue_old_fraction'):
        case_rules.append("Old numbering: add two blue-value table columns «الرقم القديم» + «التحقيق الجزئي» (headers default color 256, values blue color 5); draw blue fraction «NN جزء» / bar / «INV» near/inside the parcel.")
    if tr.get('old_unnumbered'):
        case_rules.append("Unnumbered old plan (عرش – إقليم سكرين): Word says «يقع ضمن قطعة بدون ترقيم (عرش) على المخطط القديم ل…»; table keeps «الرقم القديم» column with «بدون ترقيم»; no numeric old fraction.")
    if tr.get('old_matching'):
        case_rules.append("Old/new matching sheet: title mentions «مطابقة المخطط القديم … على الرفع الطبوغرافي وعلى مخطط المسح العام», legend adds blue «حدود المخطط القديم», and old parcels are drawn blue at true scale.")
    if tr.get('diagonal_boundaries'):
        case_rules.append("Diagonal parcel (NW/NE/SE/SW): use the 4 diagonal boundary labels only when Word shows them; place each label once along its actual parcel edge, rotated with that edge.")
    if tr.get('has_red_survey'):
        case_rules.append("Red survey extract: clip commune cadastral KML rings to the map window, draw red ConstantWidth 0.5; legend shows «حدود مخطط المسح العام».")
    else:
        case_rules.append("No red survey extract inside the frame: do NOT show the red «حدود مسح الأراضي» legend entry; only the levant / parcel outline.")
    if tr.get('wadi'):
        case_rules.append("Wadi: place «واد» between the two blue banks (color 5), rotated along the bank; never inside a house.")
    if tr.get('paved_or_national_road'):
        case_rules.append("Paved / national road: label «طريق معبد» or «الطريق الوطني رقم NN» along the road corridor; rotate with the road.")
    if tr.get('in_progress_angle') or tr.get('hatch_angle'):
        case_rules.append("In-progress building: ANGLE (or parcel) hatch is gray 251 scale 0.4; label «مسكن في طور الإنجاز» inside it; building ANSI31 hatch scale 0.4/0.5/0.6 as the models.")
    if tr.get('rural'):
        case_rules.append("Rural / large parcel: standard scales from 1/1000 to 1/4000 fit the frame; keep levant and survey at the exact chosen standard scale; table shows ha/ar/ca for ≥1 ha.")
    if not case_rules:
        case_rules.append("Single-group clean parcel: 4-col table (اللون/المساحة/مجموعة الملكية/القسم), three red group numbers around the parcel, context labels rotated along buildings/roads.")
    case = {
        "case_id": cid,
        "dossier": Path(c['source_dwg']).parent.name,
        "title": c['description'],
        "category": c['category'],
        "kind": kind,
        "section": (re.search(r'قسم\s*:?\s*(\d{1,3})', sh_text := " ".join(t.get('plain', '') for t in m.get('sheet', {}).get('texts', []))) or [None, None])[1],
        "model_path": c.get('model_path', f"benchmarks/models/{cid}/plan.dwg"),
        "report_path": c.get('report_path', f"benchmarks/models/{cid}/report.docx"),
        "export_png": f"benchmarks/exports/{cid}.png",
        "model_json": f"benchmarks/json/{cid}_model.json",
        "flags": tr,
        "styles": {
            "green_parcel_width": green_w,
            "red_polylines_widths": red_w,
            "red_polyline_count": sh.get('red_polylines', {}).get('count'),
            "hatch_styles": sh.get('hatch_styles'),
            "text_heights": sh.get('text_heights'),
            "text_colors": sh.get('text_colors'),
            "context_terms": sh.get('context_terms'),
            "text_style_counts": dict(sorted(sh.get('text_styles', {}).items(), key=lambda kv: -kv[1])[:8]),
            "cartouche_spacing_mm": cart_dist,
        },
        "sheet_summary": {
            "window": m.get('sheet_window'),
            "entity_count": sh.get('entity_count'),
            "layers_used": [l['name'] for l in sh.get('layers', [])],
            "line_widths": sh.get('line_widths'),
            "cartouche": sh.get('cartouche'),
            "legend": sh.get('legend'),
            "table_texts": sh.get('table_texts'),
            "rasters": sh.get('rasters'),
        },
        "word_shape": {
            "paragraph_count": wd.get('paragraph_count'),
            "tables": wd.get('tables'),
            "has_docs_heading": wd.get('has_docs_heading'),
            "boundary_lines": wd.get('boundary_lines'),
            "legal_lines": wd.get('legal_lines'),
            "group_lines": wd.get('group_bullets'),
            "old_marks": wd.get('old_marks'),
        },
        "rules": case_rules,
    }
    cases.append(case)

lessons = {
    "_note": "Multi-case drawing book rebuilt from the real office models under D:\\arch (read-only copies in benchmarks/). cadplan.select_closest_model() picks the closest case for each new dossier; benchmarks/json/*_model.json hold the exact extracted styles.",
    "labels": {
        "housing": "مساكن خاصة", "adjacent_house": "مسكن مجاور", "road": "طريق",
        "walkway": "ممر", "street": "شارع", "paved_road": "طريق معبد",
        "wadi": "واد", "in_progress": "مسكن في طور الإنجاز", "rural_path": "مسلك ريفي",
    },
    "styles": {
        "context_height": 3.0, "context_color": 256, "context_layer": "0",
        "group_number_height": 3.0, "group_number_color": 1,
        "green_parcel_width": 0.7, "survey_thin_width": 0.5, "survey_target_width": 0.5,
        "reference_block_width": 0.15, "old_blue_width": 0.35, "plan_scale": "1/500",
        "building_hatch_pattern": "ANSI31", "building_hatch_scale": 0.4,
        "in_progress_hatch_pattern": "ANGLE", "in_progress_hatch_scale": 0.4,
        "hatch_color": 251,
    },
    "rules": rules_common,
    "selection": {
        "scoring": {
            "multi_group": 8, "old_unnumbered": 9, "old_numbered": 6,
            "old_number_columns": 2, "old_matching": 3, "diagonal_boundaries": 9,
            "wadi": 5, "paved_or_national_road": 3, "in_progress_angle": 5,
            "rural": 4, "has_red_survey": 2, "clean_single": 2,
        },
        "notes": "cadplan.select_closest_model(F, info) matches F['groups'], F['old_case'], F['old_num'], F['kind'], boundary keys and F['area'] against flags; ties prefer C1/C8 clean single models.",
    },
    "red_line_rules": [
        "locate.py always keeps the commune-wide fallback attempt and only breaks early at score >= 0.55.",
        "app.fmt_area and ui.fmtArea round half-up floor(x+0.5):.2f (407.74 -> 408.00).",
        "ui normalizeBoundaryMap uses NW/NE/SE/SW only when no cardinal key exists and >=3 diagonals exist; otherwise merges into N/S/E/W.",
        "Never modify/recreate templates/sheet_base.dwg via build_sheet.py.",
    ],
    "cases": cases,
}
out = APP / 'data' / 'plan_lessons.json'
json.dump(lessons, open(out, 'w', encoding='utf-8'), ensure_ascii=False, indent=2)
print('wrote', out, 'cases', len(cases), 'bytes', os.path.getsize(out))
for c in cases:
    print(c['case_id'], c['kind'], {k: v for k, v in c['flags'].items() if v})

# -*- coding: utf-8 -*-
"""Enrich scanned DWG + Word JSON into compact, exact benchmark reference cards."""
import os, re, json, math
from pathlib import Path

B = Path(r"C:/Users/Bill/Desktop/_expertise_app/benchmarks")

WINDOWS = {
    'C1_koussa_single_no_red': [2749.3, 1795.7, 3139.3, 2072.7],
    'C2_harrag_red_survey': [2233.012, 1857.921, 2623.012, 2134.921],
    'C3_haddad_multi_group': [2060.45, 1585.53, 2514.06, 1915.34],
    'C4_mellizi_old_numbered_rural': [16063.1, 1012.2, 16516.7, 1342.0],
    'C5_gomri_old_unnumbered': [1500.7, 2097.6, 1695.7, 2236.1],
    'C6_hechaichi_diagonal': [1187.998, 1576.487, 1577.998, 1853.487],
    'C7_beyahia_wadi_angle': [2749.3, 1795.7, 3139.3, 2072.7],
    'C8_benadja_single_clean': [3514.885, 2383.581, 3904.885, 2660.581],
}


def plain(t):
    t = t or ''
    t = re.sub(r'\\[A-Za-z][^;]*;', '', t)
    t = re.sub(r'\\[A-Za-z0-9|\.\-;,]+;?', '', t)
    t = t.replace('{', '').replace('}', '').replace('\\P', ' ').replace('\n', ' ').replace('\r', ' ')
    return re.sub(r'\s+', ' ', t).strip()


def inwin(pt, win, pad=0):
    if not pt or len(pt) < 2:
        return False
    return win[0] - pad <= pt[0] <= win[2] + pad and win[1] - pad <= pt[1] <= win[3] + pad


def inside_bb(b, win):
    if not b or not b.get('min') or not b.get('max'):
        return False
    cx = (b['min'][0] + b['max'][0]) / 2.0
    cy = (b['min'][1] + b['max'][1]) / 2.0
    return win[0] - 5 <= cx <= win[2] + 5 and win[1] - 5 <= cy <= win[3] + 5


def dist(p, q):
    return round(math.hypot(p[0] - q[0], p[1] - q[1]), 2)


def find_pair(texts, label_kw, exclude_kw=()):
    """Find a cartouche/table label and its nearest value text on the same row/region."""
    labs = [t for t in texts if label_kw in t['plain'] and len(t['plain']) < 30]
    if not labs:
        return None
    lab = labs[0]
    others = [t for t in texts if t is not lab and t['plain'] and t.get('insertion')]
    # labels of cartouche are excluded as values
    label_words = ('المرجع', 'الولاية', 'الدائرة', 'البلدية', 'الطالب', 'المساحة', 'مجموعة الملكية', 'القسم', 'اللون')
    cand = [t for t in others if not any(w == t['plain'].strip(' :') for w in label_words) and not any(x in t['plain'] for x in exclude_kw)]
    if not cand:
        return {"label": lab['plain'], "label_pos": lab['insertion'][:2], "value": None, "distance_mm": None}
    # nearest by weighted distance; prefer similar y (same row) or slightly left/above
    def score(t):
        p = t['insertion']
        dx = abs(p[0] - lab['insertion'][0]); dy = abs(p[1] - lab['insertion'][1])
        return dx + 2.2 * dy
    v = min(cand, key=score)
    return {"label": lab['plain'], "label_pos": [round(x, 2) for x in lab['insertion'][:2]],
            "value": v['plain'], "value_pos": [round(x, 2) for x in v['insertion'][:2]],
            "distance_mm": dist(lab['insertion'], v['insertion'])}


rows = []
idx = json.load(open(B / 'INDEX_models.json', encoding='utf-8'))
for c in idx:
    cid = c['id']
    win = WINDOWS[cid]
    d = json.load(open(B / 'json' / (cid + '_dwg.json'), encoding='utf-8'))
    wd = json.load(open(B / 'json' / (cid + '_word.json'), encoding='utf-8'))
    ents = [e for e in d['entities'] if inside_bb(e.get('bb'), win, ) or (e['type'] in ('AcDbText', 'AcDbMText') and inwin(e.get('insertion'), win))]
    texts = []
    for e in d['entities']:
        if e['type'] in ('AcDbText', 'AcDbMText') and e.get('text') and (inwin(e.get('insertion'), win) or inside_bb(e.get('bb'), win)):
            texts.append({'plain': plain(e.get('text')), 'raw': e.get('text'), 'height': e.get('height'),
                          'color': e.get('color'), 'layer': e.get('layer'), 'rotation': e.get('rotation'),
                          'attachment': e.get('attachment'), 'insertion': e.get('insertion')})
    # layers used in the sheet
    layers = []
    used_layers = sorted(set(str(e.get('layer')) for e in ents if e.get('layer') is not None))
    for l in d['layers']:
        if l['name'] in used_layers:
            layers.append(l)
    # line styles in the sheet
    plines = [e for e in ents if e['type'] in ('AcDbPolyline', 'AcDb2dPolyline', 'AcDbLine')]
    widths = {}
    for e in plines:
        w = e.get('constwidth')
        widths[str(round(float(w), 3) if w is not None else 'None')] = widths.get(str(round(float(w), 3) if w is not None else 'None'), 0) + 1
    red = [e for e in plines if str(e.get('color')) in ('1', '1.0')]
    red_widths = {}
    for e in red:
        w = e.get('constwidth')
        red_widths[str(round(float(w), 3) if w is not None else 'None')] = red_widths.get(str(round(float(w), 3) if w is not None else 'None'), 0) + 1
    green = [e for e in plines if str(e.get('color')) in ('3', '3.0') and e.get('closed') and (e.get('area') or 0) > 20]
    # text style stats
    styles = {}
    for t in texts:
        k = f"H{t.get('height')}|C{t.get('color')}|R{t.get('rotation')}|A{t.get('attachment')}"
        styles[k] = styles.get(k, 0) + 1
    # hatches
    hatches = [e for e in ents if e['type'] == 'AcDbHatch']
    hatch_styles = {}
    for h in hatches:
        k = f"{h.get('pattern')}|scale={h.get('pattern_scale')}|color={h.get('color')}"
        hatch_styles[k] = hatch_styles.get(k, 0) + 1
    # cartouche pairs
    cart = {}
    for kw in ('المرجع', 'الولاية', 'الدائرة', 'البلدية', 'الطالب', 'بتاريخ', 'السلم'):
        cart[kw] = find_pair(texts, kw, exclude_kw=('المرجع', 'الولاية', 'الدائرة', 'البلدية', 'الطالب', 'السلم'))
    # table labels/values
    table_kw = ('المساحة', 'مجموعة الملكية', 'مجموعة ملكية', 'القسم', 'اللون', 'الرقم', 'التحقيق', 'المجموع', 'الترقيم')
    table_texts = [{'text': t['plain'], 'pos': [round(x, 2) for x in t['insertion'][:2]], 'h': t['height'],
                    'color': t['color'], 'rot': t['rotation'], 'att': t['attachment']}
                   for t in texts if any(k in t['plain'] for k in table_kw) or (re.fullmatch(r'[\d.,\s]+|[\d.,\s]+جزء|[\d.,\s]+م2', t['plain']) and t.get('insertion') and t['insertion'][1] < win[1] + (win[3] - win[1]) * 0.45)]
    # legend: term texts near bottom-left or legend terms
    legend_kw = ('حدود', 'المسح', 'الرفع', 'المخطط القديم', 'واد', 'طريق', 'ممر', 'مسلك', 'مسكن', 'مساكن', 'شارع', 'الطريق الوطني')
    legend = [{'text': t['plain'], 'pos': [round(x, 2) for x in t['insertion'][:2]], 'layer': t['layer'],
               'color': t['color'], 'h': t['height'], 'rot': t['rotation']}
              for t in texts if any(k in t['plain'] for k in ('حدود', 'المسح', 'الرفع', 'المخطط القديم'))]
    context_terms = {}
    for t in texts:
        for kw in ('واد', 'طريق معبد', 'طريق غير معبد', 'طريق', 'ممر', 'مسلك ريفي', 'مسكن مجاور', 'مسكن خاص', 'مساكن خاصة', 'مسكن في طور الإنجاز', 'الطريق الوطني'):
            if kw in t['plain']:
                context_terms[kw] = context_terms.get(kw, 0) + 1
    # raster / site inset
    rasters = [{"file": e.get('image_file'), "bb": e.get('bb'), "size": e.get('image_size')} for e in d['entities'] if e['type'] == 'AcDbRasterImage' and inside_bb(e.get('bb'), win)]
    # parcel info (green closed polyline(s) inside sheet)
    parcel = [{'area': e.get('area'), 'constwidth': e.get('constwidth'), 'color': e.get('color'), 'bb': e.get('bb')} for e in green]
    # traits
    det = wd.get('detected', {})
    wt = "\n".join(p['text'] for p in wd.get('paragraphs', []))
    legend_blob = " ".join(x['text'] for x in legend)
    alltxt = " ".join(t['plain'] for t in texts)
    traits = {
        "multi_group": len(det.get('group_bullets', [])) >= 2 or ('\n'.join(det.get('group_bullets', [])).count('جزء بمساحة') >= 2),
        "group_count": sum(1 for x in det.get('group_bullets', []) if 'جزء بمساحة' in x) or (2 if len(det.get('group_bullets', [])) >= 2 and 'ضمن:' in det.get('designation', '') else 1),
        "has_red_survey": bool(any(('حدود' in x['text'] and 'مسح' in x['text']) for x in legend) and len(red) >= 1),
        "has_old_number_columns": ('الرقم' in alltxt and 'القديم' in alltxt) or ('التحقيق' in alltxt and 'الجزئي' in alltxt),
        "has_blue_old_fraction": any(str(t['color']) in ('5', '5.0') and ('جزء' in t['plain'] or re.search(r'\d', t['plain'])) for t in texts),
        "diagonal_boundaries": any(k in "\n".join(det.get('boundary_lines', [])) for k in ('الشمال الشرقي', 'الشمال الغربي', 'الجنوب الشرقي', 'الجنوب الغربي')),
        "wadi": ('واد' in wt or 'واد' in alltxt),
        "paved_or_national_road": ('طريق معبد' in wt or 'طريق معبد' in alltxt or 'الطريق الوطني' in alltxt or 'وطني' in wt),
        "in_progress_angle": (any('ANGLE' == h.get('pattern') for h in hatches) and ('في طور الإنجاز' in wt or 'في طور الإنجاز' in alltxt)),
        "rural": ('قطعة أرض' in det.get('designation', '') or any('1/2000' in t['plain'] or '1/2500' in t['plain'] or '1/4000' in t['plain'] for t in texts)),
        "old_numbered": (any('جزء' in t['plain'] and str(t['color']) in ('5', '5.0') for t in texts) or
                         bool(any('التحقيق' in t['plain'] or 'الرقم' in t['plain'] for t in texts)) or
                         bool(det.get('old_marks')) or bool(re.search(r'التحقيق الجزئي|الرقم \d+ من التحقيق', wt))),
        "old_unnumbered": ('بدون ترقيم' in wt or ('عرش' in wt and 'المخطط القديم' in wt) or ('المخطط القديم' in wt and 'ضمن القطعة' not in wt and 'دون ترقيم' in wt)),
        "old_matching": ('حدود المخطط القديم' in legend_blob or 'حدود المخطط القديم' in alltxt or 'المخطط القديم لدوار' in wt and 'على الرفع' in wt),
        "no_red_survey": not (bool(any(('حدود' in x['text'] and 'مسح' in x['text']) for x in legend) and len(red) >= 1)),
        "has_red_polylines": len(red) >= 1,
        "hatch_angle": any('ANGLE' == h.get('pattern') for h in hatches),
    }
    model = {
        "id": cid, "source_dwg": c['source_dwg'], "source_docx": c['source_docx'],
        "plan_path": c['plan'], "report_path": c['report'],
        "export_png": f"exports/{cid}.png", "export_pdf": f"exports/{cid}.pdf",
        "category": c['category'], "description": c['description'],
        "sheet_window": win,
        "traits": traits,
        "sheet": {
            "entity_count": len(ents),
            "layers": layers,
            "line_widths": widths,
            "red_polylines": {"count": len(red), "widths": red_widths,
                               "samples": [{"area": e.get('area'), "width": e.get('constwidth'), "bb": e.get('bb')} for e in red[:6]]},
            "green_parcels": parcel,
            "text_styles": styles,
            "text_heights": sorted(set(t['height'] for t in texts if t['height'] is not None)),
            "text_colors": sorted(set(str(t['color']) for t in texts)),
            "hatch_styles": hatch_styles,
            "hatches": hatches,
            "rasters": rasters,
            "cartouche": cart,
            "table_texts": table_texts,
            "legend": legend,
            "context_terms": context_terms,
            "texts": texts,
        },
        "word": {
            "paragraph_count": len(wd.get('paragraphs', [])),
            "tables": len(wd.get('tables', [])),
            "sections": wd.get('sections'),
            "boundary_lines": det.get('boundary_lines', []),
            "legal_lines": det.get('legal_lines', []),
            "designation": det.get('designation', ''),
            "old_marks": det.get('old_marks', []),
            "group_bullets": det.get('group_bullets', []),
            "has_docs_heading": det.get('has_docs_heading', False),
        }
    }
    out = B / 'json' / (cid + '_model.json')
    json.dump(model, open(out, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    c['traits'] = traits
    c['export_png'] = f"exports/{cid}.png"
    c['model_json'] = f"json/{cid}_model.json"
    c['word_json'] = f"json/{cid}_word.json"
    c['dwg_json'] = f"json/{cid}_dwg.json"
    print(cid, 'ents', len(ents), 'texts', len(texts), 'traits', {k: v for k, v in traits.items() if v})

json.dump(idx, open(B / 'INDEX.json', 'w', encoding='utf-8'), ensure_ascii=False, indent=2)
print('index written', len(idx))

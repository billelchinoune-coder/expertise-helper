# -*- coding: utf-8 -*-
"""Export generated PV.dwg to PNG and check Word/plan consistency + red-line visual data."""
import sys, os, json, re, subprocess
from pathlib import Path
sys.path.insert(0, r"C:/Users/Bill/Desktop/_expertise_app/benchmarks/tools")
from plot_one import plot

B = Path(r"C:/Users/Bill/Desktop/_expertise_app/benchmarks")
SHEET = [2749.3, 1795.7, 3139.3, 2072.7]


def plain(t):
    t = t or ''
    t = re.sub(r'\\[A-Za-z][^;]*;', '', t)
    t = re.sub(r'\\[A-Za-z0-9|\.\-;,]+;?', '', t)
    t = t.replace('{', '').replace('}', '').replace('\\P', ' ').replace('\n', ' ')
    return re.sub(r'\s+', ' ', t).strip()


def check(test_name, expect):
    folder = B / 'tests' / test_name
    dwg = folder / 'PV.dwg'; docx = folder / 'pv.docx'
    out = {'test': test_name, 'dwg': str(dwg), 'docx': str(docx)}
    exp_dir = B / 'tests' / 'exports'; exp_dir.mkdir(parents=True, exist_ok=True)
    import shutil
    plot_dwg = exp_dir / (test_name + '_plot.dwg')
    try:
        shutil.copy2(str(dwg), str(plot_dwg))
    except Exception:
        plot_dwg = dwg
    png = exp_dir / (test_name + '.png'); pdf = exp_dir / (test_name + '.pdf')
    ok, size, _ = plot(str(plot_dwg), str(pdf), SHEET, dpi=150)
    out['png'] = str(png) if ok else None
    # Word
    try:
        from docx import Document
        d = Document(str(docx))
        paras = [p.text.strip() for p in d.paragraphs if p.text.strip()]
        txt = "\n".join(paras)
        out['word'] = {
            'ref_line': next((p for p in paras if p.startswith('المرجع')), ''),
            'commune_line': next((p for p in paras if p.startswith('البلدية')), ''),
            'demandeur_line': next((p for p in paras if 'الطالب' in p), ''),
            'designation': next((p for p in paras if 'يتمثل العقار' in p), ''),
            'boundaries': [p for p in paras if re.match(r'^من\s+(الشمال|الجنوب|الشرق|الغرب)', p)],
            'legal': next((p for p in paras if p.startswith('الطبيعة القانونية')), '') + ' ' +
                     (paras[paras.index(next((p for p in paras if p.startswith('الطبيعة القانونية')), '')) + 1]
                      if next((p for p in paras if p.startswith('الطبيعة القانونية')), '') in paras and
                      paras.index(next((p for p in paras if p.startswith('الطبيعة القانونية')), '')) + 1 < len(paras) else ''),
            'docs_present': 'الوثائق المقدمة' in txt,
            'has_faed': 'فائض' in "\n".join(p for p in paras if re.match(r'^من\s+(الشمال|الجنوب|الشرق|الغرب)', p)),
        }
    except Exception as ex:
        out['word'] = {'error': repr(ex)}
    # DWG scan via COM
    scan_out = B / 'tests' / (test_name + '_dwg.json')
    r = subprocess.run([r"C:/Users/Bill/Desktop/_expertise_app/.venv/Scripts/python.exe",
                        str(B / 'tools' / 'scan_dwg.py'), str(plot_dwg), str(scan_out)],
                       capture_output=True, text=True, timeout=180)
    try:
        dj = json.load(open(scan_out, encoding='utf-8'))
        ents = dj['entities']
        sheet_ents = []
        for e in ents:
            b = e.get('bb') or {}
            if b.get('min') and b.get('max'):
                cx = (b['min'][0] + b['max'][0]) / 2; cy = (b['min'][1] + b['max'][1]) / 2
                if SHEET[0] - 5 <= cx <= SHEET[2] + 5 and SHEET[1] - 5 <= cy <= SHEET[3] + 5:
                    sheet_ents.append(e)
        texts = [plain(e.get('text')) for e in sheet_ents if e['type'] in ('AcDbText', 'AcDbMText')]
        red_pl = [e for e in sheet_ents if e['type'] in ('AcDbPolyline', 'AcDb2dPolyline', 'AcDbLine') and str(e.get('color')) in ('1', '1.0')]
        red_survey = [e for e in red_pl if 0.35 <= float(e.get('constwidth') or 0) <= 0.62]
        gexp = str(expect.get('group', '')).strip()
        try:
            gexp2 = '%02d' % int(re.sub(r'\D', '', gexp)) if gexp else ''
        except Exception:
            gexp2 = gexp
        red_nums = []
        for e in sheet_ents:
            if e['type'] in ('AcDbText', 'AcDbMText') and str(e.get('color')) in ('1', '1.0'):
                tx = plain(e.get('text')).strip()
                if gexp2 and (tx == gexp2 or tx == gexp or tx == str(int(gexp2))):
                    red_nums.append({'text': tx, 'pos': (e.get('insertion') or [0, 0])[:2]})
        colored = {}
        for e in sheet_ents:
            c = str(e.get('color'))
            if c in ('2', '4', '6') and e['type'] in ('AcDbPolyline', 'AcDb2dPolyline', 'AcDbLine'):
                colored[c] = colored.get(c, 0) + 1
        out['plan'] = {
            'sheet_entities': len(sheet_ents),
            'types': dj['summary']['by_type'],
            'red_polylines': len(red_pl),
            'red_survey_lines': len(red_survey),
            'red_widths': sorted(set(str(e.get('constwidth')) for e in red_pl)),
            'stray_colors_yellow_cyan_magenta': colored,
            'hatch_styles': [{'pattern': e.get('pattern'), 'scale': e.get('pattern_scale'), 'color': e.get('color')}
                             for e in sheet_ents if e['type'] == 'AcDbHatch'],
            'texts': texts,
            'has_red_survey_legend': any('مسح' in t and 'حدود' in t and 'الرفع' not in t and 'الطبوغرافي' not in t for t in texts),
            'has_site_title': any('موقع العقار' in t for t in texts),
            'has_broken_sq': any('²' in t for t in texts),
            'group_red_count': len(red_nums),
            'group_red_positions': red_nums,
        }
        out['expect'] = expect
        out['consistency'] = {
            'area_in_designation': expect.get('area', '') in (out['word'].get('designation') or ''),
            'section_in_designation': (str(expect.get('section', '')) in (out['word'].get('designation') or '')),
            'group_in_designation': (str(expect.get('group', '')) in (out['word'].get('designation') or '')),
            'four_boundaries': len(out['word'].get('boundaries', [])) == 4,
            'no_stale_faed': not out['word'].get('has_faed'),
            'no_docs_heading': not out['word'].get('docs_present'),
            'legal_filled': len((out['word'].get('legal') or '').strip()) > 40,
            'ref_year_filled': bool(re.search(r'/\s*20\d\d', out['word'].get('ref_line', ''))),
            'legend_matches_red': bool(out['plan']['has_red_survey_legend']) == (len(red_survey) > 0),
            'three_red_numbers': len(red_nums) >= 3,
        }
    except Exception as ex:
        out['plan'] = {'error': repr(ex), 'scan_out': r.stdout[-300:] + r.stderr[-300:]}
    json.dump(out, open(B / 'tests' / (test_name + '_check.json'), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print(json.dumps(out, ensure_ascii=False, indent=1)[:5000])


if __name__ == '__main__':
    exp = json.loads(sys.argv[2]) if len(sys.argv) > 2 else {}
    check(sys.argv[1], exp)

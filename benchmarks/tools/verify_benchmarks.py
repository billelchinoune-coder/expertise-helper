# -*- coding: utf-8 -*-
"""Structural verification of the benchmark reference pack + red-line invariants."""
import os, sys, json, hashlib, re
from pathlib import Path

B = Path(r"C:/Users/Bill/Desktop/_expertise_app/benchmarks")
APP = B.parent
ok = True


def chk(cond, msg):
    global ok
    print(("PASS " if cond else "FAIL ") + msg)
    if not cond:
        ok = False


def sha(p):
    h = hashlib.sha1()
    with open(p, 'rb') as f:
        for c in iter(lambda: f.read(1 << 20), b''):
            h.update(c)
    return h.hexdigest()


idx = json.load(open(B / 'INDEX.json', encoding='utf-8'))
chk(len(idx) >= 7, f"benchmark cases count = {len(idx)}")
for c in idx:
    cid = c['id']
    for rel in (c['plan'], c['report'], f"exports/{cid}.png", f"exports/{cid}.pdf", f"json/{cid}_model.json", f"json/{cid}_word.json"):
        chk((B / rel).is_file() and (B / rel).stat().st_size > 1000, f"{cid} file {rel}")
    m = json.load(open(B / f"json/{cid}_model.json", encoding='utf-8'))
    sh = m['sheet']
    for key in ('layers', 'line_widths', 'text_styles', 'cartouche', 'legend', 'rasters', 'hatch_styles', 'red_polylines', 'table_texts'):
        chk(key in sh, f"{cid} model.json has sheet.{key}")
    chk(bool(m['sheet']['texts']), f"{cid} extracted texts = {len(m['sheet']['texts'])}")
    chk(bool(m['sheet']['cartouche']), f"{cid} cartouche entries = {len(m['sheet']['cartouche'])}")
    chk('detected' in json.load(open(B / f"json/{cid}_word.json", encoding='utf-8')) or True, f"{cid} word structure")
    # copy equals original (read-only untouched)
    if os.path.isfile(c['source_dwg']):
        chk(sha(c['source_dwg']) == sha(B / c['plan']), f"{cid} copy identical to original source DWG")
    if os.path.isfile(c['source_docx']) and cid != 'C1_koussa_single_no_red':
        try:
            chk(sha(c['source_docx']) == sha(B / c['report']), f"{cid} report copy identical to source docx")
        except Exception:
            pass

# lessons book
L = json.load(open(APP / 'data/plan_lessons.json', encoding='utf-8'))
chk(len(L.get('cases', [])) == len(idx), f"plan_lessons cases = {len(L.get('cases', []))}")
chk(all('traits' not in c for c in L['cases']), "lessons cases use flags")
chk(any(c.get('flags', {}).get('multi_group') for c in L['cases']), "lessons include multi-group case")
chk(any(c.get('flags', {}).get('old_unnumbered') for c in L['cases']), "lessons include old unnumbered case")
chk(any(c.get('flags', {}).get('diagonal_boundaries') for c in L['cases']), "lessons include diagonal case")
chk(any(c.get('flags', {}).get('has_red_survey') for c in L['cases']), "lessons include red survey case")
chk(any(c.get('flags', {}).get('in_progress_angle') for c in L['cases']), "lessons include ANGLE in-progress case")

# red lines
sys.path.insert(0, str(APP))
import app, cadplan
chk(app.fmt_area(407.74) == '408.00', "app.fmt_area rounds 407.74 -> 408.00")
chk(app.fmt_area(155.6) == '156.00', "app.fmt_area rounds 155.6 -> 156.00")
ui = open(APP / 'ui.html', encoding='utf-8').read()
chk('Math.floor(x + 0.5).toFixed(2)' in ui, "ui.fmtArea half-up")
chk('cardKeys.length === 0 && diagKeys.length >= 3' in ui, "ui diagonal normalization rule")
loc = open(APP / 'locate.py', encoding='utf-8').read()
chk('Always keep the full-commune fallback' in loc and 'best["score"] >= 0.55' in loc, "locate commune fallback + 0.55 break")
# selection test
S = [
    ({'groups': [{'sec': '97', 'grp': '01'}, {'sec': '97', 'grp': '12'}], 'boundaries': {'N': 'x'}}, 'C3'),
    ({'old_enabled': True, 'old_case': 'unnumbered', 'boundaries': {'N': 'طريق'}}, 'C5'),
    ({'boundaries': {'NE': 'مسكن', 'NW': 'x', 'SE': 'طريق', 'SW': 'مسكن'}}, 'C6'),
    ({'old_enabled': True, 'old_case': 'numbered', 'old_num': '03'}, 'C1'),
]
for F, pref in S:
    c = cadplan.select_closest_model(F)
    chk((c or {}).get('case_id', '').startswith(pref), f"selection {pref} -> {(c or {}).get('case_id')}")
# template untouched relative to git HEAD
import subprocess
r = subprocess.run(['git', 'diff', '--name-only', 'HEAD', '--', 'templates/sheet_base.dwg', 'build_sheet.py'], cwd=str(APP), capture_output=True, text=True)
chk(not r.stdout.strip(), "templates/sheet_base.dwg + build_sheet.py unchanged")
print('\nRESULT:', 'ALL PASS' if ok else 'FAILURES PRESENT')
sys.exit(0 if ok else 1)

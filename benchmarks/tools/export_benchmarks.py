# -*- coding: utf-8 -*-
import json, os, subprocess, time
from pathlib import Path
import fitz

B = Path(r"C:/Users/Bill/Desktop/_expertise_app/benchmarks")
scan = Path(r"C:/Users/Bill/AppData/Local/hermes/cache/scratch/bm_scan")
m = {
    'C1_koussa_single_no_red': 'koussa',
    'C2_harrag_red_survey': 'harrag',
    'C3_haddad_multi_group': 'haddad',
    'C4_mellizi_old_numbered_rural': 'mellizi',
    'C5_gomri_old_unnumbered': 'gomri',
    'C6_hechaichi_diagonal': 'hechaichi',
    'C7_beyahia_wadi_angle': 'beyahia',
    'C8_benadja_single_clean': 'benadja',
}
ACC = r"C:/Program Files/Autodesk/AutoCAD 2013/accoreconsole.exe"
wins = {}
for cid, nm in m.items():
    d = json.load(open(scan / (nm + '.json'), encoding='utf-8'))
    frames = []
    for e in d['entities']:
        if e['type'] in ('AcDbPolyline', 'AcDbLine') and e.get('bb'):
            b = e['bb']
            w = b['max'][0] - b['min'][0]
            h = b['max'][1] - b['min'][1]
            if 385 <= w <= 395 and 272 <= h <= 282:
                frames.append(b)
    uniq = []
    for b in frames:
        if all(abs(b['min'][0] - u['min'][0]) > 0.5 or abs(b['min'][1] - u['min'][1]) > 0.5 for u in uniq):
            uniq.append(b)
    if cid.startswith('C4'):
        blues = [t for t in d['texts'] if str(t.get('color')) == '5' and t.get('insertion')]
        best = max(uniq, key=lambda b: sum(1 for t in blues if b['min'][0] <= t['insertion'][0] <= b['max'][0] and b['min'][1] <= t['insertion'][1] <= b['max'][1]))
        win = [best['min'][0], best['min'][1], best['max'][0], best['max'][1]]
    elif uniq:
        win = [uniq[0]['min'][0], uniq[0]['min'][1], uniq[0]['max'][0], uniq[0]['max'][1]]
    else:
        win = [360.0, 1750.0, 1720.0, 2260.0]
    wins[cid] = win
    print(cid, 'frames', len(uniq), 'win', win)

(B / 'exports').mkdir(parents=True, exist_ok=True)
json.dump(wins, open(B / 'exports' / '_windows.json', 'w'), indent=1)
for cid, win in wins.items():
    pdf = (B / 'exports' / (cid + '.pdf')).as_posix()
    if os.path.exists(pdf):
        os.remove(pdf)
    scr = (B / 'exports' / ('_plot_' + cid + '.scr')).as_posix()
    txt = (
        '_.-PLOT\n_Y\nModel\nDWG To PDF.pc3\nISO full bleed A3 (420.00 x 297.00 mm)\n'
        '_M\n_L\n_N\n_W\n' + f'{win[0]},{win[1]}\n{win[2]},{win[3]}\n' +
        '_F\n_C\n_Y\nmonochrome.ctb\n_Y\n_N\n' + pdf + '\n_N\n_Y\n'
    )
    open(scr, 'w').write(txt)
    dwg = (B / 'models' / cid / 'plan.dwg').as_posix()
    r = subprocess.run([ACC, '/i', dwg, '/s', scr, '/l', 'en-US'], capture_output=True, text=True, timeout=150)
    ok = os.path.exists(pdf) and os.path.getsize(pdf) > 20000
    print('PLOT', cid, ok, os.path.getsize(pdf) if os.path.exists(pdf) else None)
    if ok:
        doc = fitz.open(pdf)
        pix = doc[0].get_pixmap(dpi=150)
        png = (B / 'exports' / (cid + '.png')).as_posix()
        pix.save(png)
        doc.close()
        print('  PNG', pix.width, pix.height)

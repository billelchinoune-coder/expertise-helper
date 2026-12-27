# -*- coding: utf-8 -*-
import sys, os, subprocess
from pathlib import Path
import fitz

ACC = r"C:/Program Files/Autodesk/AutoCAD 2013/accoreconsole.exe"


def plot(dwg, pdf, win, dpi=150):
    dwg = Path(dwg).as_posix(); pdf = Path(pdf).as_posix()
    scr = str(Path(pdf).with_suffix('.scr'))
    txt = ('_.-PLOT\n_Y\nModel\nDWG To PDF.pc3\nISO full bleed A3 (420.00 x 297.00 mm)\n'
           '_M\n_L\n_N\n_W\n' + f'{win[0]},{win[1]}\n{win[2]},{win[3]}\n' +
           '_F\n_C\n_Y\nmonochrome.ctb\n_Y\n_N\n' + pdf + '\n_N\n_Y\n')
    open(scr, 'w').write(txt)
    if os.path.exists(pdf):
        os.remove(pdf)
    subprocess.run([ACC, '/i', dwg, '/s', scr, '/l', 'en-US'], capture_output=True, timeout=150)
    ok = os.path.exists(pdf) and os.path.getsize(pdf) > 20000
    png = pdf[:-4] + '.png'
    if ok:
        d = fitz.open(pdf); pix = d[0].get_pixmap(dpi=dpi); pix.save(png); d.close()
    return ok, (os.path.getsize(pdf) if os.path.exists(pdf) else 0), png


if __name__ == '__main__':
    dwg, pdf = sys.argv[1], sys.argv[2]
    win = [float(x) for x in sys.argv[3:7]]
    print(plot(dwg, pdf, win))

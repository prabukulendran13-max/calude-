"""Check CellKart.xlsm by running its VBA in headless LibreOffice.

    python3 lo_check.py test BOOK.xlsm OUTDIR [mode] [seconds] [shots]
        Runs CK_SelfTest (mode 0: clean race on autopilot, 1: tries every cheat),
        prints its summary and writes each rendered frame to OUTDIR as PNG
        (raw colours and the palette colours the cells really show).
    python3 lo_check.py palette BOOK.xlsm [n]
        Runs a race, then fits an n-colour palette (default 200) to the frames it
        drew and writes palette.json next to this script.
    python3 lo_check.py title BOOK.xlsm
        Renders the title frame and writes title_frame.json next to this script.

LibreOffice is only a stand-in for Excel here: it runs the same VBA source, so
it catches compile errors and logic bugs, but not Excel-only behaviour.
"""
import json
import os
import subprocess
import sys
import time

import uno
from com.sun.star.beans import PropertyValue

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import build_xlsm as B  # noqa: E402

GW, GH = B.GW, B.GH


def pv(n, v):
    p = PropertyValue()
    p.Name, p.Value = n, v
    return p


class Office:
    def __init__(self, port=2099):
        prof = os.path.join(os.environ.get('TMPDIR', '/tmp'), 'cellkart-lo-profile')
        self.proc = subprocess.Popen(
            ['soffice', '--headless', '--invisible', '--norestore', '--nologo',
             '-env:UserInstallation=file://' + prof,
             '--accept=socket,host=127.0.0.1,port=%d;urp;' % port],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        local = uno.getComponentContext()
        resolver = local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver', local)
        for _ in range(80):
            try:
                ctx = resolver.resolve('uno:socket,host=127.0.0.1,port=%d;urp;StarOffice.ComponentContext' % port)
                break
            except Exception:
                time.sleep(0.5)
        else:
            raise SystemExit('LibreOffice did not start')
        self.desktop = ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop', ctx)

    def open(self, path):
        url = uno.systemPathToFileUrl(os.path.abspath(path))
        return self.desktop.loadComponentFromURL(url, '_blank', 0, (pv('Hidden', True), pv('MacroExecutionMode', 4)))

    def close(self):
        try:
            self.desktop.terminate()
        except Exception:
            pass
        self.proc.wait(timeout=30)


def call(doc, func, *args):
    s = doc.getScriptProvider().getScript(
        'vnd.sun.star.script:VBAProject.CellKart.%s?language=Basic&location=document' % func)
    return s.invoke(tuple(args), (), ())[0]


def block(doc, sheet, row0, rows, col0=0, cols=GW):
    sh = doc.Sheets.getByName(sheet)
    return sh.getCellRangeByPosition(col0, row0, col0 + cols - 1, row0 + rows - 1).getDataArray()


def to_rgb(n):
    n = int(n)
    return (n & 255, n >> 8 & 255, n >> 16 & 255)


def palette_of(doc):
    n = int(block(doc, 'Data', 0, 1, 0, 1)[0][0])
    return [to_rgb(v) for v in block(doc, 'Data', 1, 1, 0, n)[0]]


def save_png(pixels, path, scale=6):
    from PIL import Image
    im = Image.new('RGB', (GW, GH))
    im.putdata(pixels)
    im.resize((GW * scale, GH * scale), Image.NEAREST).save(path)


def run_test(doc, mode, seconds, shots):
    t0 = time.time()
    r = call(doc, 'CK_SelfTest', mode, float(seconds), shots)
    return r, time.time() - t0


def frames(doc, shots):
    out = []
    for k in range(shots):
        rgb = [to_rgb(v) for row in block(doc, 'Data', 2000 + k * GH, GH) for v in row]
        idx = [int(v) for row in block(doc, 'Data', 6000 + k * GH, GH) for v in row]
        out.append((rgb, idx))
    return out


def cmd_test(book, outdir, mode=0, seconds=60, shots=6):
    os.makedirs(outdir, exist_ok=True)
    o = Office()
    try:
        doc = o.open(book)
        r, dt = run_test(doc, int(mode), float(seconds), int(shots))
        print(r, '(%.1fs in LibreOffice)' % dt)
        if not str(r).startswith('ok'):
            raise SystemExit(1)
        pal = palette_of(doc)
        n = int(str(r).split('shots=')[1].split()[0])
        for k, (rgb, idx) in enumerate(frames(doc, n)):
            save_png(rgb, os.path.join(outdir, 'm%s_%02d_raw.png' % (mode, k)))
            save_png([pal[i - 1] for i in idx], os.path.join(outdir, 'm%s_%02d_cells.png' % (mode, k)))
        print_table(doc)
        res = block(doc, 'Results', 0, 22, 0, 4)
        print('results:')
        for row in res:
            if any(str(v).strip() for v in row):
                print('   ', ' | '.join(str(v) for v in row))
        doc.close(True)
    finally:
        o.close()


def print_table(doc):
    sh = doc.Sheets.getByName('Race')
    msg = sh.getCellByPosition(B.COL0 + B.BC['MSG'] - 1, B.BTNROW - 1).getString()
    print('message:', msg, '| FROZEN =', sh.getCellByPosition(B.FLAGCOL - 1, B.FLAGROW - 1).getValue())
    print('table:')
    for r in range(B.TROW, B.TROW + 11):
        row = sh.getRows().getByIndex(r - 1)
        cells = [sh.getCellByPosition(B.TC[n] - 1, r - 1).getString() for n, _, _ in B.TCOLS]
        if any(cells):
            print('    %s%s' % ('(hidden) ' if not row.IsVisible else '', ' | '.join(cells)))


def cmd_palette(book, n=B.NPAL):
    o = Office()
    samples = []
    try:
        for mode, secs, shots in ((0, 200, 60), (1, 120, 30)):
            doc = o.open(book)
            r, dt = run_test(doc, mode, secs, shots)
            print(r, '(%.1fs)' % dt)
            got = int(str(r).split('shots=')[1].split()[0])
            for rgb, _ in frames(doc, got):
                samples += rgb
            doc.close(True)
    finally:
        o.close()
    samples = [B.q12(c) for c in samples]
    forced = B.forced_colours()
    import numpy as np
    from PIL import Image
    meta = json.load(open(os.path.join(B.ART, 'atlas.json')))
    atlas = Image.open(os.path.join(B.ART, 'atlas.png')).convert('RGBA')
    for name, m in meta.items():               # frozen karts are tinted towards ice
        if name.startswith('kart_') and name.endswith('_0'):
            a = np.array(atlas.crop((m['x'], m['y'], m['x'] + m['w'], m['y'] + m['h'])))
            for p in a[a[..., 3] > 0][:, :3][::3]:
                samples.append(B.q12(B.mix(tuple(int(v) for v in p), B.C['ICE'], .55)))
    pal = B.fit_palette(samples, forced, int(n))
    json.dump([list(c) for c in pal], open(os.path.join(HERE, 'palette.json'), 'w'))
    print('palette.json:', len(pal), 'colours from', len(samples), 'pixels')


def cmd_title(book):
    o = Office()
    try:
        doc = o.open(book)
        r = call(doc, 'CK_TitleFrame')
        print('title:', r)
        idx = [int(v) for row in block(doc, 'Race', B.ROW0 - 1, GH, B.COL0 - 1) for v in row]
        assert min(idx) >= 1, 'title frame not drawn'
        json.dump(idx, open(os.path.join(HERE, 'title_frame.json'), 'w'))
        pal = palette_of(doc)
        save_png([pal[i - 1] for i in idx], os.path.join(HERE, 'title_frame.png'))
        print('title_frame.json written')
        doc.close(True)
    finally:
        o.close()


if __name__ == '__main__':
    cmd, args = sys.argv[1], sys.argv[2:]
    dict(test=cmd_test, palette=cmd_palette, title=cmd_title)[cmd](*args)

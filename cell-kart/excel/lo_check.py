"""Check CellKart.xlsm by running its VBA in headless LibreOffice.

    python3 lo_check.py test BOOK.xlsm OUTDIR [mode] [seconds] [shots]
        Runs CK_SelfTest (mode 0: clean race on autopilot, 1: tries every cheat),
        prints its summary and writes each rendered frame to OUTDIR as PNG
        (raw colours and the palette colours the cells really show).
    python3 lo_check.py palette BOOK.xlsm [n]
        Runs a race, then fits an n-colour palette (default 128) to the frames it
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
        panel = block(doc, 'Race', B.PR['RACE'] - 1, 46, B.PC0 - 1, 4)
        print('panel:')
        for row in panel[::2]:
            if any(str(v).strip() for v in row):
                print('   ', ' | '.join(str(v) for v in row))
        res = block(doc, 'Results', 0, 22, 0, 4)
        print('results:')
        for row in res:
            if any(str(v).strip() for v in row):
                print('   ', ' | '.join(str(v) for v in row))
        doc.close(True)
    finally:
        o.close()


def lab(rgb):
    import numpy as np
    c = np.asarray(rgb, dtype=float) / 255
    c = np.where(c > 0.04045, ((c + 0.055) / 1.055) ** 2.4, c / 12.92)
    M = np.array([[0.4124, 0.3576, 0.1805], [0.2126, 0.7152, 0.0722], [0.0193, 0.1192, 0.9505]])
    xyz = c @ M.T / np.array([0.9505, 1.0, 1.089])
    f = np.where(xyz > 0.008856, np.cbrt(xyz), 7.787 * xyz + 16 / 116)
    return np.stack([116 * f[:, 1] - 16, 500 * (f[:, 0] - f[:, 1]), 200 * (f[:, 1] - f[:, 2])], 1)


def fit_palette(samples, forced, n):
    """Weighted k-means in Lab space; forced colours are kept as they are."""
    import numpy as np
    from collections import Counter
    cnt = Counter(samples)
    fset = set(forced)
    cols = [c for c in cnt if c not in fset]
    w = np.array([cnt[c] for c in cols], float) ** 0.75
    X = lab(cols)
    F = lab(forced)
    k = n - len(forced)
    rng = np.random.default_rng(1)
    idx = [int(np.argmax(w))]
    d = ((X - X[idx[0]]) ** 2).sum(1)
    d = np.minimum(d, ((X[:, None, :] - F[None]) ** 2).sum(2).min(1))
    while len(idx) < k:
        p = d * w
        i = int(rng.choice(len(cols), p=p / p.sum()))
        idx.append(i)
        d = np.minimum(d, ((X - X[i]) ** 2).sum(1))
    Cn = X[idx].copy()
    for _ in range(40):
        A = np.concatenate([Cn, F])
        lbl = ((X[:, None, :] - A[None]) ** 2).sum(2).argmin(1)
        for j in range(k):
            m = lbl == j
            if m.any():
                Cn[j] = (X[m] * w[m, None]).sum(0) / w[m].sum()
    # map each free centre to the most-used real colour in its cluster (keeps colours exact)
    A = np.concatenate([Cn, F])
    lbl = ((X[:, None, :] - A[None]) ** 2).sum(2).argmin(1)
    out = []
    for j in range(k):
        m = np.where(lbl == j)[0]
        if len(m):
            best = m[np.argmin(((X[m] - Cn[j]) ** 2).sum(1) - 1e-3 * w[m])]
            out.append(cols[best])
    out += list(forced)
    # order by how often each colour is used, so the busiest rules come first
    allc = list(cnt)
    A = lab(out)
    lbl = ((lab(allc)[:, None, :] - A[None]) ** 2).sum(2).argmin(1)
    use = Counter()
    for c, j in zip(allc, lbl):
        use[j] += cnt[c]
    order = sorted(range(len(out)), key=lambda j: -use[j])
    return [out[j] for j in order]


def cmd_palette(book, n=128):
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
    forced = B.sprite_colours()
    for k in range(6):                       # frozen karts are tinted towards ice
        for S in B.SPRITES[k * 3:k * 3 + 1]:
            for c in set(p for p in S['px'] if p):
                samples += [B.mix(c, B.C['ICE'], .55)] * 3
    pal = fit_palette(samples, forced, int(n))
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

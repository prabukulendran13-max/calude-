"""Build CellKart.xlsm: an original kart racer that runs in Excel cells.

The workbook is made with openpyxl; the VBA project is written from scratch by
vba_project.py. Every pixel of the 160 x 90 track view is a cell holding a
palette number, and one conditional-formatting rule per palette colour paints
it. Under the view sits the race table (pos, racer, lap, speed, item), which
the game reads back: speed is a cell.

    python3 build_xlsm.py                  # writes ../CellKart.xlsm

Inputs: art/atlas.png + art/atlas.json + art/sky.png (make_art.py), and, when
present, palette.json and title_frame.json (lo_check.py, which runs the
game's VBA in LibreOffice and fits the palette to frames it really drew).
"""
import json
import math
import os
import sys
import zipfile

import numpy as np
from PIL import Image, ImageDraw
from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

HERE = os.path.dirname(os.path.abspath(__file__))
ART = os.path.join(HERE, 'art')
sys.path.insert(0, HERE)
from vba_project import build_vba_project  # noqa: E402

# ---------------------------------------------------------------- layout
GW, GH, HORY = 160, 90, 34
BTNROW, ROW0, COL0 = 2, 4, 2                 # buttons on row 2; grid B4:FE93
TROW = ROW0 + GH + 1                         # table header row (95)
TCOLS = [('pos', 13, 'center'), ('racer', 43, 'left'), ('lap', 20, 'center'), ('speed', 30, 'right'),
         ('item', 54, 'left')]               # widths in grid columns (5 px each)
TC = {}
_c = COL0
for _n, _w, _a in TCOLS:
    TC[_n] = _c
    _c += _w
BC = dict(START=0, ITEM=30, UNDO=46, LAPS=62, LAPSIN=72, MSG=77)
FLAGROW, FLAGCOL = TROW, COL0 + GW + 2
RES = dict(TITLE=1, HEAD=3, TABLE=4, CHEAD=11, CHEATS=12, TOTAL=17, BEST=19, BTN=22)
RACE_SHEET, RESULTS_SHEET, HOW_SHEET, DATA_SHEET = 'Race', 'Results', 'How to play', 'Data'
NAMES = ['You', 'Pivot', 'Macro', 'Vlook', 'Sumi', 'Hex']
WHO = ['you', 'pivot', 'macro', 'vlook', 'sumi', 'hex']
NPAL = 200
B64 = '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz+/'

# world scale: world units per sprite pixel (the player is drawn 1:1 at depth 1429)
AIK, ITK, COINK, SEEKK = 19.8, 29.8, 16.0, 18.0
SIGNK, ARCHK, GANTRYK, ROCKK, CUBEK = 24.0, 21.7, 19.5, 19.8, 22.3


# ---------------------------------------------------------------- colours
def hx(h):
    n = int(h[1:], 16)
    return (n >> 16 & 255, n >> 8 & 255, n & 255)


def mix(a, b, t):
    return tuple(int(a[i] + (b[i] - a[i]) * t) for i in range(3))


def bgr(c):
    return c[0] | c[1] << 8 | c[2] << 16


def tohex(c):
    return '%02X%02X%02X' % tuple(c)


C = {k: hx(v) for k, v in dict(
    HAZE='#5a2a86', GRID='#1a1037', EDGE='#ffc8ff', RAIL='#d4ffff', RAILGLOW='#16405c', POST='#7c68d8',
    PADA='#ff9620', PADB='#fff078', CHK='#191428', WHITE='#ffffff', BLACK='#000000', ICE='#bfeaff',
    OUTLINE='#100c26', SPEEDLINE='#5a5a70',
    K0='#2fd36b', K1='#ff8a1f', K2='#9b5cff', K3='#18c8ff', K4='#ff4f9a', K5='#ffd21f').items()}
KART_HEX = ['2FD36B', 'FF8A1F', '9B5CFF', '18C8FF', 'FF4F9A', 'D4A800']

SCALES = [  # one colour scale per section of the Causeway, like conditional formatting
    ((40, 215, 120), (255, 228, 80), (255, 70, 110)),
    ((60, 80, 255), (40, 215, 255), (255, 60, 190)),
    ((140, 70, 255), (255, 70, 200), (255, 165, 50)),
    ((20, 195, 255), (50, 230, 140), (255, 225, 70)),
]


# ---------------------------------------------------------------- deterministic random (mulberry32)
class Rng:
    def __init__(self, seed):
        self.s = seed & 0xFFFFFFFF

    def __call__(self):
        M = 0xFFFFFFFF
        self.s = (self.s + 0x6D2B79F5) & M
        s = self.s
        t = ((s ^ (s >> 15)) * (1 | s)) & M
        t = ((t + (((t ^ (t >> 7)) * (61 | t)) & M)) & M) ^ t
        return ((t ^ (t >> 14)) & M) / 4294967296


# ---------------------------------------------------------------- sprites
def sprite_order():
    o = ['player%d' % i for i in range(7)]
    o += ['kart_%s_%d_%d' % (w, v, m) for w in WHO[1:] for v in range(4) for m in range(3)]
    o += ['item_0_0', 'item_0_1', 'item_1_0', 'item_1_1', 'cube_0', 'cube_1',
          'rock0_0', 'rock0_1', 'rock1_0', 'rock1_1']
    o += ['sign%d' % i for i in range(6)] + ['arch_pink', 'arch_cyan', 'gantry']
    o += ['seeker', 'seekglow', 'itemglow', 'flame0', 'flame1', 'boost0', 'boost1', 'spark', 'frost', 'coin0', 'coin1']
    o += ['place%d' % i for i in range(1, 7)]
    o += ['d_%s' % c for c in '0123456789'] + ['d_sl', 'd_co', 'd_dt', 'd_x']
    o += ['m_%s' % c for c in '0123456789'] + ['m_sl']
    o += ['i_coin', 'i_flag', 'i_frame', 'i_seeker', 'i_boost']
    return o


def load_sprites(track_map):
    meta = json.load(open(os.path.join(ART, 'atlas.json')))
    atlas = Image.open(os.path.join(ART, 'atlas.png')).convert('RGBA')
    order = sprite_order()
    order += sorted(k for k in meta if k.startswith('w_'))
    sprites = []
    for n in order:
        m = meta[n]
        img = atlas.crop((m['x'], m['y'], m['x'] + m['w'], m['y'] + m['h']))
        ex = m.get('ex', [[0, 0], [0, 0]])
        sprites.append(dict(name=n, img=img, ax=m['ax'], ay=m['ay'], mode=m['mode'], ex=ex))
    sprites.append(dict(name='map', img=track_map, ax=0, ay=0, mode=0, ex=[[0, 0], [0, 0]]))
    return sprites


def enc_px(img, additive=False):
    a = np.array(img.convert('RGBA')).astype(int)
    v = (np.minimum(15, (a[..., 0] + 8) >> 4) << 8) | (np.minimum(15, (a[..., 1] + 8) >> 4) << 4) | \
        np.minimum(15, (a[..., 2] + 8) >> 4)
    if not additive:
        v = np.where(v == 0, 1, v)
    v = np.where(a[..., 3] == 0, 0, v).ravel()
    return ''.join(B64[x >> 6] + B64[x & 63] for x in v)


def sprite_ids(sprites):
    ids = {}
    for i, s in enumerate(sprites):
        ids[s['name']] = i
    return ids


# ---------------------------------------------------------------- track
SEG = 200


def build_track():
    rnd = Rng(20261205)
    segs, boxes, coins = [], [], []
    state = dict(sect=0)

    def last_y():
        return segs[-1]['y2'] if segs else 0

    def e_in(a, b, t):
        return a + (b - a) * t * t

    def e_io(a, b, t):
        return a + (b - a) * (-math.cos(t * math.pi) / 2 + .5)

    def road(enter, hold, leave, curve, hill, rails=(1, 1), sect=None):
        if sect is not None:
            state['sect'] = sect
        y0 = last_y()
        y1 = y0 + (hill or 0) * SEG
        tot = enter + hold + leave
        n = [0]

        def add(c):
            segs.append(dict(i=len(segs), curve=c, y1=last_y(), y2=e_io(y0, y1, (n[0] + 1) / tot),
                             rl=rails[0], rr=rails[1], flag=0, sect=state['sect'], spr=[], over=None))
            n[0] += 1
        for i in range(enter):
            add(e_in(0, curve, i / enter))
        for i in range(hold):
            add(curve)
        for i in range(leave):
            add(e_io(curve, 0, i / leave))

    def box_row():
        i = len(segs)
        for x in (-.45, -.15, .15, .45):
            boxes.append((i * SEG + SEG / 2, x))

    def coin_line(x, n=5, gap=2):
        i = len(segs)
        for k in range(n):
            coins.append(((i + k * gap) * SEG + SEG / 2, x))

    def pads(n=4):
        for s in segs[-n:]:
            s['flag'] = 2

    road(0, 34, 0, 0, 0, sect=0); box_row(); road(0, 16, 0, 0, 0)
    road(15, 40, 15, 2, 0); coin_line(.3)
    road(20, 30, 20, 0, 30)
    road(20, 40, 20, -2, -30); pads(6)
    road(10, 30, 10, 0, 0, sect=1); coin_line(-.3)
    road(20, 40, 20, 4, 0, rails=(0, 1))
    road(20, 30, 20, -2, 15, rails=(1, 0))
    road(15, 25, 15, 3, -15)
    road(10, 20, 0, 0, 0, rails=(0, 0), sect=2); box_row(); road(0, 20, 10, 0, 0, rails=(0, 0)); coin_line(0, 6)
    road(20, 30, 20, 0, 22, rails=(0, 0))
    road(20, 30, 20, 0, -22, rails=(0, 0))
    road(20, 60, 20, 3, 0, sect=3); coin_line(.35)
    road(20, 50, 20, 4, 0, rails=(0, 1))
    road(15, 30, 15, -2, 20)
    road(15, 30, 15, 2, -20, sect=0)
    road(10, 25, 0, 0, 0); box_row(); road(0, 20, 10, 0, 0); pads(5)
    road(10, 40, 10, 0, -last_y() / SEG)
    segs[0]['flag'] = segs[1]['flag'] = 1
    N = len(segs)

    # cell colours: a heat map per section, one row of six cells per two segments
    for s in segs:
        lo, mid, hi = SCALES[s['sect']]
        row = s['i'] // 2
        cols = []
        for k in range(6):
            v = .5 + .33 * math.sin(row * .09 + k * .85 + s['sect'] * 1.7) + .17 * math.sin(row * .37 + k * 2.3)
            v = min(1, max(0, v + (rnd() - .5) * .18))
            c = mix(lo, mid, v * 2) if v < .5 else mix(mid, hi, (v - .5) * 2)
            if row % 2:
                c = mix(c, (0, 0, 0), .16)
            cols.append(c)
        s['cols'] = cols

    # scenery: neon signs on posts, floating rocks and cubes, arches overhead
    for s in segs:
        i = s['i']
        if i < 6 or any(abs(b[0] / SEG - i) < 3 for b in boxes):
            continue
        if i % 37 == 0:
            side = -1 if rnd() < .5 else 1
            s['spr'].append(('sign%d' % int(rnd() * 6), side * (1.5 + rnd() * .4), SIGNK, 0))
        elif i % 5 == 0 and rnd() < .8:
            side = -1 if rnd() < .5 else 1
            r = rnd()
            name = 'cube_0' if r < .4 else 'rock0_0' if r < .7 else 'rock1_0'
            k = (CUBEK if name == 'cube_0' else ROCKK) * (1.2 + rnd() * 3.2)
            s['spr'].append((name, side * (2.3 + rnd() * 4.5), k, (rnd() - .55) * 1800))
    for i in range(N):
        segs[i]['spr'] = segs[i]['spr'][:2]
    segs[3]['over'] = ('gantry', GANTRYK)
    for i, d in enumerate(range(140, N - 60, 170)):
        if not any(abs(b[0] / SEG - d) < 6 for b in boxes):
            segs[d]['over'] = ('arch_pink' if i % 2 else 'arch_cyan', ARCHK)

    # the map: integrate the curves, close the loop, fit it in a box
    total = sum(s['curve'] for s in segs)
    h, x, y = 0.0, 0.0, 0.0
    pts = []
    for s in segs:
        pts.append((x, y))
        h += s['curve'] * 2 * math.pi / total
        x += math.sin(h)
        y -= math.cos(h)
    pts = np.array(pts)
    drift = np.array([x, y]) - pts[0]
    pts = pts - np.outer(np.arange(N) / N, drift)
    MW, MH = 34, 30
    lo_, hi_ = pts.min(0), pts.max(0)
    sc = min((MW - 5) / (hi_[0] - lo_[0]), (MH - 5) / (hi_[1] - lo_[1]))
    off = (np.array([MW, MH]) - (hi_ - lo_) * sc) / 2
    mp = (pts - lo_) * sc + off
    for s, (mx, my) in zip(segs, mp):
        s['map'] = (int(round(mx)), int(round(my)))
    ss = 4
    img = Image.new('RGBA', (MW * ss, MH * ss))
    d = ImageDraw.Draw(img)
    line = [tuple(p * ss) for p in mp] + [tuple(mp[0] * ss)]
    d.line(line, fill=C['OUTLINE'] + (255,), width=int(3.4 * ss), joint='curve')
    d.line(line, fill=(235, 240, 255, 255), width=int(1.2 * ss), joint='curve')
    sx, sy = mp[0] * ss
    d.rectangle((sx - 2.5 * ss, sy - .8 * ss, sx + 2.5 * ss, sy + .8 * ss), fill=(255, 210, 40, 255))
    track_map = img.resize((MW, MH), Image.LANCZOS)
    a = np.array(track_map)
    a[..., 3] = np.where(a[..., 3] > 110, 255, 0)
    track_map = Image.fromarray(a, 'RGBA')
    return segs, boxes, coins, track_map


# ---------------------------------------------------------------- palette
def lab(rgb):
    c = np.asarray(rgb, dtype=float) / 255
    c = np.where(c > 0.04045, ((c + 0.055) / 1.055) ** 2.4, c / 12.92)
    M = np.array([[0.4124, 0.3576, 0.1805], [0.2126, 0.7152, 0.0722], [0.0193, 0.1192, 0.9505]])
    xyz = c @ M.T / np.array([0.9505, 1.0, 1.089])
    f = np.where(xyz > 0.008856, np.cbrt(xyz), 7.787 * xyz + 16 / 116)
    return np.stack([116 * f[:, 1] - 16, 500 * (f[:, 0] - f[:, 1]), 200 * (f[:, 1] - f[:, 2])], 1)


def fit_palette(samples, forced, n, seed=1):
    """Weighted k-means in Lab space; forced colours are kept as they are.
    Returns the palette ordered by use, so the busiest rules come first."""
    from collections import Counter
    cnt = Counter(samples)
    forced = list(dict.fromkeys(forced))
    fset = set(forced)
    cols = [c for c in cnt if c not in fset]
    w = np.array([cnt[c] for c in cols], float) ** 0.7
    X = lab(cols)
    F = lab(forced)
    k = n - len(forced)
    rng = np.random.default_rng(seed)
    idx = [int(np.argmax(w))]
    d = ((X - X[idx[0]]) ** 2).sum(1)
    d = np.minimum(d, ((X[:, None, :] - F[None]) ** 2).sum(2).min(1))
    while len(idx) < k:
        p = d * w
        i = int(rng.choice(len(cols), p=p / p.sum()))
        idx.append(i)
        d = np.minimum(d, ((X - X[i]) ** 2).sum(1))
    Cn = X[idx].copy()
    for _ in range(30):
        A = np.concatenate([Cn, F])
        lbl = np.concatenate([((X[j:j + 4096, None, :] - A[None]) ** 2).sum(2).argmin(1) for j in range(0, len(X), 4096)])
        for j in range(k):
            m = lbl == j
            if m.any():
                Cn[j] = (X[m] * w[m, None]).sum(0) / w[m].sum()
    A = np.concatenate([Cn, F])
    lbl = np.concatenate([((X[j:j + 4096, None, :] - A[None]) ** 2).sum(2).argmin(1) for j in range(0, len(X), 4096)])
    out = []
    for j in range(k):
        m = np.where(lbl == j)[0]
        if len(m):
            best = m[np.argmin(((X[m] - Cn[j]) ** 2).sum(1) - 1e-3 * w[m])]
            out.append(cols[best])
    out += forced
    allc = list(cnt)
    A = lab(out)
    lbl = np.concatenate([((lab(allc[j:j + 4096])[:, None, :] - A[None]) ** 2).sum(2).argmin(1)
                          for j in range(0, len(allc), 4096)])
    use = Counter()
    for c, j in zip(allc, lbl):
        use[j] += cnt[c]
    order = sorted(range(len(out)), key=lambda j: -use[j])
    return [tuple(int(v) for v in out[j]) for j in order]


def q12(c):
    return tuple(min(15, (v + 8) >> 4) * 17 for v in c)


def forced_colours():
    f = [C[k] for k in ('OUTLINE', 'WHITE', 'RAIL', 'GRID', 'EDGE', 'ICE', 'CHK', 'PADA', 'PADB')]
    f += [C['K%d' % i] for i in range(6)]
    f += [(255, 205, 40), (255, 120, 10), (110, 200, 255), (30, 100, 230), (235, 40, 60), (255, 70, 80)]
    return [q12(c) for c in f]


def provisional_palette(sprites, segs):
    samples = []
    for s in sprites:
        a = np.array(s['img'].convert('RGBA'))
        px = a[a[..., 3] > 0][:, :3]
        samples += [q12(tuple(int(v) for v in p)) for p in px]
    sky = np.array(Image.open(os.path.join(ART, 'sky.png')).convert('RGB')).reshape(-1, 3)
    samples += [q12(tuple(int(v) for v in p)) for p in sky]
    for s in segs[::3]:
        for c in s['cols']:
            for fog in (0, .2, .4, .6, .8):
                samples += [q12(mix(c, C['HAZE'], fog))] * 6
    return fit_palette(samples, forced_colours(), NPAL)


def load_palette(sprites, segs):
    p = os.path.join(HERE, 'palette.json')
    if os.path.exists(p):
        pal = [tuple(c) for c in json.load(open(p))]
        if len(pal) == NPAL:
            return pal
    return provisional_palette(sprites, segs)


# ---------------------------------------------------------------- VBA
def vba_consts(ids):
    L = []

    def c(name, typ, val):
        L.append('Private Const %s As %s = %s' % (name, typ, val))
    c('GW', 'Long', GW); c('GH', 'Long', GH); c('NPIX', 'Long', GW * GH); c('HORY', 'Long', HORY)
    sky = Image.open(os.path.join(ART, 'sky.png'))
    c('SKYW', 'Long', sky.width)
    c('ROW0', 'Long', ROW0); c('COL0', 'Long', COL0); c('BTNROW', 'Long', BTNROW); c('TROW', 'Long', TROW)
    for k, v in BC.items():
        c('BC_' + k, 'Long', v)
    for k, v in TC.items():
        c('TC_' + k.upper(), 'Long', v)
    c('FLAGROW', 'Long', FLAGROW); c('FLAGCOL', 'Long', FLAGCOL)
    c('RES_TABLE', 'Long', RES['TABLE']); c('RES_CHEATS', 'Long', RES['CHEATS'])
    c('RES_BEST', 'Long', RES['BEST']); c('RES_BTN', 'Long', RES['BTN'])
    c('RACE_SHEET', 'String', '"%s"' % RACE_SHEET); c('RESULTS_SHEET', 'String', '"%s"' % RESULTS_SHEET)
    c('DATA_SHEET', 'String', '"%s"' % DATA_SHEET)
    c('B64CHARS', 'String', '"%s"' % B64)
    for k, v in (('AIK', AIK), ('ITK', ITK), ('COINK', COINK), ('SEEKK', SEEKK)):
        c(k, 'Double', repr(v))
    named = dict(SP_PLAYER='player0', SP_KART='kart_pivot_0_0', SP_ITEM='item_0_0', SP_SEEKER='seeker',
                 SP_SEEKGLOW='seekglow', SP_ITEMGLOW='itemglow', SP_FLAME='flame0', SP_BOOSTFX='boost0',
                 SP_SPARK='spark', SP_FROST='frost', SP_COIN='coin0', SP_PLACE='place1', SP_D='d_0', SP_M='m_0',
                 SP_ICOIN='i_coin', SP_IFLAG='i_flag', SP_IFRAME='i_frame', SP_ISEEK='i_seeker',
                 SP_IBOOST='i_boost', SP_MAP='map')
    for k, v in named.items():
        c(k, 'Long', ids[v])
    for n, i in ids.items():
        if n.startswith('w_'):
            c('SP_' + n.upper(), 'Long', i)
    for k, v in C.items():
        c('C_' + k, 'Long', bgr(v))
    return '\n'.join(L)


WORKBOOK_CODE = '''Option Explicit

Private Sub Workbook_Open()
    CK_Open
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    CK_Stop
End Sub
'''

RACE_CODE = '''Option Explicit

' Double-click START (or the track) to race; ITEM and UNDO work while racing.
Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    If CK_DoubleClick(Target) Then Cancel = True
End Sub
'''

RESULTS_CODE = '''Option Explicit

Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    If CK_ResultsDoubleClick(Target) Then Cancel = True
End Sub
'''


def build_vba(ids):
    src = open(os.path.join(HERE, 'CellKart.bas'), encoding='ascii').read()
    assert '@@CONSTS@@' in src
    src = src.replace("'@@CONSTS@@", vba_consts(ids))
    win = open(os.path.join(HERE, 'CKWin.bas'), encoding='ascii').read()
    return build_vba_project(WORKBOOK_CODE,
                             [('Sheet1', RACE_CODE), ('Sheet2', RESULTS_CODE), ('Sheet3', ''), ('Sheet4', '')],
                             [('CellKart', src), ('CKWin', win)])


# ---------------------------------------------------------------- workbook
GREEN, GREEN_SOFT, NOTE = '1D7346', 'E2EFDA', 'FFF7C2'
HEAD, BAND, LINE, MUTE = '4472C4', 'D9E1F2', 'B4C6E7', '5D625F'


def solid(c):
    return PatternFill(fill_type='solid', start_color=c, end_color=c)


def side(c=LINE, style='thin'):
    return Side(style=style, color=c)


def L(col):
    return get_column_letter(col)


def build_workbook(palette, title_frame, out_path):
    segs, boxes, coins, track_map = build_track()
    sprites = load_sprites(track_map)
    ids = sprite_ids(sprites)
    if palette is None:
        palette = load_palette(sprites, segs)
    wb = Workbook()
    wb.code_name = 'ThisWorkbook'
    ws = wb.active
    ws.title = RACE_SHEET
    ws.sheet_properties.codeName = 'Sheet1'
    ws.sheet_properties.tabColor = GREEN
    ws.sheet_view.zoomScale = 100

    # columns: square 5 px pixel cells
    ws.column_dimensions['A'].width = round(10 / 7, 4)
    for col in range(COL0, COL0 + GW):
        ws.column_dimensions[L(col)].width = round(5 / 7, 4)
    ws.column_dimensions[L(COL0 + GW)].width = round(10 / 7, 4)
    ws.column_dimensions[L(FLAGCOL)].hidden = True
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[BTNROW].height = 20
    ws.row_dimensions[3].height = 4.5
    for r in range(ROW0, ROW0 + GH):
        ws.row_dimensions[r].height = 3.75
    ws.row_dimensions[ROW0 + GH].height = 6
    for r in range(TROW, TROW + 11):
        ws.row_dimensions[r].height = 16.5
    for r in range(TROW + 7, TROW + 10):
        ws.row_dimensions[r].hidden = True

    # title
    t = ws.cell(1, COL0, 'Cell Kart')
    t.font = Font(name='Calibri', size=16, bold=True, color=GREEN)
    t.alignment = Alignment(vertical='center')
    sub = ws.cell(1, COL0 + 34, 'Every pixel below is a cell holding a number; conditional formatting paints it. '
                                'The table under the track is live: speed is a cell.')
    sub.font = Font(name='Calibri', size=10, color=MUTE)
    sub.alignment = Alignment(vertical='center')

    # button bar
    def merge_row(r, c0, c1):
        ws.merge_cells('%s%d:%s%d' % (L(COL0 + c0), r, L(COL0 + c1 - 1), r))

    def bar(c0, c1, text, fill, font, align='center'):
        merge_row(BTNROW, c0, c1)
        cell = ws.cell(BTNROW, COL0 + c0, text)
        cell.font = font
        cell.alignment = Alignment(horizontal=align, vertical='center', indent=1 if align == 'left' else 0)
        for cc in range(c0, c1):
            ws.cell(BTNROW, COL0 + cc).fill = solid(fill)
        return cell
    wfont = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
    bar(BC['START'], BC['ITEM'] - 1, '▶  START  (double-click)', GREEN, wfont)
    bar(BC['ITEM'], BC['UNDO'] - 1, 'ITEM', 'E08A00', wfont)
    bar(BC['UNDO'], BC['LAPS'] - 1, 'UNDO', '3A6FD8', wfont)
    bar(BC['LAPS'], BC['LAPSIN'], 'LAPS', 'F2F2F2', Font(name='Calibri', size=10, bold=True, color=MUTE), 'right')
    lap = bar(BC['LAPSIN'], BC['MSG'] - 1, 3, 'FFF3C4', Font(name='Calibri', size=11, bold=True, color='283593'))
    edge = side('C9B458')
    for cc in range(BC['LAPSIN'], BC['MSG'] - 1):
        ws.cell(BTNROW, COL0 + cc).border = Border(top=edge, bottom=edge, left=edge if cc == BC['LAPSIN'] else None,
                                                   right=edge if cc == BC['MSG'] - 2 else None)
    bar(BC['MSG'], GW, 'Double-click START (or the track) to race.', NOTE,
        Font(name='Calibri', size=10, italic=True), 'left')
    del lap

    # the grid of pixel cells
    grid = '%s%d:%s%d' % (L(COL0), ROW0, L(COL0 + GW - 1), ROW0 + GH - 1)
    for r in range(GH):
        for c in range(GW):
            cell = ws.cell(ROW0 + r, COL0 + c)
            cell.number_format = ';;;'
            if title_frame:
                cell.value = title_frame[r * GW + c]
    for i, col in enumerate(palette):
        h = tohex(col)
        ws.conditional_formatting.add(grid, CellIsRule(operator='equal', formula=[str(i + 1)], fill=solid(h),
                                                       font=Font(name='Calibri', color=h), stopIfTrue=True))

    # the race table
    def merge_t(r, c0, w):
        ws.merge_cells('%s%d:%s%d' % (L(c0), r, L(c0 + w - 1), r))
    hfont = Font(name='Calibri', size=12, bold=True, color='FFFFFF')
    for name, w, align in TCOLS:
        c0 = TC[name]
        merge_t(TROW, c0, w - 3)
        merge_t(TROW, c0 + w - 3, 3)
        cell = ws.cell(TROW, c0, name)
        cell.font = hfont
        cell.alignment = Alignment(horizontal='left', vertical='center', indent=1)
        btn = ws.cell(TROW, c0 + w - 3, '▾')
        btn.font = Font(name='Calibri', size=9, color='404040')
        btn.alignment = Alignment(horizontal='center', vertical='center')
        for cc in range(c0, c0 + w):
            ws.cell(TROW, cc).fill = solid(HEAD)
        for cc in range(c0 + w - 3, c0 + w):
            ws.cell(TROW, cc).fill = solid('F2F2F2')
            ws.cell(TROW, cc).border = Border(top=side('7F7F7F'), bottom=side('7F7F7F'),
                                              left=side('7F7F7F') if cc == c0 + w - 3 else None,
                                              right=side('7F7F7F') if cc == c0 + w - 1 else None)
    start = ['Pivot', 'Macro', 'Vlook', 'Sumi', 'Hex', 'You']
    bfont = Font(name='Calibri', size=12)
    for k in range(10):
        r = TROW + 1 + k
        seeker = 6 <= k < 9
        total = k == 9
        for name, w, align in TCOLS:
            c0 = TC[name]
            merge_t(r, c0, w)
            cell = ws.cell(r, c0)
            cell.font = Font(name='Calibri', size=12, bold=True, color='FFFFFF') if seeker else \
                Font(name='Calibri', size=12, bold=True) if total else bfont
            cell.alignment = Alignment(horizontal=align, vertical='center', indent=1 if align != 'center' else 0)
            fill = 'C00000' if seeker else (BAND if k % 2 == 0 and not total else 'FFFFFF')
            for cc in range(c0, c0 + w):
                ws.cell(r, cc).fill = solid(fill)
                b = Border(bottom=side(LINE))
                if total:
                    b = Border(top=side(HEAD, 'double'), bottom=side(HEAD))
                ws.cell(r, cc).border = b
            if name in ('racer', 'lap', 'item'):
                cell.number_format = '@'
        if k < 6:
            ws.cell(r, TC['pos'], k + 1)
            ws.cell(r, TC['racer'], start[k])
            ws.cell(r, TC['lap'], '1/3')
            ws.cell(r, TC['speed'], 0)
            ws.cell(r, TC['item'], '-')
        elif seeker:
            ws.cell(r, TC['item']).number_format = '"target: "@'
    tr = TROW + 10
    sp0, sp1 = '%s%d' % (L(TC['speed']), TROW + 1), '%s%d' % (L(TC['speed']), TROW + 6)
    rc0, rc1 = '%s%d' % (L(TC['racer']), TROW + 1), '%s%d' % (L(TC['racer']), TROW + 6)
    ws.cell(tr, TC['pos'], 'total')
    ws.cell(tr, TC['racer'], '=COUNTA(%s:%s)&" racers"' % (rc0, rc1))
    ws.cell(tr, TC['speed'], '=ROUND(AVERAGE(%s:%s),0)' % (sp0, sp1)).number_format = '0" avg speed"'
    ws.cell(tr, TC['racer']).number_format = 'General'

    # live formatting: your row, frozen racers, seeker targets, racer colours
    body = '%s%d:%s%d' % (L(COL0), TROW + 1, L(COL0 + GW - 1), TROW + 6)
    rc = '$%s%d' % (L(TC['racer']), TROW + 1)
    tg = ['$%s$%d' % (L(TC['item']), TROW + 7 + k) for k in range(3)]
    ws.conditional_formatting.add(body, FormulaRule(
        formula=['AND(%s<>"",OR(%s=%s,%s=%s,%s=%s))' % (rc, rc, tg[0], rc, tg[1], rc, tg[2])],
        fill=solid('F4B084'), font=Font(name='Calibri', bold=True, color='833C0B'), stopIfTrue=True))
    ws.conditional_formatting.add(body, FormulaRule(
        formula=['AND(FROZEN=1,%s<>"You",%s<>"")' % (rc, rc)],
        fill=solid('EDEDED'), font=Font(name='Calibri', italic=True, color='A6A6A6'), stopIfTrue=True))
    ws.conditional_formatting.add(body, FormulaRule(formula=['%s="You"' % rc], fill=solid(GREEN_SOFT),
                                                    font=Font(name='Calibri', bold=True, color='375623')))
    rcol = '%s%d:%s%d' % (L(TC['racer']), TROW + 1, L(TC['racer'] + dict((n, w) for n, w, _ in TCOLS)['racer'] - 1), TROW + 6)
    for n, h in zip(NAMES[1:], KART_HEX[1:]):
        ws.conditional_formatting.add(rcol, FormulaRule(formula=['%s="%s"' % (rc, n)],
                                                        font=Font(name='Calibri', bold=True, color=h)))
    ws.cell(FLAGROW, FLAGCOL, 0)
    wb.defined_names['FROZEN'] = DefinedName('FROZEN', attr_text="'%s'!$%s$%d" % (RACE_SHEET, L(FLAGCOL), FLAGROW))

    targets = DataValidation(type='list', formula1='"%s"' % ','.join(NAMES), allow_blank=True,
                             showErrorMessage=True, errorTitle='Cell Kart',
                             error='Pick a racer: ' + ', '.join(NAMES) + '.')
    targets.add('%s%d:%s%d' % (L(TC['item']), TROW + 7, L(TC['item']), TROW + 9))
    ws.add_data_validation(targets)
    speeds = DataValidation(type='decimal', operator='between', formula1='0', formula2='999', allow_blank=True,
                            showErrorMessage=True, errorTitle='Cell Kart',
                            error='Speed is a number from 0 to 999. (999 is allowed. Obviously.)')
    speeds.add('%s:%s' % (sp0, sp1))
    ws.add_data_validation(speeds)
    laps = DataValidation(type='whole', operator='between', formula1='1', formula2='9', showErrorMessage=True,
                          errorTitle='Cell Kart', error='LAPS is a whole number from 1 to 9.')
    laps.add('%s%d' % (L(COL0 + BC['LAPSIN']), BTNROW))
    ws.add_data_validation(laps)
    for name, ref in (('LAPS', (COL0 + BC['LAPSIN'], BTNROW)), ('START', (COL0 + BC['START'], BTNROW)),
                      ('YOUR_SPEED', (TC['speed'], TROW + 6))):
        wb.defined_names[name] = DefinedName(name, attr_text="'%s'!$%s$%d" % (RACE_SHEET, L(ref[0]), ref[1]))

    # help under the table
    helpf = Font(name='Calibri', size=10, color=MUTE)
    lines = ['← → steer  ·  ↑ gas  ·  ↓ brake  ·  Space item  ·  Ctrl+Z undo  '
             '·  Esc stops the race  ·  Mac: gas is automatic, ITEM and UNDO are double-clicks',
             'Cheats: type 999 in your speed cell  ·  type 0 in a rival\'s  ·  View › Freeze Panes  '
             '·  change a seeker row\'s target  ·  Ctrl+Z when you fall off',
             'Nothing moving after you double-click START? Macros are off: see the "How to play" sheet.']
    for i, s in enumerate(lines):
        c = ws.cell(TROW + 12 + i, COL0, s)
        c.font = helpf if i < 2 else Font(name='Calibri', size=10, color='A1121D')
    ws.print_area = 'A1:%s%d' % (L(COL0 + GW), TROW + 14)
    ws.page_setup.orientation = 'portrait'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.sheet_view.selection[0].activeCell = '%s%d' % (L(COL0), BTNROW)
    ws.sheet_view.selection[0].sqref = '%s%d' % (L(COL0), BTNROW)

    build_results(wb.create_sheet(RESULTS_SHEET))
    build_how(wb.create_sheet(HOW_SHEET))
    build_data(wb.create_sheet(DATA_SHEET), palette, segs, boxes, coins, sprites, ids)
    wb.active = 0
    tmp = out_path + '.tmp.xlsx'
    wb.save(tmp)
    package(tmp, out_path, build_vba(ids))
    os.remove(tmp)
    return dict(segs=len(segs), boxes=len(boxes), coins=len(coins), sprites=len(sprites),
                pixels=sum(s['img'].width * s['img'].height for s in sprites), palette=len(palette))


def build_results(ws):
    ws.sheet_properties.codeName = 'Sheet2'
    for col, w in zip('ABCD', (12, 18, 16, 34)):
        ws.column_dimensions[col].width = w
    ws['A1'] = 'No results yet. Finish a race and the standings land here.'
    ws['A1'].font = Font(name='Calibri', size=14, bold=True, color=GREEN)
    hfont = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
    for i, t in enumerate(('Place', 'Racer', 'Time', 'Note')):
        c = ws.cell(RES['HEAD'], i + 1, t); c.font = hfont; c.fill = solid(HEAD)
    for r in range(RES['TABLE'], RES['TABLE'] + 6):
        for c in range(1, 5):
            ws.cell(r, c).number_format = '@'
            ws.cell(r, c).border = Border(bottom=side())
            if (r - RES['TABLE']) % 2 == 0:
                ws.cell(r, c).fill = solid(BAND)
    for i, t in enumerate(('Cheat log', '', 'Count', '')):
        c = ws.cell(RES['CHEAD'], i + 1, t or None); c.font = hfont; c.fill = solid(HEAD)
    for i, t in enumerate(('Your speed edits', 'Freeze Panes', 'Seeker redirects', 'Undos', "Rivals' speed edits")):
        ws.cell(RES['CHEATS'] + i, 1, t)
        ws.cell(RES['CHEATS'] + i, 3, 0)
    ws.cell(RES['TOTAL'], 1, 'Total').font = Font(name='Calibri', bold=True)
    ws.cell(RES['TOTAL'], 3, '=SUM(C%d:C%d)' % (RES['CHEATS'], RES['CHEATS'] + 4)).font = Font(name='Calibri', bold=True)
    ws.cell(RES['TOTAL'], 4, "That's a real formula.").font = Font(name='Calibri', italic=True, color=MUTE)
    ws.cell(RES['BEST'], 1, 'Best clean time')
    ws.cell(RES['BEST'] + 1, 1, 'Best time, cheats allowed')
    for r in (RES['BEST'], RES['BEST'] + 1):
        ws.cell(r, 3, '(none yet)').number_format = '@'
    a = ws.cell(RES['BTN'], 1, 'Race again (double-click)')
    a.font = Font(name='Calibri', bold=True, color='FFFFFF'); a.fill = solid(GREEN); ws.cell(RES['BTN'], 2).fill = solid(GREEN)
    ws.merge_cells('A%d:B%d' % (RES['BTN'], RES['BTN']))
    b = ws.cell(RES['BTN'], 3, 'Clean race: clear typed speeds (double-click)')
    b.font = Font(name='Calibri', bold=True, color=GREEN); b.fill = solid(GREEN_SOFT); ws.cell(RES['BTN'], 4).fill = solid(GREEN_SOFT)
    ws.merge_cells('C%d:D%d' % (RES['BTN'], RES['BTN']))
    ws.row_dimensions[RES['BTN']].height = 24
    for c in (a, b):
        c.alignment = Alignment(horizontal='center', vertical='center')


HOW = [
    ('t', 'How to play Cell Kart'),
    ('p', 'Six racers, three laps (change LAPS to taste) on the Causeway, a road of glowing cells in deep space. '
          'Every pixel of the track view is a cell holding a palette number, and conditional formatting paints it. '
          'The race table under it is live.'),
    ('h', 'Turn the macros on first', '', ''),
    ('r', '1. Unblock the file', 'Windows: right-click CellKart.xlsm, Properties, tick Unblock, OK.',
     'Files downloaded from the internet have their macros blocked until you do this.'),
    ('r', '2. Enable Content', 'Open the file and click Enable Content on the yellow bar.',
     'On a Mac, click Enable Macros when Excel asks.'),
    ('r', '3. Race', 'On the Race sheet, double-click START (or the track).',
     'Needs desktop Excel for Windows or Mac. Excel on the web, iPhone and iPad cannot run macros.'),
    ('h', 'Do this', 'Keys', 'What happens'),
    ('r', 'Drive', 'Left and Right arrows', 'Steer. Rails keep you on most of the Causeway. Not all of it.'),
    ('r', 'Gas and brake', 'Up and Down arrows', 'On a Mac the gas is automatic; Down brakes.'),
    ('r', 'Item cells', 'Drive through a glowing Σ cell', 'You get a seeker or a boost. Coins add a little top speed.'),
    ('r', 'Use your item', 'Space, or double-click ITEM', 'A seeker becomes a red row in the race table.'),
    ('r', 'Stop the race', 'Esc', 'Stops the macro. Double-click START to race again.'),
    ('h', 'Cheat codes', "It's a spreadsheet, so...", ''),
    ('r', 'Speed is a cell', 'Click your speed cell in the table, type 999, press Enter',
     'Formulas work too: =500+499. Delete the cell to go back to normal. The race pauses while you type.'),
    ('r', 'So is theirs', "Type 0 in a rival's speed cell", 'Parked. Or give them 999 and watch them fly off a corner.'),
    ('r', 'Freeze Panes', 'View > Freeze Panes > Freeze Panes',
     'Every other racer freezes solid until you Unfreeze Panes.'),
    ('r', 'Seekers are rows', "Change a seeker row's target",
     'Pick a name from the list. It turns around and hits whoever you picked, even if it was fired at you.'),
    ('r', 'Undo', 'Ctrl+Z, or double-click UNDO', 'Rewinds you 2 seconds. Use it when you fall off the Causeway.'),
    ('h', 'Also', '', ''),
    ('r', 'Any pixel', 'Click a cell on the track', 'Its value is a palette number. Conditional formatting does the rest.'),
    ('r', 'The total row', 'Under the table', 'A real =AVERAGE of the speed column. Type 999 and watch it jump.'),
    ('r', 'Too big or too small?', 'View > Zoom', 'The game fits itself to the window when the file opens.'),
    ('r', 'Results', 'The Results sheet', 'Standings, a cheat log with a real =SUM, and your best times.'),
    ('r', 'Your best times', 'Save the workbook', 'Best times are kept in the file when you save it.'),
]


def build_how(ws):
    ws.sheet_properties.codeName = 'Sheet3'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    for col, w in zip('ABC', (26, 44, 70)):
        ws.column_dimensions[col].width = w
    r = 1
    hfont = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
    for row in HOW:
        kind = row[0]
        if kind == 't':
            ws.cell(r, 1, row[1]).font = Font(name='Calibri', size=16, bold=True, color=GREEN)
            ws.row_dimensions[r].height = 26
        elif kind == 'p':
            ws.cell(r, 1, row[1]).alignment = Alignment(wrap_text=True, vertical='top')
            ws.merge_cells('A%d:C%d' % (r, r))
            ws.row_dimensions[r].height = 46
        elif kind == 'h':
            r += r > 3
            for i, t in enumerate(row[1:]):
                c = ws.cell(r, i + 1, t or None)
                c.font = hfont
                c.fill = solid(GREEN)
        else:
            lines = 1
            for i, t in enumerate(row[1:]):
                c = ws.cell(r, i + 1, t)
                c.alignment = Alignment(wrap_text=True, vertical='top')
                c.border = Border(bottom=side())
                lines = max(lines, math.ceil(len(t) / ((26, 44, 70)[i] * 1.05)))
            ws.row_dimensions[r].height = 15 * lines + 2
            ws.cell(r, 1).font = Font(name='Calibri', bold=True)
            if row[2].startswith(('Click your speed', 'Windows:')):
                ws.cell(r, 2).fill = solid('FFF3C4')
        r += 1


def build_data(ws, palette, segs, boxes, coins, sprites, ids):
    ws.sheet_properties.codeName = 'Sheet4'
    ws.sheet_state = 'veryHidden'
    ws.cell(1, 1, len(palette))
    for i, c in enumerate(palette):
        ws.cell(2, i + 1, bgr(c))
    for i, v in enumerate((len(segs), len(boxes), len(sprites), len(coins))):
        ws.cell(3, i + 1, v)
    ws.cell(4, 1, 0); ws.cell(4, 2, 0)          # best clean, best any (seconds)
    for i, (pos, x) in enumerate(boxes):
        ws.cell(5, i + 1, pos); ws.cell(6, i + 1, x)
    for i, (pos, x) in enumerate(coins):
        ws.cell(7, i + 1, pos); ws.cell(8, i + 1, x)
    for s in segs:
        r = 11 + s['i']
        vals = [round(s['curve'], 6), round(s['y1'], 3), round(s['y2'], 3), s['rl'], s['rr'], s['flag']]
        vals += [bgr(c) for c in s['cols']]
        vals += list(s['map'])
        spr = s['spr'] + [None] * (2 - len(s['spr']))
        for sp in spr:
            if sp:
                name, off, k, yo = sp
                vals += [ids[name], round(off, 3), round(k, 3), round(yo, 1)]
            else:
                vals += [-1, 0, 0, 0]
        if s['over']:
            vals += [ids[s['over'][0]], s['over'][1]]
        else:
            vals += [-1, 0]
        for j, v in enumerate(vals):
            ws.cell(r, j + 1, v)
    for i, S in enumerate(sprites):
        r = 11 + i
        (e1x, e1y), (e2x, e2y) = S['ex']
        vals = [S['img'].width, S['img'].height, S['ax'], S['ay'], S['mode'], e1x, e1y, e2x, e2y,
                enc_px(S['img'], S['mode'] == 1)]
        for j, v in enumerate(vals):
            ws.cell(r, 27 + j, v)
    sky = Image.open(os.path.join(ART, 'sky.png')).convert('RGBA')
    assert sky.height == GH
    for y in range(GH):
        ws.cell(11 + y, 37, enc_px(sky.crop((0, y, sky.width, y + 1))))


# ---------------------------------------------------------------- packaging
def package(xlsx_path, out_path, vba_bin):
    zin = zipfile.ZipFile(xlsx_path)
    zout = zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED)
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == '[Content_Types].xml':
            s = data.decode()
            s = s.replace('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
                          'application/vnd.ms-excel.sheet.macroEnabled.main+xml')
            s = s.replace('<Default ', '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>'
                                       '<Default ', 1)
            data = s.encode()
        elif item.filename == 'xl/_rels/workbook.xml.rels':
            s = data.decode()
            s = s.replace('</Relationships>', '<Relationship Id="rIdVBA1" Type="http://schemas.microsoft.com/office/'
                                              '2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>')
            data = s.encode()
        zout.writestr(item, data)
    zout.writestr('xl/vbaProject.bin', vba_bin)
    zout.close()


def main():
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, '..', 'CellKart.xlsm')
    tf = os.path.join(HERE, 'title_frame.json')
    title = json.load(open(tf)) if os.path.exists(tf) else None
    if title and len(title) != GW * GH:
        title = None
    if title and max(title) > NPAL:
        title = None
    info = build_workbook(None, title, out)
    print('wrote', os.path.abspath(out), info)


if __name__ == '__main__':
    main()

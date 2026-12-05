"""Build CellKart.xlsm: an original kart racer that runs in Excel cells.

The workbook is made with openpyxl; the VBA project is written from scratch by
vba_project.py. Every pixel of the 80 x 45 track is a cell holding a palette
number and one conditional-formatting rule per palette entry paints it.

    python3 build_xlsm.py                  # writes ../CellKart.xlsm

palette.json and title_frame.json (made by lo_check.py, which runs the game's
VBA in LibreOffice) are used when present: the first picks the colours, the
second is the title screen stored in the cells so the file looks right even
before macros are enabled.
"""
import json
import math
import os
import sys
import zipfile

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from vba_project import build_vba_project  # noqa: E402

# ---------------------------------------------------------------- layout
GW, GH = 80, 45
ROW0, COL0 = 3, 2                    # grid B3:CC47
PC0 = COL0 + GW + 1                  # panel starts at CE (one spacer column)
PR = dict(RACE=3, LAP=5, TIME=7, SPEED=9, ITEM=11, RHEAD=13, RACERS=15, SHEAD=27,
          SEEK=29, MSG=35, BTN=37, CHEAT=39, HELP=41)
RES = dict(TITLE=1, HEAD=3, TABLE=4, CHEAD=11, CHEATS=12, TOTAL=17, BEST=19, BTN=22)
RACE_SHEET, RESULTS_SHEET, HOW_SHEET, DATA_SHEET = 'Race', 'Results', 'How to play', 'Data'
NAMES = ['You', 'Pivot', 'Macro', 'Vlook', 'Sumi', 'Hex']
KART_COLS = ['#ffb400', '#e63946', '#3a86ff', '#9b5de5', '#06c9a0', '#ff5ca8']

# ---------------------------------------------------------------- colours
def hx(h):
    n = int(h[1:], 16)
    return (n >> 16 & 255, n >> 8 & 255, n & 255)

def mix(a, b, t):
    return tuple(int(a[i] + (b[i] - a[i]) * t) for i in range(3))

def bgr(c):
    return c[0] | c[1] << 8 | c[2] << 16

def tohex(c):
    return '%02X%02X%02X' % c

WHITE, BLACK = (255, 255, 255), (0, 0, 0)
C = {k: hx(v) for k, v in dict(
    DTOP='#3f97f2', DHOR='#cdeeff', NTOP='#070a22', NHOR='#3b2168', NLOW='#0b0520',
    G1='#6cbf4b', G2='#60b142', GN='#1d3527', R1='#6c6d76', R2='#64656e', RNIGHT='#3a3550',
    RB1='#f2f2f2', RB2='#1d7346', LN='#f2f2f2', HFAR='#8cc5b0', HNEAR='#58a66a',
    CS0='#f8696b', CS1='#ffeb84', CS2='#63be7b', CSRB='#26214a', WHITE='#ffffff', BLACK='#000000',
    CHK='#222222', ICE='#cdefff', RED='#ff3b3b', YEL='#ffe14d', K1B='#1b1b1b', SLOT='#2b2b2b').items()}

# ---------------------------------------------------------------- font
FONT_SRC = ('0:111101101101111 1:010110010010111 2:111001111100111 3:111001111001111 4:101101111001001 '
            '5:111100111001111 6:111100111101111 7:111001001010010 8:111101111101111 9:111101111001111 '
            'A:010101111101101 B:110101110101110 C:011100100100011 D:110101101101110 E:111100110100111 '
            'F:111100110100100 G:011100101101011 H:101101111101101 I:111010010010111 J:001001001101010 '
            'K:101101110101101 L:100100100100111 M:101111111101101 N:110101101101101 O:010101101101010 '
            'P:110101110100100 Q:010101101110011 R:110101110101101 S:011100010001110 T:111010010010010 '
            'U:101101101101111 V:101101101101010 W:101101111111101 X:101101010101101 Y:101101010010010 '
            'Z:111001010100111 !:010010010000010 #:101111101111101 /:001001010100100 ::000010000010000 '
            '.:000000000000010 -:000000111000000 ?:110001010000010 (:010100100100010 ):010001001001010 '
            '%:101001010100101 +:000010111010000 =:000111000111000')
FONT = {e[0]: e[2:] for e in FONT_SRC.split(' ')}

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
def sprite(rows, pal):
    h, w = len(rows), len(rows[0])
    return dict(w=w, h=h, px=[None if ch == '.' else pal[ch] for r in rows for ch in r])

KROWS = ['......hhhh......', '.....hhhhhh.....', '.....hvvvvh.....', '....cccccccc....', 'kk.dccccccccd.kk',
         'kkkcccwwwwccckkk', 'kkkccwwwwwwcckkk', 'kkkddddddddddkkk', 'kk..gg....gg..kk']

def lean(rows, d):
    return [(('.' + r[:-1]) if d > 0 else (r[1:] + '.')) if i < 4 else r for i, r in enumerate(rows)]

def kart(col):
    c = hx(col)
    pal = dict(h=mix(c, WHITE, .72), v=hx('#16162a'), c=c, d=mix(c, BLACK, .38), w=mix(c, WHITE, .5),
               k=hx('#141414'), g=hx('#9a9a9a'))
    return [sprite(KROWS, pal), sprite(lean(KROWS, -1), pal), sprite(lean(KROWS, 1), pal)]

def pie(d):
    w, h, r = d, d + 4, d / 2
    G, Y, O, T = hx('#3caa4e'), hx('#ffc53d'), hx('#1e6a33'), hx('#7a4b2a')
    px = [None] * (w * h)
    for y in range(d):
        for x in range(d):
            dx, dy = x + .5 - r, y + .5 - r
            q = math.hypot(dx, dy)
            if q <= r:
                a = math.atan2(dy, dx)
                px[y * w + x] = O if q > r - 1.1 else (Y if -1.65 < a < -.15 else G)
    for y in range(d, h):
        px[y * w + (w >> 1) - 1] = T
        px[y * w + (w >> 1)] = T
    return dict(w=w, h=h, px=px)

def board(t):
    w, h = len(t) * 4 + 3, 13
    A, K, P = hx('#1d7346'), hx('#222222'), hx('#8c8c8c')
    px = [None] * (w * h)
    for y in range(9):
        for x in range(w):
            px[y * w + x] = A if (y in (0, 8) or x in (0, w - 1)) else WHITE
    x0 = 2
    for ch in t:
        g = FONT.get(ch)
        if g:
            for i in range(15):
                if g[i] == '1':
                    px[(2 + i // 3) * w + x0 + i % 3] = K
        x0 += 4
    for y in range(9, h):
        px[y * w + 2] = P
        px[y * w + w - 3] = P
    return dict(w=w, h=h, px=px)

def cellb(c):
    F = hx(c)
    return dict(w=6, h=6, px=[WHITE if (i % 6 in (0, 5) or i // 6 in (0, 5)) else F for i in range(36)])

def itemcell(bc):
    B = hx(bc)
    px = [B if (i % 7 in (0, 6) or i // 7 in (0, 6)) else WHITE for i in range(49)]
    g = FONT['+']
    for i in range(15):
        if g[i] == '1':
            px[(1 + i // 3) * 7 + 2 + i % 3] = B
    return dict(w=7, h=7, px=px)

BARS = sprite(['........oo', '........oo', '....bb..oo', '....bb..oo', 'yy..bb..oo', 'yy..bb..oo', 'yy..bb..oo',
               'aaaaaaaaaa', '....pp....', '....pp....', '....pp....'],
              dict(o=hx('#ed7d31'), b=hx('#4472c4'), y=hx('#ffc000'), a=hx('#3d3d3d'), p=hx('#7d7d7d')))
ORB = [sprite(['.mmm.', 'mwwmm', 'mwwmm', 'mmmmm', '.mmm.'], dict(m=hx('#ff2e88'), w=WHITE)),
       sprite(['.mmm.', 'mmwwm', 'mmwwm', 'mmmmm', '.mmm.'], dict(m=hx('#c8006a'), w=hx('#ffd0e6')))]

SPRITES = []
for col in KART_COLS:
    SPRITES += kart(col)                                       # 0..17
SP = dict(BARS=len(SPRITES)); SPRITES.append(BARS)             # 18
SP['PIE'] = len(SPRITES); SPRITES.append(pie(11))              # 19
SP['BOARD0'] = len(SPRITES)
for t in ['#N/A', '=SUM()', '#DIV/0!', '100%', '=GO()']:
    SPRITES.append(board(t))                                   # 20..24
SP['HINT'] = len(SPRITES); SPRITES.append(board('CTRL+Z'))     # 25
SP['START'] = len(SPRITES); SPRITES.append(board('START'))     # 26
SP['CELL0'] = len(SPRITES)
for c in ['#f8696b', '#ffeb84', '#63be7b', '#5a8ac6']:
    SPRITES.append(cellb(c))                                   # 27..30
SP['BOX'] = len(SPRITES); SPRITES += [itemcell('#1d7346'), itemcell('#e08a00')]   # 31, 32
SP['ORB'] = len(SPRITES); SPRITES += ORB                       # 33, 34

# ---------------------------------------------------------------- track
SEG = 200

def build_track():
    rnd = Rng(20261202)
    segs, boxes = [], []

    def last_y():
        return segs[-1]['y2'] if segs else 0

    def e_in(a, b, t):
        return a + (b - a) * t * t

    def e_io(a, b, t):
        return a + (b - a) * (-math.cos(t * math.pi) / 2 + .5)

    def road(enter, hold, leave, curve, hill, vd=False, n0=0, n1=None):
        y0 = last_y()
        y1 = y0 + (hill or 0) * SEG
        tot = enter + hold + leave
        n1 = n0 if n1 is None else n1
        n = [0]

        def add(c):
            segs.append(dict(i=len(segs), curve=c, y1=last_y(), y2=e_io(y0, y1, (n[0] + 1) / tot), vd=vd,
                             night=n0 + (n1 - n0) * n[0] / tot, fin=False, spr=[]))
            n[0] += 1
        for i in range(enter):
            add(e_in(0, curve, i / enter))
        for i in range(hold):
            add(curve)
        for i in range(leave):
            add(e_io(curve, 0, i / leave))

    def box_row():
        i = len(segs)
        for x in (-.6, -.2, .2, .6):
            boxes.append((i * SEG + SEG / 2, x))

    road(10, 40, 10, 0, 0); road(20, 40, 20, 2, 0); road(20, 30, 20, 0, 25); road(20, 40, 20, -4, -25)
    road(20, 30, 20, 3, 0); road(20, 30, 20, -3, 0)
    road(10, 20, 0, 0, 0); box_row(); road(0, 40, 10, 0, 0)
    hint_at = len(segs); road(25, 60, 25, 4, 45, n0=0, n1=1)
    cause0 = len(segs)
    road(15, 30, 15, 0, 0, vd=True, n0=1); road(20, 45, 20, -4, 10, vd=True, n0=1)
    road(20, 40, 20, 3, -10, vd=True, n0=1); road(10, 15, 0, 0, 0, vd=True, n0=1); box_row()
    road(0, 25, 10, 0, 0, vd=True, n0=1)
    cause1 = len(segs)
    road(25, 50, 25, -2, -45, n0=1, n1=0); road(25, 70, 25, 2, 0); road(20, 30, 20, 0, 18)
    road(20, 30, 20, -3, -18)
    road(10, 25, 0, 0, 0); box_row(); road(0, 25, 10, 0, 0); road(20, 40, 20, -3, 0)
    road(10, 40, 10, 0, -last_y() / SEG)
    segs[0]['fin'] = segs[1]['fin'] = True
    for s in segs:
        if s['vd']:
            if s['i'] % 4 == 0:
                S = SP['CELL0'] + int(rnd() * 4)
                side = -1 if rnd() < .5 else 1
                off = side * (1.7 + rnd() * 3.2)
                s['spr'].append((S, off, 1.4 + rnd() * 1.6))
            continue
        if s['i'] < 4 or any(abs(b[0] / SEG - s['i']) < 3 for b in boxes):
            continue
        if s['i'] % 7 == 0 and rnd() < .8:
            side = -1 if rnd() < .5 else 1
            r = rnd()
            S = SP['PIE'] if r < .4 else SP['BARS'] if r < .75 else SP['BOARD0'] + int(rnd() * 5)
            off = side * (1.25 + rnd() * 1.5)
            s['spr'].append((S, off, 2.2 if S == SP['PIE'] else 2 if S == SP['BARS'] else 1.6))
    segs[6]['spr'] = [(SP['START'], -1.2, 1.8), (SP['START'], 1.2, 1.8)]
    for d in (20, 60):
        segs[hint_at + d]['spr'] = [(SP['HINT'], -1.25, 1.8), (SP['HINT'], 1.25, 1.8)]
    stars = [(rnd() * 256, min(GH - 1, int(rnd() * GH)), .4 + rnd() * .6) for _ in range(70)]
    for s in segs:
        assert len(s['spr']) <= 2, s
    return segs, boxes, stars, dict(hint_at=hint_at, cause0=cause0, cause1=cause1)

# ---------------------------------------------------------------- palette
def sprite_colours():
    out = []
    for S in SPRITES:
        for c in S['px']:
            if c is not None and c not in out:
                out.append(c)
    for k in ('YEL', 'RED', 'ICE', 'K1B', 'SLOT', 'WHITE', 'CHK'):
        if C[k] not in out:
            out.append(C[k])
    return out

def provisional_palette():
    """Base colours and blends; lo_check.py replaces this with one fitted to real frames."""
    cols = list(sprite_colours())
    def add(c):
        if c not in cols:
            cols.append(c)
    for night in (0, .5, 1):
        top, hor = mix(C['DTOP'], C['NTOP'], night), mix(C['DHOR'], C['NHOR'], night)
        for t in (0, .25, .5, .75, 1):
            add(mix(top, hor, t))
        for fog in (0, .3, .6, .85):
            for g in ('G1', 'G2'):
                add(mix(mix(C[g], C['GN'], night), hor, fog))
            for r in ('R1', 'R2'):
                add(mix(mix(C[r], C['RNIGHT'], night * .6), hor, fog))
            add(mix(C['RB1'], hor, fog)); add(mix(C['RB2'], hor, fog))
        add(mix(C['HFAR'], hor, night)); add(mix(C['HNEAR'], hor, night))
    for v in (0, .25, .5, .75, 1):
        cs = mix(C['CS0'], C['CS1'], v * 2) if v < .5 else mix(C['CS1'], C['CS2'], (v - .5) * 2)
        add(cs); add(mix(cs, BLACK, .12))
    add(C['CSRB']); add(C['NLOW'])
    return cols

def load_palette():
    p = os.path.join(HERE, 'palette.json')
    if os.path.exists(p):
        return [tuple(c) for c in json.load(open(p))]
    return provisional_palette()

# ---------------------------------------------------------------- VBA
def vba_consts(n_spr):
    L = []
    def c(name, typ, val):
        L.append('Private Const %s As %s = %s' % (name, typ, val))
    c('GW', 'Long', GW); c('GH', 'Long', GH); c('NPIX', 'Long', GW * GH)
    c('HILLK', 'Double', repr(GH / 56)); c('SPX', 'Double', repr(1100 / (GW / 2)))
    c('ROW0', 'Long', ROW0); c('COL0', 'Long', COL0); c('PC0', 'Long', PC0)
    for k in ('RACE', 'LAP', 'TIME', 'SPEED', 'ITEM', 'RACERS', 'SEEK', 'MSG', 'BTN', 'CHEAT'):
        c('PR_' + k, 'Long', PR[k])
    c('RES_TABLE', 'Long', RES['TABLE']); c('RES_CHEATS', 'Long', RES['CHEATS'])
    c('RES_BEST', 'Long', RES['BEST']); c('RES_BTN', 'Long', RES['BTN'])
    c('RACE_SHEET', 'String', '"%s"' % RACE_SHEET); c('RESULTS_SHEET', 'String', '"%s"' % RESULTS_SHEET)
    c('DATA_SHEET', 'String', '"%s"' % DATA_SHEET)
    c('SP_BOX', 'Long', SP['BOX']); c('SP_ORB', 'Long', SP['ORB'])
    for k, v in C.items():
        c('C_' + k, 'Long', bgr(v))
    half = len(FONT_SRC) // 2
    cut = FONT_SRC.index(' ', half)
    c('FONTA', 'String', '"%s"' % FONT_SRC[:cut + 1]); c('FONTB', 'String', '"%s"' % FONT_SRC[cut + 1:])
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

def build_vba():
    src = open(os.path.join(HERE, 'CellKart.bas'), encoding='ascii').read()
    assert '@@CONSTS@@' in src
    src = src.replace("'@@CONSTS@@", vba_consts(len(SPRITES)))
    win = open(os.path.join(HERE, 'CKWin.bas'), encoding='ascii').read()
    return build_vba_project(WORKBOOK_CODE,
                             [('Sheet1', RACE_CODE), ('Sheet2', RESULTS_CODE), ('Sheet3', ''), ('Sheet4', '')],
                             [('CellKart', src), ('CKWin', win)])

# ---------------------------------------------------------------- workbook
GREEN, GREEN_SOFT, INPUT, INPUT_INK, NOTE = '1D7346', 'DCEFE3', 'FFF3C4', '283593', 'FFF7C2'
HDR, MUTE, LINE = 'F4F5F4', '5D625F', 'D5D8D6'

def solid(c):
    return PatternFill(fill_type='solid', start_color=c, end_color=c)

def thin(c=LINE):
    s = Side(style='thin', color=c)
    return Border(left=s, right=s, top=s, bottom=s)

def build_workbook(palette, title_frame, out_path):
    segs, boxes, stars, marks = build_track()
    wb = Workbook()
    wb.code_name = 'ThisWorkbook'
    ws = wb.active
    ws.title = RACE_SHEET
    ws.sheet_properties.codeName = 'Sheet1'
    ws.sheet_properties.tabColor = GREEN
    ws.sheet_view.zoomScale = 100

    # columns and rows: square 10 px pixel cells
    px_w = round(10 / 7, 4)
    for col in range(1, PC0):
        ws.column_dimensions[get_column_letter(col)].width = px_w
    for i, px in enumerate((66, 112, 72, 108)):
        ws.column_dimensions[get_column_letter(PC0 + i)].width = round(px / 7, 2)
    ws.column_dimensions[get_column_letter(PC0 + 4)].width = px_w
    ws.row_dimensions[1].height = 27
    for r in range(2, ROW0 + GH + 1):
        ws.row_dimensions[r].height = 7.5

    # title row
    ws.cell(1, 2, 'Cell Kart').font = Font(name='Calibri', size=16, bold=True, color=GREEN)
    ws.cell(1, 2).alignment = Alignment(vertical='center')
    sub = ws.cell(1, 17, 'A kart race that runs in cells. Every pixel is a cell holding a number; '
                         'conditional formatting paints it.')
    sub.font = Font(name='Calibri', size=10, color=MUTE)
    sub.alignment = Alignment(vertical='center')

    # the grid
    grid = '%s%d:%s%d' % (get_column_letter(COL0), ROW0, get_column_letter(COL0 + GW - 1), ROW0 + GH - 1)
    for r in range(GH):
        for c in range(GW):
            cell = ws.cell(ROW0 + r, COL0 + c)
            cell.number_format = ';;;'
            if title_frame:
                cell.value = title_frame[r * GW + c]
    for i, col in enumerate(palette):
        h = tohex(col)
        ws.conditional_formatting.add(grid, CellIsRule(operator='equal', formula=[str(i + 1)],
                                                       fill=solid(h), font=Font(name='Calibri', color=h), stopIfTrue=True))

    # the panel
    L = lambda i: get_column_letter(PC0 + i)
    def merge(r, c0, c1):
        ws.merge_cells('%s%d:%s%d' % (L(c0), r, L(c1), r + 1))
    def put(r, c, v, span=1, font=None, fill=None, align='left', fmt=None, border=None):
        merge(r, c, c + span - 1)
        cell = ws.cell(r, PC0 + c, v)
        cell.font = font or Font(name='Calibri', size=10)
        cell.alignment = Alignment(horizontal=align, vertical='center', indent=1 if align == 'left' else 0)
        if fill:
            for rr in (r, r + 1):
                for cc in range(c, c + span):
                    ws.cell(rr, PC0 + cc).fill = solid(fill)
        if border:
            for rr in (r, r + 1):
                for cc in range(c, c + span):
                    ws.cell(rr, PC0 + cc).border = border
        if fmt:
            cell.number_format = fmt
        return cell
    hfont = Font(name='Calibri', size=10, bold=True, color='FFFFFF')
    lfont = Font(name='Calibri', size=10, color=MUTE)
    vfont = Font(name='Calibri', size=10)
    bfont = Font(name='Calibri', size=10, bold=True)
    infont = Font(name='Calibri', size=11, bold=True, color=INPUT_INK)
    under = Border(bottom=Side(style='thin', color=LINE))
    put(PR['RACE'], 0, 'Race', 4, hfont, GREEN)
    put(PR['LAP'], 0, 'Lap', font=lfont, fill=HDR); put(PR['LAP'], 1, '1 / 3', fmt='@', border=under)
    put(PR['LAP'], 2, 'Place', font=lfont, fill=HDR); put(PR['LAP'], 3, '6th of 6', fmt='@', border=under)
    put(PR['TIME'], 0, 'Time', font=lfont, fill=HDR); put(PR['TIME'], 1, '0:00.0', fmt='@', border=under)
    put(PR['TIME'], 2, 'km/h', font=lfont, fill=HDR); put(PR['TIME'], 3, 0, align='right', border=under)
    put(PR['SPEED'], 0, 'SPEED', font=bfont, fill=HDR)
    put(PR['SPEED'], 1, 100, font=infont, fill=INPUT, align='right', border=thin('C9B458'))
    put(PR['SPEED'], 2, 'LAPS', font=bfont, fill=HDR)
    put(PR['SPEED'], 3, 3, font=infont, fill=INPUT, align='right', border=thin('C9B458'))
    put(PR['ITEM'], 0, 'Item', font=lfont, fill=HDR); put(PR['ITEM'], 1, '(none)', 3, fmt='@', border=under)
    for i, t in enumerate(('#', 'Racer', 'Lap', 'Status')):
        put(PR['RHEAD'], i, t, font=hfont, fill=GREEN)
    for k in range(6):
        r = PR['RACERS'] + 2 * k
        put(r, 0, k + 1, align='center', border=under)
        put(r, 1, NAMES[(k + 1) % 6], fmt='@', border=under)
        put(r, 2, 1, align='center', border=under)
        put(r, 3, '', fmt='@', border=under)
    racers = '%s%d:%s%d' % (L(0), PR['RACERS'], L(3), PR['RACERS'] + 11)
    ws.conditional_formatting.add(racers, FormulaRule(formula=['$%s%d="You"' % (L(1), PR['RACERS'])],
                                                      fill=solid(GREEN_SOFT), font=Font(name='Calibri', bold=True)))
    for i, t in enumerate(('Seeker', 'From', 'Target', 'ETA')):
        put(PR['SHEAD'], i, t, font=hfont, fill=GREEN)
    for k in range(3):
        r = PR['SEEK'] + 2 * k
        put(r, 0, '', fmt='@', border=under); put(r, 1, '', fmt='@', border=under)
        put(r, 2, '', font=infont, fill=INPUT, border=thin('C9B458'))
        put(r, 3, '', fmt='@', align='right', border=under)
    put(PR['MSG'], 0, 'Double-click START (or the track) to race.', 4,
        Font(name='Calibri', size=10, italic=True), NOTE, fmt='@')
    put(PR['BTN'], 0, 'START  (double-click)', 2, Font(name='Calibri', size=11, bold=True, color='FFFFFF'),
        GREEN, align='center')
    put(PR['BTN'], 2, 'ITEM', 1, Font(name='Calibri', size=10, bold=True, color='FFFFFF'), 'E08A00', align='center')
    put(PR['BTN'], 3, 'UNDO', 1, Font(name='Calibri', size=10, bold=True, color='FFFFFF'), '3A6FD8', align='center')
    put(PR['CHEAT'], 0, 'Cheats', font=lfont, fill=HDR); put(PR['CHEAT'], 1, 0, align='right', border=under)
    put(PR['CHEAT'], 2, 'Best', font=lfont, fill=HDR); put(PR['CHEAT'], 3, '(none yet)', fmt='@', border=under)
    helpf = Font(name='Calibri', size=9, color=MUTE)
    put(PR['HELP'], 0, '← → steer · ↑ gas · ↓ brake · Space item', 4, helpf)
    put(PR['HELP'] + 2, 0, 'Ctrl+Z undo · Esc stops the macro · Mac: ITEM / UNDO cells', 4, helpf)
    put(PR['HELP'] + 4, 0, 'Cheats: 999 in SPEED · View › Freeze Panes · edit a Target', 4, helpf)

    targets = DataValidation(type='list', formula1='"%s"' % ','.join(NAMES), allow_blank=True,
                             showErrorMessage=True, errorTitle='Cell Kart',
                             error='Pick a racer: ' + ', '.join(NAMES) + '.')
    targets.add('%s%d:%s%d' % (L(2), PR['SEEK'], L(2), PR['SEEK'] + 5))
    ws.add_data_validation(targets)
    laps = DataValidation(type='whole', operator='between', formula1='1', formula2='9', showErrorMessage=True,
                          errorTitle='Cell Kart', error='LAPS is a whole number from 1 to 9.')
    laps.add('%s%d' % (L(3), PR['SPEED']))
    ws.add_data_validation(laps)
    for name, ref in (('SPEED', (1, PR['SPEED'])), ('LAPS', (3, PR['SPEED'])), ('START', (0, PR['BTN']))):
        wb.defined_names[name] = DefinedName(name, attr_text="'%s'!$%s$%d" % (RACE_SHEET, L(ref[0]), ref[1]))

    note = ws.cell(ROW0 + GH + 2, 2, 'Nothing moving after you double-click START? Macros are off: see the '
                                     '"How to play" sheet (right-click the file, Properties, Unblock; then '
                                     'reopen and click Enable Content).')
    note.font = Font(name='Calibri', size=10, color='A1121D')
    ws.print_area = 'A1:%s%d' % (L(4), ROW0 + GH + 2)
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.sheet_view.selection[0].activeCell = '%s%d' % (L(0), PR['BTN'])
    ws.sheet_view.selection[0].sqref = '%s%d' % (L(0), PR['BTN'])

    build_results(wb.create_sheet(RESULTS_SHEET))
    build_how(wb.create_sheet(HOW_SHEET))
    build_data(wb.create_sheet(DATA_SHEET), palette, segs, boxes, stars)
    wb.active = 0
    tmp = out_path + '.tmp.xlsx'
    wb.save(tmp)
    package(tmp, out_path, build_vba())
    os.remove(tmp)
    return marks

def build_results(ws):
    ws.sheet_properties.codeName = 'Sheet2'
    for col, w in zip('ABCD', (12, 18, 16, 34)):
        ws.column_dimensions[col].width = w
    ws['A1'] = 'No results yet. Finish a race and the standings land here.'
    ws['A1'].font = Font(name='Calibri', size=14, bold=True, color=GREEN)
    hfont = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
    for i, t in enumerate(('Place', 'Racer', 'Time', 'Note')):
        c = ws.cell(RES['HEAD'], i + 1, t); c.font = hfont; c.fill = solid(GREEN)
    for r in range(RES['TABLE'], RES['TABLE'] + 6):
        for c in range(1, 5):
            ws.cell(r, c).number_format = '@'
            ws.cell(r, c).border = Border(bottom=Side(style='thin', color=LINE))
    for i, t in enumerate(('Cheat log', '', 'Count', '')):
        c = ws.cell(RES['CHEAD'], i + 1, t or None); c.font = hfont; c.fill = solid(GREEN)
    for i, t in enumerate(('SPEED edits', 'Freeze Panes', 'Seeker redirects', 'Undos', 'Inserted rows')):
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
    b = ws.cell(RES['BTN'], 3, 'Clean race: SPEED back to 100 (double-click)')
    b.font = Font(name='Calibri', bold=True, color=GREEN); b.fill = solid(GREEN_SOFT); ws.cell(RES['BTN'], 4).fill = solid(GREEN_SOFT)
    ws.merge_cells('C%d:D%d' % (RES['BTN'], RES['BTN']))
    ws.row_dimensions[RES['BTN']].height = 24
    for c in (a, b):
        c.alignment = Alignment(horizontal='center', vertical='center')

HOW = [
    ('t', 'How to play Cell Kart'),
    ('p', 'Six racers, three laps (change LAPS to taste). The track is drawn in cells; the race data lives in the '
          'cells beside it. Every pixel is a cell holding a palette number, and conditional formatting paints it.'),
    ('h', 'Turn the macros on first', '', ''),
    ('r', '1. Unblock the file', 'Windows: right-click CellKart.xlsm, Properties, tick Unblock, OK.',
     'Files downloaded from the internet have their macros blocked until you do this.'),
    ('r', '2. Enable Content', 'Open the file and click Enable Content on the yellow bar.',
     'On a Mac, click Enable Macros when Excel asks.'),
    ('r', '3. Race', 'On the Race sheet, double-click START (or the track).',
     'Needs desktop Excel for Windows or Mac. Excel on the web, iPhone and iPad cannot run macros.'),
    ('h', 'Do this', 'Keys', 'What happens'),
    ('r', 'Drive', 'Left and Right arrows', 'Steer. Grass slows you down.'),
    ('r', 'Gas and brake', 'Up and Down arrows', 'On a Mac the gas is automatic; Down brakes.'),
    ('r', 'Item cells', 'Drive through a + cell', 'You get a Seeker or a Fill Down boost.'),
    ('r', 'Use your item', 'Space, or double-click ITEM', 'A Seeker flies at the racer named in its Target cell.'),
    ('r', 'Stop the race', 'Esc', 'Stops the macro. Double-click START to race again.'),
    ('h', 'Cheat codes', "It's a spreadsheet, so...", ''),
    ('r', 'Speed is a cell', 'Select SPEED, type 999, press Enter',
     'Formulas work too: =500+499 or =MAX(999,1). The race pauses while you type.'),
    ('r', 'Freeze Panes', 'View > Freeze Panes > Freeze Panes',
     'Every other racer stops dead until you Unfreeze Panes.'),
    ('r', 'Seekers are rows', "Change a seeker's Target cell",
     'Pick a name from the list. It turns around and hits whoever you picked, even if it was fired at you.'),
    ('r', 'Insert a row', 'Type a name in an empty Target cell', 'A free seeker, no item cell needed.'),
    ('r', 'Undo', 'Ctrl+Z, or double-click UNDO', 'Rewinds you 2 seconds. Use it when you fall off the Causeway.'),
    ('h', 'Also', '', ''),
    ('r', 'The Causeway', 'Half-way round the lap',
     'A colour-scale bridge in the night sky with no edges. Drive off it and you fall.'),
    ('r', 'Any pixel', 'Click a cell on the track', 'Its value is a palette number. Conditional formatting does the rest.'),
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
            ws.row_dimensions[r].height = 32
        elif kind == 'h':
            r += kind == 'h' and r > 3
            for i, t in enumerate(row[1:]):
                c = ws.cell(r, i + 1, t or None)
                c.font = hfont
                c.fill = solid(GREEN)
        else:
            lines = 1
            for i, t in enumerate(row[1:]):
                c = ws.cell(r, i + 1, t)
                c.alignment = Alignment(wrap_text=True, vertical='top')
                c.border = Border(bottom=Side(style='thin', color=LINE))
                lines = max(lines, math.ceil(len(t) / ((26, 44, 70)[i] * 1.05)))
            ws.row_dimensions[r].height = 15 * lines + 2
            ws.cell(r, 1).font = Font(name='Calibri', bold=True)
            if row[2].startswith(('Select SPEED', 'Windows:')):
                ws.cell(r, 2).fill = solid(INPUT)
        r += 1

def build_data(ws, palette, segs, boxes, stars):
    ws.sheet_properties.codeName = 'Sheet4'
    ws.sheet_state = 'veryHidden'
    ws.cell(1, 1, len(palette))
    for i, c in enumerate(palette):
        ws.cell(2, i + 1, bgr(c))
    maxp = max(S['w'] * S['h'] for S in SPRITES)
    for i, v in enumerate((len(segs), len(boxes), len(SPRITES), maxp)):
        ws.cell(3, i + 1, v)
    ws.cell(4, 1, 0); ws.cell(4, 2, 0)          # best clean, best any (seconds)
    for i, (pos, x) in enumerate(boxes):
        ws.cell(5, i + 1, pos); ws.cell(6, i + 1, x)
    for i, (sx, sy, b) in enumerate(stars):
        ws.cell(7, i + 1, round(sx, 4)); ws.cell(8, i + 1, sy); ws.cell(9, i + 1, round(b, 4))
    for s in segs:
        r = 11 + s['i']
        spr = s['spr'] + [(-1, 0, 0)] * (2 - len(s['spr']))
        vals = [round(s['curve'], 6), round(s['y1'], 4), round(s['y2'], 4), int(s['vd']), round(s['night'], 4),
                int(s['fin'])]
        for S, off, k in spr:
            vals += [S, round(off, 4), round(k, 4)]
        for j, v in enumerate(vals):
            ws.cell(r, j + 1, v)
    for i, S in enumerate(SPRITES):
        r = 11 + i
        ws.cell(r, 14, S['w']); ws.cell(r, 15, S['h'])
        for j, c in enumerate(S['px']):
            ws.cell(r, 16 + j, -1 if c is None else bgr(c))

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
    palette = load_palette()
    tf = os.path.join(HERE, 'title_frame.json')
    title = json.load(open(tf)) if os.path.exists(tf) else None
    if title and max(title) > len(palette):
        title = None
    marks = build_workbook(palette, title, out)
    print('wrote', os.path.abspath(out), 'palette', len(palette), 'sprites', len(SPRITES), marks)

if __name__ == '__main__':
    main()

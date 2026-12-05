"""Make Cell Kart's art: the sprite atlas and the space sky.

    node render_karts.js three.min.js RENDERS     # the 3D renders (once)
    python3 make_art.py RENDERS                   # writes art/atlas.png, art/atlas.json, art/sky.png

Karts, item cells, cubes and rocks come from the three.js renders; the HUD,
signs, arches and effects are drawn here with PIL; the sky is procedural.
Every sprite ends up as plain RGBA pixels at the size it is shown in the
160 x 90 cell grid. build_xlsm.py packs them into the workbook.
"""
import json
import math
import os
import sys

import numpy as np
from PIL import Image, ImageDraw, ImageEnhance, ImageFilter, ImageFont

HERE = os.path.dirname(os.path.abspath(__file__))
ART = os.path.join(HERE, 'art')
FONT = '/usr/share/fonts/opentype/inter/Inter-BlackItalic.otf'
FONT_B = '/usr/share/fonts/opentype/inter/Inter-ExtraBoldItalic.otf'
OUTLINE = (16, 12, 38, 255)
SKY_W, SKY_H, HORY = 640, 90, 34

SPR = {}          # name -> dict(img=RGBA Image, ax, ay, mode)  mode 0 opaque, 1 additive


def add(name, img, ax=None, ay=None, mode=0, extra=None):
    if ax is None:
        ax = img.width / 2
    if ay is None:
        ay = img.height
    SPR[name] = dict(img=img, ax=ax, ay=ay, mode=mode, extra=extra or {})


# ------------------------------------------------------------------ helpers
def harden(img, thr=110):
    """Binary alpha: pixels are either a cell colour or transparent."""
    a = np.array(img.convert('RGBA'))
    a[..., 3] = np.where(a[..., 3] >= thr, 255, 0)
    a[a[..., 3] == 0] = 0
    return Image.fromarray(a, 'RGBA')


def outline(img, col=OUTLINE, sides='all'):
    a = np.array(img)
    m = a[..., 3] > 0
    n = np.zeros_like(m)
    n[1:] |= m[:-1]; n[:-1] |= m[1:]; n[:, 1:] |= m[:, :-1]; n[:, :-1] |= m[:, 1:]
    ring = n & ~m
    a[ring] = col
    return Image.fromarray(a, 'RGBA')


def pad(img, p=1):
    out = Image.new('RGBA', (img.width + 2 * p, img.height + 2 * p))
    out.paste(img, (p, p))
    return out


def crop(img, ax, ay):
    bb = img.getbbox()
    if not bb:
        return img, ax, ay
    return img.crop(bb), ax - bb[0], ay - bb[1]


def down(big, ss):
    """Area-average a supersampled RGBA render (premultiplied) down by ss."""
    a = np.array(big.convert('RGBA')).astype(np.float64) / 255
    h, w = a.shape[0] // ss * ss, a.shape[1] // ss * ss
    a = a[:h, :w]
    rgb = a[..., :3] * a[..., 3:4]
    rgb = rgb.reshape(h // ss, ss, w // ss, ss, 3).mean((1, 3))
    al = a[..., 3].reshape(h // ss, ss, w // ss, ss).mean((1, 3))
    out = np.zeros((h // ss, w // ss, 4))
    nz = al > 1e-6
    out[nz, :3] = rgb[nz] / al[nz, None]
    out[..., 3] = al
    return Image.fromarray((np.clip(out, 0, 1) * 255).astype(np.uint8), 'RGBA')


def punch(img, sat=1.25, con=1.12):
    rgb = img.convert('RGB')
    rgb = ImageEnhance.Color(rgb).enhance(sat)
    rgb = ImageEnhance.Contrast(rgb).enhance(con)
    out = rgb.convert('RGBA')
    out.putalpha(img.getchannel('A'))
    return out


def font(size, path=FONT):
    return ImageFont.truetype(path, size)


def grad_text(text, size, stops, stroke=2, inner=None, ss=4, path=FONT, spacing=0):
    """Text with a vertical gradient fill and a dark outline, rendered big then shrunk."""
    f = font(size * ss, path)
    pad_ = (stroke + 2) * ss
    bb = f.getbbox(text)
    w = bb[2] - bb[0] + 2 * pad_ + spacing * ss * len(text)
    h = bb[3] - bb[1] + 2 * pad_
    mask = Image.new('L', (w, h))
    d = ImageDraw.Draw(mask)
    x = pad_ - bb[0]
    for ch in text:
        d.text((x, pad_ - bb[1]), ch, font=f, fill=255)
        x += f.getlength(ch) + spacing * ss
    # gradient
    g = np.zeros((h, w, 3))
    ys = np.linspace(0, 1, h)
    top, bot = pad_ / h, 1 - pad_ / h
    t = np.clip((ys - top) / (bot - top), 0, 1)
    pos = [p for p, _ in stops]
    for ch in range(3):
        g[:, :, ch] = np.interp(t, pos, [c[ch] for _, c in stops])[:, None]
    fill = Image.fromarray(g.astype(np.uint8), 'RGB').convert('RGBA')
    fill.putalpha(mask)
    out = Image.new('RGBA', (w, h))
    o = mask.filter(ImageFilter.MaxFilter(stroke * 2 * ss + 1))
    dark = Image.new('RGBA', (w, h), OUTLINE)
    dark.putalpha(o)
    out.alpha_composite(dark)
    if inner:
        i2 = mask.filter(ImageFilter.MaxFilter(max(3, ss + 1)))
        lt = Image.new('RGBA', (w, h), inner)
        lt.putalpha(i2)
        out.alpha_composite(lt)
    out.alpha_composite(fill)
    small = out.resize((max(1, round(w / ss)), max(1, round(h / ss))), Image.LANCZOS)
    small, _, _ = crop(harden(small, 100), 0, 0)
    return small


GOLD = [(0, (255, 251, 200)), (0.45, (255, 205, 40)), (1, (255, 120, 10))]
BLUE = [(0, (235, 250, 255)), (0.45, (110, 200, 255)), (1, (30, 100, 230))]
WHITE = [(0, (255, 255, 255)), (1, (220, 230, 255))]
RED = [(0, (255, 220, 220)), (0.5, (255, 70, 80)), (1, (190, 10, 40))]
ICE = [(0, (255, 255, 255)), (0.5, (170, 235, 255)), (1, (80, 170, 255))]
LIME = [(0, (240, 255, 220)), (0.5, (120, 255, 140)), (1, (20, 190, 90))]


# ------------------------------------------------------------------ 3D renders
def from_renders(rdir):
    meta = json.load(open(os.path.join(rdir, 'renders.json')))
    for name, m in meta.items():
        big = Image.open(os.path.join(rdir, name + '.png')).convert('RGBA')
        ss = m['ss']
        img = down(big, ss)
        img = punch(img, 1.2, 1.1)
        img = harden(img, 105)
        ax, ay = m['ax'] / ss, m['ay'] / ss
        img, ax, ay = crop(img, ax, ay)
        img = pad(img)
        ax += 1; ay += 1
        small = name.endswith('_2') or name.endswith('_1') and not name.startswith('p_')
        if not name.endswith('_2'):
            img = outline(img)
        if name.startswith('p_'):
            ex = [[round(px / ss - m['ax'] / ss, 1), round(py / ss - m['ay'] / ss, 1)] for px, py in m['ex']]
            add('player%s' % name[2:], img, ax, ay, extra=dict(ex=ex))
        elif name.startswith('k_'):
            _, who, view, mip = name.split('_')
            add('kart_%s_%s_%s' % (who, view, mip), img, ax, ay)
        else:
            add(name, img, ax, ay)
        del small


# ------------------------------------------------------------------ HUD
def hud():
    for n in range(1, 7):
        suf = {1: 'st', 2: 'nd', 3: 'rd'}.get(n, 'th')
        stops = GOLD if n == 1 else BLUE
        num = grad_text(str(n), 30, stops, stroke=2, inner=(255, 255, 255, 255))
        s = grad_text(suf, 13, stops, stroke=2, inner=(255, 255, 255, 255))
        w = num.width + s.width - 2
        img = Image.new('RGBA', (w, num.height))
        img.alpha_composite(num, (0, 0))
        img.alpha_composite(s, (num.width - 2, num.height - s.height - 1))
        add('place%d' % n, img, 0, 0)
    for ch, nm in [(str(i), str(i)) for i in range(10)] + [('/', 'sl'), (':', 'co'), ('.', 'dt'), ('x', 'x')]:
        add('d_' + nm, grad_text(ch, 11, WHITE, stroke=1, path=FONT_B), 0, 0)
    for ch, nm in [(str(i), str(i)) for i in range(10)] + [('/', 'sl')]:
        add('m_' + nm, grad_text(ch, 15, WHITE, stroke=2, inner=None), 0, 0)
    words = [('GO!', 26, LIME), ('FINAL LAP', 15, GOLD), ('FINISH!', 18, GOLD), ('#REF!', 18, RED),
             ('#FALL!', 18, RED), ('LAP', 15, WHITE), ('CELL KART', 22, GOLD), ('3', 34, GOLD), ('2', 34, GOLD),
             ('1', 34, GOLD), ('CTRL+Z TO UNDO', 10, WHITE), ('PANES FROZEN', 11, ICE), ('UNDO', 13, ICE),
             ('BOOST', 13, GOLD), ('DOUBLE-CLICK START', 10, WHITE), ('SEEKER INCOMING', 10, RED),
             ('YOU WIN!', 18, GOLD), ('SPEED 999', 13, RED)]
    for w, sz, st in words:
        key = 'w_' + ''.join(ch if ch.isalnum() else '_' for ch in w)
        add(key, grad_text(w, sz, st, stroke=2 if sz > 12 else 1, inner=(255, 255, 255, 255) if sz > 12 else None,
                           path=FONT if sz > 12 else FONT_B), 0, 0)
    # coin icon
    ss = 8
    img = Image.new('RGBA', (11 * ss, 11 * ss))
    d = ImageDraw.Draw(img)
    d.ellipse((0, 0, 11 * ss - 1, 11 * ss - 1), fill=OUTLINE)
    d.ellipse((ss, ss, 10 * ss, 10 * ss), fill=(255, 196, 30))
    d.ellipse((2 * ss, 1.5 * ss, 9 * ss, 8.5 * ss), fill=(255, 226, 90))
    d.rectangle((4.8 * ss, 3 * ss, 6.2 * ss, 8 * ss), fill=(200, 120, 0))
    add('i_coin', harden(img.resize((11, 11), Image.LANCZOS), 100), 0, 0)
    # flag icon
    img = Image.new('RGBA', (11, 12))
    d = ImageDraw.Draw(img)
    d.rectangle((0, 0, 1, 11), fill=(230, 230, 240))
    for y in range(4):
        for x in range(4):
            d.rectangle((2 + x * 2, y * 2, 3 + x * 2, 1 + y * 2), fill=(250, 250, 255) if (x + y) % 2 else (20, 20, 30))
    add('i_flag', outline(pad(img)), 0, 0)
    # item frame: a rounded glass box
    ss = 8
    W = 26
    img = Image.new('RGBA', (W * ss, W * ss))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((0, 0, W * ss - 1, W * ss - 1), radius=6 * ss, fill=OUTLINE)
    d.rounded_rectangle((ss, ss, (W - 1) * ss, (W - 1) * ss), radius=5 * ss, fill=(235, 240, 255))
    d.rounded_rectangle((2.5 * ss, 2.5 * ss, (W - 2.5) * ss, (W - 2.5) * ss), radius=4 * ss, fill=(38, 30, 80))
    d.rounded_rectangle((2.5 * ss, 2.5 * ss, (W - 2.5) * ss, (W / 2) * ss), radius=4 * ss, fill=(58, 48, 112))
    add('i_frame', harden(img.resize((W, W), Image.LANCZOS), 100), 0, 0)
    # item icons
    add('i_seeker', seeker_row(18, 8), 0, 0)
    sig = grad_text('Σ', 17, GOLD, stroke=1, inner=(255, 255, 255, 255), path='/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf')
    add('i_boost', sig, 0, 0)


def seeker_row(w, h):
    """The seeker in the track view: a red spreadsheet row, cells and all."""
    ss = 8
    img = Image.new('RGBA', (w * ss, h * ss))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((0, 0, w * ss - 1, h * ss - 1), radius=2 * ss, fill=OUTLINE)
    d.rounded_rectangle((ss, ss, (w - 1) * ss, (h - 1) * ss), radius=1.5 * ss, fill=(235, 40, 60))
    d.rectangle((ss * 1.5, ss * 1.3, (w - 1.5) * ss, ss * 2.6), fill=(255, 140, 150))
    for k in range(1, 4):
        x = ss + (w - 2) * ss * k / 4
        d.rectangle((x - ss * 0.45, ss, x + ss * 0.45, (h - 1) * ss), fill=(130, 0, 20))
    return harden(img.resize((w, h), Image.LANCZOS), 100)


# ------------------------------------------------------------------ scenery and effects
def glow_blob(w, h, col, power=2.0):
    ys, xs = np.mgrid[0:h, 0:w]
    dx = (xs + 0.5 - w / 2) / (w / 2)
    dy = (ys + 0.5 - h / 2) / (h / 2)
    r = np.sqrt(dx * dx + dy * dy)
    k = np.clip(1 - r, 0, 1) ** power
    a = np.zeros((h, w, 4), np.uint8)
    for i in range(3):
        a[..., i] = np.clip(col[i] * k, 0, 255)
    a[..., 3] = 255
    return Image.fromarray(a, 'RGBA')


def neon_arch(w, h, c1, c2):
    """An additive glowing arch: a half ring, brightest in its core."""
    ys, xs = np.mgrid[0:h, 0:w].astype(float)
    cx, cy = w / 2, h - 1
    R = min(w / 2, h) * 0.86
    r = np.hypot(xs + 0.5 - cx, (ys + 0.5 - cy) * (w / 2) / h * 0.98)
    d = np.abs(r - R)
    core = np.clip(1 - d / 1.4, 0, 1)
    halo = np.clip(1 - d / 6.0, 0, 1) ** 2 * 0.55
    ang = np.clip(np.arctan2(cy - ys, xs - cx) / math.pi, 0, 1)
    out = np.zeros((h, w, 4))
    for i in range(3):
        base = c1[i] + (c2[i] - c1[i]) * ang
        out[..., i] = base * halo + (base * 0.4 + 255 * 0.6) * core
    out[..., 3] = 255
    out[ys > cy - 1] = (0, 0, 0, 255)
    return Image.fromarray(np.clip(out, 0, 255).astype(np.uint8), 'RGBA')


def gantry():
    W, H = 132, 66
    ss = 4
    img = Image.new('RGBA', (W * ss, H * ss))
    d = ImageDraw.Draw(img)
    pw = 7
    for x0 in (0, W - pw):
        d.rectangle((x0 * ss, 10 * ss, (x0 + pw) * ss - 1, H * ss - 1), fill=OUTLINE)
        d.rectangle(((x0 + 1) * ss, 10 * ss, (x0 + pw - 1) * ss - 1, H * ss - 1), fill=(46, 210, 120))
        d.rectangle(((x0 + 1) * ss, 10 * ss, (x0 + 2.5) * ss, H * ss - 1), fill=(150, 255, 190))
    d.rectangle((0, 0, W * ss - 1, 16 * ss), fill=OUTLINE)
    d.rectangle((ss, ss, (W - 1) * ss - 1, 15 * ss), fill=(20, 110, 70))
    for i in range(0, W - 2, 4):
        for j in range(2):
            if (i // 4 + j) % 2 == 0:
                d.rectangle(((1 + i) * ss, (11 + j * 2) * ss, (5 + i) * ss - 1, (13 + j * 2) * ss - 1), fill=(245, 245, 250))
            else:
                d.rectangle(((1 + i) * ss, (11 + j * 2) * ss, (5 + i) * ss - 1, (13 + j * 2) * ss - 1), fill=(22, 22, 30))
    f = font(9 * ss, FONT)
    t = '=START()'
    tw = f.getlength(t)
    d.text(((W * ss - tw) / 2, 0.5 * ss), t, font=f, fill=(255, 255, 255))
    small = harden(img.resize((W, H), Image.LANCZOS), 100)
    add('gantry', small, W / 2, H)


def neon_sign(text, col):
    f = font(40, FONT_B)
    bb = f.getbbox(text)
    tw, th = bb[2] - bb[0], bb[3] - bb[1]
    W, H = tw + 36, th + 30
    img = Image.new('RGBA', (W, H + 40))
    d = ImageDraw.Draw(img)
    d.rectangle((W // 2 - 4, H, W // 2 + 4, H + 40), fill=(70, 66, 96))
    d.rounded_rectangle((0, 0, W - 1, H - 1), radius=10, fill=OUTLINE)
    d.rounded_rectangle((4, 4, W - 5, H - 5), radius=8, fill=(26, 18, 56))
    glow = Image.new('L', img.size)
    ImageDraw.Draw(glow).text((18 - bb[0], 15 - bb[1]), text, font=f, fill=255)
    halo = glow.filter(ImageFilter.GaussianBlur(5))
    hc = Image.new('RGBA', img.size, col + (255,))
    hc.putalpha(halo.point(lambda v: min(255, v * 2)))
    img.alpha_composite(hc)
    core = Image.new('RGBA', img.size, tuple(min(255, c + 140) for c in col) + (255,))
    core.putalpha(glow)
    img.alpha_composite(core)
    k = 6
    small = harden(img.resize((W // k, (H + 40) // k), Image.LANCZOS), 120)
    return small


def scenery():
    add('arch_pink', neon_arch(120, 64, (255, 60, 200), (90, 220, 255)), 60, 64, mode=1)
    add('arch_cyan', neon_arch(120, 64, (60, 255, 220), (160, 90, 255)), 60, 64, mode=1)
    gantry()
    for i, (t, c) in enumerate([('=SUM(SPEED)', (60, 255, 160)), ('#N/A', (255, 80, 120)), ('VLOOKUP', (90, 200, 255)),
                                ('Ctrl+Z', (255, 210, 60)), ('=RAND()', (200, 120, 255)), ('#DIV/0!', (255, 120, 60))]):
        s = neon_sign(t, c)
        add('sign%d' % i, outline(pad(s)), s.width / 2 + 1, s.height + 1)
    add('seeker', outline(pad(seeker_row(26, 10))), 14, 12)
    add('seekglow', glow_blob(40, 22, (255, 40, 70), 1.6), 20, 16, mode=1)
    add('itemglow', glow_blob(30, 30, (190, 120, 255), 1.8), 15, 26, mode=1)
    add('flame0', glow_blob(7, 8, (255, 160, 40), 1.2), 3.5, 2, mode=1)
    add('flame1', glow_blob(6, 10, (255, 200, 80), 1.1), 3, 2, mode=1)
    add('boost0', glow_blob(10, 12, (120, 200, 255), 1.0), 5, 2, mode=1)
    add('boost1', glow_blob(9, 15, (200, 240, 255), 0.9), 4.5, 2, mode=1)
    add('spark', glow_blob(5, 5, (255, 240, 180), 0.8), 2.5, 2.5, mode=1)
    add('frost', glow_blob(30, 20, (90, 170, 255), 1.4), 15, 18, mode=1)
    # coins: face and edge
    ss = 8
    for nm, w in (('coin0', 10), ('coin1', 4)):
        img = Image.new('RGBA', (w * ss, 10 * ss))
        d = ImageDraw.Draw(img)
        d.ellipse((0, 0, w * ss - 1, 10 * ss - 1), fill=OUTLINE)
        d.ellipse((ss * 0.9, ss * 0.9, (w - 0.9) * ss, 9.1 * ss), fill=(255, 190, 20))
        d.ellipse((ss * 1.5, ss * 1.2, (w - 1.5) * ss, 7.6 * ss), fill=(255, 232, 110))
        if w > 6:
            d.rectangle((4.4 * ss, 2.6 * ss, 5.6 * ss, 7.4 * ss), fill=(205, 125, 0))
        add(nm, harden(img.resize((w, 10), Image.LANCZOS), 100), w / 2, 10)


# ------------------------------------------------------------------ sky
def fbm(h, w, seed, octaves=5, falloff=2.1):
    rng = np.random.default_rng(seed)
    noise = rng.standard_normal((h, w))
    F = np.fft.fft2(noise)
    fy = np.fft.fftfreq(h)[:, None]
    fx = np.fft.fftfreq(w)[None, :]
    f = np.sqrt(fx * fx + (fy * h / w * 2.2) ** 2) + 1e-4
    F *= f ** (-falloff)
    F[0, 0] = 0
    out = np.real(np.fft.ifft2(F))
    out = (out - out.min()) / (out.max() - out.min())
    return out


def sky():
    W, H = SKY_W, SKY_H
    ys = np.arange(H)[:, None].astype(float)
    xs = np.arange(W)[None, :].astype(float)
    img = np.zeros((H, W, 3))
    # base gradient: deep navy at the top, purple haze at the horizon, dark void below
    def lerp(a, b, t):
        return np.array(a)[None, None, :] * (1 - t[..., None]) + np.array(b)[None, None, :] * t[..., None]
    t_up = np.clip(ys / HORY, 0, 1) ** 1.6 * np.ones((1, W))
    up = lerp((6, 5, 26), (70, 26, 110), t_up)
    t_dn = np.clip((ys - HORY) / (H - HORY), 0, 1) ** 0.6 * np.ones((1, W))
    dn = lerp((58, 20, 96), (6, 3, 18), t_dn)
    img = np.where((ys < HORY)[..., None] * np.ones((1, W, 1)), up, dn)
    # nebula: three tileable noise fields in magenta, blue and teal
    n1 = fbm(H, W, 11, falloff=1.9)
    n2 = fbm(H, W, 23, falloff=2.0)
    n3 = fbm(H, W, 37, falloff=2.4)
    band = np.exp(-((ys - HORY + 10) / 22) ** 2)
    m = np.clip((n1 - 0.45) * 2.6, 0, 1) ** 1.5 * band
    b = np.clip((n2 - 0.5) * 2.4, 0, 1) ** 1.4 * (0.4 + 0.6 * np.exp(-((ys - 12) / 18) ** 2))
    c = np.clip((n3 - 0.55) * 3.0, 0, 1) ** 1.6 * band
    img += m[..., None] * np.array([210, 50, 170]) * 0.85
    img += b[..., None] * np.array([40, 70, 200]) * 0.8
    img += c[..., None] * np.array([30, 190, 210]) * 0.55
    # horizon glow line
    img += np.exp(-((ys - HORY) / 4.5) ** 2)[..., None] * np.array([255, 90, 200]) * 0.22
    # stars
    rng = np.random.default_rng(5)
    for _ in range(520):
        x, y = rng.integers(0, W), rng.integers(0, H)
        if abs(y - HORY) < 2:
            continue
        br = rng.random() ** 2.2
        col = np.array([255, 255, 255]) * (0.35 + 0.65 * br)
        tint = rng.integers(0, 3)
        if tint == 0:
            col *= np.array([0.8, 0.9, 1.0])
        elif tint == 1:
            col *= np.array([1.0, 0.92, 0.8])
        img[y, x] = np.maximum(img[y, x], col)
        if br > 0.75:
            for dx, dy in ((1, 0), (-1, 0), (0, 1), (0, -1)):
                yy, xx = y + dy, (x + dx) % W
                if 0 <= yy < H:
                    img[yy, xx] = np.maximum(img[yy, xx], col * 0.45)
    # the big planet, low on the horizon
    def planet(cx, cy, R, base, shade, band_col, ring=False):
        nonlocal img
        yy, xx = np.mgrid[0:H, 0:W].astype(float)
        dxw = (xx - cx + W / 2) % W - W / 2
        r = np.hypot(dxw, yy - cy)
        inside = r < R
        nz = np.sqrt(np.clip(1 - (r / R) ** 2, 0, 1))
        lx, ly = -0.55, -0.45
        light = np.clip((dxw / R) * lx + ((yy - cy) / R) * ly + nz * 0.7, 0, 1)
        bands = 0.5 + 0.5 * np.sin((yy - cy) / R * 9 + np.sin(dxw / R * 3) * 0.8)
        col = np.array(base)[None, None] * (0.25 + 0.95 * light[..., None])
        col = col * (1 - 0.3 * bands[..., None]) + np.array(band_col)[None, None] * 0.3 * bands[..., None] * light[..., None]
        col += np.array(shade)[None, None] * (1 - nz[..., None]) ** 3 * 0.8
        img = np.where(inside[..., None], col, img)
        atm = np.clip(1 - np.abs(r - R) / 3.5, 0, 1) ** 2 * (r >= R)
        img += atm[..., None] * np.array(shade) * 0.8
        if ring:
            e = np.hypot(dxw / (R * 2.1), (yy - cy) / (R * 0.45))
            rg = (np.abs(e - 1) < 0.07) & ~((yy < cy) & inside)
            img[rg] = img[rg] * 0.3 + np.array([230, 200, 160]) * 0.7
    planet(452, HORY + 6, 34, (40, 120, 220), (120, 220, 255), (40, 200, 160))
    planet(150, 13, 7, (230, 150, 90), (255, 190, 120), (200, 90, 60), ring=True)
    planet(560, 9, 3.2, (200, 210, 230), (220, 230, 255), (150, 160, 190))
    img = np.clip(img, 0, 255).astype(np.uint8)
    return Image.fromarray(img, 'RGB')


# ------------------------------------------------------------------ atlas
def pack():
    names = sorted(SPR, key=lambda n: -SPR[n]['img'].height)
    W = 512
    x = y = rowh = 0
    pos = {}
    for n in names:
        im = SPR[n]['img']
        if x + im.width > W:
            x = 0
            y += rowh + 1
            rowh = 0
        pos[n] = (x, y)
        x += im.width + 1
        rowh = max(rowh, im.height)
    atlas = Image.new('RGBA', (W, y + rowh + 1))
    meta = {}
    for n in names:
        s = SPR[n]
        atlas.paste(s['img'], pos[n])
        meta[n] = dict(x=pos[n][0], y=pos[n][1], w=s['img'].width, h=s['img'].height,
                       ax=round(s['ax'], 2), ay=round(s['ay'], 2), mode=s['mode'], **s['extra'])
    return atlas, meta


def main():
    rdir = sys.argv[1]
    os.makedirs(ART, exist_ok=True)
    from_renders(rdir)
    hud()
    scenery()
    atlas, meta = pack()
    atlas.save(os.path.join(ART, 'atlas.png'))
    json.dump(meta, open(os.path.join(ART, 'atlas.json'), 'w'), indent=0, sort_keys=True)
    sky().save(os.path.join(ART, 'sky.png'))
    print('atlas', atlas.size, len(meta), 'sprites;', sum(m['w'] * m['h'] for m in meta.values()), 'pixels')


if __name__ == '__main__':
    main()

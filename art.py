"""Original green/violet editorial artwork + duotone photo treatment."""
import math, os, random
import numpy as np
from PIL import Image, ImageDraw, ImageFilter, ImageOps

OUT_ART = "assets/art"
OUT_IMG = "assets/img"
os.makedirs(OUT_ART, exist_ok=True)
os.makedirs(OUT_IMG, exist_ok=True)

# palette (RGB)
EMERALD = (16, 104, 78)
FOREST = (18, 61, 44)
DEEP_GREEN = (8, 46, 35)
SAGE = (142, 176, 150)
MINT = (214, 238, 224)
DEEP_VIOLET = (46, 24, 78)
ROYAL = (91, 44, 138)
LAVENDER = (190, 165, 219)
LILAC = (230, 218, 243)
MUTED = (133, 112, 156)
WHITE = (255, 255, 255)

GREENS = [EMERALD, FOREST, DEEP_GREEN, SAGE]
VIOLETS = [DEEP_VIOLET, ROYAL, LAVENDER, MUTED]


def _gradient(size, c1, c2, angle=0.0):
    w, h = size
    x = np.linspace(0, 1, w)[None, :]
    y = np.linspace(0, 1, h)[:, None]
    t = np.clip(x * math.cos(angle) + y * math.sin(angle), 0, 1)[..., None]
    a = np.array(c1, float)[None, None, :]
    b = np.array(c2, float)[None, None, :]
    return Image.fromarray((a * (1 - t) + b * t).astype(np.uint8), "RGB")


def _blob_poly(cx, cy, r, rng, lobes=3, wobble=0.16, n=520):
    """Crisp organic silhouette: base ellipse with a few smooth harmonic lobes."""
    ph = [rng.uniform(0, 2 * math.pi) for _ in range(lobes + 2)]
    amp = [rng.uniform(0.4, 0.9) / (i + 1) ** 0.55 for i in range(lobes + 2)]
    pts = []
    for i in range(n):
        t = 2 * math.pi * i / n
        rr = 1.0
        for k in range(lobes + 2):
            rr += wobble * amp[k] * math.sin((k + 2) * t + ph[k])
        pts.append((cx + r * rr * math.cos(t), cy + r * rr * 0.94 * math.sin(t)))
    return pts


def _sweep(d, x0, y0, x1, y1, bend, wmax, color):
    """Brush sweep: stamp ellipses along a quadratic bezier (stable, no self-crossing)."""
    px, py = -(y1 - y0), (x1 - x0)
    L = max(1.0, math.hypot(px, py))
    px, py = px / L, py / L
    cxp, cyp = (x0 + x1) / 2 + px * bend, (y0 + y1) / 2 + py * bend
    steps = 120
    for i in range(steps + 1):
        t = i / steps
        bx = (1 - t) ** 2 * x0 + 2 * (1 - t) * t * cxp + t ** 2 * x1
        by = (1 - t) ** 2 * y0 + 2 * (1 - t) * t * cyp + t ** 2 * y1
        rr = wmax * (0.30 + 0.70 * math.sin(math.pi * t) ** 0.5)
        d.ellipse([bx - rr, by - rr, bx + rr, by + rr], fill=color)


def make_splash(path, seed=0, w=1300, h=1300, c1=EMERALD, c2=FOREST,
                droplets=12, strokes=3, base_r=0.33, center=None, alpha=255):
    """Layered editorial paint composition: crisp silhouettes, no cross-family gradients."""
    rng = random.Random(seed)
    SS = 2
    W, H = w * SS, h * SS
    img = Image.new('RGBA', (W, H), (0, 0, 0, 0))
    cx = (center[0] if center else 0.5) * W
    cy = (center[1] if center else 0.5) * H
    r = base_r * min(W, H)

    def add_layer(poly, color, a, blur=1.1):
        m = Image.new('L', (W, H), 0)
        ImageDraw.Draw(m).polygon(poly, fill=int(a))
        if blur:
            m = m.filter(ImageFilter.GaussianBlur(blur * SS))
        lay = Image.new('RGBA', (W, H), color + (0,))
        lay.putalpha(m)
        return Image.alpha_composite(img, lay)

    # 1. main mass
    main = _blob_poly(cx, cy, r, rng, wobble=0.17)
    grad = _gradient((W, H), c1, c2, angle=rng.uniform(0, math.pi)).convert('RGBA')
    mask = Image.new('L', (W, H), 0)
    ImageDraw.Draw(mask).polygon(main, fill=alpha)
    mask = mask.filter(ImageFilter.GaussianBlur(1.0 * SS))
    body = Image.new('RGBA', (W, H), (0, 0, 0, 0))
    body.paste(grad, (0, 0), mask)
    img = Image.alpha_composite(img, body)
    # 2. sculpted highlight lobe, offset from centre
    hi = _blob_poly(cx + rng.uniform(-0.3, 0.3) * r, cy + rng.uniform(-0.28, 0.28) * r,
                    r * rng.uniform(0.46, 0.62), rng, wobble=0.12)
    img = add_layer(hi, SAGE if c1 in GREENS else LAVENDER, int(alpha * 0.7), 1.0)
    # 3. counter-family accent lobe
    acc_col = rng.choice([ROYAL, MUTED, DEEP_VIOLET]) if c1 in GREENS else rng.choice([EMERALD, FOREST, SAGE])
    acc = _blob_poly(cx + rng.uniform(-0.55, 0.55) * r, cy + rng.uniform(-0.5, 0.5) * r,
                     r * rng.uniform(0.3, 0.48), rng, wobble=0.2)
    img = add_layer(acc, acc_col, int(alpha * 0.82), 1.0)
    # 4. paint sweeps stamped into a mask first so overlapping stamps never seam
    for k in range(strokes):
        m = Image.new('L', (W, H), 0)
        dm = ImageDraw.Draw(m)
        ang = rng.uniform(0, 2 * math.pi)
        L = r * rng.uniform(0.85, 1.3)
        mx, my = cx + rng.uniform(-0.35, 0.35) * r, cy + rng.uniform(-0.35, 0.35) * r
        _sweep(dm, mx - math.cos(ang) * L / 2, my - math.sin(ang) * L / 2,
               mx + math.cos(ang) * L / 2, my + math.sin(ang) * L / 2,
               rng.uniform(-0.3, 0.3) * r, r * rng.uniform(0.10, 0.16), 255)
        m = m.filter(ImageFilter.GaussianBlur(2.2 * SS))
        col = rng.choice([SAGE, LAVENDER, MINT, LILAC, MUTED])
        lay = Image.new('RGBA', (W, H), col + (0,))
        lay.putalpha(m.point(lambda v: int(v * (0.55 if k == 0 else 0.34) * alpha / 255)))
        img = Image.alpha_composite(img, lay)
    # 4b. hairline editorial arc, offset from the mass
    lay = Image.new('RGBA', (W, H), (0, 0, 0, 0))
    d = ImageDraw.Draw(lay)
    rad = r * rng.uniform(0.95, 1.2)
    ax, ay = cx + rng.uniform(-0.3, 0.3) * r, cy + rng.uniform(-0.3, 0.3) * r
    col = SAGE if c1 in GREENS else LAVENDER
    d.arc([ax - rad, ay - rad, ax + rad, ay + rad], rng.randint(10, 80), rng.randint(150, 260),
          fill=col + (int(alpha * 0.5),), width=max(2, int(r * 0.0045)))
    lay = lay.filter(ImageFilter.GaussianBlur(0.6 * SS))
    img = Image.alpha_composite(img, lay)
    # 5. droplets, varied sizes
    lay = Image.new('RGBA', (W, H), (0, 0, 0, 0))
    d = ImageDraw.Draw(lay)
    for _ in range(droplets):
        a = rng.uniform(0, 2 * math.pi)
        dist = r * rng.uniform(0.85, 1.55)
        dx, dy = cx + math.cos(a) * dist, cy + math.sin(a) * dist
        dr = r * rng.uniform(0.012, 0.055) * rng.choice([1, 1, 1, 2.1])
        col = rng.choice([c1, c2, SAGE if c1 in GREENS else LAVENDER, acc_col])
        d.ellipse([dx - dr, dy - dr, dx + dr, dy + dr], fill=col + (int(alpha * rng.uniform(0.55, 1)),))
    img = img.filter(ImageFilter.GaussianBlur(0.7 * SS))
    img = img.resize((w, h), Image.LANCZOS)
    img.save(path)
    return path


def make_wash(path, seed=0, w=1600, h=900, c1=MINT, c2=LILAC, blobs=5):
    """Soft background wash: very light organic shapes on transparent."""
    rng = random.Random(seed)
    img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    for i in range(blobs):
        tmp = os.path.join(OUT_ART, f"_tmp_{seed}_{i}.png")
        c = rng.choice([c1, c2, SAGE, LAVENDER])
        make_splash(tmp, seed=rng.randint(0, 9999), w=w // 2, h=h // 2,
                    c1=c, c2=c, droplets=0, strokes=0,
                    base_r=rng.uniform(0.5, 0.9), alpha=rng.randint(20, 48))
        sh = Image.open(tmp).convert("RGBA")
        img.alpha_composite(sh, (rng.randint(-w // 8, w // 2), rng.randint(-h // 8, h // 2)))
        os.remove(tmp)
    img = img.filter(ImageFilter.GaussianBlur(18))
    img.save(path)
    return path


def make_grain(path, w=1333, h=750, opacity=10, seed=1):
    rng = np.random.default_rng(seed)
    noise = rng.integers(0, 255, (h, w), dtype=np.uint8)
    im = Image.fromarray(noise, "L").convert("RGBA")
    im.putalpha(opacity)
    im.save(path)


def duotone(src, dst, shadow=DEEP_VIOLET, mid=EMERALD, highlight=(244, 241, 232), midpos=0.52, contrast=1.05):
    im = Image.open(src).convert("RGB")
    g = ImageOps.grayscale(im)
    g = ImageOps.autocontrast(g, cutoff=1)
    if contrast != 1.0:
        g = g.point(lambda p: max(0, min(255, (p - 128) * contrast + 128)))
    g = np.array(g, float) / 255.0
    h, w = g.shape
    out = np.zeros((h, w, 3), float)
    s = np.array(shadow, float)
    m = np.array(mid, float)
    hi = np.array(highlight, float)
    lo = g <= midpos
    t = np.clip(g / midpos, 0, 1)[..., None]
    out_lo = s[None, None, :] * (1 - t) + m[None, None, :] * t
    t2 = np.clip((g - midpos) / (1 - midpos), 0, 1)[..., None]
    out_hi = m[None, None, :] * (1 - t2) + hi[None, None, :] * t2
    out[lo] = out_lo[lo]
    out[~lo] = out_hi[~lo]
    Image.fromarray(out.astype(np.uint8), "RGB").save(dst, quality=92)
    return dst


def rounded_photo(src, dst, radius=60, size=None):
    im = Image.open(src).convert("RGB")
    if size:
        im = ImageOps.fit(im, size, Image.LANCZOS)
    im = im.convert("RGBA")
    mask = Image.new("L", im.size, 0)
    ImageDraw.Draw(mask).rounded_rectangle([0, 0, im.size[0], im.size[1]], radius=radius, fill=255)
    im.putalpha(mask)
    im.save(dst)
    return dst


if __name__ == "__main__":
    specs = [
        ("splash_01", EMERALD, FOREST, 11),
        ("splash_02", ROYAL, DEEP_VIOLET, 22),
        ("splash_03", FOREST, EMERALD, 33),
        ("splash_04", DEEP_VIOLET, ROYAL, 44),
        ("splash_05", SAGE, EMERALD, 55),
        ("splash_06", EMERALD, DEEP_GREEN, 66),
        ("splash_07", ROYAL, MUTED, 77),
        ("splash_08", DEEP_GREEN, FOREST, 88),
        ("splash_09", MUTED, DEEP_VIOLET, 99),
        ("splash_10", ROYAL, DEEP_VIOLET, 111),
        ("hero_cover", EMERALD, FOREST, 7),
        ("hero_thanks", ROYAL, DEEP_VIOLET, 9),
    ]
    for name, c1, c2, sd in specs:
        make_splash(f"{OUT_ART}/{name}.png", seed=sd, w=1300, h=1300, c1=c1, c2=c2,
                    droplets=14, strokes=3, base_r=0.33)
    for i, (c1, c2) in enumerate([(EMERALD, SAGE), (ROYAL, MUTED), (FOREST, SAGE),
                                  (DEEP_VIOLET, ROYAL), (SAGE, EMERALD), (MUTED, ROYAL)]):
        make_splash(f"{OUT_ART}/corner_{i}.png", seed=200 + i, w=700, h=700, c1=c1, c2=c2,
                    droplets=8, strokes=2, base_r=0.4)
    make_wash(f"{OUT_ART}/wash_light.png", seed=3, w=1600, h=900, c1=MINT, c2=LILAC)
    make_wash(f"{OUT_ART}/wash_green.png", seed=4, w=1600, h=900, c1=SAGE, c2=MINT)
    make_grain(f"{OUT_ART}/grain.png")

    # duotone photo set
    photos = ["roy_portrait", "roy_portrait_alt", "nurse_assess", "nurse_talk", "nurse_care_bw",
              "nurse_smile", "bp_check", "glucose_check", "team"]
    for i, p in enumerate(photos):
        variant = i % 3
        if variant == 0:
            duotone(f"assets/raw/{p}.jpg", f"{OUT_IMG}/{p}_duo.jpg", DEEP_VIOLET, EMERALD, (246, 242, 232))
        elif variant == 1:
            duotone(f"assets/raw/{p}.jpg", f"{OUT_IMG}/{p}_duo.jpg", DEEP_GREEN, ROYAL, (240, 232, 248))
        else:
            duotone(f"assets/raw/{p}.jpg", f"{OUT_IMG}/{p}_duo.jpg", DEEP_VIOLET, FOREST, (238, 244, 236))

    # extra portraits / clinical frames used by the deck
    duotone('image-search/sister-callista-roy-nurse-theorist-portr-2.jpg',
            f'{OUT_IMG}/roy_portrait2_duo.jpg', DEEP_VIOLET, EMERALD, (246, 242, 232))
    duotone('image-search/unsplash-nurse-patient-hospital-care-pho-3.jpg',
            f'{OUT_IMG}/nurse_care_duo.jpg', DEEP_GREEN, ROYAL, (240, 232, 248))
    Image.open('assets/raw/roy_portrait_alt.jpg').crop((225, 258, 622, 812)).save(
        'assets/raw/roy_portrait_crop.jpg', quality=95)
    duotone('assets/raw/roy_portrait_crop.jpg', f'{OUT_IMG}/roy_portrait3_duo.jpg',
            DEEP_VIOLET, EMERALD, (246, 242, 232))
    print("art done")

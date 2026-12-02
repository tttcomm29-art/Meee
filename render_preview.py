"""Approximate PPTX renderer (PIL) for visual QA without LibreOffice."""
import io, os, math
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, MSO_SHAPE
from PIL import Image, ImageDraw, ImageFont

SCALE = 120 / 72.0
W, H = int(13.333 * 120), int(7.5 * 120)

FONT_BODY = '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf'
FONT_BODY_B = '/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf'
FONT_HEAD = '/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf'
FONT_HEAD_B = '/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf'
_fc = {}
OVERFLOWS = []


def font(name, bold, size_px):
    serif = name and ('Georgia' in name or 'serif' in name.lower())
    path = (FONT_HEAD_B if bold else FONT_HEAD) if serif else (FONT_BODY_B if bold else FONT_BODY)
    key = (path, int(size_px))
    if key not in _fc:
        _fc[key] = ImageFont.truetype(path, max(6, int(size_px)))
    return _fc[key]


def emu_px(v):
    return v / 914400.0 * 120


def color_of(fmt, default=(35, 49, 43)):
    try:
        if fmt.type is None:
            return tuple(default)
        return tuple(fmt.rgb)
    except Exception:
        return tuple(default)


def shape_fill(sh):
    try:
        if sh.fill.type == 1:
            c = tuple(sh.fill.fore_color.rgb)
            tr = 0
            try:
                tr = sh.fill.transparency or 0
            except Exception:
                pass
            return c + (int(255 * (1 - tr / 100.0)),)
    except Exception:
        pass
    return None


def shape_line(sh):
    try:
        if sh.line.color and sh.line.color.type is not None:
            return tuple(sh.line.color.rgb) + (255,), max(1, int((sh.line.width.pt if sh.line.width else 1) * 120 / 72))
    except Exception:
        pass
    return None


def _tokens(t):
    out, buf = [], ''
    for ch in t:
        if ch == '\n':
            if buf:
                out.append(buf); buf = ''
            out.append('\n')
        elif ch == ' ':
            buf += ch
            out.append(buf); buf = ''
        else:
            buf += ch
    if buf:
        out.append(buf)
    return out


def render(path, outdir):
    prs = Presentation(path)
    os.makedirs(outdir, exist_ok=True)
    outs = []
    for idx, slide in enumerate(prs.slides, 1):
        bg = (250, 248, 244, 255)
        try:
            if slide.background.fill.type == 1:
                bg = tuple(slide.background.fill.fore_color.rgb) + (255,)
        except Exception:
            pass
        img = Image.new('RGBA', (W, H), bg)
        for sh in slide.shapes:
            if sh.left is None:
                continue
            x, y = emu_px(sh.left), emu_px(sh.top)
            w, h = emu_px(sh.width), emu_px(sh.height)
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    im = Image.open(io.BytesIO(sh.image.blob)).convert('RGBA')
                    im = im.resize((max(1, int(w)), max(1, int(h))), Image.LANCZOS)
                    img.alpha_composite(im, (int(x), int(y)))
                except Exception:
                    ImageDraw.Draw(img).rectangle([x, y, x + w, y + h], fill=(200, 200, 200, 255))
                continue
            layer = Image.new('RGBA', (W, H), (0, 0, 0, 0))
            d = ImageDraw.Draw(layer)
            fill = shape_fill(sh)
            ln = shape_line(sh)
            st = sh.shape_type
            if st == MSO_SHAPE_TYPE.LINE:
                if ln:
                    d.line([x, y, x + w, y + h], fill=ln[0], width=ln[1])
                    img.alpha_composite(layer)
                continue
            try:
                auto = sh.auto_shape_type
            except Exception:
                auto = None
            if auto == MSO_SHAPE.OVAL:
                d.ellipse([x, y, x + w, y + h], fill=fill,
                          outline=ln[0] if ln else None, width=ln[1] if ln else 1)
            elif auto in (MSO_SHAPE.ROUNDED_RECTANGLE, MSO_SHAPE.HEART, MSO_SHAPE.TEAR,
                          MSO_SHAPE.MATH_NOT_EQUAL):
                d.rounded_rectangle([x, y, x + w, y + h], radius=min(w, h) * 0.14, fill=fill,
                                    outline=ln[0] if ln else None, width=ln[1] if ln else 1)
            elif st == MSO_SHAPE_TYPE.AUTO_SHAPE:
                d.rectangle([x, y, x + w, y + h], fill=fill,
                            outline=ln[0] if ln else None, width=ln[1] if ln else 1)
            if sh.has_text_frame and sh.text_frame.text.strip():
                tf = sh.text_frame
                ml = emu_px(tf.margin_left or 0); mt = emu_px(tf.margin_top or 0)
                mr = emu_px(tf.margin_right or 0)
                avail = w - ml - mr
                cy = y + mt
                plan = []
                for p in tf.paragraphs:
                    if not p.runs:
                        continue
                    size_pt = max([(r.font.size.pt if r.font.size else 14) for r in p.runs])
                    spc = p.line_spacing if isinstance(p.line_spacing, float) else 1.05
                    line_h = size_pt * 120 / 72 * 1.18 * (spc / 1.05 if spc else 1)
                    words = []
                    for r in p.runs:
                        fname = r.font.name
                        fbold = bool(r.font.bold)
                        fsize = (r.font.size.pt if r.font.size else 14) * 120 / 72
                        fcol = color_of(r.font.color) + (255,)
                        for tok in _tokens(r.text):
                            words.append((tok, font(fname, fbold, fsize), fcol))
                    cur, curw = [], 0
                    for tok, fnt, fcol in words:
                        clean = tok.replace('\n', '')
                        tw = d.textlength(clean, font=fnt) if clean else 0
                        if tok == '\n':
                            plan.append((cur, line_h, p.alignment)); cur, curw = [], 0
                            continue
                        if curw + tw > avail and cur:
                            plan.append((cur, line_h, p.alignment)); cur, curw = [], 0
                        cur.append((clean, fnt, fcol)); curw += tw
                    if cur:
                        plan.append((cur, line_h, p.alignment))
                    plan.append(('PARA', p.space_after.pt if p.space_after else 0))
                plan_h = sum((it[1] * 120 / 72) if it[0] == 'PARA' else it[1] for it in plan)
                nlines = sum(1 for it in plan if it[0] != 'PARA')
                if nlines > 1 and plan_h > h * 1.03 + 6:
                    OVERFLOWS.append((idx, round(plan_h), round(h), tf.text[:70].replace('\n', ' ')))
                for item in plan:
                    if item[0] == 'PARA':
                        cy += item[1] * 120 / 72
                        continue
                    toks, line_h, align = item
                    tw = sum(d.textlength(t[0], font=t[1]) for t in toks)
                    a = 0 if align is None else int(align)
                    if a == 2:
                        cx = x + ml + (avail - tw) / 2
                    elif a == 3:
                        cx = x + ml + avail - tw
                    else:
                        cx = x + ml
                    for tok, fnt, fcol in toks:
                        d.text((cx, cy), tok, font=fnt, fill=fcol)
                        cx += d.textlength(tok, font=fnt)
                    cy += line_h
            img.alpha_composite(layer)
        out = os.path.join(outdir, f'slide_{idx:02d}.png')
        img.convert('RGB').save(out, quality=82)
        outs.append(out)
    return outs


if __name__ == '__main__':
    import sys
    p = sys.argv[1] if len(sys.argv) > 1 else 'presentation/Sister_Callista_Roy_Roy_Adaptation_Model.pptx'
    o = sys.argv[2] if len(sys.argv) > 2 else 'build/preview'
    outs = render(p, o)
    print('rendered', len(outs))
    print('overflows:', len(OVERFLOWS))
    for r in OVERFLOWS:
        print('  slide %s: text %spx in %spx box :: %s' % r)

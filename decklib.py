"""Design system + helpers for the Roy Adaptation Model editorial deck."""
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls
from PIL import Image, ImageOps, ImageDraw
import os
import math

# ---------- palette ----------
def C(h):
    h = h.lstrip('#')
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))

EMERALD = '10684E'
FOREST = '123D2C'
DEEP_GREEN = '082E23'
SAGE = '8EB096'
MINT = 'D6EEE0'
PALE_MINT = 'EDF6F0'
DEEP_VIOLET = '2E184E'
ROYAL = '5B2C8A'
LAVENDER = 'BEA5DB'
LILAC = 'E6DAF3'
PALE_LILAC = 'F3EDF9'
MUTED = '85709C'
WHITE = 'FFFFFF'
OFFWHITE = 'FAF8F4'
INK = '23312B'
INK_SOFT = '4A4458'

HEAD_FONT = 'Georgia'
BODY_FONT = 'Calibri'
SW, SH = 13.333, 7.5


def new_prs():
    prs = Presentation()
    prs.slide_width = Inches(SW)
    prs.slide_height = Inches(SH)
    return prs


def add_slide(prs, bg=OFFWHITE):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = C(bg)
    return slide


def rect(slide, x, y, w, h, fill, line=None, lw=1.0, radius=False, transparency=0):
    shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE,
                                 Inches(x), Inches(y), Inches(w), Inches(h))
    if radius:
        try:
            shp.adjustments[0] = 0.16
        except Exception:
            pass
    shp.fill.solid()
    shp.fill.fore_color.rgb = C(fill)
    if transparency:
        shp.fill.transparency = transparency
    if line:
        shp.line.color.rgb = C(line)
        shp.line.width = Pt(lw)
    else:
        shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def oval(slide, x, y, w, h, fill, line=None, lw=1.0, transparency=0):
    shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = C(fill)
    if transparency:
        shp.fill.transparency = transparency
    if line:
        shp.line.color.rgb = C(line)
        shp.line.width = Pt(lw)
    else:
        shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def line(slide, x1, y1, x2, y2, color=EMERALD, width=1.5, dash=None, arrow=False):
    ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    ln.line.color.rgb = C(color)
    ln.line.width = Pt(width)
    if dash:
        ln.line.dash_style = dash
    if arrow:
        ln.line._get_or_add_ln().append(
            parse_xml(f'<a:tailEnd {nsdecls("a")} type="triangle" w="sm" len="sm"/>'))
    return ln


def _alt(pic, text):
    """Give a picture descriptive alt text for accessibility."""
    try:
        pic._element.nvPicPr.cNvPr.set('descr', text)
    except Exception:
        pass
    return pic


def picture(slide, path, x, y, w, h=None, alt=None):
    name = alt or os.path.basename(path).replace('.png', '').replace('_', ' ')
    if h is None:
        return _alt(slide.shapes.add_picture(path, Inches(x), Inches(y), width=Inches(w)), name)
    return _alt(slide.shapes.add_picture(path, Inches(x), Inches(y), width=Inches(w), height=Inches(h)), name)


def text(slide, x, y, w, h, runs, size=18, color=INK, font=BODY_FONT, bold=False,
         align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP, margin=0, line_spacing=1.05,
         space_after=0, italic=False):
    """runs: str, or list of (text, {bold,color,size,font,italic}) for one paragraph."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(margin)
    tf.vertical_anchor = valign
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = line_spacing
    p.space_after = Pt(space_after)
    if isinstance(runs, str):
        runs = [(runs, {})]
    for txt, opts in runs:
        r = p.add_run()
        r.text = txt
        r.font.name = opts.get('font', font)
        r.font.size = Pt(opts.get('size', size))
        r.font.bold = opts.get('bold', bold)
        r.font.italic = opts.get('italic', italic)
        r.font.color.rgb = C(opts.get('color', color))
    return tb


def paragraphs(slide, x, y, w, h, paras, font=BODY_FONT, size=17, color=INK,
               valign=MSO_ANCHOR.TOP, margin=0, line_spacing=1.05):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(margin)
    tf.vertical_anchor = valign
    for i, spec in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = spec.get('align', PP_ALIGN.LEFT)
        p.line_spacing = spec.get('line_spacing', line_spacing)
        p.space_after = Pt(spec.get('space_after', 6))
        p.space_before = Pt(spec.get('space_before', 0))
        runs = spec.get('runs', '')
        if isinstance(runs, str):
            runs = [(runs, {})]
        base = {'size': spec.get('size', size), 'color': spec.get('color', color),
                'bold': spec.get('bold', False), 'font': spec.get('font', font),
                'italic': spec.get('italic', False)}
        if spec.get('bullet'):
            b = dict(base)
            b['color'] = spec.get('bullet_color', EMERALD)
            r = p.add_run(); r.text = '•  '
            r.font.name = base['font']; r.font.size = Pt(base['size']); r.font.bold = True
            r.font.color.rgb = C(b['color'])
            pPr = p._p.get_or_add_pPr()
            pPr.set('marL', str(int(Inches(spec.get('bullet_indent', 0.24)))))
            pPr.set('indent', str(-int(Inches(spec.get('bullet_indent', 0.24)))))
        for txt, opts in runs:
            o = dict(base); o.update(opts)
            r = p.add_run(); r.text = txt
            r.font.name = o['font']; r.font.size = Pt(o['size']); r.font.bold = o['bold']
            r.font.italic = o['italic']; r.font.color.rgb = C(o['color'])
    return tb


def bullets(slide, x, y, w, h, items, size=17, color=INK, bullet_color=EMERALD,
            space_after=9, line_spacing=1.05, font=BODY_FONT):
    paras = []
    for it in items:
        if isinstance(it, str):
            paras.append({'runs': it, 'bullet': True, 'bullet_color': bullet_color,
                          'space_after': space_after, 'line_spacing': line_spacing})
        else:
            lead, body = it
            paras.append({'runs': [(lead, {'bold': True, 'color': color}), (body, {})],
                          'bullet': True, 'bullet_color': bullet_color,
                          'space_after': space_after, 'line_spacing': line_spacing})
    return paragraphs(slide, x, y, w, h, paras, size=size, color=color, font=font)


_MEASURE_FONT = '/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf'


def _text_inches(txt, size_pt):
    """Approximate rendered width in inches using a serif bold face (conservative)."""
    try:
        from PIL import ImageFont, ImageDraw, Image
        f = ImageFont.truetype(_MEASURE_FONT, max(8, int(round(size_pt * 4))))
        d = ImageDraw.Draw(Image.new('RGB', (8, 8)))
        return d.textlength(txt, font=f) / 4.0 / 72.0
    except Exception:
        return len(txt) * size_pt * 0.52 / 72


def fit_size(txt, w, h, start, minimum=18, factor=0.52):
    """Largest size (<= start) at which the heading stays on one line inside w."""
    size = start
    while size > minimum and _text_inches(txt, size) > w * 0.965:
        size -= 1
    return size


def title_block(slide, title, kicker=None, x=0.75, y=0.52, w=10.6, title_size=30, color=DEEP_GREEN,
                accent=ROYAL):
    if kicker:
        text(slide, x, y, w, 0.26, kicker.upper(), size=10.5, color=accent, font=BODY_FONT, bold=True)
        y += 0.3
    size = fit_size(title, w, 0.62, title_size, minimum=19)
    text(slide, x, y - 0.02, w, 0.68, title, size=size, color=color, font=HEAD_FONT, bold=True,
         valign=MSO_ANCHOR.MIDDLE)
    line(slide, x, y + 0.66, x + 0.85, y + 0.66, color=accent, width=3)
    line(slide, x + 0.85, y + 0.66, x + 1.6, y + 0.66, color=SAGE, width=3)
    return y + 0.9


def footer(slide, num, label='Sister Callista Roy  •  Roy Adaptation Model', dark=False):
    col = LAVENDER if dark else MUTED
    line(slide, 0.75, 7.12, 12.58, 7.12, color=(ROYAL if dark else LILAC), width=0.8)
    text(slide, 0.75, 7.18, 9.5, 0.22, label, size=9.5, color=col, font=BODY_FONT)
    text(slide, 11.6, 7.16, 0.98, 0.24, f'{num:02d}', size=11, color=col, font=HEAD_FONT,
         bold=True, align=PP_ALIGN.RIGHT)


def chip(slide, x, y, label, fill=MINT, color=DEEP_GREEN, w=None, h=0.34, size=11.5):
    if w is None:
        w = 0.28 + 0.085 * len(label)
    rect(slide, x, y, w, h, fill, radius=True)
    text(slide, x, y + 0.01, w, h - 0.02, label, size=size, color=color, bold=True,
         align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    return w


def card(slide, x, y, w, h, heading, body_items, fill=WHITE, accent=EMERALD, heading_color=DEEP_GREEN,
         body_size=15, head_size=17, line_color=None, bullet_color=None):
    rect(slide, x, y, w, h, fill, line=line_color, radius=True)
    rect(slide, x, y, 0.07, h, accent, radius=True)
    text(slide, x + 0.26, y + 0.2, w - 0.45, 0.42, heading, size=head_size, color=heading_color,
         font=HEAD_FONT, bold=True)
    if body_items:
        bullets(slide, x + 0.26, y + 0.74, w - 0.5, h - 0.92, body_items, size=body_size,
                bullet_color=bullet_color or accent, space_after=6)


def photo_framed(slide, path, x, y, w, h, caption=None, accent=EMERALD, radius=46, shadow=ROYAL):
    """Duotone photo in rounded frame with offset editorial mat + caption."""
    rect(slide, x + 0.14, y + 0.16, w, h, shadow, radius=True, transparency=18)
    tmp = os.path.join('assets/img', f'_frame_{abs(hash((path, w, h, radius)))}.png')
    im = Image.open(path).convert('RGB')
    im = ImageOps.fit(im, (int(w * 220), int(h * 220)), Image.LANCZOS).convert('RGBA')
    mask = Image.new('L', im.size, 0)
    ImageDraw.Draw(mask).rounded_rectangle([0, 0, im.size[0], im.size[1]], radius=int(radius * 2.4), fill=255)
    im.putalpha(mask)
    im.save(tmp)
    pic = _alt(slide.shapes.add_picture(tmp, Inches(x), Inches(y), width=Inches(w), height=Inches(h)),
               (caption + ' — portrait/clinical photograph') if caption else 'Clinical photograph')
    if caption:
        chip(slide, x + 0.22, y + h - 0.46, caption, fill=DEEP_GREEN, color=WHITE, h=0.32, size=10.5)
    return pic


def add_notes(slide, txt):
    slide.notes_slide.notes_text_frame.text = txt


def emblem(slide, cx, cy, kind='plus', color=WHITE, scale=1.0):
    """Simple monoline editorial emblems built from shapes."""
    if kind == 'plus':
        rect(slide, cx - 0.16 * scale, cy - 0.62 * scale, 0.32 * scale, 1.24 * scale, color, radius=True)
        rect(slide, cx - 0.62 * scale, cy - 0.16 * scale, 1.24 * scale, 0.32 * scale, color, radius=True)
    elif kind == 'heart':
        shp = slide.shapes.add_shape(MSO_SHAPE.HEART, Inches(cx - 0.7 * scale), Inches(cy - 0.6 * scale),
                                     Inches(1.4 * scale), Inches(1.2 * scale))
        shp.fill.solid(); shp.fill.fore_color.rgb = C(color); shp.line.fill.background(); shp.shadow.inherit = False
    elif kind == 'rings':
        for i, a in enumerate([1.5, 1.05, 0.6]):
            oval(slide, cx - a * scale / 2, cy - a * scale / 2, a * scale, a * scale,
                 fill=color, transparency=15 + i * 18)
    elif kind == 'spark':
        shp = slide.shapes.add_shape(MSO_SHAPE.MATH_NOT_EQUAL, Inches(cx - 0.6 * scale), Inches(cy - 0.6 * scale),
                                     Inches(1.2 * scale), Inches(1.2 * scale))
        shp.fill.solid(); shp.fill.fore_color.rgb = C(color); shp.line.fill.background(); shp.shadow.inherit = False
    elif kind == 'drop':
        shp = slide.shapes.add_shape(MSO_SHAPE.TEAR, Inches(cx - 0.5 * scale), Inches(cy - 0.7 * scale),
                                     Inches(1.0 * scale), Inches(1.4 * scale))
        shp.fill.solid(); shp.fill.fore_color.rgb = C(color); shp.line.fill.background(); shp.shadow.inherit = False
        shp.rotation = 180
    elif kind == 'book':
        rect(slide, cx - 0.75 * scale, cy - 0.5 * scale, 0.7 * scale, 1.0 * scale, color, radius=True)
        rect(slide, cx + 0.05 * scale, cy - 0.5 * scale, 0.7 * scale, 1.0 * scale, color, radius=True)
        line(slide, cx, cy - 0.5 * scale, cx, cy + 0.5 * scale, color=DEEP_GREEN, width=2)
    elif kind == 'cycle':
        import math
        for i in range(4):
            a = i * math.pi / 2
            ox = cx + math.cos(a) * 0.62 * scale
            oy = cy + math.sin(a) * 0.62 * scale
            oval(slide, ox - 0.2 * scale, oy - 0.2 * scale, 0.4 * scale, 0.4 * scale, color)
    elif kind == 'target':
        for i, a in enumerate([1.35, 0.9, 0.45]):
            oval(slide, cx - a * scale / 2, cy - a * scale / 2, a * scale, a * scale,
                 fill=color, transparency=i * 28)
    elif kind == 'brain':
        oval(slide, cx - 0.6 * scale, cy - 0.5 * scale, 1.2 * scale, 1.0 * scale, color)
        line(slide, cx, cy - 0.45 * scale, cx, cy + 0.45 * scale, color=DEEP_VIOLET, width=2)
        for sgn in [-1, 1]:
            line(slide, cx + sgn * 0.3 * scale, cy - 0.35 * scale, cx + sgn * 0.3 * scale, cy + 0.35 * scale,
                 color=DEEP_VIOLET, width=1.5)
    elif kind == 'people':
        oval(slide, cx - 0.65 * scale, cy - 0.55 * scale, 0.55 * scale, 0.55 * scale, color)
        oval(slide, cx + 0.1 * scale, cy - 0.55 * scale, 0.55 * scale, 0.55 * scale, color)
        rect(slide, cx - 0.85 * scale, cy + 0.1 * scale, 0.95 * scale, 0.6 * scale, color, radius=True)
        rect(slide, cx - 0.1 * scale, cy + 0.1 * scale, 0.95 * scale, 0.6 * scale, color, radius=True)
    elif kind == 'modes':
        import math
        for i in range(4):
            a = math.pi / 4 + i * math.pi / 2
            ox = cx + math.cos(a) * 0.5 * scale
            oy = cy + math.sin(a) * 0.5 * scale
            oval(slide, ox - 0.42 * scale, oy - 0.42 * scale, 0.84 * scale, 0.84 * scale,
                 fill=color, transparency=i * 10)
    elif kind == 'clipboard':
        rect(slide, cx - 0.62 * scale, cy - 0.72 * scale, 1.24 * scale, 1.44 * scale, color, radius=True)
        rect(slide, cx - 0.3 * scale, cy - 0.85 * scale, 0.6 * scale, 0.3 * scale, color, radius=True)
        for i in range(3):
            line(slide, cx - 0.4 * scale, cy + (-0.3 + i * 0.35) * scale,
                 cx + 0.4 * scale, cy + (-0.3 + i * 0.35) * scale, color=DEEP_VIOLET, width=2)
    elif kind == 'cross':
        rect(slide, cx - 0.18 * scale, cy - 0.68 * scale, 0.36 * scale, 1.36 * scale, color, radius=True)
        rect(slide, cx - 0.68 * scale, cy - 0.18 * scale, 1.36 * scale, 0.36 * scale, color, radius=True)
        oval(slide, cx - 0.95 * scale, cy - 0.95 * scale, 1.9 * scale, 1.9 * scale, color, transparency=70)


def arrow_between(slide, x1, y1, x2, y2, color=ROYAL, width=2):
    return line(slide, x1, y1, x2, y2, color=color, width=width, arrow=True)


def content_base(prs, num, section, title, kicker=None, corner=True, bg=OFFWHITE, corner_idx=None):
    slide = add_slide(prs, bg)
    if corner:
        i = (num if corner_idx is None else corner_idx) % 6
        picture(slide, f'assets/art/corner_{i}.png', 11.55, -0.55, 1.9, 1.9)
    title_block(slide, title, kicker=kicker or section)
    footer(slide, num)
    return slide


def section_divider(prs, num, section_no, title, member, emblem_kind='plus', splash=None,
                    dark='green', subtitle=None, photo=None, caption=None):
    bg = DEEP_GREEN if dark == 'green' else DEEP_VIOLET
    slide = add_slide(prs, bg)
    sp = splash or f'assets/art/splash_{section_no:02d}.png'
    picture(slide, sp, 6.55, -0.55, 7.3, 7.3)
    accent = LAVENDER if dark == 'green' else SAGE
    pale = MINT if dark == 'green' else LILAC
    rect(slide, 0.72, 0.72, 0.1, 1.1, accent, radius=True)
    text(slide, 1.02, 0.78, 6.0, 0.35, 'BSN NURSING  /  ROY ADAPTATION MODEL',
         size=12, color=pale, bold=True)
    text(slide, 1.02, 1.2, 6.0, 0.3, f'SECTION {section_no:02d}  •  MEMBER {section_no}',
         size=11, color=accent)
    text(slide, 0.62, 1.42, 4.2, 2.0, f'{section_no:02d}', size=116, color=accent,
         font=HEAD_FONT, bold=True, valign=MSO_ANCHOR.MIDDLE)
    line(slide, 6.62, 0.75, 6.62, 3.35, color=accent, width=0.9)
    text(slide, 0.86, 3.6, 6.1, 1.75, title, size=31, color=WHITE, font=HEAD_FONT, bold=True,
         line_spacing=0.95, valign=MSO_ANCHOR.TOP)
    line(slide, 0.9, 5.44, 3.2, 5.44, color=accent, width=3)
    text(slide, 0.9, 5.56, 5.9, 0.4, member, size=19.5, color=pale, font=BODY_FONT, bold=True)
    if subtitle:
        text(slide, 0.9, 6.02, 5.9, 0.34, subtitle, size=12.2,
             color=LAVENDER if dark == 'green' else SAGE, italic=True)
    if photo:
        photo_framed(slide, photo, 7.05, 3.95, 2.95, 2.35, accent=EMERALD, radius=34,
                     shadow=DEEP_VIOLET if dark == 'green' else DEEP_GREEN)
        text(slide, 7.05, 6.42, 3.4, 0.26, (caption or '').upper(), size=9.5,
             color=accent, bold=True)
    if emblem_kind and not photo:
        emblem(slide, 11.4, 2.0, kind=emblem_kind, color=WHITE, scale=0.8)
    footer(slide, num, dark=True)
    return slide

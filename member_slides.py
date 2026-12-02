"""30 dedicated member content slides (3 per member)."""
from decklib import *
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE


def _bullets_block(slide, items, x=0.85, y=1.85, w=6.15, h=4.4, size=16.5, key=None, key_label='KEY IDEA'):
    bullets(slide, x, y, w, h, items, size=size, space_after=12)
    if key:
        rect(slide, x, 6.18, w, 0.58, PALE_LILAC, radius=True)
        text(slide, x + 0.2, 6.27, w - 0.4, 0.4,
             [(key_label + '  ', {'bold': True, 'color': ROYAL, 'size': 11}),
              (key, {'size': 13.5, 'color': INK_SOFT})],
             size=13.5, valign=MSO_ANCHOR.MIDDLE)


def _photo_right(prs, num, section, title, items, img, caption, notes, key=None,
                 kicker=None, photo_box=(7.55, 1.9, 5.05, 3.55)):
    slide = content_base(prs, num, section, title, kicker)
    _bullets_block(slide, items, key=key)
    x, y, w, h = photo_box
    photo_framed(slide, f'assets/img/{img}', x, y, w, h, caption=caption,
                 accent=EMERALD, shadow=ROYAL)
    add_notes(slide, notes)
    return slide


def _photo_left(prs, num, section, title, items, img, caption, notes, key=None, kicker=None):
    slide = content_base(prs, num, section, title, kicker)
    photo_framed(slide, f'assets/img/{img}', 0.85, 1.9, 5.0, 3.55, caption=caption,
                 accent=ROYAL, shadow=EMERALD)
    _bullets_block(slide, items, x=6.25, y=1.85, w=6.2, h=4.4, size=15.5, key=key)
    add_notes(slide, notes)
    return slide


def _mode_panel(slide, x, y, w, h, heading, items, terms, accent, note=None, body_size=13.4):
    rect(slide, x, y, w, h, WHITE, line=LILAC, radius=True)
    rect(slide, x, y, 0.09, h, accent, radius=True)
    text(slide, x + 0.3, y + 0.2, w - 0.5, 0.34, heading, size=15.5, color=accent,
         font=HEAD_FONT, bold=True)
    bullets(slide, x + 0.3, y + 0.64, w - 0.55, h - 1.62, items, size=body_size, space_after=5,
            bullet_color=accent)
    if terms:
        yy = y + h - 1.06
        text(slide, x + 0.3, yy - 0.03, w - 0.6, 0.24, 'KEY TERMS', size=9, color=MUTED, bold=True)
        cx = x + 0.3
        for t in terms:
            cw = 0.16 + 0.074 * len(t)
            chip(slide, cx, yy + 0.24, t,
                 fill=PALE_MINT if accent == EMERALD else PALE_LILAC,
                 color=DEEP_GREEN if accent == EMERALD else DEEP_VIOLET, w=cw, h=0.31, size=9.5)
            cx += cw + 0.1
    if note:
        text(slide, x + 0.3, y + h - 0.42, w - 0.55, 0.3, note, size=11, color=MUTED, italic=True)


# ---------------------------------------------------------------- MEMBER 1
def member1(prs, nums):
    sec = '01  •  Introduction to Sister Callista Roy'
    _photo_right(
        prs, nums[0], sec, 'Introduction to Sister Callista Roy',
        [('Who she is: ', 'Sister Callista Roy (born 1939), American nun, nurse and influential nursing theorist.'),
         ('Her contribution: ', 'creator of the Roy Adaptation Model, first published in 1970.'),
         ('Central idea: ', 'people are adaptive systems who respond to a changing environment.'),
         ('Why she matters: ', 'her model links nursing care to adaptation, health and quality of life.')],
        'roy_portrait_duo.jpg', 'Sister Callista Roy',
        'Open by introducing Sister Callista Roy as a clinician, educator and theorist. Stress that the model grew out of bedside paediatric nursing, not only from books. The model’s central question is simple: how do people adapt, and how can nursing help them adapt?')

    s = content_base(prs, nums[1], sec, 'Biography and Educational Background')
    entries = [
        ('1939', 'Born in Los Angeles, California; later entered the Sisters of St. Joseph of Carondelet.'),
        ('1963', 'Bachelor of Science in Nursing, Mount St. Mary’s College, Los Angeles.'),
        ('1966', 'Master of Science in Nursing (paediatric focus), University of California, Los Angeles.'),
        ('1973–77', 'Master’s degree (1973) and PhD in sociology (1977), University of California, Los Angeles.'),
        ('VOCATION', 'United religious life, paediatric clinical practice, scholarship and teaching.')]
    y = 1.82
    line(s, 1.62, y + 0.22, 1.62, 5.95, color=LAVENDER, width=3)
    for i, (yr, txt) in enumerate(entries):
        yy = y + i * 0.78
        oval(s, 1.44, yy + 0.09, 0.36, 0.36, EMERALD if i % 2 == 0 else ROYAL)
        text(s, 2.0, yy, 1.2, 0.32, yr, size=(11.5 if len(yr) > 5 else 14.5),
             color=ROYAL if i % 2 == 0 else EMERALD, font=HEAD_FONT, bold=True)
        text(s, 3.38, yy - 0.03, 5.15, 0.78, txt, size=14.4, color=INK, line_spacing=1.02)
    photo_framed(s, 'assets/img/roy_portrait3_duo.jpg', 9.05, 1.8, 3.3, 4.75,
                 caption='Clinician  •  Scholar  •  Sister', accent=ROYAL, shadow=EMERALD)
    rect(s, 1.05, 6.1, 7.4, 0.82, PALE_LILAC, radius=True)
    text(s, 1.3, 6.18, 6.95, 0.68,
         [('WHY IT MATTERS  ', {'bold': True, 'color': ROYAL, 'size': 10.5}),
          ('Graduate study in sociology gave Roy the systems thinking that shaped the model; paediatric nursing gave her its clinical questions.',
           {'size': 12.6, 'color': INK})])
    add_notes(s, 'Trace the timeline from Los Angeles to UCLA. Roy’s nursing education and sociology training both shaped the model: nursing supplied the clinical questions; sociology strengthened the systems thinking. Her membership of the Sisters of St. Joseph of Carondelet is central to her life of service.')

    s = content_base(prs, nums[2], sec, 'Professional Career and Contribution to Nursing')
    cards = [
        ('CLINICAL ROOTS', [('Paediatric practice: ', 'cared for children and saw adaptation happening every day.'),
                            ('Staff nurse: ', 'worked in paediatric and medical-surgical settings.'),
                            ('Education: ', 'taught nursing and built curricula around the model.')]),
        ('SCHOLARSHIP', [('Author: ', 'major books in 1976, 1981, 1991, 1999 and 2009.'),
                         ('Theory builder: ', 'refined the model with Roberts and Andrews.'),
                         ('Researcher: ', 'tested the model in practice, education and research.')]),
        ('LEGACY', [('Boston College: ', 'professor and nurse theorist at the Connell School of Nursing.'),
                    ('Recognition: ', 'Living Legend, American Academy of Nursing, 2007.'),
                    ('Global reach: ', 'lectured and consulted in more than thirty countries.')])]
    for i, (h, b) in enumerate(cards):
        card(s, 0.85 + i * 4.13, 1.9, 3.85, 3.75, h, b, fill=WHITE if i % 2 == 0 else PALE_MINT,
             accent=EMERALD if i != 1 else ROYAL, body_size=14.2)
    rect(s, 0.85, 5.95, 12.1, 0.72, DEEP_GREEN, radius=True)
    text(s, 1.12, 6.07, 11.55, 0.48,
         [('ENDURING INFLUENCE  ', {'bold': True, 'color': SAGE, 'size': 12}),
          ('The model continues to guide nursing practice, education and research in many countries.',
           {'color': WHITE, 'size': 16})], valign=MSO_ANCHOR.MIDDLE)
    add_notes(s, 'Emphasise the movement from clinical nurse to educator to internationally known theorist. The model was not static: each edition refined its concepts and expanded its use. Roy’s 2007 Living Legend recognition reflects her lasting influence on the profession.')


# ---------------------------------------------------------------- MEMBER 2
def member2(prs, nums):
    sec = '02  •  Historical Development of the Model'
    s = content_base(prs, nums[0], sec, 'Historical Development of the Roy Adaptation Model')
    events = [
        ('1964', 'Began as a graduate class project, guided by Dorothy E. Johnson.'),
        ('1970', 'Published in Nursing Outlook: “Adaptation: A Conceptual Framework for Nursing”.'),
        ('1976', 'First book and use as a curriculum framework at Mount St. Mary’s.'),
        ('1981–91', 'Refined with Roberts and Andrews; The Definitive Statement appeared in 1991.'),
        ('1999–09', 'Second and third editions extended the model to groups and global nursing.')]
    x0 = 0.95
    line(s, x0 + 0.4, 3.55, 12.2, 3.55, color=LAVENDER, width=4)
    for i, (yr, txt) in enumerate(events):
        x = x0 + i * 2.45
        oval(s, x + 0.18, 3.32, 0.5, 0.5, EMERALD if i % 2 == 0 else ROYAL)
        text(s, x - 0.15, 2.55, 2.1, 0.45, yr, size=20, color=ROYAL if i % 2 == 0 else EMERALD,
             font=HEAD_FONT, bold=True, align=PP_ALIGN.CENTER)
        text(s, x - 0.22, 4.05, 2.2, 1.75, txt, size=13.8, color=INK, align=PP_ALIGN.LEFT)
        line(s, x + 0.43, 3.82, x + 0.43, 4.0, color=SAGE, width=1.5)
    rect(s, 0.95, 6.05, 11.75, 0.55, PALE_MINT, radius=True)
    text(s, 1.18, 6.14, 11.3, 0.36,
         [('FROM CLASS PROJECT TO GLOBAL THEORY  ', {'bold': True, 'color': EMERALD, 'size': 11.5}),
          ('Five decades of testing, refinement and application.', {'size': 14, 'color': INK_SOFT})])
    add_notes(s, 'Walk the audience left to right. The 1964 starting point shows that a major theory can begin in a classroom. The publication milestones show steady development. The later editions expanded the model beyond the individual to families, groups and communities.')

    s = content_base(prs, nums[1], sec, 'Origins and Evolution of the Theory')
    cols = [
        ('SEED  •  1964', 'Paediatric nursing revealed how children and families adapt during illness. Dorothy Johnson challenged Roy to develop a conceptual framework.', EMERALD),
        ('FRAMEWORK  •  1970s', 'The model organised nursing around adaptation. Teaching and clinical use clarified stimuli, coping mechanisms and adaptive modes.', ROYAL),
        ('THEORY  •  1981 →', 'Collaborators and researchers refined assumptions, extended the model to groups, and tested it in practice and education.', EMERALD)]
    for i, (h, b, ac) in enumerate(cols):
        x = 0.85 + i * 4.13
        rect(s, x, 1.9, 3.85, 2.55, WHITE, line=LILAC, radius=True)
        rect(s, x, 1.9, 3.85, 0.16, ac, radius=True)
        text(s, x + 0.25, 2.16, 3.35, 0.4, h, size=17, color=ac, font=HEAD_FONT, bold=True)
        text(s, x + 0.25, 2.7, 3.35, 1.55, b, size=14.5, color=INK)
        if i < 2:
            text(s, x + 3.86, 2.95, 0.3, 0.4, '→', size=24, color=MUTED, bold=True)
    rect(s, 0.85, 4.85, 12.1, 1.5, PALE_LILAC, radius=True)
    text(s, 1.1, 5.02, 6.0, 0.3, 'THEORETICAL ROOTS', size=12, color=ROYAL, bold=True)
    text(s, 1.1, 5.32, 11.6, 0.32,
         'Three traditions shaped the model’s scientific assumptions and its view of the person as a system.',
         size=12.6, color=INK_SOFT, italic=True)
    chip(s, 1.1, 5.78, 'Systems thinking  •  von Bertalanffy', fill=MINT, color=DEEP_GREEN, w=3.7, size=11)
    chip(s, 5.0, 5.78, 'Adaptation-level theory  •  Helson', fill=LILAC, color=DEEP_VIOLET, w=3.45, size=11)
    chip(s, 8.65, 5.78, 'Behavioural system  •  Johnson', fill=MINT, color=DEEP_GREEN, w=3.3, size=11)
    add_notes(s, 'Separate the origins from the later theory. Clinical practice provided the questions; graduate education provided the first framework; research and collaboration turned it into a tested theory. Helson explains why the total stimulus pool matters, and Johnson’s behavioural system thinking influenced Roy’s early work.')

    _photo_left(
        prs, nums[2], sec, 'Importance of the Model in Modern Nursing',
        [('Holistic assessment: ', 'organises data around adaptation and four adaptive modes.'),
         ('Clear causes: ', 'assesses behaviour first, then focal, contextual and residual stimuli.'),
         ('Focused intervention: ', 'nurses manage stimuli to support coping and adaptation.'),
         ('Measurable outcomes: ', 'adaptive responses and mutual goals can be evaluated.'),
         ('Wide application: ', 'hospitals, communities, chronic illness, maternal-child and rehabilitation care.')],
        'nurse_smile_duo.jpg', 'Adaptation-focused care in practice',
        'Explain why a 1970 model is still useful. It gives nurses a common language, connects assessment to intervention, and keeps the person — not the disease — at the centre. It is used across settings and countries and continues to generate research.',
        key='A shared framework for assessment, intervention and evaluation.')


# ---------------------------------------------------------------- MEMBER 3
def member3(prs, nums):
    sec = '03  •  Definition, Philosophy and Purpose'
    s = content_base(prs, nums[0], sec, 'Definition of the Roy Adaptation Model')
    text(s, 0.85, 1.78, 6.0, 0.3, 'ROY’S DEFINITION  ·  ADAPTATION MODEL', size=10.5,
         color=ROYAL, bold=True)
    rect(s, 0.85, 2.1, 12.1, 1.45, DEEP_VIOLET, radius=True)
    text(s, 1.3, 2.16, 11.2, 1.33,
         '“The person is an adaptive system. Nursing promotes adaptive responses to stimuli, supporting health, quality of life and dignity.”',
         size=21, color=WHITE, font=HEAD_FONT, italic=True, line_spacing=1.15,
         valign=MSO_ANCHOR.MIDDLE)
    defs = [('ADAPTIVE SYSTEM', 'Input: stimuli  •  Control: coping  •  Output: responses', EMERALD),
            ('ADAPTATION', 'A positive process and outcome of responding to environmental change', ROYAL),
            ('NURSING GOAL', 'Promote adaptation in the four adaptive modes', EMERALD)]
    for i, (h, b, ac) in enumerate(defs):
        x = 0.85 + i * 4.13
        rect(s, x, 3.85, 3.85, 1.9, WHITE, line=LILAC, radius=True)
        rect(s, x, 3.85, 3.85, 0.14, ac, radius=True)
        text(s, x + 0.24, 4.12, 3.4, 0.32, h, size=13.5, color=ac, font=HEAD_FONT, bold=True)
        text(s, x + 0.24, 4.52, 3.4, 1.1, b, size=13, color=INK)
    text(s, 0.85, 6.15, 12.1, 0.34,
         'In short: stimuli enter  →  coping processes respond  →  behaviour shows adaptation.',
         size=14, color=INK_SOFT, italic=True, align=PP_ALIGN.CENTER)
    add_notes(s, 'Give the model’s definition in one sentence, then unpack it: the person is a system, stimuli are the input, coping is the process, and behaviour is the output. Adaptation is both a process and an outcome. Nursing’s goal is to promote adaptive responses.')

    s = content_base(prs, nums[1], sec, 'Philosophy and Theoretical Foundation')
    card(s, 0.85, 1.85, 5.95, 3.4, 'PHILOSOPHICAL ASSUMPTIONS', [
        ('Humanism: ', 'every person has inherent value, meaning and purpose.'),
        ('Veritivity: ', 'Roy’s term for unity of purpose, the common good, and the value of human life.'),
        ('Creative choice: ', 'aware, creative decisions help people adapt and transform their world.'),
        ('Accountability: ', 'people share responsibility for integrating creative processes.')],
        fill=WHITE, accent=EMERALD, body_size=13.4)
    card(s, 7.0, 1.85, 5.95, 3.4, 'SCIENTIFIC ASSUMPTIONS', [
        ('Systems theory: ', 'the person is a whole with interdependent biological, psychological and social parts.'),
        ('Adaptation-level theory: ', 'behaviour depends on the pooled effect of all current stimuli (Helson).'),
        ('Cognitive–emotive view: ', 'adaptation uses physiological, thinking and feeling processes.'),
        ('Person–environment link: ', 'matter, energy and information are exchanged continuously.')],
        fill=WHITE, accent=ROYAL, body_size=13.4)
    rect(s, 0.85, 5.42, 5.95, 0.95, PALE_MINT, radius=True)
    text(s, 1.05, 5.52, 5.6, 0.78,
         [('WHY IT MATTERS  ', {'bold': True, 'color': EMERALD, 'size': 10}),
          ('it sets the ethical tone: care that respects meaning, choice and shared responsibility.', {'size': 12.4, 'color': INK})])
    rect(s, 7.0, 5.42, 5.95, 0.95, PALE_LILAC, radius=True)
    text(s, 7.2, 5.52, 5.6, 0.78,
         [('WHY IT MATTERS  ', {'bold': True, 'color': ROYAL, 'size': 10}),
          ('it sets the analytical frame: a whole system studied through stimuli, coping and modes.', {'size': 12.4, 'color': INK})])
    rect(s, 0.85, 6.55, 12.1, 0.46, DEEP_GREEN, radius=True)
    text(s, 1.05, 6.6, 11.7, 0.38,
         'Philosophy gives the model its values; science gives it structure.',
         size=14, color=WHITE, italic=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_notes(s, 'Roy’s assumptions matter because they explain the model’s tone: humanistic and respectful, but systematic. Veritivity is her own term — do not confuse it with virtue. Helson’s adaptation-level theory explains why a stimulus affects people differently.')

    s = content_base(prs, nums[2], sec, 'Main Purpose and Objectives of the Model')
    rect(s, 0.85, 1.8, 12.1, 0.72, PALE_MINT, radius=True)
    text(s, 1.1, 1.9, 11.6, 0.52,
         [('CENTRAL PURPOSE  ', {'bold': True, 'color': EMERALD, 'size': 11.5}),
          ('To promote adaptation for individuals and groups, contributing to health, quality of life and dying with dignity.',
           {'size': 14.4, 'color': INK})], valign=MSO_ANCHOR.MIDDLE)
    goals = [('01', 'DESCRIBE', 'Persons and groups as adaptive systems with inputs, coping and outputs.'),
             ('02', 'EXPLAIN', 'How stimuli influence behaviour and adaptation.'),
             ('03', 'PREDICT', 'Links between stimuli, coping and adaptive or ineffective responses.'),
             ('04', 'PRESCRIBE', 'Nursing care that manages stimuli and supports effective coping.'),
             ('05', 'EVALUATE', 'Whether adaptive responses and shared goals are achieved.')]
    for i, (n, h, b) in enumerate(goals):
        x = 0.85 + i * 2.45
        ac = EMERALD if i % 2 == 0 else ROYAL
        rect(s, x, 2.78, 2.2, 3.15, WHITE, line=LILAC, radius=True)
        text(s, x + 0.18, 2.94, 1.9, 0.45, n, size=24, color=LAVENDER if ac == ROYAL else SAGE,
             font=HEAD_FONT, bold=True)
        text(s, x + 0.18, 3.5, 1.9, 0.32, h, size=12.5, color=ac, font=HEAD_FONT, bold=True)
        text(s, x + 0.18, 3.92, 1.86, 1.85, b, size=12.4, color=INK)
    rect(s, 0.85, 6.15, 12.1, 0.5, PALE_LILAC, radius=True)
    text(s, 1.05, 6.2, 11.7, 0.4,
         'These five objectives mirror the nursing process: assess  →  diagnose  →  plan  →  intervene  →  evaluate.',
         size=13.2, color=ROYAL, italic=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_notes(s, 'The purpose is stated in Roy’s own language: adaptation for individuals and groups. The five objectives follow the classic theory-building sequence describe, explain, predict, prescribe and evaluate — which also mirrors the nursing process.')


# ---------------------------------------------------------------- MEMBER 4
def member4(prs, nums):
    sec = '04  •  Major Concepts of the Model'
    s = content_base(prs, nums[0], sec, 'Major Concepts: Nursing’s Metaparadigm')
    quads = [('PERSON', 'The recipient of care: an individual or group adaptive system in constant interaction with the environment.', EMERALD),
             ('ENVIRONMENT', 'All internal and external conditions, circumstances and influences affecting development and behaviour.', ROYAL),
             ('HEALTH', 'A state and process of being and becoming integrated and whole, expressed through the four adaptive modes.', EMERALD),
             ('NURSING', 'The science and practice that expands adaptive abilities and enhances person–environment transformation.', ROYAL)]
    for i, (h, b, ac) in enumerate(quads):
        row, col = divmod(i, 2)
        x = 0.85 + col * 6.15
        y = 1.85 + row * 2.15
        rect(s, x, y, 5.95, 1.95, WHITE, line=LILAC, radius=True)
        rect(s, x, y, 5.95, 0.1, ac, radius=True)
        oval(s, x + 0.3, y + 0.5, 0.6, 0.6, ac)
        text(s, x + 0.5, y + 0.62, 0.3, 0.3, str(i + 1), size=12, color=WHITE, font=HEAD_FONT,
             bold=True, align=PP_ALIGN.CENTER)
        text(s, x + 1.1, y + 0.44, 4.55, 0.36, h, size=16, color=ac, font=HEAD_FONT, bold=True)
        text(s, x + 1.1, y + 0.92, 4.55, 0.95, b, size=13.6, color=INK)
    rect(s, 0.85, 6.2, 12.1, 0.5, PALE_MINT, radius=True)
    text(s, 1.05, 6.25, 11.7, 0.4, 'Nursing’s unique focus: managing stimuli to promote adaptation.',
         size=13.8, color=EMERALD, italic=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_notes(s, 'Introduce the four metaparadigm concepts as Roy defines them. Keep this slide short: the next two slides take the same concepts further, and Nadia Nabi then examines each one in depth.')

    s = content_base(prs, nums[1], sec, 'Person as an Adaptive System')
    stages = [
        ('INPUT', 'Stimuli from self and environment', 0.85, 1.95, 2.6, EMERALD),
        ('CONTROL', 'Regulator + cognator coping processes', 3.85, 1.95, 2.75, ROYAL),
        ('MODES', 'Physiological • self-concept • roles • relationships', 7.0, 1.95, 2.8, EMERALD),
        ('OUTPUT', 'Adaptive or ineffective responses', 10.2, 1.95, 2.55, ROYAL)]
    for h, b, x, y, w, ac in stages:
        rect(s, x, y, w, 2.55, WHITE, line=ac, radius=True)
        rect(s, x, y, w, 0.18, ac, radius=True)
        text(s, x + 0.18, y + 0.38, w - 0.36, 0.4, h, size=17, color=ac, font=HEAD_FONT, bold=True,
             align=PP_ALIGN.CENTER)
        text(s, x + 0.2, y + 0.95, w - 0.4, 0.95, b, size=13.4, color=INK, align=PP_ALIGN.CENTER)
        ex = {'INPUT': 'e.g. pain, surgery, news',
              'CONTROL': 'automatic + learned',
              'MODES': 'where behaviour is seen',
              'OUTPUT': 'e.g. healing, anxiety'}[h]
        rect(s, x + 0.14, y + 2.02, w - 0.28, 0.34, PALE_MINT if ac == EMERALD else PALE_LILAC, radius=True)
        text(s, x + 0.16, y + 2.06, w - 0.32, 0.28, ex, size=10.5,
             color=EMERALD if ac == EMERALD else ROYAL, italic=True, align=PP_ALIGN.CENTER)
    for x1, x2 in [(3.45, 3.85), (6.6, 7.0), (9.8, 10.2)]:
        arrow_between(s, x1, 3.2, x2, 3.2, color=MUTED, width=2)
    line(s, 11.45, 4.5, 11.45, 5.05, color=ROYAL, width=2)
    line(s, 11.45, 5.05, 2.15, 5.05, color=ROYAL, width=2)
    arrow_between(s, 2.15, 5.05, 2.15, 4.5, color=ROYAL, width=2)
    text(s, 4.6, 5.16, 4.3, 0.35, 'FEEDBACK  •  responses become new stimuli', size=12.5,
         color=ROYAL, bold=True, align=PP_ALIGN.CENTER)
    rect(s, 0.85, 5.95, 12.1, 0.62, PALE_LILAC, radius=True)
    text(s, 1.08, 6.06, 11.65, 0.42,
         'The person functions as a whole — biological, psychological and social parts are interdependent.',
         size=14.8, color=DEEP_VIOLET, italic=True, align=PP_ALIGN.CENTER)
    add_notes(s, 'Use the diagram as a system. Inputs are stimuli. Control processes are the regulator and cognator. The four modes show where behaviour can be observed. Outputs are adaptive or ineffective responses. Feedback means the system is always changing.')

    s = content_base(prs, nums[2], sec, 'Environment, Health and Nursing')
    rows = [
        ('ENVIRONMENT', 'The changing world around and within the person; the source of focal, contextual and residual stimuli.', 'Person and environment continuously exchange matter, energy and information.', EMERALD),
        ('HEALTH', 'A state and process of being and becoming integrated and whole.', 'Adaptation supports health; ineffective responses may reduce integration and wholeness.', ROYAL),
        ('NURSING', 'Assess behaviour and stimuli, diagnose adaptation, set goals, manage stimuli and evaluate responses.', 'Aim: increase adaptive responses and decrease ineffective responses.', EMERALD)]
    for i, (h, b1, b2, ac) in enumerate(rows):
        y = 1.85 + i * 1.55
        rect(s, 0.85, y, 12.1, 1.35, WHITE, line=LILAC, radius=True)
        rect(s, 0.85, y, 2.55, 1.35, ac, radius=True)
        text(s, 0.95, y + 0.45, 2.35, 0.42, h, size=15, color=WHITE, font=HEAD_FONT, bold=True,
             align=PP_ALIGN.CENTER)
        text(s, 3.62, y + 0.2, 9.0, 0.48, b1, size=14.4, color=INK, bold=True)
        text(s, 3.62, y + 0.75, 9.0, 0.45, b2, size=13.6, color=INK_SOFT)
    add_notes(s, 'Show how the three concepts fit together. The environment supplies stimuli; health is the integrated outcome; nursing is the deliberate process that supports adaptation. The nursing aim is practical and measurable.')


# ---------------------------------------------------------------- MEMBER 5
def member5(prs, nums):
    sec = '05  •  Person, Environment, Health and Nursing'
    _photo_left(
        prs, nums[0], sec, 'The Concept of Person',
        [('Bio-psycho-social being: ', 'in constant interaction with a changing environment.'),
         ('Adaptive system: ', 'receives stimuli, processes them through coping mechanisms and responds as a whole.'),
         ('More than an individual: ', 'the model also applies to a family, group, community or society.'),
         ('Unique adaptation level: ', 'shaped by development, culture, experience and current stimuli.'),
         ('Nursing focus: ', 'the person’s behaviour and influencing stimuli — not only disease.')],
        'nurse_talk_duo.jpg', 'Seeing the whole person',
        'Present the person as the centre of the model. Roy’s person is active, not passive: people respond, choose and adapt. Emphasise that the model can be applied to groups as well as individuals, and that each person’s adaptation level is unique.',
        key='Person = individual or group adaptive system.')

    s = content_base(prs, nums[1], sec, 'The Concept of Environment')
    cx, cy = 3.55, 4.05
    oval(s, cx - 2.25, cy - 2.25, 4.5, 4.5, LILAC)
    oval(s, cx - 1.6, cy - 1.6, 3.2, 3.2, LAVENDER)
    oval(s, cx - 0.95, cy - 0.95, 1.9, 1.9, EMERALD)
    text(s, cx - 0.9, cy - 0.22, 1.8, 0.4, 'PERSON', size=15, color=WHITE, font=HEAD_FONT,
         bold=True, align=PP_ALIGN.CENTER)
    text(s, cx - 1.5, cy - 1.32, 3.0, 0.3, 'INTERNAL', size=11, color=DEEP_VIOLET, bold=True,
         align=PP_ALIGN.CENTER)
    text(s, cx - 2.1, cy - 2.05, 4.2, 0.3, 'EXTERNAL ENVIRONMENT', size=11, color=ROYAL, bold=True,
         align=PP_ALIGN.CENTER)
    _bullets_block(s, [
        ('Definition: ', 'all conditions, circumstances and influences surrounding and affecting the person.'),
        ('External: ', 'family, hospital, culture, workload and physical surroundings.'),
        ('Internal: ', 'oxygenation, fluid balance, emotions, beliefs and coping.'),
        ('Constant interaction: ', 'change in one produces change in the other.'),
        ('Stimulus categories: ', 'focal, contextual and residual may change as the situation changes.')],
        x=6.4, y=1.82, w=6.05, h=3.55, size=14.6)
    rect(s, 6.4, 5.5, 6.05, 1.15, PALE_LILAC, radius=True)
    text(s, 6.6, 5.62, 5.6, 0.95,
         [('KEY IDEA  ', {'bold': True, 'color': ROYAL, 'size': 10.5}),
          ('the environment is not only the hospital room — it includes the person’s own body, beliefs and feelings.',
           {'size': 13, 'color': INK})])
    text(s, 0.95, 6.55, 5.2, 0.4,
         'Nursing works on both rings.', size=12, color=EMERALD, italic=True,
         align=PP_ALIGN.CENTER)
    add_notes(s, 'The environment is not just the hospital room: it includes the person’s internal state. Because person and environment constantly exchange matter, energy and information, adaptation is never static. This slide sets up the stimuli section.')

    s = content_base(prs, nums[2], sec, 'The Concepts of Health and Nursing')
    card(s, 0.85, 1.85, 5.9, 3.3, 'HEALTH', [
        ('Integrated and whole: ', 'a state and process of being and becoming.'),
        ('Dynamic continuum: ', 'more than the absence of disease.'),
        ('Adaptation outcome: ', 'effective coping supports soundness of body and mind.'),
        ('Includes dignity: ', 'health and quality of life remain goals at the end of life.')],
        fill=WHITE, accent=EMERALD, body_size=13.8)
    card(s, 6.95, 1.85, 6.0, 3.3, 'NURSING', [
        ('Science and practice: ', 'a discipline focused on adaptation.'),
        ('Assess and collaborate: ', 'assess behaviour and stimuli; set goals with the person.'),
        ('Manage stimuli: ', 'alter, increase, decrease, remove or maintain them.'),
        ('Evaluate: ', 'judge adaptive responses and revise the plan.')],
        fill=WHITE, accent=ROYAL, body_size=13.8)
    rect(s, 0.85, 5.32, 5.9, 0.72, PALE_MINT, radius=True)
    text(s, 1.05, 5.4, 5.5, 0.58,
         [('IN PRACTICE  ', {'bold': True, 'color': EMERALD, 'size': 10.5}),
          ('a patient who sleeps well, eats, mobilises and feels hopeful after surgery is showing integration.', {'size': 12, 'color': INK})])
    rect(s, 6.95, 5.32, 6.0, 0.72, PALE_LILAC, radius=True)
    text(s, 7.15, 5.4, 5.6, 0.58,
         [('IN PRACTICE  ', {'bold': True, 'color': ROYAL, 'size': 10.5}),
          ('the nurse teaches inhaler technique, reduces a noisy environment and reviews the response next shift.', {'size': 12, 'color': INK})])
    rect(s, 0.85, 6.22, 12.1, 0.42, DEEP_VIOLET, radius=True)
    text(s, 1.05, 6.27, 11.7, 0.32,
         'Health is the outcome; nursing is the purposeful process that supports it.',
         size=14, color=WHITE, italic=True, align=PP_ALIGN.CENTER)
    add_notes(s, 'Health is presented as integration and wholeness rather than a simple normal/abnormal label. Nursing is the deliberate process: assess, set goals, manage stimuli and evaluate. This leads naturally into the next section on stimuli.')


# ---------------------------------------------------------------- MEMBER 6
def member6(prs, nums):
    sec = '06  •  Stimuli'
    s = content_base(prs, nums[0], sec, 'Introduction to Stimuli')
    cx, cy = 3.45, 3.9
    oval(s, cx - 1.05, cy - 1.05, 2.1, 2.1, EMERALD)
    text(s, cx - 0.85, cy - 0.28, 1.7, 0.5, 'PERSON', size=17, color=WHITE, font=HEAD_FONT,
         bold=True, align=PP_ALIGN.CENTER)
    arrow_between(s, 3.32, 2.7, cx - 0.9, cy - 0.72, color=ROYAL, width=2.5)
    arrow_between(s, 3.32, 5.5, cx - 0.9, cy + 0.72, color=EMERALD, width=2.5)
    text(s, 0.78, 1.72, 2.4, 0.34, 'EXTERNAL STIMULI', size=11.5, color=ROYAL, bold=True)
    text(s, 0.78, 6.06, 2.4, 0.34, 'INTERNAL STIMULI', size=11.5, color=EMERALD, bold=True)
    chip(s, 0.78, 2.52, 'family • hospital • culture', fill=LILAC, color=DEEP_VIOLET, w=2.5, size=10.5)
    chip(s, 0.78, 5.42, 'pain • beliefs • emotions', fill=MINT, color=DEEP_GREEN, w=2.5, size=10.5)
    text(s, 0.6, 6.38, 5.6, 0.52,
         'The same stimulus affects people differently, because each person has a different adaptation level.',
         size=11.5, color=INK_SOFT, italic=True)
    arrow_between(s, cx + 1.05, cy, 6.15, cy, color=MUTED, width=2.5)
    text(s, 4.55, 3.42, 1.7, 0.35, 'RESPONSE', size=11.5, color=MUTED, bold=True,
         align=PP_ALIGN.CENTER)
    _bullets_block(s, [
        ('Definition: ', 'any internal or external factor that provokes a response or influences adaptation.'),
        ('Sources: ', 'the changing environment and the person’s own body and mind.'),
        ('Effect: ', 'depends on the person’s adaptation level and current coping.'),
        ('Dynamic: ', 'a stimulus may be positive or challenging; its category can change.'),
        ('Nursing task: ', 'identify the stimuli most affecting behaviour before planning care.')],
        x=6.65, y=1.85, w=6.0, h=4.5, size=15.0,
        key='A stimulus is a point of interaction between person and environment.', key_label='KEY TERM')
    add_notes(s, 'Define stimulus as anything that provokes a response. Use the diagram to show internal and external sources. The same stimulus does not affect everyone equally: adaptation level and coping explain the difference. Nurses assess stimuli before choosing interventions.')

    s = content_base(prs, nums[1], sec, 'Focal, Contextual and Residual Stimuli')
    stim = [
        ('FOCAL', 'The immediate stimulus most directly confronting the person; the main concern requiring a response.',
         'Example: postoperative wound pain.', EMERALD, 'target'),
        ('CONTEXTUAL', 'All other stimuli present in the situation that add to the effect of the focal stimulus.',
         'Example: IV line, noisy ward, fatigue, family support.', ROYAL, 'rings'),
        ('RESIDUAL', 'Factors that may affect the person, but whose effect is not yet clearly validated.',
         'Example: past hospital experiences, cultural beliefs.', MUTED, 'drop')]
    for i, (h, b, ex, ac, emb) in enumerate(stim):
        x = 0.85 + i * 4.13
        rect(s, x, 1.85, 3.85, 4.3, WHITE, line=LILAC, radius=True)
        oval(s, x + 1.35, 2.15, 1.15, 1.15, ac, transparency=12)
        emblem(s, x + 1.925, 2.72, kind=emb, color=WHITE, scale=0.62)
        text(s, x + 0.25, 3.55, 3.35, 0.4, h, size=18, color=ac, font=HEAD_FONT, bold=True,
             align=PP_ALIGN.CENTER)
        text(s, x + 0.28, 4.12, 3.3, 1.0, b, size=14.4, color=INK, align=PP_ALIGN.CENTER)
        rect(s, x + 0.25, 5.28, 3.35, 0.66, PALE_MINT if ac == EMERALD else PALE_LILAC, radius=True)
        text(s, x + 0.38, 5.36, 3.1, 0.5, ex, size=12.8, color=INK_SOFT, italic=True,
             align=PP_ALIGN.CENTER)
    text(s, 0.85, 6.38, 12.1, 0.3,
         'Residual stimuli become contextual or focal only when their effect is confirmed.',
         size=14.5, color=MUTED, italic=True, align=PP_ALIGN.CENTER)
    add_notes(s, 'This is a core slide. Use one patient example to make the three categories clear. Focal is what is confronting the person now. Contextual stimuli add to that effect. Residual factors are possible influences that must be validated. Categories can shift as assessment continues.')

    s = content_base(prs, nums[2], sec, 'Practical Examples of the Three Stimuli')
    rect(s, 0.85, 1.78, 12.1, 0.66, DEEP_GREEN, radius=True)
    text(s, 1.1, 1.9, 11.6, 0.42,
         [('CASE  ', {'bold': True, 'color': SAGE, 'size': 12}),
          ('A 24-year-old patient, first day after appendectomy.', {'color': WHITE, 'size': 17})],
         valign=MSO_ANCHOR.MIDDLE)
    rows = [
        ('FOCAL', 'Incisional pain rated 7/10', 'Immediate internal stimulus demanding a response.', EMERALD),
        ('CONTEXTUAL', 'IV cannula • noisy ward • poor sleep • limited mobility • anxious family',
         'These add to the pain and increase coping demands.', ROYAL),
        ('RESIDUAL', 'Past surgery • “good patients do not complain” • fear of addiction',
         'Possible influences; the nurse must explore and validate them.', MUTED)]
    for i, (h, b, d, ac) in enumerate(rows):
        y = 2.68 + i * 1.1
        rect(s, 0.85, y, 12.1, 0.95, WHITE, line=LILAC, radius=True)
        rect(s, 0.85, y, 1.85, 0.95, ac, radius=True)
        text(s, 0.95, y + 0.28, 1.65, 0.38, h, size=14.5, color=WHITE, font=HEAD_FONT, bold=True,
             align=PP_ALIGN.CENTER)
        text(s, 2.95, y + 0.14, 9.65, 0.4, b, size=14.4, color=INK, bold=True)
        text(s, 2.95, y + 0.56, 9.65, 0.32, d, size=12.8, color=INK_SOFT)
    rect(s, 0.85, 6.15, 12.1, 0.56, PALE_LILAC, radius=True)
    text(s, 1.08, 6.24, 11.65, 0.4,
         [('NURSING LINK  ', {'bold': True, 'color': ROYAL, 'size': 11.5}),
          ('Treat the focal stimulus • modify contextual stimuli • explore residual beliefs.',
           {'size': 14, 'color': INK})])
    add_notes(s, 'Apply the categories to a familiar postoperative case. Notice that contextual stimuli can often be changed by nursing care. Residual beliefs need sensitive assessment — do not assume them from culture or age. This example sets up the coping mechanisms in the next section.')


# ---------------------------------------------------------------- MEMBER 7
def member7(prs, nums):
    sec = '07  •  Coping Mechanisms'
    s = content_base(prs, nums[0], sec, 'Introduction to Coping Mechanisms')
    oval(s, 0.95, 2.0, 2.55, 2.55, EMERALD)
    oval(s, 3.35, 2.0, 2.55, 2.55, ROYAL)
    text(s, 1.02, 2.95, 2.4, 0.4, 'REGULATOR', size=15, color=WHITE, font=HEAD_FONT,
         bold=True, align=PP_ALIGN.CENTER)
    text(s, 3.42, 2.95, 2.4, 0.4, 'COGNATOR', size=15, color=WHITE, font=HEAD_FONT,
         bold=True, align=PP_ALIGN.CENTER)
    text(s, 1.02, 3.35, 2.4, 0.9, 'automatic\nbody response', size=10.5, color=MINT,
         align=PP_ALIGN.CENTER)
    text(s, 3.42, 3.35, 2.4, 0.9, 'thinking, learning,\nfeeling', size=10.5, color=LILAC,
         align=PP_ALIGN.CENTER)
    oval(s, 3.07, 3.02, 0.72, 0.72, WHITE)
    text(s, 3.07, 3.1, 0.72, 0.34, '+', size=20, color=ROYAL, bold=True, align=PP_ALIGN.CENTER)
    arrow_between(s, 3.65, 4.75, 3.65, 5.35, color=MUTED, width=2.5)
    chip(s, 1.55, 5.4, 'COPING  →  RESPONSES', fill=PALE_MINT, color=DEEP_GREEN, w=3.55, h=0.4, size=12)
    _bullets_block(s, [
        ('Definition: ', 'the control processes a person uses to respond to stimuli.'),
        ('Innate and acquired: ', 'some mechanisms are inborn; others are learned and developed.'),
        ('Automatic or deliberate: ', 'responses may be physiological, psychological or social.'),
        ('Two subsystems: ', 'the regulator and the cognator work together.'),
        ('Outcome: ', 'effective coping gives adaptive responses; ineffective coping signals a need for nursing.')],
        x=6.55, y=1.82, w=6.1, h=3.6, size=15.0)
    rect(s, 0.85, 5.95, 12.1, 0.82, DEEP_GREEN, radius=True)
    text(s, 1.1, 6.03, 11.6, 0.68,
         [('BOTH AT ONCE  ', {'bold': True, 'color': SAGE, 'size': 10.5}),
          ('a patient with pneumonia breathes faster (regulator) and also understands the diagnosis and asks for help (cognator).',
           {'color': WHITE, 'size': 13.4})], valign=MSO_ANCHOR.MIDDLE)
    add_notes(s, 'Coping is the control process of the model. Explain that coping is partly innate and partly learned, which is why teaching and support are nursing interventions. Stress that the regulator and cognator are not alternatives — they work together.')

    s = content_base(prs, nums[1], sec, 'Regulator Subsystem')
    steps = [('STIMULUS', 'Internal or external change', 'any change in the person or environment', EMERALD),
             ('RECEPTORS', 'Neural, chemical and endocrine input', 'sensors that detect the change', EMERALD),
             ('PROCESSING', 'CNS, autonomic and endocrine activity', 'brain, nerves and glands coordinate', ROYAL),
             ('RESPONSE', 'Physiological coping response', 'body functions adjust to the demand', ROYAL),
             ('EXAMPLE', 'Stress → adrenaline → ↑ HR, BP and glucose', 'the classic fight-or-flight pattern', EMERALD)]
    for i, (h, b, gloss, ac) in enumerate(steps):
        x = 0.85 + i * 2.48
        rect(s, x, 1.85, 2.3, 1.85, WHITE, line=ac, radius=True)
        text(s, x + 0.12, 1.96, 2.06, 0.26, f'0{i+1}', size=10, color=LAVENDER if ac == ROYAL else SAGE,
             font=HEAD_FONT, bold=True, align=PP_ALIGN.CENTER)
        text(s, x + 0.12, 2.2, 2.06, 0.28, h, size=12, color=ac, font=HEAD_FONT, bold=True,
             align=PP_ALIGN.CENTER)
        text(s, x + 0.12, 2.52, 2.06, 0.6, b, size=11.6, color=INK, align=PP_ALIGN.CENTER)
        rect(s, x + 0.12, 3.2, 2.06, 0.36, PALE_MINT if ac == EMERALD else PALE_LILAC, radius=True)
        text(s, x + 0.16, 3.24, 1.98, 0.3, gloss, size=9.4,
             color=EMERALD if ac == EMERALD else ROYAL, italic=True, align=PP_ALIGN.CENTER)
        if i < 4:
            text(s, x + 2.3, 2.6, 0.18, 0.3, '›', size=20, color=MUTED, bold=True,
                 align=PP_ALIGN.CENTER)
    bullets(s, 0.85, 3.95, 12.1, 2.6, [
        ('Automatic system: ', 'the body’s built-in physiological coping response.'),
        ('Input channels: ', 'neural, chemical and endocrine pathways carry information.'),
        ('Processing: ', 'the central and autonomic nervous systems and endocrine glands respond.'),
        ('Output: ', 'changes in heart rate, breathing, blood pressure, glucose and other body functions.'),
        ('Nursing relevance: ', 'vital signs and physical findings reveal regulator activity, especially in acute illness.')],
        size=14.6, space_after=9)
    rect(s, 0.85, 5.9, 12.1, 0.7, DEEP_GREEN, radius=True)
    text(s, 1.1, 6.0, 11.6, 0.52,
         [('BEDSIDE LINK  ', {'bold': True, 'color': SAGE, 'size': 11}),
          ('a patient in shock shows a racing pulse, falling blood pressure and cool skin — the regulator at work.',
           {'color': WHITE, 'size': 14})], valign=MSO_ANCHOR.MIDDLE)
    add_notes(s, 'The regulator handles automatic physiological responses. Walk the chain from stimulus to receptors to processing to response. Point out the clinical link: the regulator is what nurses observe when they take vital signs or interpret laboratory results.')

    s = content_base(prs, nums[2], sec, 'Cognator Subsystem and Their Combined Function')
    card(s, 0.85, 1.85, 5.9, 2.75, 'COGNATOR  •  COGNITIVE–EMOTIVE', [
        ('Perceptual / information processing: ', 'selecting, organising and interpreting information.'),
        ('Learning: ', 'using past experience and new teaching.'),
        ('Judgement: ', 'choosing a course of action.'),
        ('Emotion: ', 'experiencing and managing feelings.')], fill=WHITE, accent=ROYAL, body_size=14.0)
    card(s, 6.95, 1.85, 6.0, 2.75, 'COMBINED FUNCTION', [
        ('Regulator: ', 'automatic body response.'),
        ('Cognator: ', 'thinking, learning, judgement and feeling.'),
        ('Interaction: ', 'physiological responses and thoughts/emotions influence each other.'),
        ('Observed output: ', 'behaviour in all four adaptive modes.')], fill=WHITE, accent=EMERALD, body_size=14.0)
    text(s, 0.85, 4.98, 6.0, 0.24, 'THE FOUR COGNATOR PROCESSES', size=9.5, color=MUTED, bold=True)
    for i, (lab, col) in enumerate([('PERCEPTION', ROYAL), ('LEARNING', EMERALD),
                                    ('JUDGEMENT', ROYAL), ('EMOTION', EMERALD)]):
        chip(s, 0.85 + i * 3.06, 5.3, lab, fill=PALE_LILAC if col == ROYAL else PALE_MINT,
             color=DEEP_VIOLET if col == ROYAL else DEEP_GREEN, w=2.45, h=0.44, size=11.5)
    rect(s, 0.85, 6.15, 12.1, 0.8, DEEP_VIOLET, radius=True)
    text(s, 1.12, 6.24, 11.55, 0.62,
         [('CLINICAL EXAMPLE  ', {'bold': True, 'color': LAVENDER, 'size': 11.5}),
          ('A patient notices tremor, recalls hypoglycaemia teaching, takes glucose, seeks help and manages anxiety — cognator and regulator working together.',
           {'color': WHITE, 'size': 14.5})], valign=MSO_ANCHOR.MIDDLE)
    add_notes(s, 'The cognator handles complex human responses: perception, learning, judgement and emotion. Use the hypoglycaemia example to show both subsystems together. The nurse sees the combined output in the four adaptive modes, not the subsystems directly.')


# ---------------------------------------------------------------- MEMBER 8
def member8(prs, nums):
    sec = '08  •  Four Adaptive Modes'
    s = content_base(prs, nums[0], sec, 'Introduction to the Four Adaptive Modes')
    quads = [
        ('PHYSIOLOGICAL', 'Body responses to physical needs; in groups, physical resources and operations.',
         'Observed as vital signs, skin, sleep, pain and activity.', EMERALD, 0.85, 1.8, 'plus'),
        ('SELF-CONCEPT', 'Psychological and spiritual self; in groups, identity, culture and goals.',
         'Observed as how the person describes themselves.', ROYAL, 7.0, 1.8, 'heart'),
        ('ROLE FUNCTION', 'The roles a person or group occupies and performs in society.',
         'Observed as role performance and role strain.', ROYAL, 0.85, 3.95, 'clipboard'),
        ('INTERDEPENDENCE', 'Relationships, affection, inclusion and support among people or groups.',
         'Observed as closeness, support, communication.', EMERALD, 7.0, 3.95, 'people')]
    for h, b, note, ac, x, y, emb in quads:
        rect(s, x, y, 5.95, 2.14, WHITE, line=LILAC, radius=True)
        rect(s, x, y, 5.95, 0.1, ac, radius=True)
        oval(s, x + 0.32, y + 0.38, 0.8, 0.8, ac)
        emblem(s, x + 0.72, y + 0.78, kind=emb, color=WHITE, scale=0.42)
        text(s, x + 1.32, y + 0.36, 4.3, 0.4, h, size=17.5, color=ac, font=HEAD_FONT, bold=True)
        text(s, x + 0.32, y + 1.18, 5.3, 0.56, b, size=13.6, color=INK)
        text(s, x + 0.32, y + 1.76, 5.3, 0.3, note, size=11.2, color=INK_SOFT, italic=True)
    rect(s, 0.85, 6.2, 12.1, 0.5, PALE_LILAC, radius=True)
    text(s, 1.05, 6.25, 11.7, 0.4,
         'All four modes are assessed together: one stimulus, such as surgery, can affect all of them at once.',
         size=13, color=ROYAL, italic=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_notes(s, 'The adaptive modes are the observable expression of coping. Introduce all four before going deeper. Stress that they are interrelated: one event, such as surgery, can affect physiology, self-concept, roles and relationships at the same time.')

    s = content_base(prs, nums[1], sec, 'Physiological and Self-Concept Modes')
    _mode_panel(s, 0.85, 1.85, 6.0, 3.95, 'PHYSIOLOGICAL MODE', [
        ('Purpose: ', 'maintain physiological integrity.'),
        ('Nine components: ', 'oxygenation, nutrition, elimination, activity and rest, protection, senses, fluid and electrolytes, neurological and endocrine function.'),
        ('Assessment: ', 'airway, breathing, circulation, skin, sleep, pain and vital signs.'),
        ('Example: ', 'supporting oxygenation and wound healing after surgery.')],
        ['Oxygenation', 'Nutrition', 'Elimination', 'Activity & rest', 'Protection'],
        EMERALD, note='Behaviour is observed as vital signs, skin, sleep and comfort.')
    _mode_panel(s, 7.0, 1.85, 5.95, 3.95, 'SELF-CONCEPT MODE', [
        ('Physical self: ', 'body sensation and body image.'),
        ('Personal self: ', 'self-consistency, self-ideal and moral-ethical-spiritual self.'),
        ('Example: ', 'altered body image after a stoma or amputation affects coping.'),
        ('For groups: ', 'self-concept becomes group identity, shared goals and culture.')],
        ['Body image', 'Self-ideal', 'Moral-ethical self', 'Spiritual self'],
        ROYAL, note='Behaviour is observed as feelings, beliefs and self-description.')
    rect(s, 0.85, 6.0, 12.1, 0.46, DEEP_GREEN, radius=True)
    text(s, 1.05, 6.04, 11.7, 0.38,
         'Both modes interact: a changed body can reshape self-concept, and self-concept can change healing behaviour.',
         size=12.8, color=WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_notes(s, 'The physiological mode has nine components — do not list them too quickly; give examples. Then move to self-concept, which includes body image and the personal, moral and spiritual self. For groups, this mode is about identity and shared culture.')

    s = content_base(prs, nums[2], sec, 'Role Function and Interdependence Modes')
    _mode_panel(s, 0.85, 1.85, 6.0, 3.95, 'ROLE FUNCTION MODE', [
        ('Role: ', 'expected behaviour for a position in society.'),
        ('Primary: ', 'age, sex and developmental stage — for example, adult woman.'),
        ('Secondary: ', 'achieved positions — nurse, mother, shopkeeper.'),
        ('Tertiary: ', 'temporary or chosen roles — patient, student, support-group member.'),
        ('Ineffective responses: ', 'role conflict, role failure or role distance.')],
        ['Primary role', 'Secondary role', 'Tertiary role', 'Role conflict'],
        ROYAL, note='Behaviour is observed as role performance and role strain.', body_size=12.4)
    _mode_panel(s, 7.0, 1.85, 5.95, 3.95, 'INTERDEPENDENCE MODE', [
        ('Focus: ', 'close relationships and the giving and receiving of affection and support.'),
        ('Key elements: ', 'inclusion, nurture, significant others and support systems.'),
        ('Example: ', 'a spouse supports diabetes care while the patient keeps autonomy.'),
        ('For groups: ', 'relations with other groups and the use of resources and infrastructure.')],
        ['Inclusion', 'Affection', 'Support system', 'Autonomy'],
        EMERALD, note='Behaviour is observed as closeness, support and communication.')
    rect(s, 0.85, 6.0, 12.1, 0.46, DEEP_VIOLET, radius=True)
    text(s, 1.05, 6.04, 11.7, 0.38,
         'Illness rarely affects one mode alone: changed roles and relationships also change how a person copes.',
         size=12.8, color=WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_notes(s, 'Use familiar examples for roles: primary roles are tied to development, secondary roles are achieved, and tertiary roles are often temporary. Interdependence is about balance — receiving support without losing independence. The next presenter will show how the nursing process assesses these modes.')


# ---------------------------------------------------------------- MEMBER 9
def member9(prs, nums):
    sec = '09  •  Roy Adaptation Model Nursing Process'
    s = content_base(prs, nums[0], sec, 'Roy Adaptation Model Nursing Process')
    steps = [
        ('01', 'BEHAVIOUR\nASSESSMENT', 'Data in the four adaptive modes'),
        ('02', 'STIMULI\nASSESSMENT', 'Focal, contextual and residual stimuli'),
        ('03', 'NURSING\nDIAGNOSIS', 'Adaptation problem + influential stimuli'),
        ('04', 'GOAL\nSETTING', 'Mutual, behavioural goals and outcomes'),
        ('05', 'INTERVENTION', 'Manage stimuli and support coping'),
        ('06', 'EVALUATION', 'Compare behaviour with goals')]
    for i, (n, h, b) in enumerate(steps):
        x = 0.85 + i * 2.03
        ac = EMERALD if i % 2 == 0 else ROYAL
        rect(s, x, 2.0, 1.82, 3.1, WHITE, line=ac, radius=True)
        oval(s, x + 0.57, 2.22, 0.68, 0.68, ac)
        text(s, x + 0.57, 2.35, 0.68, 0.38, n, size=17, color=WHITE, font=HEAD_FONT, bold=True,
             align=PP_ALIGN.CENTER)
        text(s, x + 0.12, 3.15, 1.58, 0.75, h, size=13.5, color=ac, font=HEAD_FONT, bold=True,
             align=PP_ALIGN.CENTER)
        text(s, x + 0.14, 4.02, 1.54, 0.9, b, size=12.3, color=INK, align=PP_ALIGN.CENTER)
        if i < 5:
            text(s, x + 1.82, 3.25, 0.22, 0.4, '›', size=24, color=MUTED, bold=True,
                 align=PP_ALIGN.CENTER)
    line(s, 11.95, 5.3, 11.95, 5.62, color=ROYAL, width=2)
    line(s, 11.95, 5.62, 1.75, 5.62, color=ROYAL, width=2)
    arrow_between(s, 1.75, 5.62, 1.75, 5.3, color=ROYAL, width=2)
    text(s, 4.05, 5.68, 5.9, 0.28, 'FEEDBACK  •  evaluation data become new assessment data',
         size=11.5, color=ROYAL, bold=True, align=PP_ALIGN.CENTER)
    for i, (lab, fill, col, note) in enumerate([
            ('ADAPTIVE RESPONSE', MINT, EMERALD, 'goals met — continue and reinforce'),
            ('INEFFECTIVE RESPONSE', LILAC, ROYAL, 'goals not met — reassess and revise')]):
        x = 0.85 + i * 6.15
        rect(s, x, 6.42, 5.95, 0.46, fill, radius=True)
        text(s, x + 0.18, 6.45, 5.6, 0.4,
             [(lab + '  ', {'bold': True, 'color': col, 'size': 10.5}), (note, {'size': 11.5, 'color': INK})],
             valign=MSO_ANCHOR.MIDDLE)
    add_notes(s, 'Present the six steps as Roy’s version of the nursing process. The first two steps are distinctive: assess behaviour, then assess the stimuli influencing it. Evaluation is not the end — it feeds back into reassessment.')

    s = content_base(prs, nums[1], sec, 'Assessment, Nursing Diagnosis and Goal Setting')
    photo_framed(s, 'assets/img/bp_check_duo.jpg', 9.25, 1.82, 3.3, 2.62,
                 caption='First-level assessment', accent=EMERALD, shadow=ROYAL)
    card(s, 0.85, 1.82, 8.0, 1.55, '01  •  TWO-LEVEL ASSESSMENT', [
        ('Behaviour first: ', 'observe responses in the four adaptive modes.'),
        ('Stimuli second: ', 'identify focal, contextual and residual stimuli.')],
        fill=WHITE, accent=EMERALD, body_size=13.6, head_size=15)
    card(s, 0.85, 3.47, 8.0, 1.45, '02  •  NURSING DIAGNOSIS', [
        ('Problem plus influences: ', '“Ineffective coping related to uncontrolled pain and lack of information.”')],
        fill=WHITE, accent=ROYAL, body_size=13.6, head_size=15)
    card(s, 0.85, 5.02, 8.0, 1.85, '03  •  GOAL SETTING', [
        ('Mutual and behavioural: ', 'specific, observable and time-framed.'),
        ('Example: ', '“Within 24 hours, pain will be ≤3/10 using two relief techniques.”')],
        fill=WHITE, accent=EMERALD, body_size=13.6, head_size=15)
    add_notes(s, 'Explain the two levels of assessment with examples. A nursing diagnosis in this model links the adaptation problem with the stimuli causing it. Goals must be set with the patient and written so that behaviour can be observed and measured.')

    s = content_base(prs, nums[2], sec, 'Nursing Intervention and Evaluation')
    card(s, 0.85, 1.85, 5.9, 2.95, 'INTERVENTION  •  MANAGE STIMULI', [
        ('Strategies: ', 'alter, increase, decrease, remove or maintain stimuli.'),
        ('Partnership: ', 'involve the person and family; build on coping strengths.'),
        ('Support coping: ', 'teaching, resources and emotional support.'),
        ('Example: ', 'analgesia, positioning, a quiet room, education.')],
        fill=WHITE, accent=EMERALD, body_size=13.4)
    card(s, 6.95, 1.85, 6.0, 2.95, 'EVALUATION  •  JUDGE ADAPTATION', [
        ('Reassess: ', 'observe behaviour in the four modes again.'),
        ('Compare: ', 'judge behaviour against the expected outcomes.'),
        ('Analyse stimuli: ', 'decide whether the influential stimuli changed.'),
        ('Revise: ', 'continue, modify or stop the plan; document it.')],
        fill=WHITE, accent=ROYAL, body_size=13.4)
    rect(s, 0.85, 4.98, 12.1, 1.18, WHITE, line=LILAC, radius=True)
    text(s, 1.1, 5.0, 6.0, 0.22, 'MANAGING EACH STIMULUS CATEGORY', size=9.2, color=ROYAL, bold=True)
    for i, (lab, txt, col) in enumerate([
            ('FOCAL', 'treat the immediate problem — analgesia, positioning, wound care', EMERALD),
            ('CONTEXTUAL', 'change what surrounds it — noise, lighting, visiting, information', ROYAL),
            ('RESIDUAL', 'explore beliefs and past experience; correct misconceptions', MUTED)]):
        y = 5.30 + i * 0.26
        chip(s, 1.1, y, lab, fill=PALE_MINT if col == EMERALD else PALE_LILAC,
             color=DEEP_GREEN if col == EMERALD else DEEP_VIOLET, w=1.66, h=0.23, size=9.0)
        text(s, 2.78, y - 0.02, 9.6, 0.26, txt, size=11.8, color=INK)
    rect(s, 0.85, 6.25, 12.1, 0.42, PALE_LILAC, radius=True)
    text(s, 1.05, 6.29, 11.7, 0.32, 'INTERVENE  →  OBSERVE BEHAVIOUR  →  EVALUATE  →  RESET GOALS',
         size=13.5, color=DEEP_VIOLET, bold=True, align=PP_ALIGN.CENTER)
    add_notes(s, 'Intervention is not random: each action should change a stimulus or support coping. Evaluation asks whether the behaviour became more adaptive and whether the stimuli changed. If not, the nurse returns to assessment and resets the plan.')


# ---------------------------------------------------------------- MEMBER 10
def member10(prs, nums):
    sec = '10  •  Clinical Application and Conclusion'
    _photo_right(
        prs, nums[0], sec, 'Clinical Application of the Model',
        [('A practical map: ', 'Roy’s model guides care from assessment to evaluation in any setting.'),
         ('Medical–surgical: ', 'organises pain, mobility and wound-healing data around stimuli and modes.'),
         ('Chronic illness and diabetes: ', 'balances physiological needs with self-concept, roles and family support.'),
         ('Maternal-child and rehabilitation: ', 'focuses on developmental roles and changing coping.'),
         ('Community health: ', 'treats the family or community as the adaptive system.')],
        'nurse_assess_duo.jpg', 'Assessment across clinical settings',
        'Show that the model is not limited to one ward. Its strength is that it makes nursing’s focus explicit: assess behaviour and stimuli, change the stimuli, support coping, and measure the response. The next slide applies this to a diabetes case.',
        key='Change the stimuli, support coping, measure the response.')

    s = content_base(prs, nums[1], sec, 'Diabetes Patient Case Study Using the Four Adaptive Modes')
    rect(s, 0.85, 1.75, 12.1, 0.7, DEEP_VIOLET, radius=True)
    text(s, 1.08, 1.85, 11.65, 0.5,
         [('CASE  •  MR. A, 58  ', {'bold': True, 'color': LAVENDER, 'size': 12}),
          ('Type 2 diabetes  •  HbA1c 9.2%  •  small foot ulcer  •  shopkeeper  •  lives with his wife',
           {'color': WHITE, 'size': 15.5})], valign=MSO_ANCHOR.MIDDLE)
    rect(s, 0.85, 2.65, 12.1, 0.45, EMERALD, radius=True)
    text(s, 1.05, 2.73, 2.1, 0.3, 'MODE', size=12.5, color=WHITE, bold=True)
    text(s, 3.55, 2.73, 3.6, 0.3, 'ASSESSMENT', size=12.5, color=WHITE, bold=True)
    text(s, 7.75, 2.73, 4.85, 0.3, 'NURSING ACTION', size=12.5, color=WHITE, bold=True)
    rows = [
        ('PHYSIOLOGICAL', 'Hyperglycaemia; impaired skin integrity.',
         'Monitor glucose; nutrition plan; daily foot care; activity and rest.'),
        ('SELF-CONCEPT', '“My body is failing”; fear of amputation.',
         'Explore feelings; clear teaching; support a realistic body image.'),
        ('ROLE FUNCTION', 'Long shop hours disrupt meals and foot care.',
         'Mutual plan for work, rest and self-care; gradual return to roles.'),
        ('INTERDEPENDENCE', 'Wife wants to help; he resists dependency.',
         'Involve wife in education; share tasks while protecting autonomy.')]
    for i, (mode, assess, action) in enumerate(rows):
        y = 3.1 + i * 0.8
        rect(s, 0.85, y, 12.1, 0.8, WHITE if i % 2 == 0 else PALE_LILAC, line=LILAC, radius=False)
        text(s, 1.05, y + 0.12, 2.2, 0.55, mode, size=12.8,
             color=EMERALD if i % 2 == 0 else ROYAL, font=HEAD_FONT, bold=True)
        text(s, 3.55, y + 0.1, 3.85, 0.62, assess, size=12.6, color=INK)
        text(s, 7.75, y + 0.1, 4.95, 0.62, action, size=12.6, color=INK)
    rect(s, 0.85, 6.42, 12.1, 0.32, PALE_MINT, radius=True)
    text(s, 1.05, 6.44, 11.7, 0.28,
         'GOALS  •  Heal the ulcer  •  improve glucose control  •  return safely to valued roles',
         size=12.8, color=DEEP_GREEN, bold=True, align=PP_ALIGN.CENTER)
    add_notes(s, 'Talk through the case mode by mode. Notice how physical care, emotional support, role planning and family involvement are all required. The goals are holistic: healing, glucose control and a safe return to the roles that matter to Mr. A.')

    s = content_base(prs, nums[2], sec, 'Advantages, Limitations and Conclusion')
    card(s, 0.85, 1.85, 3.85, 4.25, 'ADVANTAGES', [
        'Holistic, systematic and patient-centred.',
        'Applicable across the lifespan and many settings.',
        'Observable behaviour and clear, shared goals.',
        'Useful for practice, education and research.',
        'Supports holistic documentation of care.'], fill=WHITE, accent=EMERALD, body_size=13.8)
    card(s, 4.93, 1.85, 3.85, 4.25, 'LIMITATIONS', [
        'Terminology can feel complex and abstract for beginners.',
        'A full assessment of modes and stimuli can be time-consuming.',
        'Less specific guidance for some clinical decisions.',
        'Requires local evidence and cultural sensitivity.',
        'Group application needs careful adaptation.'], fill=WHITE, accent=ROYAL, body_size=13.8)
    card(s, 9.0, 1.85, 3.95, 4.25, 'CONCLUSION', [
        'Roy’s central message: nursing promotes adaptation.',
        'Assess behaviour and stimuli; manage stimuli; support coping.',
        'The result: health, quality of life and dignity.',
        'A practical framework for individualised care.',
        'Nursing’s focus is adaptation, not disease alone.'], fill=WHITE, accent=EMERALD, body_size=13.8)
    rect(s, 0.85, 6.28, 12.1, 0.44, DEEP_GREEN, radius=True)
    text(s, 1.05, 6.32, 11.7, 0.34, 'ADAPTATION   →   HEALTH   →   QUALITY OF LIFE',
         size=15.5, color=WHITE, font=HEAD_FONT, bold=True, align=PP_ALIGN.CENTER)
    add_notes(s, 'End with a balanced judgement. The model is holistic and practical but takes time and practice to use well. Finish on Roy’s central message: adaptation is the route through which nursing supports health, quality of life and dignity.')

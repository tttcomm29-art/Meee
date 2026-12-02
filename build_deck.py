"""Assemble the complete 49-slide editorial BSN presentation."""
from decklib import *
from member_slides import member1, member2, member3, member4, member5, member6, member7, member8, member9, member10
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

prs = new_prs()

# ---------------------------------------------------------------- 01 COVER
s = add_slide(prs, DEEP_GREEN)
picture(s, 'assets/art/hero_cover.png', 6.55, -0.55, 7.4, 7.4)
text(s, 0.9, 0.72, 6.4, 0.35, 'BSN NURSING  •  GROUP PRESENTATION  •  2026', size=12.5,
     color=SAGE, bold=True)
line(s, 0.9, 1.22, 2.1, 1.22, color=LAVENDER, width=4)
text(s, 0.85, 1.45, 5.6, 1.55, 'SISTER CALLISTA', size=40, color=WHITE, font=HEAD_FONT,
     bold=True, line_spacing=0.95)
text(s, 0.85, 2.5, 5.6, 0.9, 'ROY', size=80, color=WHITE, font=HEAD_FONT, bold=True,
     line_spacing=0.9)
text(s, 0.92, 3.78, 6.2, 0.6, 'ROY ADAPTATION MODEL', size=24, color=LAVENDER,
     font=HEAD_FONT, bold=True)
text(s, 0.92, 4.42, 5.9, 0.9,
     'An artistic academic presentation on the theorist, the model and its use in nursing practice.',
     size=17, color=MINT, line_spacing=1.1)
photo_framed(s, 'assets/img/roy_portrait_duo.jpg', 8.55, 1.42, 3.75, 4.35,
             caption='Sister Callista Roy  •  born 1939', accent=EMERALD, shadow=ROYAL)
names_left = ['01  QUSAIN ALI', '02  M. ZAID', '03  MUSKAN', '04  S. ZEHRA', '05  NADIA NABI']
names_right = ['06  SABA SALAM', '07  ANSAR', '08  AWAIS', '09  M. SHOAIB', '10  NOOR MUHAMMAD']
text(s, 0.92, 5.48, 3.2, 0.28, 'PRESENTED BY', size=11, color=SAGE, bold=True)
for i, n in enumerate(names_left):
    text(s, 0.92, 5.85 + i * 0.22, 3.3, 0.22, n, size=10.5, color=WHITE)
for i, n in enumerate(names_right):
    text(s, 4.35, 5.85 + i * 0.22, 3.3, 0.22, n, size=10.5, color=WHITE)
text(s, 0.92, 7.12, 6.0, 0.24, 'Department of Nursing  •  Bachelor of Science in Nursing',
     size=9.5, color=LAVENDER)
text(s, 11.6, 7.1, 0.98, 0.26, '01', size=11, color=SAGE, font=HEAD_FONT, bold=True,
     align=PP_ALIGN.RIGHT)

# ---------------------------------------------------------------- 02 MEMBERS
s = content_base(prs, 2, 'Front Matter', 'Meet the Presenting Team',
                 kicker='GROUP MEMBERS  •  TEN SECTIONS, ONE SHARED STORY')
members = [
    ('QUSAIN ALI', 'Theorist introduction'), ('M. ZAID', 'History & development'),
    ('MUSKAN', 'Definition & philosophy'), ('S. ZEHRA', 'Major concepts'),
    ('NADIA NABI', 'Person & environment'), ('SABA SALAM', 'Stimuli'),
    ('ANSAR', 'Coping mechanisms'), ('AWAIS', 'Four adaptive modes'),
    ('M. SHOAIB', 'Nursing process'), ('NOOR MUHAMMAD', 'Clinical application')]
for i, (name, topic) in enumerate(members):
    row, col = divmod(i, 5)
    x = 0.85 + col * 2.42
    y = 1.9 + row * 2.28
    ac = EMERALD if (i + row) % 2 == 0 else ROYAL
    rect(s, x, y, 2.28, 2.0, WHITE, line=LILAC, radius=True)
    rect(s, x, y, 2.28, 0.13, ac, radius=True)
    text(s, x + 0.16, y + 0.28, 0.55, 0.45, f'{i+1:02d}', size=23,
         color=LAVENDER if ac == ROYAL else SAGE, font=HEAD_FONT, bold=True)
    text(s, x + 0.16, y + 0.8, 1.98, 0.6, name, size=(12.8 if len(name) > 12 else 14.2),
         color=ac, font=HEAD_FONT, bold=True)
    text(s, x + 0.16, y + 1.26, 1.98, 0.4, topic, size=11.6, color=INK_SOFT)
    line(s, x + 0.16, y + 1.66, x + 2.12, y + 1.66, color=LILAC, width=0.75)
    text(s, x + 0.16, y + 1.72, 1.98, 0.22, '3 slides  •  section ' + f'{i+1:02d}', size=9.5,
         color=MUTED)
rect(s, 0.85, 6.5, 12.1, 0.32, PALE_MINT, radius=True)
text(s, 1.05, 6.52, 11.7, 0.28,
     'Each member presents three dedicated content slides, introduced by an editorial section page.',
     size=12.5, color=DEEP_GREEN, italic=True, align=PP_ALIGN.CENTER)

# ---------------------------------------------------------------- 03 ROADMAP
s = content_base(prs, 3, 'Front Matter', 'Presentation Roadmap',
                 kicker='THE ACADEMIC STORY  •  FROM THEORIST TO CLINICAL APPLICATION')
stops = [
    ('01', 'Theorist', 'Qusain'), ('02', 'History', 'Zaid'), ('03', 'Definition', 'Muskan'),
    ('04', 'Concepts', 'Zehra'), ('05', 'Metaparadigm', 'Nadia'), ('06', 'Stimuli', 'Saba'),
    ('07', 'Coping', 'Ansar'), ('08', 'Modes', 'Awais'), ('09', 'Process', 'Shoaib'),
    ('10', 'Application', 'Noor')]
for i, (n, t, who) in enumerate(stops):
    row, col = divmod(i, 5)
    x = 0.85 + col * 2.42
    y = 1.9 + row * 2.15
    ac = EMERALD if row == 0 else ROYAL
    rect(s, x, y, 2.28, 1.58, WHITE, line=LILAC, radius=True)
    rect(s, x, y, 2.28, 0.1, ac, radius=True)
    text(s, x + 0.16, y + 0.16, 0.6, 0.45, n, size=24, color=ac, font=HEAD_FONT, bold=True)
    text(s, x + 0.16, y + 0.72, 1.96, 0.36, t, size=16, color=ac, font=HEAD_FONT, bold=True)
    text(s, x + 0.16, y + 1.18, 1.96, 0.3, who, size=12, color=INK_SOFT)
text(s, 0.85, 3.62, 11.6, 0.26, 'SECTIONS 01–05  •  THEORY AND CONCEPTS', size=9.5, color=MUTED,
     bold=True, align=PP_ALIGN.CENTER)
text(s, 0.85, 5.78, 11.6, 0.26, 'SECTIONS 06–10  •  STIMULI, COPING, MODES AND PRACTICE', size=9.5,
     color=MUTED, bold=True, align=PP_ALIGN.CENTER)
rect(s, 0.85, 6.42, 12.1, 0.34, DEEP_VIOLET, radius=True)
text(s, 1.05, 6.44, 11.7, 0.3,
     'Introduction  →  History  →  Model  →  Stimuli  →  Coping  →  Modes  →  Process  →  Clinical care  →  Conclusion',
     size=12.3, color=WHITE, align=PP_ALIGN.CENTER)

# ---------------------------------------------------------------- 04 OBJECTIVES
s = content_base(prs, 4, 'Front Matter', 'Learning Objectives',
                 kicker='BY THE END OF THIS PRESENTATION, YOU WILL BE ABLE TO')
objectives = [
    ('01', 'Describe', 'the life and work of Sister Callista Roy and the historical development of her model.',
     'Sections 01–02  •  slides 7–13'),
    ('02', 'Explain', 'the philosophical and scientific assumptions that underpin the Roy Adaptation Model.',
     'Section 03  •  slides 15–17'),
    ('03', 'Define', 'person, environment, health and nursing as the model’s four major concepts.',
     'Sections 04–05  •  slides 19–25'),
    ('04', 'Differentiate', 'focal, contextual and residual stimuli in clinical examples.',
     'Section 06  •  slides 27–29'),
    ('05', 'Compare', 'the regulator and cognator subsystems and the four adaptive modes.',
     'Sections 07–08  •  slides 31–37'),
    ('06', 'Apply', 'Roy’s six-step nursing process to a patient with diabetes.',
     'Sections 09–10  •  slides 39–45')]
for i, (n, lead, body, where) in enumerate(objectives):
    row, col = divmod(i, 3)
    x = 0.85 + col * 4.13
    y = 1.9 + row * 2.2
    ac = EMERALD if i % 2 == 0 else ROYAL
    rect(s, x, y, 3.85, 2.0, WHITE, line=LILAC, radius=True)
    rect(s, x, y, 3.85, 0.1, ac, radius=True)
    text(s, x + 0.2, y + 0.22, 0.7, 0.5, n, size=26, color=LAVENDER if ac == ROYAL else SAGE,
         font=HEAD_FONT, bold=True)
    text(s, x + 0.95, y + 0.28, 2.65, 0.36, lead.upper(), size=15, color=ac, font=HEAD_FONT,
         bold=True)
    text(s, x + 0.22, y + 0.82, 3.42, 0.7, body, size=12.8, color=INK)
    line(s, x + 0.22, y + 1.66, x + 3.6, y + 1.66, color=LILAC, width=0.75)
    text(s, x + 0.22, y + 1.73, 3.42, 0.24, where, size=9.6, color=MUTED)
rect(s, 0.85, 6.25, 12.1, 0.44, PALE_MINT, radius=True)
text(s, 1.05, 6.29, 11.7, 0.36,
     'Each objective is answered by a specific section — and revisited on the Key Learning Points slide.',
     size=12, color=DEEP_GREEN, italic=True, align=PP_ALIGN.CENTER)

# ---------------------------------------------------------------- 05 OVERVIEW INFOGRAPHIC
s = content_base(prs, 5, 'Front Matter', 'Roy Adaptation Model  •  Overview Infographic',
                 kicker='INPUT  →  PROCESS  →  OUTPUT  •  WITH FEEDBACK')
rect(s, 0.75, 1.9, 3.15, 4.25, PALE_MINT, line=EMERALD, radius=True)
text(s, 0.98, 2.12, 2.7, 0.38, 'INPUT  •  STIMULI', size=17, color=EMERALD, font=HEAD_FONT,
     bold=True, align=PP_ALIGN.CENTER)
for i, (lab, sub) in enumerate([('FOCAL', 'Immediate concern'), ('CONTEXTUAL', 'Contributing factors'),
                                ('RESIDUAL', 'Beliefs and past experience')]):
    yy = 2.75 + i * 0.98
    rect(s, 1.05, yy, 2.55, 0.78, WHITE, line=SAGE, radius=True)
    text(s, 1.18, yy + 0.1, 2.3, 0.28, lab, size=13.5, color=EMERALD, bold=True)
    text(s, 1.18, yy + 0.4, 2.3, 0.28, sub, size=11.3, color=INK_SOFT)
rect(s, 4.35, 1.9, 4.55, 4.25, PALE_LILAC, line=ROYAL, radius=True)
text(s, 4.58, 2.12, 4.1, 0.38, 'ADAPTIVE SYSTEM', size=17, color=ROYAL, font=HEAD_FONT, bold=True,
     align=PP_ALIGN.CENTER)
rect(s, 4.7, 2.72, 3.85, 1.15, WHITE, line=LAVENDER, radius=True)
text(s, 4.85, 2.85, 3.55, 0.3, 'COPING MECHANISMS', size=13.5, color=ROYAL, bold=True,
     align=PP_ALIGN.CENTER)
text(s, 4.85, 3.23, 3.55, 0.45, 'Regulator  +  Cognator', size=15.5, color=INK, font=HEAD_FONT,
     align=PP_ALIGN.CENTER)
rect(s, 4.7, 4.1, 3.85, 1.65, WHITE, line=LAVENDER, radius=True)
text(s, 4.85, 4.23, 3.55, 0.3, 'FOUR ADAPTIVE MODES', size=13.5, color=ROYAL, bold=True,
     align=PP_ALIGN.CENTER)
text(s, 4.85, 4.62, 3.55, 0.95,
     'Physiological  •  Self-concept\nRole function  •  Interdependence', size=14.5, color=INK,
     align=PP_ALIGN.CENTER)
rect(s, 9.35, 1.9, 3.35, 1.9, PALE_MINT, line=EMERALD, radius=True)
text(s, 9.58, 2.12, 2.9, 0.72, 'ADAPTIVE\nRESPONSES', size=17, color=EMERALD, font=HEAD_FONT,
     bold=True, align=PP_ALIGN.CENTER)
text(s, 9.62, 3.12, 2.8, 0.5, 'Promote integrity, health and quality of life', size=12.5, color=INK,
     align=PP_ALIGN.CENTER)
rect(s, 9.35, 4.2, 3.35, 1.95, PALE_LILAC, line=ROYAL, radius=True)
text(s, 9.58, 4.42, 2.9, 0.72, 'INEFFECTIVE\nRESPONSES', size=17, color=ROYAL, font=HEAD_FONT,
     bold=True, align=PP_ALIGN.CENTER)
text(s, 9.62, 5.42, 2.8, 0.5, 'Signal the need for nursing assessment and support', size=12.5,
     color=INK, align=PP_ALIGN.CENTER)
arrow_between(s, 3.9, 4.0, 4.35, 4.0, color=MUTED, width=2.5)
arrow_between(s, 8.9, 3.35, 9.35, 3.35, color=MUTED, width=2.5)
arrow_between(s, 8.9, 4.75, 9.35, 4.75, color=MUTED, width=2.5)
line(s, 11.0, 6.2, 11.0, 6.32, color=ROYAL, width=2)
line(s, 11.0, 6.32, 2.3, 6.32, color=ROYAL, width=2)
arrow_between(s, 2.3, 6.32, 2.3, 6.2, color=ROYAL, width=2)
text(s, 5.0, 6.36, 4.0, 0.22, 'FEEDBACK  •  responses become new stimuli', size=10.5,
     color=ROYAL, bold=True, align=PP_ALIGN.CENTER)
text(s, 0.85, 6.68, 12.1, 0.24,
     'NURSING FOCUS  •  assess behaviour and stimuli  →  manage stimuli  →  evaluate adaptive responses',
     size=11, color=MUTED, italic=True, align=PP_ALIGN.CENTER)

# ---------------------------------------------------------------- 06–45  MEMBERS
sections = [
    (1, 'Introduction to Sister Callista Roy', 'QUSAIN ALI', 'book', 'green',
     'Theorist  •  biography  •  professional legacy', member1),
    (2, 'Historical Development of the Model', 'M. ZAID', 'cycle', 'violet',
     'Origins  •  evolution  •  modern importance', member2),
    (3, 'Definition, Philosophy and Purpose', 'MUSKAN', 'spark', 'green',
     'Definition  •  assumptions  •  objectives', member3),
    (4, 'Major Concepts of the Model', 'S. ZEHRA', 'modes', 'violet',
     'Person  •  environment  •  health  •  nursing', member4),
    (5, 'Person, Environment, Health and Nursing', 'NADIA NABI', 'people', 'green',
     'The metaparadigm in depth', member5),
    (6, 'Stimuli', 'SABA SALAM', 'target', 'violet',
     'Focal  •  contextual  •  residual', member6),
    (7, 'Coping Mechanisms', 'ANSAR', 'brain', 'green',
     'Regulator  •  cognator  •  combined function', member7),
    (8, 'Four Adaptive Modes', 'AWAIS', 'heart', 'violet',
     'Physiological  •  self-concept  •  role  •  interdependence', member8),
    (9, 'Roy Adaptation Model Nursing Process', 'M. SHOAIB', 'clipboard', 'green',
     'Assessment  →  diagnosis  →  goals  →  intervention  →  evaluation', member9),
    (10, 'Clinical Application and Conclusion', 'NOOR MUHAMMAD', 'cross', 'violet',
     'Clinical use  •  diabetes case study  •  evaluation', member10)]
section_photos = {1: ('assets/img/roy_portrait2_duo.jpg', 'Sister Callista Roy'),
                  2: ('assets/img/team_duo.jpg', 'Nursing scholarship'),
                  3: ('assets/img/nurse_smile_duo.jpg', 'Person-centred care'),
                  4: ('assets/img/nurse_talk_duo.jpg', 'Person and environment'),
                  5: ('assets/img/nurse_care_duo.jpg', 'Human connection'),
                  6: ('assets/img/nurse_assess_duo.jpg', 'Clinical assessment'),
                  7: ('assets/img/bp_check_duo.jpg', 'Physiological coping'),
                  8: ('assets/img/glucose_check_duo.jpg', 'Adaptive modes'),
                  9: ('assets/img/nurse_care_bw_duo.jpg', 'Nursing process'),
                  10: ('assets/img/nurse_assess_duo.jpg', 'Clinical application')}
for sec_no, title, member, emb, dark, subtitle, builder in sections:
    div_num = 6 + (sec_no - 1) * 4
    ph, cap = section_photos[sec_no]
    section_divider(prs, div_num, sec_no, title, member, emblem_kind=emb, dark=dark,
                    subtitle=subtitle, photo=ph, caption=cap)
    builder(prs, [div_num + 1, div_num + 2, div_num + 3])

# ---------------------------------------------------------------- 46 SUMMARY DIAGRAM
s = content_base(prs, 46, 'Synthesis', 'Complete Theory Summary Diagram',
                 kicker='THE WHOLE MODEL ON ONE PAGE')
rect(s, 0.55, 2.0, 2.55, 3.85, PALE_MINT, line=EMERALD, radius=True)
text(s, 0.72, 2.2, 2.2, 0.55, 'INPUT\nSTIMULI', size=16, color=EMERALD, font=HEAD_FONT, bold=True,
     align=PP_ALIGN.CENTER)
for i, lab in enumerate(['FOCAL', 'CONTEXTUAL', 'RESIDUAL']):
    chip(s, 0.95, 3.15 + i * 0.72, lab, fill=WHITE, color=EMERALD, w=1.75, h=0.45, size=12)
rect(s, 3.55, 1.72, 6.1, 4.65, PALE_LILAC, line=ROYAL, radius=True)
text(s, 3.8, 1.93, 5.6, 0.5, 'PERSON / GROUP AS AN ADAPTIVE SYSTEM', size=15.5,
     color=ROYAL, font=HEAD_FONT, bold=True, align=PP_ALIGN.CENTER)
rect(s, 3.95, 2.62, 5.3, 1.1, WHITE, line=LAVENDER, radius=True)
text(s, 4.12, 2.75, 4.95, 0.3, 'CONTROL PROCESSES  •  COPING MECHANISMS', size=12.5,
     color=ROYAL, bold=True, align=PP_ALIGN.CENTER)
text(s, 4.12, 3.12, 4.95, 0.4, 'Regulator   +   Cognator', size=16, color=INK, font=HEAD_FONT,
     align=PP_ALIGN.CENTER)
arrow_between(s, 6.6, 3.72, 6.6, 4.05, color=MUTED, width=2)
rect(s, 3.95, 4.1, 5.3, 1.75, WHITE, line=LAVENDER, radius=True)
text(s, 4.12, 4.24, 4.95, 0.3, 'EFFECTORS  •  FOUR ADAPTIVE MODES', size=12.5, color=ROYAL,
     bold=True, align=PP_ALIGN.CENTER)
for i, (lab, col) in enumerate([('PHYSIOLOGICAL', EMERALD), ('SELF-CONCEPT', ROYAL),
                                ('ROLE FUNCTION', ROYAL), ('INTERDEPENDENCE', EMERALD)]):
    xx = 4.2 + (i % 2) * 2.55
    yy = 4.68 + (i // 2) * 0.52
    chip(s, xx, yy, lab, fill=PALE_MINT if col == EMERALD else PALE_LILAC, color=col,
         w=2.3, h=0.38, size=10.8)
rect(s, 10.1, 2.0, 2.7, 1.65, PALE_MINT, line=EMERALD, radius=True)
text(s, 10.27, 2.22, 2.36, 0.55, 'ADAPTIVE\nRESPONSES', size=15, color=EMERALD, font=HEAD_FONT,
     bold=True, align=PP_ALIGN.CENTER)
text(s, 10.3, 3.0, 2.3, 0.4, 'Promote integrity', size=12, color=INK, align=PP_ALIGN.CENTER)
rect(s, 10.1, 4.2, 2.7, 1.65, PALE_LILAC, line=ROYAL, radius=True)
text(s, 10.27, 4.42, 2.36, 0.55, 'INEFFECTIVE\nRESPONSES', size=15, color=ROYAL, font=HEAD_FONT,
     bold=True, align=PP_ALIGN.CENTER)
text(s, 10.3, 5.2, 2.3, 0.4, 'Need for nursing support', size=12, color=INK, align=PP_ALIGN.CENTER)
arrow_between(s, 3.1, 3.9, 3.55, 3.9, color=MUTED, width=2.5)
arrow_between(s, 9.65, 3.0, 10.1, 3.0, color=MUTED, width=2.5)
arrow_between(s, 9.65, 4.85, 10.1, 4.85, color=MUTED, width=2.5)
line(s, 11.45, 6.0, 11.45, 6.45, color=ROYAL, width=2)
line(s, 11.45, 6.45, 1.82, 6.45, color=ROYAL, width=2)
arrow_between(s, 1.82, 6.45, 1.82, 6.0, color=ROYAL, width=2)
text(s, 4.3, 6.55, 4.7, 0.26, 'FEEDBACK  •  responses become new stimuli', size=11,
     color=ROYAL, bold=True, align=PP_ALIGN.CENTER)
text(s, 0.75, 6.8, 12.1, 0.25,
     'NURSING  •  assess behaviour + stimuli  →  diagnose  →  set goals  →  manage stimuli  →  evaluate',
     size=12.5, color=MUTED, italic=True, align=PP_ALIGN.CENTER)

# ---------------------------------------------------------------- 47 KEY LEARNING
s = content_base(prs, 47, 'Synthesis', 'Key Learning Points',
                 kicker='EIGHT THINGS TO REMEMBER')
points = [
    ('01', 'Roy’s model began in 1964 and was published in 1970.'),
    ('02', 'The person or group is an adaptive system: input, control processes and output.'),
    ('03', 'Health is integration and wholeness; nursing promotes adaptation.'),
    ('04', 'Focal, contextual and residual stimuli guide the second level of assessment.'),
    ('05', 'Regulator and cognator coping produce behaviour seen in four adaptive modes.'),
    ('06', 'Roy’s nursing process has six steps; intervention means managing stimuli.'),
    ('07', 'Evaluation creates feedback for continuing, individualised care.'),
    ('08', 'The model links clinical detail with holistic, dignified nursing.')]
for i, (n, body) in enumerate(points):
    row, col = divmod(i, 2)
    x = 0.85 + col * 6.2
    y = 1.85 + row * 1.12
    ac = EMERALD if (i + col) % 2 == 0 else ROYAL
    rect(s, x, y, 5.95, 0.95, WHITE, line=LILAC, radius=True)
    text(s, x + 0.18, y + 0.18, 0.65, 0.45, n, size=24, color=LAVENDER if ac == ROYAL else SAGE,
         font=HEAD_FONT, bold=True)
    text(s, x + 0.95, y + 0.16, 4.78, 0.66, body, size=14.2, color=INK)
rect(s, 0.85, 6.45, 12.1, 0.34, DEEP_VIOLET, radius=True)
text(s, 1.05, 6.47, 11.7, 0.3, 'ADAPTATION IS THE HEART OF ROY’S MODEL — AND THE FOCUS OF NURSING.',
     size=13.5, color=WHITE, bold=True, align=PP_ALIGN.CENTER)

# ---------------------------------------------------------------- 48 REFERENCES
s = content_base(prs, 48, 'Back Matter', 'Academic References  •  APA 7',
                 kicker='CORE BOOKS, CHAPTERS AND THE ORIGINAL 1970 PAPER')
refs_left = [
    [('Alligood, M. R. (2018). ', {}), ('Nursing theorists and their work', {'italic': True}), (' (9th ed.). Elsevier.', {})],
    [('Boston College. (n.d.). ', {}), ('Callista Roy, CSJ papers', {'italic': True}), ('. Burns Library, Boston College. https://findingaids.bc.edu/repositories/2/resources/832', {})],
    [('Fawcett, J., & DeSanto-Madeya, S. (2013). ', {}), ('Contemporary nursing knowledge: Analysis and evaluation of nursing models and theories', {'italic': True}), (' (3rd ed.). F. A. Davis.', {})],
    [('Helson, H. (1964). ', {}), ('Adaptation-level theory: An experimental and systematic approach to behavior', {'italic': True}), ('. Harper & Row.', {})],
    [('Roy, C. (1970). Adaptation: A conceptual framework for nursing. ', {}), ('Nursing Outlook, 18', {'italic': True}), ('(3), 42–45.', {})]]
refs_right = [
    [('Roy, C. (1976). ', {}), ('Introduction to nursing: An adaptation model', {'italic': True}), ('. Prentice-Hall.', {})],
    [('Roy, C. (2009). ', {}), ('The Roy adaptation model', {'italic': True}), (' (3rd ed.). Pearson.', {})],
    [('Roy, C., & Andrews, H. A. (1991). ', {}), ('The Roy adaptation model: The definitive statement', {'italic': True}), ('. Appleton & Lange.', {})],
    [('Roy, C., & Andrews, H. A. (1999). ', {}), ('The Roy adaptation model', {'italic': True}), (' (2nd ed.). Appleton & Lange.', {})],
    [('Roy, C., & Roberts, S. L. (1981). ', {}), ('Theory construction in nursing: An adaptation model', {'italic': True}), ('. Prentice-Hall.', {})]]
paragraphs(s, 0.85, 1.8, 5.9, 2.45,
           [{'runs': r, 'space_after': 8, 'line_spacing': 1.0, 'size': 11.6} for r in refs_left])
paragraphs(s, 6.95, 1.8, 5.95, 2.45,
           [{'runs': r, 'space_after': 8, 'line_spacing': 1.0, 'size': 11.6} for r in refs_right])
rect(s, 0.85, 4.32, 12.1, 1.72, PALE_MINT, radius=True)
text(s, 1.12, 4.46, 8.0, 0.24, 'SOURCES BEHIND EACH PART OF THE PRESENTATION', size=10,
     color=EMERALD, bold=True)
src = [('Model, concepts and modes', 'Roy (2009); Roy & Andrews (1991, 1999)'),
       ('Philosophy and assumptions', 'Roy (2009); Fawcett & DeSanto-Madeya (2013)'),
       ('Biography and history', 'Boston College (n.d.); Alligood (2018)'),
       ('Adaptation-level theory', 'Helson (1964)')]
for i, (lab, ref) in enumerate(src):
    x = 1.12 + (i % 2) * 6.0
    y = 4.8 + (i // 2) * 0.55
    text(s, x, y, 5.7, 0.24, lab.upper(), size=9, color=DEEP_GREEN, bold=True)
    text(s, x, y + 0.22, 5.7, 0.26, ref, size=11.5, color=INK)
text(s, 0.85, 6.42, 12.1, 0.5,
     'Photographs: Mount St. Mary’s University portrait of Sister Callista Roy and free-licence clinical photographs, used for educational purposes. '
     'All diagrams, timelines, infographics and green–violet artwork were created for this presentation.',
     size=10, color=MUTED, italic=True, align=PP_ALIGN.CENTER, line_spacing=1.05)

# ---------------------------------------------------------------- 49 THANK YOU
s = add_slide(prs, DEEP_VIOLET)
picture(s, 'assets/art/hero_thanks.png', -1.0, -0.5, 7.6, 7.6)
text(s, 7.35, 0.85, 5.3, 0.35, 'SISTER CALLISTA ROY  •  ROY ADAPTATION MODEL', size=11.5,
     color=LAVENDER, bold=True, align=PP_ALIGN.RIGHT)
text(s, 6.85, 2.0, 5.9, 1.35, 'Thank You', size=62, color=WHITE, font=HEAD_FONT, bold=True,
     align=PP_ALIGN.RIGHT)
line(s, 9.0, 3.55, 12.65, 3.55, color=SAGE, width=4)
text(s, 7.05, 3.85, 5.6, 0.55, 'Questions  &  Discussion', size=23, color=MINT, font=HEAD_FONT,
     italic=True, align=PP_ALIGN.RIGHT)
text(s, 6.35, 4.85, 6.5, 1.15,
     'Qusain Ali  •  M. Zaid  •  Muskan  •  S. Zehra  •  Nadia Nabi\nSaba Salam  •  Ansar  •  Awais  •  M. Shoaib  •  Noor Muhammad',
     size=11.8, color=LAVENDER, align=PP_ALIGN.RIGHT, line_spacing=1.35)
text(s, 7.35, 6.75, 5.3, 0.3, 'BSN NURSING  •  2026', size=11, color=SAGE, bold=True,
     align=PP_ALIGN.RIGHT)
text(s, 11.6, 7.1, 0.98, 0.26, '49', size=11, color=LAVENDER, font=HEAD_FONT, bold=True,
     align=PP_ALIGN.RIGHT)

# ---- speaker notes for the additional slides
add_notes(prs.slides[0], 'Welcome the audience and introduce the group. Explain that the presentation follows one continuous academic story: the theorist, the history, the model, its concepts, stimuli, coping, the adaptive modes, the nursing process and a clinical case. Ten presenters, each with three content slides.')
add_notes(prs.slides[1], 'Introduce each presenter and the part of the model they will explain. Keep it brief — the audience will hear the detail in each section.')
add_notes(prs.slides[2], 'Use the roadmap to show that the presentation is one connected argument, not ten separate talks. Point out the two halves: theory (sections 1–5) and clinical use (sections 6–10).')
add_notes(prs.slides[3], 'Read the objectives as promises to the audience. They also work as a checklist for the conclusion, where the key learning points answer each objective.')
add_notes(prs.slides[4], 'This is the master diagram. Introduce input, control processes and output, then note the feedback loop: every response becomes a new stimulus. Do not explain every box here; the following sections do that.')
add_notes(prs.slides[45], 'Use this diagram to synthesise the whole presentation. Ask the audience to trace one patient through it: stimuli, coping, modes, responses, nursing action and evaluation.')
add_notes(prs.slides[46], 'Summarise the eight points quickly. Each one corresponds to a section the audience has just heard, so this slide also revises the structure of the talk.')
add_notes(prs.slides[47], 'These are the sources used for the model, its assumptions and Roy’s biography. All are standard nursing-theory texts or the original publications; the Boston College finding aid supports the biographical detail.')
add_notes(prs.slides[48], 'Thank the audience and invite questions. Keep the reference slide in mind if a question asks where a definition came from.')

# save
import os
os.makedirs('presentation', exist_ok=True)
out = 'presentation/Sister_Callista_Roy_Roy_Adaptation_Model.pptx'
prs.save(out)
print('saved', out, 'slides:', len(prs.slides))

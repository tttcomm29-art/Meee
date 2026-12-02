"""Programmatic QA for the generated deck."""
from pptx import Presentation
import collections

P = 'presentation/Sister_Callista_Roy_Roy_Adaptation_Model.pptx'
prs = Presentation(P)
SW, SH = prs.slide_width, prs.slide_height
issues = []
notes = 0
colors = collections.Counter()

for i, slide in enumerate(prs.slides, 1):
    for sh in slide.shapes:
        if sh.left is None:
            continue
        if sh.left < 0 or sh.top < 0 or sh.left + sh.width > SW + 1000 or sh.top + sh.height > SH + 1000:
            if sh.shape_type != 13:
                issues.append(f'slide {i}: out-of-bounds shape')
        if sh.has_text_frame:
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    if r.font.color and r.font.color.type is not None:
                        try:
                            colors[str(r.font.color.rgb)] += 1
                        except Exception:
                            pass
                if p.runs:
                    sizes = [r.font.size.pt for r in p.runs if r.font.size]
                    if sizes:
                        fs = max(sizes)
                        content = ''.join(r.text for r in p.runs)
                        w_in = sh.width / 914400
                        h_in = sh.height / 914400
                        if w_in > 0 and content:
                            cpl = max(1, w_in * 72 / (fs * 0.50))
                            lines = sum(max(1, len(seg) / cpl) for seg in content.split('\n'))
                            est_h = lines * fs * 1.18 / 72 + 0.08
                            if est_h > h_in * 1.35 and len(content) > 12:
                                issues.append(f'slide {i}: possible overflow "{content[:50]}"')
    if slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip():
        notes += 1

bad_nums = []
for i, slide in enumerate(prs.slides, 1):
    nums = [sh.text_frame.text.strip() for sh in slide.shapes
            if sh.has_text_frame and sh.text_frame.text.strip().isdigit()]
    if f'{i:02d}' not in nums:
        bad_nums.append(i)

print('slides:', len(prs.slides), 'notes slides:', notes)
print('slides missing their own number:', bad_nums)
print('colors:', colors.most_common(15))
print('issues:', len(issues))
for x in issues[:40]:
    print(' -', x)

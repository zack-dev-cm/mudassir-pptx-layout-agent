from __future__ import annotations

from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

FONT_HEAD = "Aptos Display"
FONT_BODY = "Aptos"
NAVY = RGBColor(15, 30, 48)
BLUE = RGBColor(31, 96, 196)
TEAL = RGBColor(17, 158, 146)
GOLD = RGBColor(232, 169, 62)
INK = RGBColor(26, 34, 43)
MUTED = RGBColor(97, 112, 126)
PAPER = RGBColor(247, 244, 238)
WHITE = RGBColor(255, 255, 255)


def create_demo_source_deck(path: str | Path) -> Path:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    _slide_title_metrics(prs.slides.add_slide(blank))
    _slide_three_columns(prs.slides.add_slide(blank))
    _slide_bar_analysis(prs.slides.add_slide(blank))
    _slide_decision_board(prs.slides.add_slide(blank))

    prs.save(path)
    return path


def _background(slide, color=PAPER):
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = color


def _text(slide, x, y, w, h, text, size=18, color=INK, bold=False, font=FONT_BODY, align=None):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = text
    if align is not None:
        p.alignment = align
    r = p.runs[0]
    r.font.name = font
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = color
    return box


def _bullets(slide, x, y, w, h, items, size=16, color=INK):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    for idx, item in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.text = item
        p.level = 0
        r = p.runs[0]
        r.font.name = FONT_BODY
        r.font.size = Pt(size)
        r.font.color.rgb = color
    return box


def _rect(slide, x, y, w, h, color, radius=False, line=None):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    if line:
        shape.line.color.rgb = line
        shape.line.width = Pt(1)
    else:
        shape.line.fill.background()
    return shape


def _slide_title_metrics(slide):
    _background(slide, NAVY)
    _rect(slide, 0, 0, 13.333, 0.14, GOLD)
    _text(slide, 0.75, 0.55, 3.0, 0.3, "Q4 OPERATING REVIEW", 11, GOLD, True)
    _text(slide, 0.72, 1.1, 8.2, 1.2, "Northstar growth is slowing", 43, WHITE, True, FONT_HEAD)
    _text(slide, 0.78, 2.22, 7.2, 0.8, "Revenue quality improved, but acquisition efficiency weakened across the mid-market funnel.", 18, RGBColor(205, 216, 228))
    cards = [(0.82, "18%", "YoY revenue"), (3.05, "4.2M", "Active users"), (5.28, "$9.8M", "ARR run-rate")]
    for x, value, label in cards:
        _rect(slide, x, 4.65, 1.85, 1.18, RGBColor(27, 50, 76), radius=True, line=RGBColor(56, 83, 112))
        _text(slide, x + 0.2, 4.85, 1.3, 0.35, value, 25, WHITE, True, FONT_HEAD)
        _text(slide, x + 0.2, 5.28, 1.35, 0.26, label, 10, RGBColor(184, 197, 212), False)
    _rect(slide, 9.25, 0.95, 3.15, 5.1, RGBColor(20, 44, 67), radius=True, line=RGBColor(56, 83, 112))
    _text(slide, 9.55, 1.35, 2.25, 0.4, "Main implication", 13, GOLD, True)
    _bullets(slide, 9.55, 2.0, 2.42, 2.6, ["Expansion revenue masks top-of-funnel drag", "Sales cycle variance widened", "Pipeline inspection needs tighter gates"], 15, WHITE)
    _text(slide, 0.78, 6.95, 3.5, 0.22, "Confidential draft - Strategy team", 8, RGBColor(132, 152, 174))


def _slide_three_columns(slide):
    _background(slide, PAPER)
    _rect(slide, 0, 0, 0.32, 7.5, BLUE)
    _text(slide, 0.72, 0.52, 7.6, 0.58, "Three pressure points define the quarter", 30, INK, True, FONT_HEAD)
    _text(slide, 0.76, 1.15, 7.2, 0.42, "The same story appears across acquisition, activation, and expansion.", 15, MUTED)
    columns = [
        (0.82, "01", "Acquisition", ["CAC increased 12%", "Paid mix became less efficient", "Referral share declined"]),
        (4.55, "02", "Activation", ["Onboarding completion stalled", "Time-to-value rose", "Training content underused"]),
        (8.28, "03", "Expansion", ["Cross-sell rose 9%", "Renewal risk concentrated", "Enterprise retained momentum"]),
    ]
    for x, num, title, items in columns:
        _rect(slide, x, 2.0, 3.05, 3.85, WHITE, radius=True, line=RGBColor(222, 226, 229))
        _text(slide, x + 0.28, 2.3, 0.7, 0.35, num, 13, BLUE, True)
        _text(slide, x + 0.28, 2.82, 2.2, 0.34, title, 21, INK, True, FONT_HEAD)
        _bullets(slide, x + 0.3, 3.55, 2.35, 1.55, items, 13, INK)
    _text(slide, 0.78, 6.9, 4.4, 0.25, "Source: internal CRM, product analytics, finance model", 8, MUTED)


def _slide_bar_analysis(slide):
    _background(slide, RGBColor(250, 250, 247))
    _text(slide, 0.7, 0.48, 7.8, 0.6, "Segment momentum diverged sharply", 31, INK, True, FONT_HEAD)
    _text(slide, 0.73, 1.1, 6.7, 0.4, "Enterprise accounts offset SMB contraction, creating a cleaner but narrower growth base.", 15, MUTED)
    _rect(slide, 0.82, 2.02, 3.1, 3.75, RGBColor(238, 242, 246), radius=True, line=RGBColor(219, 226, 233))
    _text(slide, 1.12, 2.36, 2.4, 0.35, "Readout", 18, INK, True, FONT_HEAD)
    _bullets(slide, 1.12, 3.0, 2.3, 1.9, ["Enterprise adoption widened", "SMB churn stayed elevated", "Partner channel became volatile"], 14, INK)
    labels = [(4.55, 2.2, "Enterprise", 3.6, "+32%", TEAL), (4.55, 3.2, "Mid-market", 2.3, "+11%", BLUE), (4.55, 4.2, "SMB", 1.15, "-7%", GOLD)]
    for x, y, label, width, value, color in labels:
        _text(slide, x, y - 0.03, 1.35, 0.28, label, 12, MUTED)
        _rect(slide, x + 1.5, y, 4.15, 0.32, RGBColor(230, 234, 238), radius=True)
        _rect(slide, x + 1.5, y, width, 0.32, color, radius=True)
        _text(slide, x + 5.82, y - 0.03, 0.8, 0.3, value, 13, INK, True)
    _text(slide, 4.55, 5.55, 6.0, 0.44, "Visual hierarchy: chart first, diagnostic note second, action footer last.", 13, MUTED)
    _text(slide, 0.72, 6.92, 2.9, 0.22, "Editable bars built from PowerPoint shapes", 8, MUTED)


def _slide_decision_board(slide):
    _background(slide, INK)
    _text(slide, 0.72, 0.55, 8.8, 0.62, "Recommended next moves", 34, WHITE, True, FONT_HEAD)
    _text(slide, 0.76, 1.22, 7.2, 0.4, "Protect enterprise momentum while rebuilding acquisition discipline.", 16, RGBColor(200, 209, 216))
    cards = [
        (0.85, "Decision", "Shift budget toward partner-qualified enterprise accounts", BLUE),
        (4.65, "Risk", "SMB churn will obscure the benefit unless tracked separately", GOLD),
        (8.45, "Next action", "Install weekly pipeline QA with owner-level accountability", TEAL),
    ]
    for x, label, body, color in cards:
        _rect(slide, x, 2.28, 3.18, 3.25, RGBColor(42, 51, 62), radius=True, line=RGBColor(78, 92, 106))
        _rect(slide, x, 2.28, 3.18, 0.15, color)
        _text(slide, x + 0.28, 2.72, 1.5, 0.28, label, 12, color, True)
        _text(slide, x + 0.28, 3.32, 2.4, 1.25, body, 20, WHITE, True, FONT_HEAD)
    _text(slide, 0.78, 6.88, 5.5, 0.24, "Decision draft for leadership discussion", 8, RGBColor(143, 157, 170))

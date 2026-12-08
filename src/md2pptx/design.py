"""Content-aware styling of editable slides."""

import math
import re

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from .parser import plain


def mix(a, b, amount):
    return "".join(
        f"{round(int(a[i : i + 2], 16) * (1 - amount) + int(b[i : i + 2], 16) * amount):02X}"
        for i in (0, 2, 4)
    )


def color(value):
    return RGBColor.from_string(value)


def panel(slide, x, y, w, h, fill, before=None, rounded=False):
    kind = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(kind, x, y, w, h)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color(fill)
    shape.line.fill.background()
    if rounded:
        shape.adjustments[0] = 0.09
    if before is not None:
        before._element.addprevious(shape._element)
    return shape


def label(slide, text, x, y, w, h, theme, size=12, fg=None):
    shape = slide.shapes.add_textbox(x, y, w, h)
    tf = shape.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.text = text
    p.font.name = theme.font
    p.font.size = Pt(size)
    p.font.bold = True
    p.font.color.rgb = color(fg or theme.fg)
    return shape


def simple_list(spec):
    blocks = [
        b for b in spec.blocks if not (b["t"] == "Div" and "notes" in b["c"][0][1])
    ]
    if not blocks or len(blocks) > 2:
        return None
    if len(blocks) == 2 and blocks[1]["t"] != "BlockQuote":
        return None
    b = blocks[0]
    if b["t"] not in ("BulletList", "OrderedList"):
        return None
    ordered = b["t"] == "OrderedList"
    entries = b["c"][1] if ordered else b["c"]
    if not 2 <= len(entries) <= 6:
        return None
    if not all(
        len(e) == 1
        and e[0]["t"] in ("Plain", "Para")
        and len(plain(e[0]["c"])) <= 105
        and "\n" not in plain(e[0]["c"])
        for e in entries
    ):
        return None
    return ordered, entries, b["c"][0][0] if ordered else 1


def style_cards(slide, spec, theme, width, surface):
    info = simple_list(spec)
    if info is None:
        return
    ordered, entries, start = info
    shapes = [
        s
        for s in slide.shapes
        if s.has_text_frame
        and Inches(1.7) <= s.top < Inches(6.7)
        and re.match(r"^(?:• |\d+\. )", s.text)
    ]
    if len(shapes) != len(entries):
        return
    # Leave room for the existing terminal callout and all its text.
    ids = {s.shape_id for s in shapes}
    others = [
        s
        for s in slide.shapes
        if s.shape_id not in ids and Inches(1.7) <= s.top < Inches(6.7)
    ]
    bottom = min((s.top - Inches(0.18) for s in others), default=Inches(6.65))
    top = Inches(1.78)
    cols = 2 if len(entries) <= 4 or width < Inches(11) else 3
    rows = math.ceil(len(entries) / cols)
    gap = Inches(0.18)
    left = Inches(0.65)
    card_w = (width - 2 * left - (cols - 1) * gap) // cols
    card_h = min(Inches(1.65), (bottom - top - (rows - 1) * gap) // rows)
    if card_h < Inches(1.05):
        return
    size = 20 if card_w >= Inches(5) else 17
    cap = max(12, int((card_w - Inches(0.52)) / Inches(1) * 72 / (size * 0.60)))
    if any(
        math.ceil(len(plain(e[0]["c"])) / cap) * size / 72 * 1.35
        + (0.78 if ordered else 0.56)
        > card_h / Inches(1)
        for e in entries
    ):
        return
    top += max(0, (bottom - top - rows * card_h - (rows - 1) * gap) // 2)
    for i, s in enumerate(shapes):
        x = left + (i % cols) * (card_w + gap)
        y = top + (i // cols) * (card_h + gap)
        panel(slide, x, y, card_w, card_h, surface, before=s, rounded=True)
        panel(
            slide,
            x + Inches(0.22),
            y + Inches(0.20),
            Inches(0.34),
            Inches(0.05),
            theme.accent,
            before=s,
        )
        if ordered:
            label(
                slide,
                f"{start + i:02d}",
                x + Inches(0.22),
                y + Inches(0.31),
                Inches(0.65),
                Inches(0.25),
                theme,
                12,
                theme.accent,
            )
        p = s.text_frame.paragraphs[0]
        if p.runs:
            p.runs[0].text = re.sub(r"^(?:• |\d+\. )", "", p.runs[0].text)
        s.left = x + Inches(0.22)
        s.top = y + Inches(0.62 if ordered else 0.40)
        s.width = card_w - Inches(0.44)
        s.height = card_h - Inches(0.75 if ordered else 0.53)
        for run in p.runs:
            run.font.size = Pt(size)


def apply_design(prs, slides, theme):
    width = prs.slide_width
    dark = theme.bg == "131B24"
    surface = mix(theme.bg, theme.fg, 0.07) if dark else mix(theme.bg, "FFFFFF", 0.85)
    deck = slides[0].title if slides else ""
    cursor = 0
    for slide in prs.slides:
        original = list(slide.shapes)
        texts = [s for s in original if s.has_text_frame and s.text]
        if not texts:
            continue
        title = texts[0]
        spec = None
        if cursor < len(slides) and title.text == slides[cursor].title:
            spec = slides[cursor]
            cursor += 1
        cover = title.top >= Inches(2)
        # Footer and title treatment remain consistent across all pages.
        footer = next((s for s in texts if s.top >= Inches(7)), None)
        if footer is not None:
            footer.text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT
        if cover:
            panel(
                slide,
                width - Inches(2.15),
                Inches(0.65),
                Inches(1.3),
                Inches(5.65),
                mix(theme.cover, theme.accent, 0.20),
                before=title,
                rounded=True,
            )
            panel(
                slide,
                width - Inches(1.60),
                Inches(1.20),
                Inches(0.55),
                Inches(4.50),
                theme.accent,
                before=title,
                rounded=True,
            )
            title.width = width - Inches(3.0)
            for p in title.text_frame.paragraphs:
                p.font.size = Pt(46 if len(title.text) < 35 else 34)
            for s in texts[1:]:
                if Inches(3.4) <= s.top < Inches(6.8):
                    s.width = min(s.width, width - Inches(3.0))
            continue
        panel(
            slide,
            Inches(0.65),
            Inches(6.90),
            width - Inches(1.30),
            Inches(0.015),
            mix(theme.bg, theme.fg, 0.15),
        )
        if deck:
            label(
                slide,
                deck[:65],
                Inches(0.65),
                Inches(7.02),
                width - Inches(2.5),
                Inches(0.22),
                theme,
                10,
                theme.muted,
            )
        if spec is not None:
            style_cards(slide, spec, theme, width, surface)
            visible = [
                b
                for b in spec.blocks
                if not (b["t"] == "Div" and "notes" in b["c"][0][1])
            ]
            if len(visible) == 1 and visible[0]["t"] == "BlockQuote":
                body = [s for s in texts if Inches(1.7) <= s.top < Inches(6.7)]
                if len(body) == 1 and len(body[0].text) <= 130:
                    statement = body[0]
                    for shape in original:
                        if shape.shape_id != statement.shape_id and Inches(
                            1.7
                        ) <= shape.top < Inches(6.7):
                            if not shape.has_text_frame or not shape.text:
                                shape._element.getparent().remove(shape._element)
                    statement.left = Inches(1.05)
                    statement.top = Inches(2.65)
                    statement.width = width - Inches(2.1)
                    statement.height = Inches(2.35)
                    statement.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
                    panel(
                        slide,
                        Inches(0.65),
                        Inches(2.1),
                        width - Inches(1.3),
                        Inches(3.4),
                        theme.cover,
                        before=statement,
                        rounded=True,
                    )
                    for p in statement.text_frame.paragraphs:
                        for run in p.runs:
                            run.font.size = Pt(34 if len(statement.text) < 75 else 28)
                            run.font.color.rgb = color("FFFFFF")
                            run.font.bold = True
        for s in original:
            if s._element.getparent() is None:
                continue
            if s.has_table:
                table = s.table
                for ri in range(1, len(table.rows)):
                    for cell in table.rows[ri].cells:
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = color(
                            surface if ri % 2 else mix(theme.bg, theme.fg, 0.045)
                        )
                        cell.margin_left = Inches(0.14)
                        cell.margin_right = Inches(0.14)
                        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            if (
                s.shape_type == MSO_SHAPE_TYPE.PICTURE
                and spec is not None
                and any(
                    b["t"] == "CodeBlock" and "mermaid" in b["c"][0][1]
                    for b in spec.blocks
                )
            ):
                # Keep exact diagram geometry; complement it with a subtle canvas.
                panel(
                    slide,
                    Inches(0.65),
                    s.top - Inches(0.08),
                    width - Inches(1.30),
                    s.height + Inches(0.16),
                    surface,
                    before=s,
                    rounded=True,
                )
            if s.has_text_frame and s.top >= Inches(1.7) and s.top < Inches(6.7):
                runs = [r for p in s.text_frame.paragraphs for r in p.runs]
                if runs and all(r.font.name == "Consolas" for r in runs):
                    panel(
                        slide,
                        s.left - Inches(0.08),
                        s.top - Inches(0.04),
                        s.width + Inches(0.16),
                        s.height + Inches(0.08),
                        mix(theme.bg, theme.fg, 0.065),
                        before=s,
                        rounded=True,
                    )
                    panel(
                        slide,
                        s.left - Inches(0.08),
                        s.top - Inches(0.04),
                        Inches(0.05),
                        s.height + Inches(0.08),
                        theme.accent,
                        before=s,
                    )

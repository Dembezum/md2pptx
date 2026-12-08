"""Presentation polish: flat shapes, terminal cards, and balanced layouts."""

import math
import re

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt
from pygments import lex
from pygments.lexers import TextLexer, get_lexer_by_name
from pygments.styles import get_style_by_name

from .design import label, mix, panel


def orient_workflow(source):
    """Use horizontal layout only for short, unambiguous linear flows."""
    lines = source.splitlines()
    if not lines or not re.fullmatch(r"\s*(flowchart|graph)\s+(TD|TB)\s*", lines[0]):
        return source
    edges = []
    node = r'([A-Za-z][\w-]*)(?:\["([^"\n]{1,32})"\])?'
    pattern = re.compile(r"\s*" + node + r"\s*-->\s*" + node + r"\s*;?\s*")
    for line in lines[1:]:
        if not line.strip() or line.lstrip().startswith("%%"):
            continue
        match = pattern.fullmatch(line)
        if not match:
            return source
        edges.append((match[1], match[3]))
    if not 2 <= len(edges) <= 4:
        return source
    chain = [edges[0][0], *(edge[1] for edge in edges)]
    if len(set(chain)) != len(chain) or any(
        a[1] != b[0] for a, b in zip(edges, edges[1:])
    ):
        return source
    lines[0] = re.sub(r"\b(TD|TB)\b", "LR", lines[0])
    return "\n".join(lines)


def terminal_metrics(lines, width):
    longest = max((len(line.expandtabs(4)) for line in lines), default=1)
    available = (width - 0.58) * 72
    size = min(18, max(12, int(available / max(1, longest) / 0.63)))
    capacity = max(1, int(available / (size * 0.63)))
    count = sum(max(1, math.ceil(len(line.expandtabs(4)) / capacity)) for line in lines)
    return size, 0.77 + count * size / 72 * 1.30


def terminal(slide, x, y, width, height, lines, language, size, theme):
    x, y, width, height = map(Inches, (x, y, width, height))
    base = "152233"
    panel(slide, x, y, width, height, base, rounded=True)
    for i, fill in enumerate(("E47778", "E8BA62", "66BD91")):
        dot = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            x + Inches(0.24 + i * 0.20),
            y + Inches(0.19),
            Inches(0.11),
            Inches(0.11),
        )
        dot.fill.solid()
        dot.fill.fore_color.rgb = RGBColor.from_string(fill)
        dot.line.fill.background()
    label(
        slide,
        language.upper(),
        x + width - Inches(1.8),
        y + Inches(0.12),
        Inches(1.5),
        Inches(0.23),
        theme,
        10,
        "A7BACB",
    )
    panel(
        slide,
        x + Inches(0.22),
        y + Inches(0.45),
        width - Inches(0.44),
        Inches(0.012),
        "34465C",
    )
    shape = slide.shapes.add_textbox(
        x + Inches(0.29), y + Inches(0.58), width - Inches(0.58), height - Inches(0.67)
    )
    shape.name = "md2pptx-terminal-code"
    tf = shape.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    try:
        lexer = get_lexer_by_name(language, stripnl=False, ensurenl=False)
    except Exception:
        lexer = TextLexer(stripnl=False, ensurenl=False)
    style = get_style_by_name("monokai")
    for token, value in lex("\n".join(lines), lexer):
        run = p.add_run()
        run.text = value
        run.font.name = "Liberation Mono"
        run.font.size = Pt(size)
        shade = None
        while token is not None:
            try:
                shade = style.style_for_token(token).get("color")
                break
            except KeyError:
                token = token.parent
        run.font.color.rgb = RGBColor.from_string((shade or "E2EAF4").upper())
    return shape


def flatten(shape):
    """Override inherited PowerPoint theme effects, including drop shadows."""
    sppr = shape._element.find(qn("p:spPr"))
    if sppr is None:
        return
    for tag in ("a:effectLst", "a:effectDag"):
        for child in sppr.findall(qn(tag)):
            sppr.remove(child)
    effects = OxmlElement("a:effectLst")
    sppr.insert_element_before(effects, "a:scene3d", "a:sp3d", "a:extLst")
    style = shape._element.find(qn("p:style"))
    if style is not None:
        ref = style.find(qn("a:effectRef"))
        if ref is not None:
            ref.set("idx", "0")


def balance_cards(slide, width, theme):
    shapes = list(slide.shapes)
    cards = [
        s
        for s in shapes
        if s.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE
        and s.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE
        and Inches(2.1) < s.width < width / 2
        and Inches(1.0) <= s.height <= Inches(1.7)
        and Inches(1.7) <= s.top < Inches(6.6)
    ]
    if not cards:
        return
    rows = {}
    for card in cards:
        rows.setdefault(card.top, []).append(card)
        card.line.color.rgb = RGBColor.from_string(mix(theme.bg, theme.fg, 0.15))
        card.line.width = Pt(0.65)
    max_count = max(map(len, rows.values()))
    for row in rows.values():
        if len(row) == max_count:
            continue
        left = min(s.left for s in row)
        right = max(s.left + s.width for s in row)
        delta = (width - right - left) // 2
        for card in row:
            contained = [
                s
                for s in shapes
                if s.shape_id != card.shape_id
                and s.left >= card.left
                and s.top >= card.top
                and s.left + s.width <= card.left + card.width + Inches(0.01)
                and s.top + s.height <= card.top + card.height + Inches(0.01)
            ]
            card.left += delta
            for s in contained:
                s.left += delta


def polish(prs, theme):
    for slide in prs.slides:
        if not any(s.name == "md2pptx-flow-node" for s in slide.shapes):
            balance_cards(slide, prs.slide_width, theme)
        shapes = list(slide.shapes)
        for i, shape in enumerate(shapes):
            # Fit the diagram canvas to the actual image instead of framing
            # a narrow vertical diagram with acres of white space.
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE and i:
                canvas = shapes[i - 1]
                if (
                    canvas.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE
                    and canvas.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE
                    and abs(canvas.top - shape.top) < Inches(0.12)
                    and abs(canvas.height - shape.height) < Inches(0.20)
                ):
                    wanted = min(canvas.width, shape.width + Inches(0.56))
                    canvas.left = (prs.slide_width - wanted) // 2
                    canvas.width = wanted
                    canvas.line.color.rgb = RGBColor.from_string(
                        mix(theme.bg, theme.fg, 0.12)
                    )
                    canvas.line.width = Pt(0.65)
            flatten(shape)

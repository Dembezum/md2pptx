"""Native workflow, cover and table design."""

import re

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from .design import mix, panel
from .refine import glyph_width


def parse_flow(source):
    """Accept only a small, lossless subset of Mermaid. Everything else falls back."""
    lines = source.strip().splitlines()
    if not lines or not re.fullmatch(
        r"\s*(?:flowchart|graph)\s+(?:TD|TB|LR)\s*", lines[0]
    ):
        return None
    node = r'([A-Za-z][\w-]*)(?:\["([^"<>\n]{1,60})"\])?'
    edge_pattern = re.compile(r"\s*" + node + r"\s*-->\s*" + node + r"\s*;?\s*")
    labels, edges = {}, []
    for line in lines[1:]:
        if not line.strip():
            continue
        # Directives, classes, edge labels and arbitrary Mermaid syntax are
        # intentionally not interpreted by the native renderer.
        match = edge_pattern.fullmatch(line)
        if not match:
            return None
        a, first, b, second = match.groups()
        for ident, label in ((a, first), (b, second)):
            if label is not None and not label.strip():
                return None
            if (
                label is not None
                and ident in labels
                and labels[ident] not in (ident, label)
            ):
                return None
            if label is not None:
                labels[ident] = label
            else:
                labels.setdefault(ident, ident)
        if a == b or (a, b) in edges:
            return None
        edges.append((a, b))
    if not 2 <= len(labels) <= 9 or not edges:
        return None
    incoming = {node_id: [] for node_id in labels}
    for a, b in edges:
        incoming[b].append(a)
    ranks = {}
    while len(ranks) < len(labels):
        ready = [
            n for n in labels if n not in ranks and all(a in ranks for a in incoming[n])
        ]
        if not ready:
            return None
        for n in ready:
            ranks[n] = max((ranks[a] + 1 for a in incoming[n]), default=0)
    groups = [
        [n for n in labels if ranks[n] == i] for i in range(max(ranks.values()) + 1)
    ]
    if any(ranks[b] != ranks[a] + 1 for a, b in edges):
        return None
    if len(groups) > 5 or max(map(len, groups)) > 3:
        return None
    return labels, edges, groups


def native_flow(slide, source, width, theme):
    graph = parse_flow(source)
    if graph is None:
        return False
    labels, edges, groups = graph
    left, top, body_w, body_h = 0.65, 1.78, width - 1.3, 4.85
    gap = 0.44
    card_w = (body_w - gap * (len(groups) - 1)) / len(groups)
    card_h = min(
        1.45, (body_h - 0.28 * (max(map(len, groups)) - 1)) / max(map(len, groups))
    )
    positions = {}
    sizes = {}
    for i, group in enumerate(groups):
        for j, ident in enumerate(group):
            x = left + i * (card_w + gap)
            y = (
                top
                + (body_h - len(group) * card_h - (len(group) - 1) * 0.28) / 2
                + j * (card_h + 0.28)
            )
            longest = max(glyph_width(word) for word in labels[ident].split())
            font = min(21, int((card_w - 0.30) * 72 / (max(1, longest) * 1.12)))
            if font < 14 or glyph_width(labels[ident]) * font > (
                card_w - 0.30
            ) * 72 * max(1, int((card_h - 0.28) * 72 / (font * 1.4))):
                return False
            positions[ident] = (x, y)
            sizes[ident] = font
    # Connections go underneath the boxes. Native labels and shapes are editable.
    for a, b in edges:
        ax, ay = positions[a]
        bx, by = positions[b]
        connector = slide.shapes.add_connector(
            MSO_CONNECTOR.STRAIGHT,
            *map(Inches, (ax + card_w, ay + card_h / 2, bx, by + card_h / 2)),
        )
        connector.line.color.rgb = RGBColor.from_string(theme.accent)
        connector.line.width = Pt(1.6)
        ln = connector._element.spPr.get_or_add_ln()
        end = OxmlElement("a:tailEnd")
        end.set("type", "triangle")
        ln.append(end)
    for i, group in enumerate(groups):
        for ident in group:
            x, y = positions[ident]
            fill = (
                theme.cover if i == len(groups) - 1 else mix(theme.bg, theme.fg, 0.05)
            )
            fg = "FFFFFF" if i == len(groups) - 1 else theme.fg
            shape = panel(
                slide, *map(Inches, (x, y, card_w, card_h)), fill, rounded=True
            )
            shape.line.color.rgb = RGBColor.from_string(mix(theme.bg, theme.fg, 0.14))
            shape.line.width = Pt(0.65)
            shape.name = "md2pptx-flow-node"
            tf = shape.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = tf.margin_right = Inches(0.13)
            tf.margin_top = tf.margin_bottom = Inches(0.10)
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            p.text = labels[ident]
            p.font.name = theme.font
            p.font.size = Pt(sizes[ident])
            p.font.bold = True
            p.font.color.rgb = RGBColor.from_string(fg)
    return True


def cover(slide, width, theme):
    shapes = list(slide.shapes)
    title = next((s for s in shapes if s.has_text_frame and s.text), None)
    if title is None or title.top < Inches(2):
        return
    # Replace the previous generic bars with a composed geometric illustration.
    for shape in shapes:
        if (
            shape.left >= Inches(width - 2.2)
            and shape.top < Inches(6.8)
            and not (shape.has_text_frame and shape.text)
        ):
            shape._element.getparent().remove(shape._element)
    art_left = width * 0.70
    art_w = width - art_left - 0.55
    for i, (x, y, scale) in enumerate(
        ((0, 0.78, 1), (0.28, 2.08, 0.83), (0.02, 3.62, 0.71))
    ):
        side = min(art_w * 0.73, 2.45) * scale
        shape = slide.shapes.add_shape(
            MSO_SHAPE.HEXAGON, *map(Inches, (art_left + x, y, side, side))
        )
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor.from_string(
            mix(theme.cover, theme.accent, 0.20 + 0.15 * i)
        )
        shape.line.color.rgb = RGBColor.from_string(
            mix(theme.cover, theme.accent, 0.65)
        )
        shape.line.width = Pt(1.15)
        shape.rotation = 15
        title._element.addprevious(shape._element)
    title.width = Inches(art_left - 1.05)
    title.top = Inches(2.03)
    title.height = Inches(1.48)
    for p in title.text_frame.paragraphs:
        p.font.size = Pt(48 if len(title.text) < 34 else 36)
    for shape in shapes:
        if (
            shape.has_text_frame
            and shape.text
            and Inches(3.4) <= shape.top < Inches(6.8)
        ):
            shape.width = min(shape.width, Inches(art_left - 1.05))
    panel(slide, Inches(0.65), Inches(6.62), Inches(1.00), Inches(0.055), theme.accent)


def style_table(table, theme):
    for ri, row in enumerate(table.rows):
        for ci, cell in enumerate(row.cells):
            header = ri == 0 and any(p.font.bold for p in cell.text_frame.paragraphs)
            shade = (
                theme.cover
                if header
                else (
                    mix(theme.bg, theme.accent, 0.10)
                    if ci == 0
                    else mix(theme.bg, theme.fg, 0.035 if ri % 2 == 0 else 0.0)
                )
            )
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor.from_string(shade)
            cell.margin_left = Inches(0.14)
            cell.margin_right = Inches(0.14)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            for p in cell.text_frame.paragraphs:
                p.font.bold = header or ci == 0
                p.font.color.rgb = RGBColor.from_string(
                    "FFFFFF" if header else theme.fg
                )
            # Explicit subtle row separators, without the bright default grid.
            tcpr = cell._tc.get_or_add_tcPr()
            for name in ("lnB", "lnT", "lnR", "lnL"):
                existing = tcpr.find(qn("a:" + name))
                if existing is not None:
                    tcpr.remove(existing)
                line = OxmlElement("a:" + name)
                line.set("w", "6350")
                if name != "lnB":
                    line.append(OxmlElement("a:noFill"))
                else:
                    fill = OxmlElement("a:solidFill")
                    color = OxmlElement("a:srgbClr")
                    color.set("val", mix(theme.bg, theme.fg, 0.15))
                    fill.append(color)
                    line.append(fill)
                tcpr.insert(0, line)


def studio(prs, theme):
    width = prs.slide_width / Inches(1)
    for slide in prs.slides:
        cover(slide, width, theme)
        for shape in slide.shapes:
            if shape.has_table:
                style_table(shape.table, theme)

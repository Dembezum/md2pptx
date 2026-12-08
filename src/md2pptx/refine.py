"""Final typography and placement pass."""

import re
import unicodedata

from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.util import Inches, Pt


def glyph_width(value):
    """Conservative em-width estimate, independent of installed fonts."""
    total = 0.0
    for char in value:
        if unicodedata.combining(char):
            continue
        if char in "ilI.,:;!'|":
            total += 0.32
        elif char in "MW@%ÆØ":
            total += 0.91
        elif char.isspace():
            total += 0.34
        elif unicodedata.east_asian_width(char) in ("W", "F"):
            total += 1.0
        elif char.isupper():
            total += 0.72
        else:
            total += 0.59
    return total


def fit_text(shape):
    if not shape.has_text_frame or not shape.text.strip():
        return
    if shape.name == "md2pptx-terminal-code":
        return
    tf = shape.text_frame
    available = (shape.width - tf.margin_left - tf.margin_right) / Inches(1) * 72
    if available <= 0:
        return
    for p in tf.paragraphs:
        runs = [r for r in p.runs if r.text]
        if not runs:
            continue
        sizes = [
            r.font.size.pt if r.font.size else (p.font.size.pt if p.font.size else 20)
            for r in runs
        ]
        original = max(sizes)
        if original < 17:
            continue
        # A bold or monospaced run can be substantially wider than regular text.
        factor = (
            1.12
            if any(r.font.bold or r.font.name == "Consolas" for r in runs)
            else 1.04
        )
        words = re.findall(r"\S+", p.text)
        widest = max((glyph_width(word) for word in words), default=0)
        if not widest:
            continue
        limit = (available * 0.94) / (widest * factor)
        scale = min(1.0, limit / original)
        if scale < 1:
            for r, size in zip(runs, sizes):
                r.font.size = Pt(max(9, size * scale))
            if p.font.size:
                p.font.size = Pt(max(9, p.font.size.pt * scale))


def center_diagram(slide):
    shapes = list(slide.shapes)
    images = [s for s in shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE]
    if len(images) != 1:
        return
    image = images[0]
    # Only center an otherwise empty content area; never move mixed slides.
    if any(
        s.has_text_frame and s.text.strip() and Inches(1.7) <= s.top < Inches(6.8)
        for s in shapes
    ) or any(s.has_table for s in shapes):
        return
    index = shapes.index(image)
    canvas = None
    if index:
        candidate = shapes[index - 1]
        if (
            candidate.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE
            and candidate.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE
            and abs(candidate.top - image.top) < Inches(0.15)
            and abs(candidate.height - image.height) < Inches(0.25)
        ):
            canvas = candidate
    top = Inches(1.78)
    bottom = Inches(6.72)
    desired = top + max(0, (bottom - top - image.height) // 2)
    change = desired - image.top
    image.top = desired
    if canvas is not None:
        canvas.top += change


def refine(prs):
    for slide in prs.slides:
        center_diagram(slide)
        for shape in slide.shapes:
            fit_text(shape)

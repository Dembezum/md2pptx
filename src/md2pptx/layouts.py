"""Adaptive native PowerPoint layouts for sparse, structured content."""

import math
import re

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR
from pptx.util import Inches, Pt

from .design import mix, panel
from .parser import plain


def text(slide, nodes, x, y, w, h, theme, size, fg=None, bold=False):
    from .renderer import inline

    shape = slide.shapes.add_textbox(*map(Inches, (x, y, w, h)))
    tf = shape.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    inline(p, nodes, theme, size, bold=bold)
    if fg:
        for run in p.runs:
            run.font.color.rgb = RGBColor.from_string(fg)
    return shape


def words(value):
    return [{"t": "Str", "c": value}]


def surface(slide, x, y, w, h, fill, border=None):
    shape = panel(slide, *map(Inches, (x, y, w, h)), fill, rounded=True)
    if border:
        shape.line.color.rgb = RGBColor.from_string(border)
        shape.line.width = Pt(0.65)
    return shape


def symbol(slide, nodes, x, y, theme, dark=False):
    """Small editable geometric symbols; derive meaning conservatively."""
    value = plain(nodes).casefold()
    ink = "FFFFFF" if dark else theme.accent
    bg = mix(theme.cover if dark else theme.bg, theme.accent, 0.22)
    surface(slide, x, y, 0.46, 0.46, bg)
    if re.search(r"security|sikker|compliance|rettighed|auth|secret|adgang", value):
        kind = MSO_SHAPE.PENTAGON
    elif re.search(r"update|opdater|workflow|onboard|hurtig|lifecycle", value):
        kind = MSO_SHAPE.RIGHT_ARROW
    elif re.search(r"miljø|toolchain|platform|projekt|konfiguration", value):
        kind = MSO_SHAPE.HEXAGON
    elif re.search(r"test|quality|kontrol|check", value):
        kind = MSO_SHAPE.DIAMOND
    else:
        kind = MSO_SHAPE.DIAMOND
    shape = slide.shapes.add_shape(
        kind, *map(Inches, (x + 0.105, y + 0.105, 0.25, 0.25))
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(ink)
    shape.line.fill.background()


def fits(nodes, width, height, size):
    capacity = max(1, int(width * 72 / (size * 0.62)))
    lines = sum(
        max(1, math.ceil(len(line) / capacity))
        for line in plain(nodes).splitlines() or [""]
    )
    return lines * size / 72 * 1.34 <= height


def content(spec):
    blocks = [
        b for b in spec.blocks if not (b["t"] == "Div" and "notes" in b["c"][0][1])
    ]
    if not blocks or blocks[0]["t"] != "BulletList" or len(blocks) > 2:
        return None
    entries = blocks[0]["c"]
    if not 2 <= len(entries) <= 6:
        return None
    if not all(len(e) == 1 and e[0]["t"] in ("Plain", "Para") for e in entries):
        return None
    items = [e[0]["c"] for e in entries]
    if any(len(plain(n)) > 110 for n in items):
        return None
    takeaway = None
    if len(blocks) == 2:
        b = blocks[1]
        if b["t"] != "BlockQuote" or len(b["c"]) != 1:
            return None
        p = b["c"][0]
        if p["t"] not in ("Plain", "Para"):
            return None
        takeaway = p["c"]
        if plain(takeaway).startswith("[!") or len(plain(takeaway)) > 180:
            return None
    return items, takeaway


def clear_body(slide):
    for shape in list(slide.shapes):
        if Inches(1.7) <= shape.top < Inches(6.8):
            shape._element.getparent().remove(shape._element)


def editorial(slide, items, quote, width, theme):
    left, top, height = 0.65, 1.78, 4.85
    hero_w = (width - 1.3) * 0.39
    list_x = left + hero_w + 0.40
    list_w = width - 0.65 - list_x
    size = 21 if width > 11 else 18
    row_h = height / len(items)
    hero_size = 30 if width > 11 else 25
    if not fits(quote, hero_w - 0.64, height - 1.15, hero_size):
        return False
    if not all(fits(n, list_w - 0.76, row_h - 0.18, size) for n in items):
        return False
    clear_body(slide)
    surface(slide, left, top, hero_w, height, theme.cover)
    # The quote itself remains verbatim and editable.
    panel(slide, *map(Inches, (left + 0.32, top + 0.35, 0.48, 0.055)), theme.accent)
    text(
        slide,
        quote,
        left + 0.32,
        top + 0.72,
        hero_w - 0.64,
        height - 1.05,
        theme,
        hero_size,
        "FFFFFF",
        True,
    )
    for i, nodes in enumerate(items):
        yy = top + i * row_h
        text(
            slide,
            words(f"{i + 1:02d}"),
            list_x,
            yy,
            0.54,
            row_h,
            theme,
            16,
            theme.accent,
            True,
        )
        text(
            slide,
            nodes,
            list_x + 0.69,
            yy + 0.06,
            list_w - 0.69,
            row_h - 0.12,
            theme,
            size,
        )
        if i < len(items) - 1:
            panel(
                slide,
                *map(Inches, (list_x, yy + row_h, list_w, 0.012)),
                mix(theme.bg, theme.fg, 0.15),
            )
    return True


def bento(slide, items, quote, width, theme):
    if len(items) not in (3, 4):
        return False
    left, top, gap = 0.65, 1.78, 0.16
    full = width - 1.3
    height = 3.62 if quote else 4.78
    hero_w = full * 0.40
    other_w = full - hero_w - gap
    other_h = (height - (len(items) - 2) * gap) / (len(items) - 1)
    main_size = 28 if width > 11 else 23
    small_size = 19 if width > 11 else 17
    if not fits(items[0], hero_w - 0.58, height - 1.05, main_size):
        return False
    if not all(fits(n, other_w - 1.05, other_h - 0.18, small_size) for n in items[1:]):
        return False
    if quote and not fits(quote, full - 0.65, 0.78, 20):
        return False
    clear_body(slide)
    surface(slide, left, top, hero_w, height, theme.cover)
    symbol(slide, items[0], left + 0.29, top + 0.29, theme, True)
    text(
        slide,
        items[0],
        left + 0.29,
        top + 0.90,
        hero_w - 0.58,
        height - 1.12,
        theme,
        main_size,
        "FFFFFF",
        True,
    )
    bg = mix(theme.bg, theme.fg, 0.045)
    border = mix(theme.bg, theme.fg, 0.13)
    for i, nodes in enumerate(items[1:]):
        x = left + hero_w + gap
        y = top + i * (other_h + gap)
        surface(slide, x, y, other_w, other_h, bg, border)
        symbol(slide, nodes, x + 0.22, y + (other_h - 0.46) / 2, theme)
        text(
            slide,
            nodes,
            x + 0.88,
            y + 0.09,
            other_w - 1.10,
            other_h - 0.18,
            theme,
            small_size,
        )
    if quote:
        y = top + height + gap
        surface(slide, left, y, full, 0.99, mix(theme.bg, theme.accent, 0.16))
        text(
            slide, quote, left + 0.29, y + 0.10, full - 0.58, 0.79, theme, 20, bold=True
        )
    return True


def icon_grid(slide, items, quote, width, theme):
    left, top, gap = 0.65, 1.78, 0.17
    full = width - 1.3
    cols = 2 if len(items) <= 4 or width < 11 else 3
    rows = math.ceil(len(items) / cols)
    height = 3.63 if quote else 4.78
    w = (full - (cols - 1) * gap) / cols
    h = (height - (rows - 1) * gap) / rows
    size = 20 if w >= 4.8 else 17
    if not all(fits(n, w - 0.50, h - 0.89, size) for n in items):
        return False
    if quote and not fits(quote, full - 0.65, 0.78, 20):
        return False
    clear_body(slide)
    bg = (
        mix(theme.bg, theme.fg, 0.035)
        if theme.bg == "131B24"
        else mix(theme.bg, "FFFFFF", 0.85)
    )
    border = mix(theme.bg, theme.fg, 0.13)
    for i, nodes in enumerate(items):
        row, col = divmod(i, cols)
        count = min(cols, len(items) - row * cols)
        x = left + (full - count * w - (count - 1) * gap) / 2 + col * (w + gap)
        y = top + row * (h + gap)
        surface(slide, x, y, w, h, bg, border)
        symbol(slide, nodes, x + 0.24, y + 0.20, theme)
        text(
            slide, nodes, x + 0.24, y + 0.76, w - 0.48, h - 0.89, theme, size, bold=True
        )
    if quote:
        y = top + height + gap
        surface(slide, left, y, full, 0.99, theme.cover)
        text(
            slide,
            quote,
            left + 0.29,
            y + 0.10,
            full - 0.58,
            0.79,
            theme,
            20,
            "FFFFFF",
            True,
        )
    return True


def apply_layouts(prs, specs, theme):
    width = prs.slide_width / Inches(1)
    cursor = 0
    eligible = 0
    for index, slide in enumerate(prs.slides):
        title = next(
            (s.text for s in slide.shapes if s.has_text_frame and s.text), None
        )
        if cursor >= len(specs) or title != specs[cursor].title:
            continue
        spec = specs[cursor]
        cursor += 1
        info = content(spec)
        if info is None or spec.cover:
            continue
        # Avoid replacing content if pagination created a continuation slide.
        if any(
            s.has_text_frame and s.text == spec.title + " (continued)"
            for following in list(prs.slides)[index + 1 : index + 2]
            for s in following.shapes
        ):
            continue
        items, quote = info
        hint = getattr(spec, "layout", None)
        if hint == "classic":
            continue
        choice = hint or (
            "editorial"
            if quote and eligible % 3 == 0
            else "bento"
            if eligible % 3 == 1
            else "cards"
        )
        eligible += 1
        if (
            choice == "editorial"
            and quote
            and editorial(slide, items, quote, width, theme)
        ):
            continue
        if choice == "bento" and bento(slide, items, quote, width, theme):
            continue
        icon_grid(slide, items, quote, width, theme)

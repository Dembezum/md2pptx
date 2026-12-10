import math
import re
import tempfile
import textwrap

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR
from pptx.util import Inches, Pt

from .mermaid import render_mermaid
from .parser import plain
from .polish import orient_workflow, polish, terminal, terminal_metrics


def rgb(s):
    return RGBColor.from_string(s)


def token_color(style, token, default):
    while token is not None:
        try:
            color = style.style_for_token(token)["color"]
            return color.upper() if color else default
        except KeyError:
            token = token.parent
    return default


ALERT_COLORS = {
    "NOTE": ("2563EB", "93B4FF"),
    "TIP": ("15803D", "70E0A1"),
    "IMPORTANT": ("7E22CE", "D3A5FF"),
    "WARNING": ("946000", "FFD078"),
    "CAUTION": ("B91C1C", "FFA0A0"),
}


def blend(bg, accent, fraction):
    return "".join(
        f"{round(int(bg[i : i + 2], 16) * (1 - fraction) + int(accent[i : i + 2], 16) * fraction):02X}"
        for i in (0, 2, 4)
    )


def quote_parts(items):
    if not items or items[0]["t"] not in ("Para", "Plain"):
        return None, items
    nodes = items[0]["c"]
    match = re.fullmatch(
        r"\[!(NOTE|TIP|IMPORTANT|WARNING|CAUTION)\]", plain(nodes).split("\n")[0]
    )
    if not match:
        return None, items
    count = 0
    while count < len(nodes) and nodes[count]["t"] not in ("LineBreak", "SoftBreak"):
        count += 1
    rest = nodes[count + 1 :]
    return match[1], ([{"t": items[0]["t"], "c": rest}] if rest else []) + items[1:]


def speaker_notes(items):
    lines = []
    for block in items:
        t, c = block["t"], block["c"]
        if t in ("Para", "Plain"):
            lines.append(plain(c))
        elif t in ("BulletList", "OrderedList"):
            ordered = t == "OrderedList"
            entries = c[1] if ordered else c
            start = c[0][0] if ordered else 1
            for index, entry in enumerate(entries, start):
                prefix = f"{index}. " if ordered else "- "
                lines.append(prefix + speaker_notes(entry))
    return "\n".join(lines)


def rect(slide, x, y, w, h, color):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, *map(Inches, (x, y, w, h)))
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(color)
    shape.line.fill.background()
    return shape


def box(slide, x, y, w, h, text, theme, size=22, color=None, bold=False, font=None):
    shape = slide.shapes.add_textbox(*map(Inches, (x, y, w, h)))
    tf = shape.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.text = text
    p.font.name = font or theme.font
    p.font.size = Pt(size)
    p.font.bold = bold
    p.font.color.rgb = rgb(color or theme.fg)
    return tf


def inline(p, nodes, theme, size=22, bold=False, italic=False):
    for n in nodes:
        t, c = n["t"], n.get("c")
        if t in ("Strong", "Emph"):
            inline(p, c, theme, size, bold or t == "Strong", italic or t == "Emph")
            continue
        r = p.add_run()
        r.text = plain(n)
        r.font.name = "Consolas" if t == "Code" else theme.font
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.italic = italic
        r.font.color.rgb = rgb(theme.fg)
        if t == "Link":
            r.hyperlink.address = c[2][0]


def render(slides, output, theme, ratio="16:9", template=None):
    prs = Presentation(str(template)) if template else Presentation()
    if len(prs.slides):
        raise ValueError("Template must contain no slides")
    W = 13.333 if ratio == "16:9" else 10
    prs.slide_width = Inches(W)
    prs.slide_height = Inches(7.5)
    layout = min(prs.slide_layouts, key=lambda layout: len(layout.placeholders))
    margin = 0.65
    width = W - 2 * margin

    def new(title, cover=False):
        s = prs.slides.add_slide(layout)
        s.background.fill.solid()
        s.background.fill.fore_color.rgb = rgb(theme.cover if cover else theme.bg)
        rect(s, margin, 0.55, 0.55, 0.07, theme.accent)
        box(
            s,
            margin,
            2.3 if cover else 0.78,
            width,
            1.15 if cover else 0.85,
            title,
            theme,
            42 if cover else 32,
            "FFFFFF" if cover else theme.fg,
            True,
        )
        box(
            s,
            W - 1.25,
            7.02,
            0.65,
            0.25,
            str(len(prs.slides)),
            theme,
            11,
            "DDDDDD" if cover else theme.muted,
        )
        return s

    with tempfile.TemporaryDirectory() as tmp:
        for spec in slides:
            # Speaker notes are invisible slide content and must not affect layout.
            visible = [
                b
                for b in spec.blocks
                if not (b["t"] == "Div" and "notes" in b["c"][0][1])
            ]
            cover = (
                spec.cover
                and all(
                    b["t"] in ("Para", "Plain")
                    and not any(n["t"] == "Image" for n in b["c"])
                    for b in visible
                )
                and sum(len(plain(b["c"])) for b in visible) < 180
            )
            s = new(spec.title, cover)
            y = 3.6 if cover else 1.78

            def ensure(h):
                nonlocal s, y
                if y + h > 6.8:
                    s = new((spec.title + " (continued)") if spec.title else "")
                    y = 1.78

            def paragraph(nodes, prefix="", size=22):
                nonlocal y
                txt = prefix + plain(nodes)
                cap = max(20, int(width * 72 / (size * 0.60)))
                lines = sum(
                    max(1, math.ceil(len(line) / cap))
                    for line in txt.splitlines() or [""]
                )
                h = lines * size / 72 * 1.35 + 0.15
                if h > 4.8:
                    for chunk in textwrap.wrap(txt, width=cap * 8):
                        paragraph([{"t": "Str", "c": chunk}], size=size)
                    return
                ensure(h)
                tf = box(
                    s, margin, y, width, h, "", theme, size, "FFFFFF" if cover else None
                )
                p = tf.paragraphs[0]
                if cover:
                    p.text = txt
                else:
                    if prefix:
                        inline(p, [{"t": "Str", "c": prefix}], theme, size)
                    inline(p, nodes, theme, size)
                y += h

            def picture(path):
                nonlocal y
                with Image.open(path) as im:
                    iw, ih = im.size
                h = min(4.75, width * ih / iw)
                if 6.8 - y < min(h, 2.0) + 0.15:
                    ensure(h + 0.15)
                h = min(h, 6.8 - y - 0.15)
                w = h * iw / ih
                shape = s.shapes.add_picture(
                    str(path),
                    Inches((W - w) / 2),
                    Inches(y),
                    width=Inches(w),
                    height=Inches(h),
                )
                y += h + 0.15
                return shape

            def callout(items, terminal=False):
                nonlocal y
                kind, content = quote_parts(items)
                dark = theme.bg == "131B24"
                accent = ALERT_COLORS[kind][int(dark)] if kind else theme.accent
                tint = blend(theme.bg, accent, 0.13)
                size = 21
                inner = width - 0.7
                cap = max(12, int(inner * 72 / (size * 0.62)))
                pending = []
                for block in content:
                    if block["t"] not in ("Para", "Plain"):
                        if pending:
                            draw_callout(pending, kind, accent, tint, False)
                            pending = []
                        blocks([block])
                        continue
                    nodes = block["c"]
                    value = plain(nodes)
                    # Keep inline markup for normal paragraphs; split exceptionally long text.
                    if (
                        sum(
                            max(1, math.ceil(len(line) / cap))
                            for line in value.splitlines() or [""]
                        )
                        > 7
                    ):
                        pending.extend(
                            [
                                {"t": "Str", "c": part}
                                for part in textwrap.wrap(value, width=cap * 6)
                            ]
                        )
                    else:
                        pending.append(nodes)
                if pending or not content:
                    draw_callout(pending, kind, accent, tint, terminal)

            def draw_callout(paragraphs, kind, accent, tint, terminal):
                nonlocal y
                size = 21
                inner = width - 0.7
                cap = max(12, int(inner * 72 / (size * 0.62)))

                def height(nodes):
                    value = plain(nodes)
                    return (
                        sum(
                            max(1, math.ceil(len(line) / cap))
                            for line in value.splitlines() or [""]
                        )
                        * size
                        / 72
                        * 1.35
                        + 0.10
                    )

                paragraphs = [[p] if isinstance(p, dict) else p for p in paragraphs]
                overhead = 0.48 + (0.43 if kind else 0)
                while paragraphs or overhead:
                    if paragraphs:
                        ensure(overhead + height(paragraphs[0]) + 0.15)
                    else:
                        ensure(overhead + 0.15)
                    batch = []
                    h = overhead
                    while paragraphs and y + h + height(paragraphs[0]) + 0.15 <= 6.8:
                        nodes = paragraphs.pop(0)
                        batch.append(nodes)
                        h += height(nodes)
                    if paragraphs and not batch:
                        raise ValueError("Blockquote paragraph too tall for slide")
                    if terminal and not paragraphs and y > 1.78:
                        y = max(y + 0.12 if y + h + 0.27 <= 6.8 else y, 6.65 - h)
                    rect(s, margin, y, width, h, tint)
                    rect(s, margin, y, 0.07, h, accent)
                    top = y + 0.24
                    if kind:
                        box(
                            s,
                            margin + 0.29,
                            top,
                            inner,
                            0.32,
                            kind,
                            theme,
                            13,
                            accent,
                            True,
                        )
                        top += 0.43
                    for nodes in batch:
                        ph = height(nodes)
                        tf = box(s, margin + 0.29, top, inner, ph, "", theme, size)
                        inline(tf.paragraphs[0], nodes, theme, size)
                        top += ph
                    y += h + 0.15
                    if not paragraphs:
                        break
                    ensure(6.8)

            def blocks(items, depth=0):
                nonlocal y
                for index, b in enumerate(items):
                    t, c = b["t"], b.get("c")
                    if t in ("Para", "Plain"):
                        if len(c) == 1 and c[0]["t"] == "Image":
                            picture(spec.base / c[0]["c"][2][0])
                        else:
                            paragraph(c)
                    elif t == "Header":
                        paragraph(c[2], size=24)
                    elif t in ("BulletList", "OrderedList"):
                        entries = c if t == "BulletList" else c[1]
                        for i, entry in enumerate(entries):
                            prefix = "   " * depth + (
                                "• " if t == "BulletList" else f"{i + c[0][0]}. "
                            )
                            for item in entry:
                                if item["t"] in ("Plain", "Para"):
                                    paragraph(item["c"], prefix, 20)
                                else:
                                    blocks([item], depth + 1)
                    elif t == "CodeBlock":
                        lang = c[0][1][0] if c[0][1] else "text"
                        if lang == "mermaid":
                            from .studio import native_flow

                            visible = [
                                block
                                for block in spec.blocks
                                if not (
                                    block["t"] == "Div" and "notes" in block["c"][0][1]
                                )
                            ]
                            if len(visible) == 1 and native_flow(s, c[1], W, theme):
                                y = 6.65
                                continue
                            png = render_mermaid(orient_workflow(c[1]), tmp, theme)
                            picture(png)
                            continue
                        lines = c[1].splitlines() or [""]
                        start = 0
                        while start < len(lines):
                            end = min(start + 12, len(lines))
                            size, h = terminal_metrics(lines[start:end], width)
                            while h > 4.75 and end > start + 1:
                                end -= 1
                                size, h = terminal_metrics(lines[start:end], width)
                            if h > 4.75:
                                # Split an exceptionally long line across panels.
                                line = lines[start]
                                limit = max(
                                    1, int((width - 0.58) * 72 / (12 * 0.63)) * 14
                                )
                                if len(line) > limit:
                                    lines[start : start + 1] = [
                                        line[i : i + limit]
                                        for i in range(0, len(line), limit)
                                    ]
                                    continue
                                h = 4.75
                            ensure(h + 0.15)
                            terminal(
                                s,
                                margin,
                                y,
                                width,
                                h,
                                lines[start:end],
                                lang,
                                size,
                                theme,
                            )
                            y += h + 0.15
                            start = end
                    elif t == "Div":
                        if "notes" in c[0][1]:
                            s.notes_slide.notes_text_frame.text = speaker_notes(c[1])
                        else:
                            blocks(c[1], depth)
                    elif t == "BlockQuote":
                        callout(
                            c,
                            all(
                                v["t"] == "Div" and "notes" in v["c"][0][1]
                                for v in items[index + 1 :]
                            ),
                        )
                    elif t == "Table":
                        head = c[3][1]
                        body = [r for group in c[4] for r in group[2] + group[3]]
                        foot = c[5][1]
                        rows = head + body + foot

                        def cells(row):
                            return [
                                " ".join(
                                    plain(b["c"])
                                    for b in cell[4]
                                    if b["t"] in ("Plain", "Para")
                                )
                                for cell in row[1]
                            ]

                        data = [cells(r) for r in rows]
                        if not data:
                            continue
                        n = max(map(len, data))
                        header = data[: len(head)]
                        remaining = data[len(head) :] if head else data
                        font = 18 if n <= 3 else 14
                        min_row = 0.46
                        reserve = 0.0
                        following = [
                            block
                            for block in items[index + 1 :]
                            if not (block["t"] == "Div" and "notes" in block["c"][0][1])
                        ]
                        if len(following) == 1 and following[0]["t"] == "BlockQuote":
                            kind, quote = quote_parts(following[0]["c"])
                            if quote and all(
                                block["t"] in ("Plain", "Para") for block in quote
                            ):
                                qcap = max(12, int((width - 0.7) * 72 / (21 * 0.62)))
                                reserve = 0.48 + (0.43 if kind else 0) + 0.30
                                for block in quote:
                                    reserve += (
                                        0.10
                                        + sum(
                                            max(1, math.ceil(len(line) / qcap))
                                            for line in plain(block["c"]).splitlines()
                                            or [""]
                                        )
                                        * 21
                                        / 72
                                        * 1.35
                                    )
                                if reserve > 2.0:
                                    reserve = 0.0
                        col_width = width / n

                        def row_height(row):
                            cap = max(8, int((col_width - 0.28) * 72 / (font * 0.57)))
                            lines = max(
                                (
                                    sum(
                                        max(1, math.ceil(len(line) / cap))
                                        for line in value.splitlines() or [""]
                                    )
                                    for value in row
                                ),
                                default=1,
                            )
                            return max(min_row, lines * font / 72 * 1.22 + 0.16)

                        # Compact a short table first, preserving readable type.
                        if reserve and y + sum(map(row_height, data)) + reserve > 6.8:
                            font = max(14, font - 2)
                            min_row = 0.39
                        header_h = sum(map(row_height, header))
                        if (
                            reserve
                            and remaining
                            and header_h + row_height(remaining[-1]) + reserve > 5.02
                        ):
                            reserve = 0.0
                        while remaining or header:
                            if (
                                remaining
                                and y
                                + header_h
                                + row_height(remaining[0])
                                + (reserve if len(remaining) == 1 else 0.15)
                                > 6.8
                            ):
                                ensure(
                                    header_h
                                    + row_height(remaining[0])
                                    + (reserve if len(remaining) == 1 else 0.15)
                                )
                            part = list(header)
                            h = header_h
                            while (
                                remaining
                                and y
                                + h
                                + row_height(remaining[0])
                                + (reserve if len(remaining) == 1 else 0.15)
                                <= 6.8
                            ):
                                row = remaining.pop(0)
                                part.append(row)
                                h += row_height(row)
                            if remaining and len(part) == len(header):
                                raise ValueError("Table row too tall for a slide")
                            if not part:
                                break
                            table = s.shapes.add_table(
                                len(part),
                                n,
                                Inches(margin),
                                Inches(y),
                                Inches(width),
                                Inches(h),
                            ).table
                            for ri, row in enumerate(part):
                                is_header = ri < len(header)
                                table.rows[ri].height = Inches(row_height(row))
                                for ci, value in enumerate(row):
                                    cell = table.cell(ri, ci)
                                    cell.text = value
                                    cell.fill.solid()
                                    cell.fill.fore_color.rgb = rgb(
                                        theme.accent if is_header else theme.bg
                                    )
                                    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                                    for p in cell.text_frame.paragraphs:
                                        p.font.size = Pt(font)
                                        p.font.name = theme.font
                                        p.font.bold = is_header
                                        p.font.color.rgb = rgb(
                                            (
                                                "102238"
                                                if theme.bg == "131B24"
                                                else "FFFFFF"
                                            )
                                            if is_header
                                            else theme.fg
                                        )
                            y += h + 0.15
                            if not remaining:
                                break
                            ensure(6.8)
                    else:
                        raise ValueError(f"Unsupported Markdown block: {t}")

            blocks(spec.blocks)
    from .design import apply_design
    from .layouts import apply_layouts

    apply_design(prs, slides, theme)
    apply_layouts(prs, slides, theme)
    from .refine import refine
    from .studio import studio

    studio(prs, theme)
    polish(prs, theme)
    refine(prs)
    output.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output))

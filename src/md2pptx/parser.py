import json
import subprocess
from dataclasses import dataclass
from pathlib import Path


@dataclass
class Slide:
    title: str
    blocks: list
    base: Path
    cover: bool = False
    layout: str | None = None


def plain(nodes):
    if isinstance(nodes, list):
        return "".join(plain(n) for n in nodes)
    if not isinstance(nodes, dict):
        return ""
    t, c = nodes["t"], nodes.get("c")
    if t == "Str":
        return c
    if t in ("Space", "SoftBreak"):
        return " "
    if t == "LineBreak":
        return "\n"
    if t in ("Code", "Math"):
        return c[1]
    if t in ("Link", "Image", "Span"):
        return plain(c[1])
    return plain(c)


def parse(path):
    if not path.is_file():
        raise FileNotFoundError(f"Markdown input not found: {path}")
    proc = subprocess.run(
        [
            "pandoc",
            "-f",
            "markdown+fenced_divs+pipe_tables+hard_line_breaks",
            "-t",
            "json",
            str(path),
        ],
        capture_output=True,
        text=True,
        check=True,
    )
    doc = json.loads(proc.stdout)
    slides = []
    title, blocks, cover, layout = "", [], False, None

    def flush():
        nonlocal title, blocks, cover, layout
        if title or blocks:
            slides.append(Slide(title, blocks, path.parent, cover, layout))
        title, blocks, cover, layout = "", [], False, None

    for block in doc["blocks"]:
        t, c = block["t"], block.get("c")
        if t == "HorizontalRule":
            flush()
        elif t == "Header" and (c[0] <= 2 or not (title or blocks)):
            flush()
            title, cover = plain(c[2]), c[0] == 1
            layout = dict(c[1][2]).get("layout")
        else:
            blocks.append(block)
    flush()
    return slides

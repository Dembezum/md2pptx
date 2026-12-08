import argparse
import subprocess
from pathlib import Path

from .parser import parse
from .renderer import render
from .themes import THEMES


def main():
    p = argparse.ArgumentParser(description="Convert Markdown to editable PowerPoint")
    p.add_argument("inputs", nargs="+", type=Path)
    p.add_argument("-o", "--output", type=Path, required=True)
    p.add_argument("--theme", choices=THEMES, default="professional")
    p.add_argument("--ratio", choices=["16:9", "4:3"], default="16:9")
    p.add_argument("--template", type=Path)
    a = p.parse_args()
    try:
        slides = [s for path in a.inputs for s in parse(path)]
        if not slides:
            p.error("No slides found")
        render(slides, a.output, THEMES[a.theme], a.ratio, a.template)
    except subprocess.CalledProcessError as e:
        detail = (e.stderr or "").strip()
        if isinstance(detail, bytes):
            detail = detail.decode(errors="replace")
        p.exit(1, f"md2pptx: {e}\n" + (detail + "\n" if detail else ""))
    except (OSError, ValueError, RuntimeError) as e:
        p.exit(1, f"md2pptx: {e}\n")


if __name__ == "__main__":
    main()

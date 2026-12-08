"""Render Mermaid as high-resolution PNGs."""

import json
import subprocess
from pathlib import Path


def render_mermaid(source, directory, theme=None):
    source_path = Path(directory) / "diagram.mmd"
    png = source_path.with_suffix(".png")
    source_path.write_text(source, encoding="utf-8")
    png.unlink(missing_ok=True)
    config = source_path.with_suffix(".json")
    options = []
    if theme is not None:
        config.write_text(
            json.dumps(
                {
                    "theme": "base",
                    "themeVariables": {
                        "primaryColor": "#" + theme.bg,
                        "primaryTextColor": "#" + theme.fg,
                        "primaryBorderColor": "#" + theme.accent,
                        "lineColor": "#" + theme.muted,
                        "secondaryColor": "#" + theme.bg,
                        "tertiaryColor": "#" + theme.bg,
                        "fontFamily": theme.font + ", sans-serif",
                        "fontSize": "18px",
                        "darkMode": theme.bg == "131B24",
                    },
                    "flowchart": {
                        "htmlLabels": False,
                        "nodeSpacing": 40,
                        "rankSpacing": 45,
                    },
                }
            ),
            encoding="utf-8",
        )
        options = ["-c", str(config)]
    subprocess.run(
        [
            "mmdc",
            "-i",
            str(source_path),
            "-o",
            str(png),
            "-b",
            "transparent",
            "-s",
            "4",
            *options,
        ],
        check=True,
        capture_output=True,
    )
    return png

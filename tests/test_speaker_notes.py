"""Regression tests for layout-neutral speaker notes."""

import tempfile
import unittest
from pathlib import Path

from pptx import Presentation

from md2pptx.parser import parse
from md2pptx.renderer import render
from md2pptx.themes import THEMES


class SpeakerNotesTest(unittest.TestCase):
    def convert(self, markdown):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "slides.md"
            output = source.with_suffix(".pptx")
            source.write_text(markdown, encoding="utf-8")
            render(parse(source), output, THEMES["professional"])
            return Presentation(output)

    def test_notes_do_not_change_layout(self):
        base = "# Titel\n\nKort introduktion.\n\n"
        # Include enough notes to exceed the cover's visible-text threshold.
        notes = "::: notes\n" + ("Stikord " * 40).strip() + "\n:::"
        for heading in ("# Titel", "# Sektion"):
            with self.subTest(heading=heading):
                content = base.replace("# Titel", heading)
                without = self.convert(content).slides[0]
                with_notes = self.convert(content + notes).slides[0]
                self.assertEqual(
                    without.background.fill.fore_color.rgb,
                    with_notes.background.fill.fore_color.rgb,
                )
                self.assertEqual(
                    without._element.xml, with_notes._element.xml
                )
                self.assertIn("Stikord", with_notes.notes_slide.notes_text_frame.text)

    def test_standard_markdown_bullets_in_notes(self):
        deck = self.convert(
            "## Indhold\n\n- Synligt punkt\n\n"
            "::: notes\n- Første stikord\n- Andet stikord\n:::"
        )
        self.assertEqual(
            deck.slides[0].notes_slide.notes_text_frame.text,
            "- Første stikord\n- Andet stikord",
        )

    def test_plain_notes(self):
        deck = self.convert(
            "# Titel\n\nIntroduktion\n\n"
            "::: notes\nFørste stikord\nAndet stikord\n:::"
        )
        self.assertEqual(
            deck.slides[0].notes_slide.notes_text_frame.text,
            "Første stikord\nAndet stikord",
        )


if __name__ == "__main__":
    unittest.main()

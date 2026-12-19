"""Smoke test verifying all 5 synthetic example decks load and render cleanly to HTML."""

from pathlib import Path

import pytest

from pptx_cli.package import PptxPackage
from pptx_cli.render.html_builder import SlideHtmlBuilder

DECKS_DIR = Path(__file__).resolve().parent.parent / "examples" / "decks"
EXPECTED_DECKS = [
    "01_brackets_crop_tables.pptx",
    "02_table_styles_and_headers.pptx",
    "03_flowchart_omml_math.pptx",
    "04_embedded_charts_dashboard.pptx",
    "05_dark_theme_groups_clips.pptx",
]


@pytest.mark.parametrize("filename", EXPECTED_DECKS)
def test_example_deck_renders_to_html(filename: str):
    path = DECKS_DIR / filename
    assert path.is_file(), f"Missing example deck: {path}"
    pkg = PptxPackage.open(path)
    builder = SlideHtmlBuilder(pkg)
    html = builder.build_slide_html(1)
    assert "<div class=\"slide\"" in html
    assert "text-align:right" in html  # Inherited master sldNum alignment

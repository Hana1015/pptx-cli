"""HTML invariant tests against the bundled domain-neutral benchmark decks."""

from pathlib import Path

from pptx_cli.package import PptxPackage
from pptx_cli.render.html_builder import SlideHtmlBuilder

DECKS_DIR = Path(__file__).resolve().parent.parent / "examples" / "decks"


def test_benchmark_01_brackets_table_and_sldnum_invariants():
    pkg = PptxPackage.open(DECKS_DIR / "01_brackets_crop_tables.pptx")
    builder = SlideHtmlBuilder(pkg)
    html = builder.build_slide_html(1)

    # Slide number 1 must be present, right-aligned, 24pt Arial (inherited from layout+master)
    assert ">1</span>" in html
    assert "text-align:right" in html
    assert "font-size:24.00pt" in html

    # Open curved brackets must NOT have a closing Z on the stroke path
    assert 'fill="none" stroke="#000000"' in html

    # Table grid borders (built-in {5940675A-B579-460E-94D1-54222C63F5DA})
    assert "border-left:1.33px solid #000000" in html
    assert "Baseline" in html
    assert "12,410" in html


def test_benchmark_02_omitted_style_id_keeps_bold_black_header():
    pkg = PptxPackage.open(DECKS_DIR / "02_table_styles_and_headers.pptx")
    builder = SlideHtmlBuilder(pkg)
    html = builder.build_slide_html(1)

    assert "Service" in html
    assert "api-gateway" in html
    assert "font-weight:700" in html
    # The first table's omitted tableStyleId must not force white header text onto white fill
    idx = html.find("Service")
    snippet = html[max(0, idx - 180) : idx]
    assert "color:#000000" in snippet

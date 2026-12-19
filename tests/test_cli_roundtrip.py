"""End-to-end CLI round-trip tests (create, slide, edit, xml, inspect, patch, render)."""

import json
import struct
import zlib
from pathlib import Path

from pptx_cli.cli import main
from pptx_cli.package import PptxPackage
from pptx_cli.render.browser import find_browser


def _make_tiny_png(path: Path, w: int = 8, h: int = 6) -> None:
    def chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    ihdr = struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0)
    raw = b"".join(b"\x00" + b"\x44\x72\xc4" * w for _ in range(h))
    png = b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b"")
    path.write_bytes(png)


def test_cli_full_roundtrip(tmp_path: Path, capsys):
    deck = tmp_path / "demo.pptx"
    img = tmp_path / "swatch.png"
    _make_tiny_png(img)

    assert main(["create", str(deck), "--ratio", "16:9"]) == 0
    assert deck.exists()

    assert main(["edit", str(deck), "add-text", "1", "--text", "Hello PPTX", "--x", "1in", "--y", "0.5in", "--w", "6in", "--h", "1in", "--size", "28", "--bold"]) == 0
    assert main(["edit", str(deck), "add-shape", "1", "--preset", "leftBracket", "--x", "1in", "--y", "2in", "--w", "0.4in", "--h", "2in", "--rot", "270"]) == 0
    assert main(["edit", str(deck), "add-image", "1", "--src", str(img), "--x", "5in", "--y", "2in", "--w", "2in", "--crop", "0.1,0.1,0.1,0.1"]) == 0
    assert main(["edit", str(deck), "add-table", "1", "--data", '[["A","B"],["1","2"]]', "--x", "1in", "--y", "4.5in", "--w", "4in", "--header-fill", "DDEEFF"]) == 0

    capsys.readouterr()
    assert main(["inspect", str(deck), "1", "--json"]) == 0
    insp = json.loads(capsys.readouterr().out)
    assert len(insp["elements"]) == 4

    pkg = PptxPackage.open(deck)
    assert len(pkg.slide_paths()) == 1

    # Slide clone / move / delete
    assert main(["slide", str(deck), "clone", "1"]) == 0
    assert main(["slide", str(deck), "add", "--layout", "2"]) == 0
    assert main(["slide", str(deck), "move", "3", "1"]) == 0
    assert main(["slide", str(deck), "delete", "1"]) == 0

    # Patch batch op
    patch_file = tmp_path / "ops.json"
    patch_file.write_text(json.dumps([
        {"op": "set-text", "slide": 1, "target": "1", "text": "Updated Title"},
        {"op": "set-text", "slide": 1, "target": "4", "text": "99", "cell": [2, 2]},
        {"op": "set-pos", "slide": 1, "target": "1", "x": "1.2in"},
    ]), encoding="utf-8")
    assert main(["edit", str(deck), "patch", str(patch_file)]) == 0

    # XML xpath
    capsys.readouterr()
    assert main(["xml", str(deck), "xpath", "slide1", "//a:prstGeom[@prst='leftBracket']"]) == 0
    xp_out = capsys.readouterr().out
    assert "leftBracket" in xp_out

    # HTML render (always works without browser)
    html_out = tmp_path / "s1.html"
    assert main(["render", str(deck), "-s", "1", "-o", str(html_out), "--html"]) == 0
    html_txt = html_out.read_text(encoding="utf-8")
    assert "Updated Title" in html_txt
    assert "99" in html_txt
    assert "<svg" in html_txt

    # PNG render smoke test if browser present
    if find_browser():
        png_out = tmp_path / "s1.png"
        assert main(["render", str(deck), "-s", "1", "-o", str(png_out), "-w", "960"]) == 0
        assert png_out.exists() and png_out.stat().st_size > 2000

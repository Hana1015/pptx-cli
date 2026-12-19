"""Generate 5 complex, 100% synthetic PPTX benchmark decks for comparing
standalone renderers (e.g., OfficeCLI vs pptx-cli).

Usage:
    uv run python examples/generate_examples.py
"""

from __future__ import annotations

import html
import math
import struct
import zlib
from pathlib import Path

from lxml import etree

from pptx_cli.data.blank_template import create_blank_package
from pptx_cli.package import (
    A_NS,
    NS,
    P_NS,
    REL_TYPE_IMAGE,
    R_NS,
    PptxPackage,
)

OUT_DIR = Path(__file__).resolve().parent / "decks"
REL_TYPE_CHART = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"
CT_CHART = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"


# --- Pure-Python PNG generators (zero PIL/matplotlib deps) ---

def _encode_png(w: int, h: int, rows: list[bytearray]) -> bytes:
    def chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    raw = b"".join(b"\x00" + bytes(r) for r in rows)
    ihdr = struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0)
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", zlib.compress(raw, 6)) + chunk(b"IEND", b"")


def _new_canvas(w: int, h: int, rgb: tuple[int, int, int] = (255, 255, 255)) -> list[bytearray]:
    line = bytearray(rgb) * w
    return [bytearray(line) for _ in range(h)]


def _fill_rect(rows: list[bytearray], x0: int, y0: int, x1: int, y1: int, rgb: tuple[int, int, int]) -> None:
    h = len(rows)
    w = len(rows[0]) // 3
    x0, x1 = max(0, x0), min(w, x1)
    y0, y1 = max(0, y0), min(h, y1)
    r, g, b = rgb
    for y in range(y0, y1):
        row = rows[y]
        for x in range(x0, x1):
            i = x * 3
            row[i] = r
            row[i + 1] = g
            row[i + 2] = b


def _make_grouped_plot_png(w: int = 720, h: int = 380) -> bytes:
    """Create a crisp synthetic multi-group bar/whisker plot PNG."""
    rows = _new_canvas(w, h, (255, 255, 255))
    # Axes
    _fill_rect(rows, 58, 20, 62, h - 42, (30, 30, 30))
    _fill_rect(rows, 58, h - 42, w - 20, h - 38, (30, 30, 30))
    # Subtle horizontal ticks
    for frac in (0.2, 0.4, 0.6, 0.8):
        ty = int(20 + (h - 62) * frac)
        _fill_rect(rows, 48, ty, 58, ty + 3, (30, 30, 30))
    # 10 paired bars across 3 groups (5 + 1 + 4)
    vals_a = [0.78, 0.54, 0.66, 0.45, 0.72, 0.38, 0.84, 0.61, 0.52, 0.69]
    vals_b = [0.62, 0.71, 0.49, 0.64, 0.55, 0.44, 0.70, 0.82, 0.48, 0.58]
    c_a = (142, 202, 193)  # teal
    c_b = (232, 179, 190)  # rose
    edge = (55, 55, 55)
    plot_h = h - 66
    base_y = h - 42
    x_positions = [85, 145, 205, 265, 325, 405, 485, 545, 605, 665]
    for cx, va, vb in zip(x_positions, vals_a, vals_b):
        for off, v, col in ((-14, va, c_a), (6, vb, c_b)):
            top = int(base_y - v * plot_h)
            x0, x1 = cx + off, cx + off + 18
            _fill_rect(rows, x0, top, x1, base_y, edge)
            _fill_rect(rows, x0 + 2, top + 2, x1 - 2, base_y - 1, col)
            # Whisker line above
            wy = max(24, top - 18)
            _fill_rect(rows, (x0 + x1) // 2 - 1, wy, (x0 + x1) // 2 + 1, top, edge)
    return _encode_png(w, h, rows)


def _make_legend_png(w: int = 420, h: int = 120) -> bytes:
    """Create a legend image with heavy padding designed to be cropped via srcRect."""
    rows = _new_canvas(w, h, (255, 255, 255))
    # Outer noise margin (should be completely cropped away!)
    _fill_rect(rows, 0, 0, w, 18, (235, 64, 52))
    _fill_rect(rows, 0, h - 18, w, h, (235, 64, 52))
    _fill_rect(rows, 0, 0, 42, h, (235, 64, 52))
    _fill_rect(rows, w - 42, 0, w, h, (235, 64, 52))
    # Inner color swatches
    _fill_rect(rows, 80, 42, 118, 78, (50, 50, 50))
    _fill_rect(rows, 83, 45, 115, 75, (142, 202, 193))
    _fill_rect(rows, 240, 42, 278, 78, (50, 50, 50))
    _fill_rect(rows, 243, 45, 275, 75, (232, 179, 190))
    return _encode_png(w, h, rows)


def _make_gradient_pattern_png(w: int = 360, h: int = 360) -> bytes:
    """Smooth diagonal teal-to-amber-to-violet texture for preset-shape image clipping."""
    rows: list[bytearray] = []
    for y in range(h):
        row = bytearray(w * 3)
        fy = y / max(1, h - 1)
        for x in range(w):
            fx = x / max(1, w - 1)
            t = 0.5 * fx + 0.5 * fy
            wave = 0.12 * math.sin(fx * 18.0) * math.cos(fy * 18.0)
            r = int(max(0, min(255, 30 + 215 * t + 60 * wave)))
            g = int(max(0, min(255, 170 - 95 * t + 110 * (1 - abs(t - 0.5) * 2) * 0.45)))
            b = int(max(0, min(255, 210 - 120 * abs(t - 0.7) + 40 * wave)))
            i = x * 3
            row[i] = r
            row[i + 1] = g
            row[i + 2] = b
        rows.append(row)
    return _encode_png(w, h, rows)


# --- XML helpers ---

def _add_image_bytes(pkg: PptxPackage, slide_path: str, data: bytes, name: str, ext: str = ".png") -> str:
    idx = 1
    while pkg.has(f"ppt/media/synth{idx}{ext}"):
        idx += 1
    mp = f"ppt/media/synth{idx}{ext}"
    pkg.set_bytes(mp, data)
    return pkg.add_rel(slide_path, REL_TYPE_IMAGE, f"../media/synth{idx}{ext}")


def _append_xml(parent: etree._Element, xml_str: str) -> etree._Element:
    el = etree.fromstring(xml_str.encode("utf-8"))
    parent.append(el)
    return el


def _setup_mismatched_sldnum_master_layout(pkg: PptxPackage, *, title_text: str, sld_num_text: str = "1") -> None:
    """Configure master sldNum (idx=4, algn='r', anchor='ctr') and layout sldNum (idx=12, sz=2400 Arial)."""
    master_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="{NS['a']}" xmlns:r="{NS['r']}" xmlns:p="{NS['p']}">
  <p:cSld>
    <p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="6" name="SlideNumMaster"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldNum" sz="quarter" idx="4"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="8610600" y="6356350"/><a:ext cx="2743200" cy="365125"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody>
          <a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0" anchor="ctr"/>
          <a:lstStyle><a:lvl1pPr algn="r"><a:defRPr sz="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:defRPr></a:lvl1pPr></a:lstStyle>
          <a:p><a:fld id="{{9DAAAB9A-6652-E741-BE76-9462AB1582C3}}" type="slidenum"><a:rPr lang="en-US"/><a:t>‹#›</a:t></a:fld></a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst>
    <p:sldLayoutId id="2147483649" r:id="rId1"/>
    <p:sldLayoutId id="2147483650" r:id="rId2"/>
  </p:sldLayoutIdLst>
  <p:txStyles>
    <p:titleStyle><a:lvl1pPr algn="ctr"><a:buNone/><a:defRPr sz="3600"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="Arial"/></a:defRPr></a:lvl1pPr></p:titleStyle>
    <p:bodyStyle><a:lvl1pPr algn="l"><a:defRPr sz="2000"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="Arial"/></a:defRPr></a:lvl1pPr></p:bodyStyle>
    <p:otherStyle><a:lvl1pPr algn="l"><a:defRPr sz="1800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="Arial"/></a:defRPr></a:lvl1pPr></p:otherStyle>
  </p:txStyles>
</p:sldMaster>"""
    pkg.set_bytes("ppt/slideMasters/slideMaster1.xml", master_xml.encode("utf-8"))

    layout2_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="{NS['a']}" xmlns:r="{NS['r']}" xmlns:p="{NS['p']}" type="obj" preserve="1">
  <p:cSld name="Title and Content">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="457200" y="137160"/><a:ext cx="11277600" cy="822960"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="3200" b="1"><a:latin typeface="Arial"/></a:defRPr></a:lvl1pPr></a:lstStyle><a:p><a:r><a:rPr lang="en-US"/><a:t>Title</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="6" name="SlideNumLayout"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldNum" sz="quarter" idx="12"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="9357360" y="6400800"/><a:ext cx="2560320" cy="365125"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="2400"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="Arial"/></a:defRPr></a:lvl1pPr></a:lstStyle><a:p><a:fld id="{{9DAAAB9A-6652-E741-BE76-9462AB1582C3}}" type="slidenum"><a:rPr lang="en-US"/><a:t>‹#›</a:t></a:fld></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>"""
    pkg.set_bytes("ppt/slideLayouts/slideLayout2.xml", layout2_xml.encode("utf-8"))

    # Point slide1 to slideLayout2
    s1_rels = pkg.get_xml("ppt/slides/_rels/slide1.xml.rels")
    for rel in s1_rels:
        if "slideLayout" in rel.get("Type", ""):
            rel.set("Target", "../slideLayouts/slideLayout2.xml")
    pkg.mark_dirty("ppt/slides/_rels/slide1.xml.rels")

    # Add title + sldNum placeholders on slide1
    s1 = pkg.get_xml("ppt/slides/slide1.xml")
    sp_tree = s1.find("p:cSld/p:spTree", NS)
    assert sp_tree is not None
    _append_xml(sp_tree, f"""
    <p:sp xmlns:p="{NS['p']}" xmlns:a="{NS['a']}">
      <p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
      <p:spPr/>
      <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>{html.escape(title_text)}</a:t></a:r></a:p></p:txBody>
    </p:sp>""")
    _append_xml(sp_tree, f"""
    <p:sp xmlns:p="{NS['p']}" xmlns:a="{NS['a']}">
      <p:nvSpPr><p:cNvPr id="4" name="Slide Number 3"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldNum" sz="quarter" idx="12"/></p:nvPr></p:nvSpPr>
      <p:spPr/>
      <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:fld id="{{9DAAAB9A-6652-E741-BE76-9462AB1582C3}}" type="slidenum"><a:rPr lang="en-US"/><a:t>{sld_num_text}</a:t></a:fld></a:p></p:txBody>
    </p:sp>""")
    pkg.mark_dirty("ppt/slides/slide1.xml")


def _table_xml(
    sid: int,
    name: str,
    x: int, y: int, w: int, h: int,
    rows: list[list[str]],
    *,
    style_id: str | None = None,
    first_row: bool = False,
    band_row: bool = False,
    explicit_grid: bool = False,
    header_white_fill: bool = False,
    header_bold: bool = False,
    red_cells: set[tuple[int, int]] | None = None,
    col_widths: list[int] | None = None,
    grid_span_first: int = 1,
    row_span_cell: tuple[int, int, int] | None = None,  # (r, c, span)
    font_sz: int = 1800,
) -> str:
    n_rows = len(rows)
    n_cols = len(rows[0])
    cws = col_widths if col_widths else [w // n_cols] * n_cols
    rh = h // n_rows
    attrs = []
    if first_row:
        attrs.append('firstRow="1"')
    if band_row:
        attrs.append('bandRow="1"')
    tbl_pr_attr = (" " + " ".join(attrs)) if attrs else ""
    sid_xml = f"<a:tableStyleId>{style_id}</a:tableStyleId>" if style_id else ""
    grid_xml = "".join(f'<a:gridCol w="{cw}"/>' for cw in cws)

    rows_xml = []
    for ri, row in enumerate(rows):
        tcs = []
        for ci, val in enumerate(row):
            tc_attrs = []
            # Handle merged header span
            if ri == 0 and grid_span_first > 1:
                if ci == 0:
                    tc_attrs.append(f'gridSpan="{grid_span_first}"')
                elif ci < grid_span_first:
                    tc_attrs.append('hMerge="1"')
            if row_span_cell is not None:
                rr, cc, rs = row_span_cell
                if ci == cc:
                    if ri == rr:
                        tc_attrs.append(f'rowSpan="{rs}"')
                    elif rr < ri < rr + rs:
                        tc_attrs.append('vMerge="1"')
            tc_attr_s = (" " + " ".join(tc_attrs)) if tc_attrs else ""

            rpr_attrs = f'lang="en-US" sz="{font_sz}"'
            if ri == 0 and header_bold:
                rpr_attrs += ' b="1"'
            fill_xml = ""
            if red_cells and (ri, ci) in red_cells:
                fill_xml = '<a:solidFill><a:srgbClr val="CC0000"/></a:solidFill>'
            p_xml = (
                f'<a:p><a:pPr algn="ctr"/><a:r><a:rPr {rpr_attrs}>{fill_xml}'
                f'<a:latin typeface="Arial"/><a:cs typeface="Arial"/></a:rPr><a:t>{html.escape(val)}</a:t></a:r></a:p>'
                if val else f'<a:p><a:pPr algn="ctr"/><a:endParaRPr lang="en-US" sz="{font_sz}"/></a:p>'
            )
            tcpr_children = []
            if explicit_grid:
                for bt in ("lnL", "lnR", "lnT", "lnB"):
                    tcpr_children.append(f'<a:{bt} w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:{bt}>')
            if header_white_fill and ri == 0:
                tcpr_children.append('<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>')
            tcs.append(
                f'<a:tc{tc_attr_s}><a:txBody><a:bodyPr/><a:lstStyle/>{p_xml}</a:txBody>'
                f'<a:tcPr marL="45720" marR="45720" marT="22860" marB="22860" anchor="ctr">{"".join(tcpr_children)}</a:tcPr></a:tc>'
            )
        rows_xml.append(f'<a:tr h="{rh}">{"".join(tcs)}</a:tr>')

    return f"""
    <p:graphicFrame xmlns:p="{NS['p']}" xmlns:a="{NS['a']}">
      <p:nvGraphicFramePr><p:cNvPr id="{sid}" name="{name}"/><p:cNvGraphicFramePr><a:graphicLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>
      <p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></p:xfrm>
      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
        <a:tbl><a:tblPr{tbl_pr_attr}>{sid_xml}</a:tblPr><a:tblGrid>{grid_xml}</a:tblGrid>{"".join(rows_xml)}</a:tbl>
      </a:graphicData></a:graphic>
    </p:graphicFrame>"""


def _add_chart_part(pkg: PptxPackage, slide_path: str, chart_num: int, xml_text: str) -> str:
    part = f"ppt/charts/chart{chart_num}.xml"
    pkg.set_bytes(part, xml_text.encode("utf-8"))
    pkg.set_content_type_override(part, CT_CHART)
    return pkg.add_rel(slide_path, REL_TYPE_CHART, f"../charts/chart{chart_num}.xml")


def _chart_frame_xml(sid: int, name: str, rid: str, x: int, y: int, w: int, h: int) -> str:
    return f"""
    <p:graphicFrame xmlns:p="{NS['p']}" xmlns:a="{NS['a']}" xmlns:r="{NS['r']}" xmlns:c="{C_NS}">
      <p:nvGraphicFramePr><p:cNvPr id="{sid}" name="{name}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
      <p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></p:xfrm>
      <a:graphic><a:graphicData uri="{C_NS}"><c:chart r:id="{rid}"/></a:graphicData></a:graphic>
    </p:graphicFrame>"""


# --- Benchmark 1: Rotated leftBracket + srcRect Crop + Built-in Table Grid + Inherited sldNum ---

def build_01() -> None:
    pkg = create_blank_package("16:9")
    _setup_mismatched_sldnum_master_layout(pkg, title_text="01. Brackets, Cropped Legend, Table Grid & Slide Number")
    s1_path = "ppt/slides/slide1.xml"
    s1 = pkg.get_xml(s1_path)
    st = s1.find("p:cSld/p:spTree", NS)
    assert st is not None

    plot_rid = _add_image_bytes(pkg, s1_path, _make_grouped_plot_png(), "plot")
    leg_rid = _add_image_bytes(pkg, s1_path, _make_legend_png(), "legend")

    # Cropped legend (red outer border MUST be cropped off completely!)
    _append_xml(st, f"""
    <p:pic xmlns:p="{NS['p']}" xmlns:a="{NS['a']}" xmlns:r="{NS['r']}">
      <p:nvPicPr><p:cNvPr id="10" name="LegendCropped"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
      <p:blipFill><a:blip r:embed="{leg_rid}"/><a:srcRect l="15000" t="25000" r="15000" b="25000"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
      <p:spPr><a:xfrm><a:off x="1600000" y="960000"/><a:ext cx="3000000" cy="600000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
    </p:pic>""")
    # Labels over cropped legend
    for lid, lx, txt in ((11, 2240000, "Baseline"), (12, 3960000, "Optimized")):
        _append_xml(st, f"""
        <p:sp xmlns:p="{NS['p']}" xmlns:a="{NS['a']}">
          <p:nvSpPr><p:cNvPr id="{lid}" name="LegTxt{lid}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="{lx}" y="1095000"/><a:ext cx="1100000" cy="340000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
          <p:txBody><a:bodyPr wrap="none" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="l"/><a:r><a:rPr lang="en-US" sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>{txt}</a:t></a:r></a:p></p:txBody>
        </p:sp>""")

    # Plot image
    _append_xml(st, f"""
    <p:pic xmlns:p="{NS['p']}" xmlns:a="{NS['a']}" xmlns:r="{NS['r']}">
      <p:nvPicPr><p:cNvPr id="13" name="MainPlot"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
      <p:blipFill><a:blip r:embed="{plot_rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
      <p:spPr><a:xfrm><a:off x="1350000" y="1500000"/><a:ext cx="9600000" cy="2700000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
    </p:pic>""")

    # Rotated y-axis label with opaque white background mask
    _append_xml(st, f"""
    <p:sp xmlns:p="{NS['p']}" xmlns:a="{NS['a']}">
      <p:nvSpPr><p:cNvPr id="14" name="YAxisMask"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm rot="16200000"><a:off x="260000" y="2550000"/><a:ext cx="2350000" cy="560000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></p:spPr>
      <p:txBody><a:bodyPr wrap="square" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>Throughput (req/s)</a:t></a:r></a:p></p:txBody>
    </p:sp>""")

    # 3 rotated leftBracket shapes (open curved arcs, NOT closed rectangles!)
    brackets = [
        (20, 4120000, 2240000, 310000, 3980000, "US-East (5)", 3375000),
        (22, 6670000, 3880000, 310000, 680000, "Edge", 5925000),
        (24, 9220000, 2680000, 310000, 3080000, "EU-West (4)", 8475000),
    ]
    for bid, bx, by, bw, bh, lbl, lx in brackets:
        _append_xml(st, f"""
        <p:sp xmlns:p="{NS['p']}" xmlns:a="{NS['a']}">
          <p:nvSpPr><p:cNvPr id="{bid}" name="Bracket{bid}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm rot="16200000"><a:off x="{bx}" y="{by}"/><a:ext cx="{bw}" cy="{bh}"/></a:xfrm><a:prstGeom prst="leftBracket"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="19050"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:ln></p:spPr>
        </p:sp>""")
        _append_xml(st, f"""
        <p:sp xmlns:p="{NS['p']}" xmlns:a="{NS['a']}">
          <p:nvSpPr><p:cNvPr id="{bid+1}" name="Label{bid}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="{lx}" y="4400000"/><a:ext cx="1800000" cy="360000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
          <p:txBody><a:bodyPr wrap="none" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>{lbl}</a:t></a:r></a:p></p:txBody>
        </p:sp>""")

    # Built-in Table Grid style GUID ({5940675A-B579-460E-94D1-54222C63F5DA}) — omitted from tableStyles.xml!
    t_rows = [
        ["Metric", "N1", "N2", "N3", "N4", "N5", "Edge", "N6", "N7", "N8", "N9"],
        ["Baseline", "12,410", "11,880", "13,205", "10,940", "12,115", "14,002", "13,510", "11,760", "12,840", "13,090"],
        ["Optimized", "18,320", "16,440", "19,010", "15,870", "17,990", "14,220", "20,105", "18,450", "17,630", "19,340"],
    ]
    _append_xml(st, _table_xml(
        30, "SummaryGrid", 760000, 4950000, 10672000, 1180000, t_rows,
        style_id="{5940675A-B579-460E-94D1-54222C63F5DA}", font_sz=1500,
    ))
    pkg.mark_dirty(s1_path)
    pkg.save(OUT_DIR / "01_brackets_crop_tables.pptx")


# --- Benchmark 2: Omitted tableStyleId (Must NOT turn headers white!) vs Explicit Medium Style 2 ---

def build_02() -> None:
    pkg = create_blank_package("16:9")
    # Set tblStyleLst def to Medium Style 2 - Accent 1 (UI default ONLY!)
    pkg.set_bytes(
        "ppt/tableStyles.xml",
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>',
    )
    _setup_mismatched_sldnum_master_layout(pkg, title_text="02. Table Style Cascade & Merged Cells")
    s1_path = "ppt/slides/slide1.xml"
    st = pkg.get_xml(s1_path).find("p:cSld/p:spTree", NS)
    assert st is not None

    for lid, ly, txt in (
        (10, 1100000, "A) Omitted tableStyleId with white fill + bold black header (must remain visible!)"),
        (11, 3850000, "B) Explicit Medium Style 2 - Accent 1 with gridSpan=2 & rowSpan=2"),
    ):
        _append_xml(st, f"""
        <p:sp xmlns:p="{NS['p']}" xmlns:a="{NS['a']}">
          <p:nvSpPr><p:cNvPr id="{lid}" name="Sub{lid}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="685800" y="{ly}"/><a:ext cx="10800000" cy="360000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
          <p:txBody><a:bodyPr wrap="none"/><a:lstStyle/><a:p><a:pPr algn="l"/><a:r><a:rPr lang="en-US" sz="1800" b="1"><a:solidFill><a:srgbClr val="1F2937"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>{html.escape(txt)}</a:t></a:r></a:p></p:txBody>
        </p:sp>""")

    rows_a = [
        ["Service", "Region", "Peak RPS", "P99 Latency (ms)"],
        ["api-gateway", "us-east-1", "30,791", "162"],
        ["auth-worker", "us-west-2", "21,988", "84"],
        ["search-index", "eu-central-1", "28,734", "198"],
        ["billing-sync", "ap-northeast-1", "19,377", "71"],
    ]
    _append_xml(st, _table_xml(
        20, "TableNoStyleId", 685800, 1560000, 10800000, 1950000, rows_a,
        style_id=None, first_row=True, band_row=True,
        explicit_grid=True, header_white_fill=True, header_bold=True,
        red_cells={(1, 2), (1, 3), (3, 2), (3, 3)}, font_sz=1800,
    ))

    rows_b = [
        ["Metric Group", "", "Baseline", "Optimized", "Delta"],
        ["Latency", "P50 (ms)", "142", "38", "-73%"],
        ["", "P99 (ms)", "410", "94", "-77%"],
        ["Throughput", "Slides/sec", "0.8", "6.4", "+700%"],
    ]
    _append_xml(st, _table_xml(
        21, "TableMedium2", 685800, 4300000, 10800000, 1800000, rows_b,
        style_id="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}",
        first_row=True, band_row=True,
        grid_span_first=2, row_span_cell=(1, 0, 2), font_sz=1800,
    ))
    pkg.mark_dirty(s1_path)
    pkg.save(OUT_DIR / "02_table_styles_and_headers.pptx")


# --- Benchmark 3: Flowchart + Flipped Zero-Width Connectors + Inline OMML Math + fontRef ---

def build_03() -> None:
    pkg = create_blank_package("16:9")
    _setup_mismatched_sldnum_master_layout(pkg, title_text="03. Flowchart, Flipped Connectors & Inline OMML Math")
    s1_path = "ppt/slides/slide1.xml"
    st = pkg.get_xml(s1_path).find("p:cSld/p:spTree", NS)
    assert st is not None

    # Top row: preset shapes (roundRect, chevron, flowChartDecision)
    _append_xml(st, f"""
    <p:sp xmlns:p="{NS['p']}" xmlns:a="{NS['a']}">
      <p:nvSpPr><p:cNvPr id="10" name="InputBox"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="680000" y="1350000"/><a:ext cx="2700000" cy="1100000"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 16667"/></a:avLst></a:prstGeom><a:solidFill><a:srgbClr val="E8F1FA"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="1D4ED8"/></a:solidFill></a:ln></p:spPr>
      <p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1800" b="1"><a:solidFill><a:srgbClr val="1E3A8A"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>1. Raw OOXML</a:t></a:r></a:p><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1400"><a:latin typeface="Arial"/></a:rPr><a:t>ZIP + XML parts</a:t></a:r></a:p></p:txBody>
    </p:sp>""")

    # Dark accent chevron using p:style/a:fontRef lt1 (white text beating defaultTextStyle tx1!)
    _append_xml(st, f"""
    <p:sp xmlns:p="{NS['p']}" xmlns:a="{NS['a']}">
      <p:nvSpPr><p:cNvPr id="11" name="ChevronStage"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="4120000" y="1350000"/><a:ext cx="3050000" cy="1100000"/></a:xfrm><a:prstGeom prst="chevron"><a:avLst/></a:prstGeom></p:spPr>
      <p:style>
        <a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef>
        <a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef>
        <a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef>
        <a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef>
      </p:style>
      <p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1800" b="1"><a:latin typeface="Arial"/></a:rPr><a:t>2. Cascade + Math</a:t></a:r></a:p></p:txBody>
    </p:sp>""")

    # Decision diamond
    _append_xml(st, f"""
    <p:sp xmlns:p="{NS['p']}" xmlns:a="{NS['a']}">
      <p:nvSpPr><p:cNvPr id="12" name="DecisionNode"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="8050000" y="1180000"/><a:ext cx="3450000" cy="1440000"/></a:xfrm><a:prstGeom prst="flowChartDecision"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FEF3C7"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="B45309"/></a:solidFill></a:ln></p:spPr>
      <p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1700" b="1"><a:solidFill><a:srgbClr val="78350F"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>Fidelity Check</a:t></a:r></a:p><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1400"><a:solidFill><a:srgbClr val="78350F"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>MAD &lt; 10?</a:t></a:r></a:p></p:txBody>
    </p:sp>""")

    # Horizontal connectors (cy=0)
    for cid, cx, cy, cw, ch, attrs, dash in (
        (15, 3420000, 1900000, 660000, 0, "", ""),
        (16, 7210000, 1900000, 780000, 0, "", ""),
        # Zero-width vertical connector pointing DOWN
        (17, 9775000, 2660000, 0, 820000, "", ""),
        # Zero-width vertical connector pointing UP (flipV=1)
        (18, 2030000, 2500000, 0, 980000, ' flipV="1"', '<a:prstDash val="dash"/>'),
        # Diagonal flipped connector (flipH=1 flipV=1) pointing up-left
        (19, 5600000, 2500000, 2600000, 1020000, ' flipH="1" flipV="1"', '<a:prstDash val="dash"/>'),
    ):
        _append_xml(st, f"""
        <p:cxnSp xmlns:p="{NS['p']}" xmlns:a="{NS['a']}">
          <p:nvCxnSpPr><p:cNvPr id="{cid}" name="Conn{cid}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>
          <p:spPr><a:xfrm{attrs}><a:off x="{cx}" y="{cy}"/><a:ext cx="{cw}" cy="{ch}"/></a:xfrm><a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom><a:ln w="25400"><a:solidFill><a:srgbClr val="111827"/></a:solidFill>{dash}<a:tailEnd type="triangle" w="med" len="med"/></a:ln></p:spPr>
        </p:cxnSp>""")

    # AlternateContent box containing inline OMML math equation (<a14:m><m:oMath>) + highlight!
    _append_xml(st, f"""
    <mc:AlternateContent xmlns:mc="{MC_NS}" xmlns:a14="{A14_NS}" xmlns:m="{M_NS}" xmlns:p="{NS['p']}" xmlns:a="{NS['a']}">
      <mc:Choice Requires="a14">
        <p:sp>
          <p:nvSpPr><p:cNvPr id="30" name="MathBox"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="680000" y="3560000"/><a:ext cx="6800000" cy="2400000"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 8000"/></a:avLst></a:prstGeom><a:solidFill><a:srgbClr val="F8FAFC"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="334155"/></a:solidFill></a:ln></p:spPr>
          <p:txBody>
            <a:bodyPr anchor="ctr" lIns="182880" rIns="182880" tIns="91440" bIns="91440"/>
            <a:lstStyle/>
            <a:p><a:pPr algn="ctr"><a:spcAft><a:spcPts val="1000"/></a:spcAft></a:pPr>
              <a:r><a:rPr lang="en-US" sz="2000" b="1"><a:highlight><a:srgbClr val="FEF08A"/></a:highlight><a:latin typeface="Arial"/></a:rPr><a:t>Inline OMML Scoring Equation</a:t></a:r>
            </a:p>
            <a:p><a:pPr algn="ctr"><a:spcAft><a:spcPts val="800"/></a:spcAft></a:pPr>
              <a14:m><m:oMath>
                <m:r><m:t>S</m:t></m:r><m:r><m:t>=</m:t></m:r>
                <m:f>
                  <m:num><m:d><m:e><m:sSub><m:e><m:r><m:t>a</m:t></m:r></m:e><m:sub><m:r><m:t>1</m:t></m:r></m:sub></m:sSub><m:r><m:t>−</m:t></m:r><m:sSub><m:e><m:r><m:t>b</m:t></m:r></m:e><m:sub><m:r><m:t>1</m:t></m:r></m:sub></m:sSub></m:e></m:d></m:num>
                  <m:den><m:d><m:e><m:sSub><m:e><m:r><m:t>a</m:t></m:r></m:e><m:sub><m:r><m:t>1</m:t></m:r></m:sub></m:sSub><m:r><m:t>+</m:t></m:r><m:sSub><m:e><m:r><m:t>b</m:t></m:r></m:e><m:sub><m:r><m:t>1</m:t></m:r></m:sub></m:sSub></m:e></m:d></m:den>
                </m:f>
                <m:r><m:t>,</m:t></m:r><m:r><m:t> </m:t></m:r>
                <m:r><m:t>σ</m:t></m:r><m:r><m:t>=</m:t></m:r>
                <m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:e><m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup><m:r><m:t>+</m:t></m:r><m:sSup><m:e><m:r><m:t>y</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:e></m:rad>
              </m:oMath></a14:m>
            </a:p>
            <a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1400"><a:solidFill><a:srgbClr val="475569"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>Rendered natively via HTML5 MathML — zero JS runtime.</a:t></a:r></a:p>
          </p:txBody>
        </p:sp>
      </mc:Choice>
      <mc:Fallback>
        <p:sp>
          <p:nvSpPr><p:cNvPr id="30" name="MathBox"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="680000" y="3560000"/><a:ext cx="6800000" cy="2400000"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="F8FAFC"/></a:solidFill></p:spPr>
          <p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1800"/><a:t>[Equation fallback]</a:t></a:r></a:p></p:txBody>
        </p:sp>
      </mc:Fallback>
    </mc:AlternateContent>""")

    # Output badge (rightArrow)
    _append_xml(st, f"""
    <p:sp xmlns:p="{NS['p']}" xmlns:a="{NS['a']}">
      <p:nvSpPr><p:cNvPr id="31" name="OutputArrow"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="8050000" y="3620000"/><a:ext cx="3450000" cy="2200000"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="ECFDF5"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="047857"/></a:solidFill></a:ln></p:spPr>
      <p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="2000" b="1"><a:solidFill><a:srgbClr val="065F46"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>3. PNG Output</a:t></a:r></a:p><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1500"><a:solidFill><a:srgbClr val="065F46"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>Single-launch CDP</a:t></a:r></a:p></p:txBody>
    </p:sp>""")

    pkg.mark_dirty(s1_path)
    pkg.save(OUT_DIR / "03_flowchart_omml_math.pptx")


# --- Benchmark 4: Embedded OOXML 4-Chart Dashboard ---

def build_04() -> None:
    pkg = create_blank_package("16:9")
    _setup_mismatched_sldnum_master_layout(pkg, title_text="04. Native OOXML 4-Chart Dashboard")
    s1_path = "ppt/slides/slide1.xml"
    st = pkg.get_xml(s1_path).find("p:cSld/p:spTree", NS)
    assert st is not None

    pie_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="{C_NS}" xmlns:a="{NS['a']}">
  <c:chart>
    <c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Cloud Cost Share (Pie)</a:t></a:r></a:p></c:rich></c:tx></c:title>
    <c:plotArea>
      <c:pieChart>
        <c:varyColors val="1"/>
        <c:ser>
          <c:idx val="0"/><c:order val="0"/>
          <c:tx><c:strRef><c:strCache><c:pt idx="0"><c:v>Share</c:v></c:pt></c:strCache></c:strRef></c:tx>
          <c:dPt><c:idx val="0"/><c:spPr><a:solidFill><a:srgbClr val="FF636F"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr></c:dPt>
          <c:dPt><c:idx val="1"/><c:spPr><a:solidFill><a:srgbClr val="F4C95D"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr></c:dPt>
          <c:dPt><c:idx val="2"/><c:spPr><a:solidFill><a:srgbClr val="2E9E5B"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr></c:dPt>
          <c:dPt><c:idx val="3"/><c:spPr><a:solidFill><a:srgbClr val="6C8EBF"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr></c:dPt>
          <c:cat><c:strRef><c:strCache><c:pt idx="0"><c:v>Compute</c:v></c:pt><c:pt idx="1"><c:v>Storage</c:v></c:pt><c:pt idx="2"><c:v>Network</c:v></c:pt><c:pt idx="3"><c:v>Other</c:v></c:pt></c:strCache></c:strRef></c:cat>
          <c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>34</c:v></c:pt><c:pt idx="1"><c:v>18</c:v></c:pt><c:pt idx="2"><c:v>31</c:v></c:pt><c:pt idx="3"><c:v>17</c:v></c:pt></c:numCache></c:numRef></c:val>
        </c:ser>
        <c:dLbls><c:showPercent val="1"/></c:dLbls>
      </c:pieChart>
    </c:plotArea>
    <c:legend><c:legendPos val="r"/></c:legend>
  </c:chart>
  <c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:ln></c:spPr>
</c:chartSpace>"""

    bar_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="{C_NS}" xmlns:a="{NS['a']}">
  <c:chart>
    <c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Throughput Comparison (Clustered Bar)</a:t></a:r></a:p></c:rich></c:tx></c:title>
    <c:plotArea>
      <c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>
        <c:ser><c:idx val="0"/><c:tx><c:strRef><c:strCache><c:pt idx="0"><c:v>Baseline</c:v></c:pt></c:strCache></c:strRef></c:tx>
          <c:spPr><a:solidFill><a:srgbClr val="94A3B8"/></a:solidFill></c:spPr>
          <c:cat><c:strRef><c:strCache><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt><c:pt idx="2"><c:v>Q3</c:v></c:pt><c:pt idx="3"><c:v>Q4</c:v></c:pt></c:strCache></c:strRef></c:cat>
          <c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>42</c:v></c:pt><c:pt idx="1"><c:v>55</c:v></c:pt><c:pt idx="2"><c:v>61</c:v></c:pt><c:pt idx="3"><c:v>73</c:v></c:pt></c:numCache></c:numRef></c:val>
        </c:ser>
        <c:ser><c:idx val="1"/><c:tx><c:strRef><c:strCache><c:pt idx="0"><c:v>New CLI</c:v></c:pt></c:strCache></c:strRef></c:tx>
          <c:spPr><a:solidFill><a:srgbClr val="2563EB"/></a:solidFill></c:spPr>
          <c:cat><c:strRef><c:strCache><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt><c:pt idx="2"><c:v>Q3</c:v></c:pt><c:pt idx="3"><c:v>Q4</c:v></c:pt></c:strCache></c:strRef></c:cat>
          <c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>88</c:v></c:pt><c:pt idx="1"><c:v>112</c:v></c:pt><c:pt idx="2"><c:v>136</c:v></c:pt><c:pt idx="3"><c:v>158</c:v></c:pt></c:numCache></c:numRef></c:val>
        </c:ser>
      </c:barChart>
    </c:plotArea>
    <c:legend><c:legendPos val="b"/></c:legend>
  </c:chart>
  <c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:ln></c:spPr>
</c:chartSpace>"""

    line_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="{C_NS}" xmlns:a="{NS['a']}">
  <c:chart>
    <c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Accuracy Trend (Line)</a:t></a:r></a:p></c:rich></c:tx></c:title>
    <c:plotArea>
      <c:lineChart>
        <c:ser><c:idx val="0"/><c:tx><c:strRef><c:strCache><c:pt idx="0"><c:v>Model A</c:v></c:pt></c:strCache></c:strRef></c:tx>
          <c:spPr><a:ln w="25400"><a:solidFill><a:srgbClr val="0F766E"/></a:solidFill></a:ln></c:spPr>
          <c:cat><c:strRef><c:strCache><c:pt idx="0"><c:v>v1</c:v></c:pt><c:pt idx="1"><c:v>v2</c:v></c:pt><c:pt idx="2"><c:v>v3</c:v></c:pt><c:pt idx="3"><c:v>v4</c:v></c:pt><c:pt idx="4"><c:v>v5</c:v></c:pt></c:strCache></c:strRef></c:cat>
          <c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>74</c:v></c:pt><c:pt idx="1"><c:v>81</c:v></c:pt><c:pt idx="2"><c:v>88</c:v></c:pt><c:pt idx="3"><c:v>92</c:v></c:pt><c:pt idx="4"><c:v>96</c:v></c:pt></c:numCache></c:numRef></c:val>
        </c:ser>
        <c:ser><c:idx val="1"/><c:tx><c:strRef><c:strCache><c:pt idx="0"><c:v>Model B</c:v></c:pt></c:strCache></c:strRef></c:tx>
          <c:spPr><a:ln w="25400"><a:solidFill><a:srgbClr val="E11D48"/></a:solidFill></a:ln></c:spPr>
          <c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>65</c:v></c:pt><c:pt idx="1"><c:v>70</c:v></c:pt><c:pt idx="2"><c:v>72</c:v></c:pt><c:pt idx="3"><c:v>79</c:v></c:pt><c:pt idx="4"><c:v>83</c:v></c:pt></c:numCache></c:numRef></c:val>
        </c:ser>
      </c:lineChart>
    </c:plotArea>
    <c:legend><c:legendPos val="b"/></c:legend>
  </c:chart>
  <c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:ln></c:spPr>
</c:chartSpace>"""

    scatter_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="{C_NS}" xmlns:a="{NS['a']}">
  <c:chart>
    <c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Latency vs. Load (Scatter)</a:t></a:r></a:p></c:rich></c:tx></c:title>
    <c:plotArea>
      <c:scatterChart>
        <c:ser><c:idx val="0"/><c:tx><c:strRef><c:strCache><c:pt idx="0"><c:v>Tier A</c:v></c:pt></c:strCache></c:strRef></c:tx>
          <c:spPr><a:solidFill><a:srgbClr val="7C3AED"/></a:solidFill></c:spPr>
          <c:xVal><c:numRef><c:numCache><c:pt idx="0"><c:v>1.2</c:v></c:pt><c:pt idx="1"><c:v>2.4</c:v></c:pt><c:pt idx="2"><c:v>3.1</c:v></c:pt><c:pt idx="3"><c:v>4.8</c:v></c:pt><c:pt idx="4"><c:v>5.5</c:v></c:pt></c:numCache></c:numRef></c:xVal>
          <c:yVal><c:numRef><c:numCache><c:pt idx="0"><c:v>2.1</c:v></c:pt><c:pt idx="1"><c:v>4.0</c:v></c:pt><c:pt idx="2"><c:v>4.8</c:v></c:pt><c:pt idx="3"><c:v>6.9</c:v></c:pt><c:pt idx="4"><c:v>8.2</c:v></c:pt></c:numCache></c:numRef></c:yVal>
        </c:ser>
        <c:ser><c:idx val="1"/><c:tx><c:strRef><c:strCache><c:pt idx="0"><c:v>Tier B</c:v></c:pt></c:strCache></c:strRef></c:tx>
          <c:spPr><a:solidFill><a:srgbClr val="EA580C"/></a:solidFill></c:spPr>
          <c:xVal><c:numRef><c:numCache><c:pt idx="0"><c:v>1.5</c:v></c:pt><c:pt idx="1"><c:v>2.8</c:v></c:pt><c:pt idx="2"><c:v>4.2</c:v></c:pt><c:pt idx="3"><c:v>5.0</c:v></c:pt><c:pt idx="4"><c:v>6.1</c:v></c:pt></c:numCache></c:numRef></c:xVal>
          <c:yVal><c:numRef><c:numCache><c:pt idx="0"><c:v>7.5</c:v></c:pt><c:pt idx="1"><c:v>6.2</c:v></c:pt><c:pt idx="2"><c:v>5.1</c:v></c:pt><c:pt idx="3"><c:v>3.9</c:v></c:pt><c:pt idx="4"><c:v>2.4</c:v></c:pt></c:numCache></c:numRef></c:yVal>
        </c:ser>
      </c:scatterChart>
    </c:plotArea>
    <c:legend><c:legendPos val="b"/></c:legend>
  </c:chart>
  <c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:ln></c:spPr>
</c:chartSpace>"""

    placements = [
        (1, "PieChart", pie_xml, 550000, 1080000, 5400000, 2500000),
        (2, "BarChart", bar_xml, 6240000, 1080000, 5400000, 2500000),
        (3, "LineChart", line_xml, 550000, 3820000, 5400000, 2450000),
        (4, "ScatterChart", scatter_xml, 6240000, 3820000, 5400000, 2450000),
    ]
    for idx, cname, cxml, cx, cy, cw, ch in placements:
        rid = _add_chart_part(pkg, s1_path, idx, cxml)
        _append_xml(st, _chart_frame_xml(10 + idx, cname, rid, cx, cy, cw, ch))

    pkg.mark_dirty(s1_path)
    pkg.save(OUT_DIR / "04_embedded_charts_dashboard.pptx")


# --- Benchmark 5: Dark clrMapOvr + Scaled grpSp + custGeom + Preset-Clipped Images + buAutoNum ---

def build_05() -> None:
    pkg = create_blank_package("16:9")
    _setup_mismatched_sldnum_master_layout(pkg, title_text="05. Dark clrMapOvr, Groups, custGeom & Preset Clips")
    # Apply dark-mode color map override on layout2!
    l2 = pkg.get_xml("ppt/slideLayouts/slideLayout2.xml")
    cm = l2.find("p:clrMapOvr", NS)
    if cm is not None:
        cm.clear()
        etree.SubElement(
            cm, f"{A_NS}overrideClrMapping",
            {
                "bg1": "dk1", "tx1": "lt1", "bg2": "dk2", "tx2": "lt2",
                "accent1": "accent1", "accent2": "accent2", "accent3": "accent3",
                "accent4": "accent4", "accent5": "accent5", "accent6": "accent6",
                "hlink": "accent4", "folHlink": "accent6",
            },
        )
    pkg.mark_dirty("ppt/slideLayouts/slideLayout2.xml")

    s1_path = "ppt/slides/slide1.xml"
    s1 = pkg.get_xml(s1_path)
    # Dark slide background gradient
    c_sld = s1.find("p:cSld", NS)
    assert c_sld is not None
    bg = etree.fromstring(f"""
    <p:bg xmlns:p="{NS['p']}" xmlns:a="{NS['a']}">
      <p:bgPr>
        <a:gradFill><a:gsLst>
          <a:gs pos="0"><a:srgbClr val="0F172A"/></a:gs>
          <a:gs pos="100000"><a:srgbClr val="1E293B"/></a:gs>
        </a:gsLst><a:lin ang="2700000"/></a:gradFill>
      </p:bgPr>
    </p:bg>""")
    c_sld.insert(0, bg)
    st = c_sld.find("p:spTree", NS)
    assert st is not None

    # Update title color cleanly via schemeClr tx1 (now lt1 = white via layout clrMapOvr!)
    tex_rid = _add_image_bytes(pkg, s1_path, _make_gradient_pattern_png(), "tex")

    # Star5-clipped image & Hexagon-clipped image
    for pid, preset, px, py in ((10, "star5", 720000, 1280000), (11, "hexagon", 3420000, 1280000)):
        _append_xml(st, f"""
        <p:pic xmlns:p="{NS['p']}" xmlns:a="{NS['a']}" xmlns:r="{NS['r']}">
          <p:nvPicPr><p:cNvPr id="{pid}" name="Clip_{preset}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
          <p:blipFill><a:blip r:embed="{tex_rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
          <p:spPr><a:xfrm><a:off x="{px}" y="{py}"/><a:ext cx="2350000" cy="2350000"/></a:xfrm><a:prstGeom prst="{preset}"><a:avLst/></a:prstGeom></p:spPr>
        </p:pic>""")

    # Custom geometry shield badge (<a:custGeom>)
    _append_xml(st, f"""
    <p:sp xmlns:p="{NS['p']}" xmlns:a="{NS['a']}">
      <p:nvSpPr><p:cNvPr id="15" name="ShieldCustGeom"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr>
        <a:xfrm><a:off x="6250000" y="1320000"/><a:ext cx="2200000" cy="2300000"/></a:xfrm>
        <a:custGeom>
          <a:pathLst><a:path w="100" h="100">
            <a:moveTo><a:pt x="50" y="0"/></a:moveTo>
            <a:lnTo><a:pt x="95" y="18"/></a:lnTo>
            <a:lnTo><a:pt x="86" y="68"/></a:lnTo>
            <a:lnTo><a:pt x="50" y="100"/></a:lnTo>
            <a:lnTo><a:pt x="14" y="68"/></a:lnTo>
            <a:lnTo><a:pt x="5" y="18"/></a:lnTo>
            <a:close/>
          </a:path></a:pathLst>
        </a:custGeom>
        <a:solidFill><a:srgbClr val="0EA5E9"/></a:solidFill>
        <a:ln w="25400"><a:solidFill><a:srgbClr val="E0F2FE"/></a:solidFill></a:ln>
      </p:spPr>
      <p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="2000" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>custGeom</a:t></a:r></a:p><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1500"><a:solidFill><a:srgbClr val="E0F2FE"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>Shield</a:t></a:r></a:p></p:txBody>
    </p:sp>""")

    # Scaled group (<p:grpSp>) with chExt != ext (1.25x scale!)
    _append_xml(st, f"""
    <p:grpSp xmlns:p="{NS['p']}" xmlns:a="{NS['a']}">
      <p:nvGrpSpPr><p:cNvPr id="20" name="ScaledGroup"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="8900000" y="1420000"/><a:ext cx="2650000" cy="2100000"/><a:chOff x="0" y="0"/><a:chExt cx="2000000" cy="1600000"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="21" name="GrpBg"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="1600000"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="334155"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="38BDF8"/></a:solidFill></a:ln></p:spPr>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="22" name="GrpDot"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="220000" y="220000"/><a:ext cx="460000" cy="460000"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="F59E0B"/></a:solidFill></p:spPr>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="23" name="GrpLbl"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="160000" y="780000"/><a:ext cx="1680000" cy="680000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1600" b="1"><a:solidFill><a:srgbClr val="F8FAFC"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>Scaled grpSp</a:t></a:r></a:p><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1200"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>1.32x child xfrm</a:t></a:r></a:p></p:txBody>
      </p:sp>
    </p:grpSp>""")

    # Nested buAutoNum list panel (verifies counter reset when level returns to 0!)
    _append_xml(st, f"""
    <p:sp xmlns:p="{NS['p']}" xmlns:a="{NS['a']}" xmlns:r="{NS['r']}">
      <p:nvSpPr><p:cNvPr id="30" name="AutoNumPanel"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="720000" y="4050000"/><a:ext cx="10830000" cy="2150000"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 6000"/></a:avLst></a:prstGeom><a:solidFill><a:srgbClr val="1E293B"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="475569"/></a:solidFill></a:ln></p:spPr>
      <p:txBody>
        <a:bodyPr anchor="ctr" lIns="274320" rIns="274320"/>
        <a:lstStyle/>
        <a:p><a:pPr lvl="0" algn="l"><a:buAutoNum type="arabicPeriod"/><a:spcAft><a:spcPts val="400"/></a:spcAft></a:pPr><a:r><a:rPr lang="en-US" sz="1800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>Layout clrMapOvr swaps bg1/tx1 cleanly without editing slide XML</a:t></a:r></a:p>
        <a:p><a:pPr lvl="1" marL="360000" algn="l"><a:buAutoNum type="alphaLcPeriod"/><a:spcAft><a:spcPts val="300"/></a:spcAft></a:pPr><a:r><a:rPr lang="en-US" sz="1600"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>Nested counter a. starts cleanly</a:t></a:r></a:p>
        <a:p><a:pPr lvl="1" marL="360000" algn="l"><a:buAutoNum type="alphaLcPeriod"/><a:spcAft><a:spcPts val="300"/></a:spcAft></a:pPr><a:r><a:rPr lang="en-US" sz="1600"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>Nested counter b. increments cleanly</a:t></a:r></a:p>
        <a:p><a:pPr lvl="0" algn="l"><a:buAutoNum type="arabicPeriod"/></a:pPr><a:r><a:rPr lang="en-US" sz="1800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>Parent item 2. resets nested sub-list counters — </a:t></a:r><a:r><a:rPr lang="en-US" sz="1800"><a:hlinkClick r:id="rId1"/><a:latin typeface="Arial"/></a:rPr><a:t>hyperlink styling</a:t></a:r></a:p>
      </p:txBody>
    </p:sp>""")

    pkg.mark_dirty(s1_path)
    pkg.save(OUT_DIR / "05_dark_theme_groups_clips.pptx")


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    for fn in (build_01, build_02, build_03, build_04, build_05):
        fn()
        print(f"Generated {fn.__name__}")
    for p in sorted(OUT_DIR.glob("*.pptx")):
        print(f"  {p.name}: {p.stat().st_size:,} bytes")


if __name__ == "__main__":
    main()

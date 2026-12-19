"""Unit tests for OOXML placeholder inheritance, color transforms, and table styles."""

from lxml import etree

from pptx_cli.package import NS
from pptx_cli.render.colors import Color, ThemeColors
from pptx_cli.render.inheritance import (
    find_placeholder,
    resolve_body_props,
    resolve_para_props,
    resolve_run_props,
    resolve_xfrm,
)
from pptx_cli.render.table_styles import TableStyleCatalog


def test_sldnum_mismatched_idx_inherits_master_algn_and_layout_size():
    master = etree.fromstring("""
    <p:sldMaster xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <p:cSld><p:spTree>
        <p:sp>
          <p:nvSpPr><p:cNvPr id="6" name="SldNum"/><p:cNvSpPr/><p:nvPr><p:ph type="sldNum" idx="4"/></p:nvPr></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="8610600" y="6356350"/><a:ext cx="2743200" cy="365125"/></a:xfrm></p:spPr>
          <p:txBody>
            <a:bodyPr anchor="ctr"/>
            <a:lstStyle><a:lvl1pPr algn="r"><a:defRPr sz="1200"/></a:lvl1pPr></a:lstStyle>
            <a:p><a:fld type="slidenum"><a:t>‹#›</a:t></a:fld></a:p>
          </p:txBody>
        </p:sp>
      </p:spTree></p:cSld>
    </p:sldMaster>""")

    layout = etree.fromstring("""
    <p:sldLayout xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <p:cSld><p:spTree>
        <p:sp>
          <p:nvSpPr><p:cNvPr id="6" name="SldNum"/><p:cNvSpPr/><p:nvPr><p:ph type="sldNum" idx="12"/></p:nvPr></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="9448800" y="6492875"/><a:ext cx="2743200" cy="365125"/></a:xfrm></p:spPr>
          <p:txBody>
            <a:bodyPr/>
            <a:lstStyle><a:lvl1pPr><a:defRPr sz="2400"><a:latin typeface="Arial"/></a:defRPr></a:lvl1pPr></a:lstStyle>
            <a:p><a:fld type="slidenum"><a:t>‹#›</a:t></a:fld></a:p>
          </p:txBody>
        </p:sp>
      </p:spTree></p:cSld>
    </p:sldLayout>""")

    slide_sp = etree.fromstring("""
    <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <p:nvSpPr><p:cNvPr id="4" name="SldNum"/><p:cNvSpPr/><p:nvPr><p:ph type="sldNum" idx="12"/></p:nvPr></p:nvSpPr>
      <p:spPr/>
      <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:fld type="slidenum"><a:t>3</a:t></a:fld></a:p></p:txBody>
    </p:sp>""")

    layout_ph = find_placeholder(layout, "sldNum", "12", prefer_type=False)
    master_ph = find_placeholder(master, "sldNum", "12", prefer_type=True)
    assert layout_ph is not None
    assert master_ph is not None

    xf = resolve_xfrm(slide_sp, layout_ph, master_ph)
    assert xf is not None and xf.x == 9_448_800 and xf.y == 6_492_875

    bp = resolve_body_props(slide_sp, layout_ph, master_ph)
    assert bp.anchor == "ctr"

    theme = ThemeColors()
    pp = resolve_para_props(None, slide_sp.find("p:txBody", NS), layout_ph, master_ph, master, None, "sldNum", theme)
    assert pp.algn == "r"

    rp = resolve_run_props(None, None, slide_sp, slide_sp.find("p:txBody", NS), layout_ph, master_ph, master, None, "sldNum", theme)
    assert rp.sz_pt == 24.0
    assert rp.latin_font == "Arial"


def test_color_transforms():
    theme = ThemeColors()
    tint_el = etree.fromstring(
        '<a:schemeClr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" val="tx1">'
        '  <a:tint val="50000"/>'
        '</a:schemeClr>'
    )
    c = theme.resolve_element(tint_el)
    assert c is not None
    assert 125 <= c.r <= 130 and c.r == c.g == c.b

    alpha_el = etree.fromstring(
        '<a:srgbClr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" val="FF0000">'
        '  <a:alpha val="40000"/>'
        '</a:srgbClr>'
    )
    ca = theme.resolve_element(alpha_el)
    assert ca == Color(255, 0, 0, 0.4)


def test_builtin_table_grid_style():
    cat = TableStyleCatalog(None)
    theme = ThemeColors()
    cs = cat.resolve_cell(
        "{5940675A-B579-460E-94D1-54222C63F5DA}", None, None, theme,
        row_idx=0, col_idx=0, num_rows=3, num_cols=4,
    )
    assert not cs.left.is_none and not cs.right.is_none and not cs.top.is_none and not cs.bottom.is_none
    assert cs.left.width_emu == 12_700
    assert cs.left.color == Color(0, 0, 0, 1.0)


def test_table_without_style_id_does_not_inherit_tblstyles_def():
    ts_root = etree.fromstring(
        '<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>'
    )
    tbl_pr = etree.fromstring(
        '<a:tblPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'firstRow="1" bandRow="1"/>'
    )
    cat = TableStyleCatalog(ts_root)
    theme = ThemeColors()
    cs = cat.resolve_cell(
        None, tbl_pr, None, theme,
        row_idx=0, col_idx=0, num_rows=3, num_cols=4,
    )
    assert cs.default_color is None
    assert cs.fill is None

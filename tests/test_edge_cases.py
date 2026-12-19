"""Regression tests for OOXML inheritance, OMML math, charts, CDP buffering, and edge cases."""

import json

from lxml import etree

from pptx_cli.package import NS
from pptx_cli.render.browser import _CdpSession
from pptx_cli.render.charts import render_chart_svg
from pptx_cli.render.colors import Color, ThemeColors
from pptx_cli.render.geometry import evaluate_geometry
from pptx_cli.render.inheritance import resolve_run_props
from pptx_cli.render.omml import omml_to_html
from pptx_cli.render.table_styles import TableStyleCatalog


def test_fontref_beats_default_text_style():
    pres = etree.fromstring("""
    <p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                    xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <p:defaultTextStyle>
        <a:lvl1pPr><a:defRPr sz="1800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:defRPr></a:lvl1pPr>
      </p:defaultTextStyle>
    </p:presentation>""")
    sp = etree.fromstring("""
    <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <p:style><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>
      <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr/><a:t>White</a:t></a:r></a:p></p:txBody>
    </p:sp>""")
    theme = ThemeColors()
    rp = resolve_run_props(
        sp.find(".//a:rPr", NS), None, sp, sp.find("p:txBody", NS),
        None, None, None, pres, None, theme,
    )
    assert rp.color == Color(255, 255, 255, 1.0)


def test_other_style_applies_to_non_placeholder_shape():
    master = etree.fromstring("""
    <p:sldMaster xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <p:txStyles>
        <p:otherStyle>
          <a:lvl1pPr><a:defRPr sz="2200" b="1"/></a:lvl1pPr>
        </p:otherStyle>
      </p:txStyles>
    </p:sldMaster>""")
    sp = etree.fromstring("""
    <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr/><a:t>Hi</a:t></a:r></a:p></p:txBody>
    </p:sp>""")
    rp = resolve_run_props(
        None, None, sp, sp.find("p:txBody", NS),
        None, None, master, None, None, ThemeColors(),
    )
    assert rp.sz_pt == 22.0 and rp.bold is True


def test_layout_clr_map_override():
    theme_xml = etree.fromstring("""
    <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <a:themeElements><a:clrScheme name="T">
        <a:dk1><a:srgbClr val="111111"/></a:dk1>
        <a:lt1><a:srgbClr val="EEEEEE"/></a:lt1>
        <a:accent1><a:srgbClr val="FF0000"/></a:accent1>
      </a:clrScheme></a:themeElements>
    </a:theme>""")
    layout_ovr = etree.fromstring("""
    <p:clrMapOvr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <a:overrideClrMapping bg1="dk1" tx1="lt1"/>
    </p:clrMapOvr>""")
    theme = ThemeColors.from_xml(theme_xml, None, layout_ovr, None)
    assert theme.resolve_scheme_hex("bg1") == "111111"
    assert theme.resolve_scheme_hex("tx1") == "EEEEEE"


def test_rpr_nofill_hlink_highlight_and_outline():
    theme = ThemeColors()
    nf = etree.fromstring(
        '<a:rPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:noFill/></a:rPr>'
    )
    assert resolve_run_props(nf, None, None, None, None, None, None, None, None, theme).color.a == 0.0

    hl = etree.fromstring(
        '<a:rPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        '  <a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/>'
        '  <a:highlight><a:srgbClr val="FFFF00"/></a:highlight>'
        '  <a:ln w="12700"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln>'
        '</a:rPr>'
    )
    rp = resolve_run_props(hl, None, None, None, None, None, None, None, None, theme)
    assert rp.underline == "sng"
    assert rp.color.to_hex() == "#0563c1"
    assert rp.highlight == Color(255, 255, 0, 1.0)
    assert rp.outline_color == Color(0, 0, 255, 1.0)
    assert abs(rp.outline_pt - 1.0) < 1e-4


def test_custom_table_style_fillref_and_lnref():
    theme_xml = etree.fromstring("""
    <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <a:themeElements><a:fmtScheme>
        <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
        <a:lnStyleLst><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      </a:fmtScheme></a:themeElements>
    </a:theme>""")
    ts_xml = etree.fromstring("""
    <a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <a:tblStyle styleId="{11111111-1111-1111-1111-111111111111}">
        <a:wholeTbl>
          <a:tcStyle>
            <a:fillRef idx="1"><a:srgbClr val="AABBCC"/></a:fillRef>
            <a:tcBdr><a:left><a:lnRef idx="1"><a:srgbClr val="112233"/></a:lnRef></a:left></a:tcBdr>
          </a:tcStyle>
        </a:wholeTbl>
      </a:tblStyle>
    </a:tblStyleLst>""")
    cat = TableStyleCatalog(ts_xml, theme_root=theme_xml)
    cs = cat.resolve_cell(
        "{11111111-1111-1111-1111-111111111111}", None, None, ThemeColors(),
        row_idx=0, col_idx=0, num_rows=2, num_cols=2,
    )
    assert cs.fill == Color(0xAA, 0xBB, 0xCC, 1.0)
    assert cs.left.color == Color(0x11, 0x22, 0x33, 1.0)
    assert cs.left.width_emu == 19_050


def test_omml_to_mathml():
    # Include <a14:m> wrapper (same local name 'm' as matrix <m:m>!)
    omml = etree.fromstring("""
    <a14:m xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"
           xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
           xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <m:oMath>
        <m:f>
          <m:num><m:sSub><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sub><m:r><m:t>i</m:t></m:r></m:sub></m:sSub></m:num>
          <m:den><m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:e><m:r><m:t>2</m:t></m:r></m:e></m:rad></m:den>
        </m:f>
      </m:oMath>
    </a14:m>""")
    out = omml_to_html(omml, default_sz_pt=20.0, color_css="#000000")
    assert "<math" in out and "<mfrac>" in out and "<msub>" in out and "<msqrt>" in out
    assert "<mtable>" not in out


def test_charts_bar_pie_line_scatter():
    theme = ThemeColors()
    pie = etree.fromstring("""
    <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
                  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>Pie</a:t></a:r></a:p></c:rich></c:tx></c:title>
      <c:plotArea><c:pieChart><c:ser>
        <c:dPt><c:idx val="0"/><c:spPr><a:solidFill><a:srgbClr val="FF636F"/></a:solidFill></c:spPr></c:dPt>
        <c:cat><c:strRef><c:strCache><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt></c:strCache></c:strRef></c:cat>
        <c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>30</c:v></c:pt><c:pt idx="1"><c:v>70</c:v></c:pt></c:numCache></c:numRef></c:val>
      </c:ser></c:pieChart></c:plotArea><c:legend><c:legendPos val="b"/></c:legend></c:chart>
    </c:chartSpace>""")
    pie_svg = render_chart_svg(pie, theme, 400, 300)
    assert "#ff636f" in pie_svg and "<path d=" in pie_svg and "Pie" in pie_svg

    bar = etree.fromstring("""
    <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
      <c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser>
        <c:cat><c:strRef><c:strCache><c:pt idx="0"><c:v>X</c:v></c:pt><c:pt idx="1"><c:v>Y</c:v></c:pt></c:strCache></c:strRef></c:cat>
        <c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>25</c:v></c:pt></c:numCache></c:numRef></c:val>
      </c:ser></c:barChart></c:plotArea></c:chart>
    </c:chartSpace>""")
    assert "<rect " in render_chart_svg(bar, theme, 400, 300)

    line = etree.fromstring("""
    <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
      <c:chart><c:plotArea><c:lineChart><c:ser>
        <c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>4</c:v></c:pt></c:numCache></c:numRef></c:val>
      </c:ser></c:lineChart></c:plotArea></c:chart>
    </c:chartSpace>""")
    assert "<polyline " in render_chart_svg(line, theme, 400, 300)

    scat = etree.fromstring("""
    <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
      <c:chart><c:plotArea><c:scatterChart><c:ser>
        <c:xVal><c:numRef><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>5</c:v></c:pt></c:numCache></c:numRef></c:xVal>
        <c:yVal><c:numRef><c:numCache><c:pt idx="0"><c:v>2</c:v></c:pt><c:pt idx="1"><c:v>8</c:v></c:pt></c:numCache></c:numRef></c:yVal>
      </c:ser></c:scatterChart></c:plotArea></c:chart>
    </c:chartSpace>""")
    assert "<circle " in render_chart_svg(scat, theme, 400, 300)


def test_degenerate_one_axis_arc():
    cust = etree.fromstring(
        '<a:custGeom xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        '  <a:pathLst><a:path w="100" h="100">'
        '    <a:moveTo><a:pt x="0" y="0"/></a:moveTo>'
        '    <a:arcTo wR="50" hR="0" stAng="0" swAng="10800000"/>'
        '  </a:path></a:pathLst>'
        '</a:custGeom>'
    )
    geom = evaluate_geometry(None, cust, 100.0, 100.0)
    assert "L" in geom.paths[0].d


def test_cdp_session_buffers_early_events():
    class _FakeWs:
        def __init__(self):
            self.queue = [
                json.dumps({"method": "Page.loadEventFired", "params": {"timestamp": 1.0}}),
                json.dumps({"id": 1, "result": {"frameId": "f1"}}),
            ]
        def send_text(self, _t):
            pass
        def recv_text(self):
            return self.queue.pop(0)
        def close(self):
            pass

    sess = _CdpSession.__new__(_CdpSession)
    sess._ws = _FakeWs()
    sess._next_id = 0
    sess._events = []
    res = sess.call("Page.navigate", {"url": "about:blank"})
    assert res["frameId"] == "f1"
    ev = sess.wait_event("Page.loadEventFired", timeout=1.0)
    assert ev["timestamp"] == 1.0

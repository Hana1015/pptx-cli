"""Unit tests for ECMA-376 DrawingML formula & geometry evaluation."""

from lxml import etree

from pptx_cli.package import A_NS
from pptx_cli.render.geometry import (
    available_presets,
    build_arrow_marker,
    eval_formula,
    evaluate_geometry,
)


def _prst(name: str, av: dict[str, int] | None = None) -> etree._Element:
    el = etree.Element(f"{A_NS}prstGeom", {"prst": name})
    av_lst = etree.SubElement(el, f"{A_NS}avLst")
    if av:
        for k, v in av.items():
            etree.SubElement(av_lst, f"{A_NS}gd", {"name": k, "fmla": f"val {v}"})
    return el


def test_all_187_presets_loaded():
    presets = available_presets()
    assert len(presets) == 187
    for must in ("rect", "roundRect", "ellipse", "leftBracket", "rightBracket", "straightConnector1"):
        assert must in presets


def test_formula_ops():
    env = {"w": 200.0, "h": 100.0, "ss": 100.0}
    assert eval_formula("val 42", env) == 42.0
    assert eval_formula("*/ w 1 4", env) == 50.0
    assert eval_formula("+- w h 50", env) == 250.0
    assert eval_formula("+/ w h 2", env) == 150.0
    assert eval_formula("?: 1 10 20", env) == 10.0
    assert eval_formula("?: 0 10 20", env) == 20.0
    assert eval_formula("abs -7", env) == 7.0
    assert eval_formula("max 3 9", env) == 9.0
    assert eval_formula("min 3 9", env) == 3.0
    assert eval_formula("pin 10 5 20", env) == 10.0
    assert eval_formula("pin 10 25 20", env) == 20.0
    assert eval_formula("pin 10 15 20", env) == 15.0
    assert eval_formula("sqrt 81", env) == 9.0
    assert eval_formula("mod 3 4 0", env) == 5.0
    assert abs(eval_formula("cos 100 5400000", env)) < 1e-6
    assert abs(eval_formula("sin 100 5400000", env) - 100.0) < 1e-6
    assert abs(eval_formula("at2 0 10", env) - 5400000.0) < 1e-3
    assert abs(eval_formula("cat2 10 3 4", env) - 6.0) < 1e-6
    assert abs(eval_formula("sat2 10 3 4", env) - 8.0) < 1e-6
    assert abs(eval_formula("tan 100 2700000", env) - 100.0) < 1e-5


def test_left_bracket_is_open_stroke_path():
    geom = evaluate_geometry(_prst("leftBracket"), None, 35.0, 246.0)
    assert len(geom.paths) == 2
    fill_path, stroke_path = geom.paths[0], geom.paths[1]
    assert fill_path.stroke is False
    assert fill_path.d.endswith("Z")
    assert stroke_path.fill_mode == "none"
    assert stroke_path.stroke is True
    assert not stroke_path.d.endswith("Z"), "leftBracket stroke must remain open (no closing edge)"
    assert "A" in stroke_path.d


def test_right_bracket_and_round_rect():
    rb = evaluate_geometry(_prst("rightBracket"), None, 35.0, 246.0)
    assert len(rb.paths) == 2
    assert rb.paths[1].fill_mode == "none"
    assert not rb.paths[1].d.endswith("Z")

    rr = evaluate_geometry(_prst("roundRect", {"adj": 25000}), None, 200.0, 100.0)
    assert len(rr.paths) == 1
    assert "A" in rr.paths[0].d
    assert rr.paths[0].d.endswith("Z")


def test_zero_width_connector_does_not_fail():
    geom = evaluate_geometry(_prst("straightConnector1"), None, 0.0, 120.0)
    assert len(geom.paths) == 1
    assert geom.paths[0].d == "M0,0 L0,120"


def test_custom_geometry_and_arrowhead():
    cust = etree.fromstring(
        f'<a:custGeom xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        f'  <a:pathLst><a:path w="100" h="100">'
        f'    <a:moveTo><a:pt x="0" y="0"/></a:moveTo>'
        f'    <a:lnTo><a:pt x="100" y="50"/></a:lnTo>'
        f'    <a:lnTo><a:pt x="0" y="100"/></a:lnTo>'
        f'    <a:close/>'
        f'  </a:path></a:pathLst>'
        f'</a:custGeom>'
    )
    geom = evaluate_geometry(None, cust, 200.0, 100.0)
    assert geom.paths[0].d == "M0,0 L200,50 L0,100 Z"

    m = build_arrow_marker("m1", "triangle", "med", "med", "#000000", is_head=False)
    assert m is not None and 'marker id="m1"' in m
    assert build_arrow_marker("m2", "none", "med", "med", "#000000", is_head=False) is None

"""ECMA-376 DrawingML preset & custom geometry formula evaluator -> SVG paths.

Supports all 187 standard preset shapes loaded from the bundled
``presetShapeDefinitions.xml.gz``, all 17 ECMA-376 guide formula operations,
custom ``<a:custGeom>`` shapes, exact elliptical ``arcTo`` conversion,
path-level ``fill``/``stroke`` flags, dash styles, and arrowheads.
"""

from __future__ import annotations

import gzip
import math
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path

from lxml import etree

from pptx_cli.package import local_name

_PRESET_PATH = Path(__file__).resolve().parent.parent / "data" / "presetShapeDefinitions.xml.gz"

_ANGLE_TO_RAD = math.pi / (180.0 * 60_000.0)
_CD_FULL = 21_600_000.0


@dataclass(frozen=True)
class SvgPathSpec:
    d: str
    fill_mode: str = "norm"  # norm | none | lighten | lightenLess | darken | darkenLess
    stroke: bool = True


@dataclass(frozen=True)
class TextRect:
    l: float
    t: float
    r: float
    b: float


@dataclass(frozen=True)
class GeometryResult:
    paths: list[SvgPathSpec]
    text_rect: TextRect


@lru_cache(maxsize=1)
def _load_presets() -> dict[str, etree._Element]:
    with gzip.open(_PRESET_PATH, "rb") as f:
        root = etree.fromstring(f.read())
    return {local_name(el.tag): el for el in root}


def available_presets() -> list[str]:
    return sorted(_load_presets().keys())


def _builtin_vars(w: float, h: float) -> dict[str, float]:
    ss = min(w, h)
    ls = max(w, h)
    v: dict[str, float] = {
        "l": 0.0,
        "t": 0.0,
        "r": w,
        "b": h,
        "w": w,
        "h": h,
        "hc": w / 2.0,
        "vc": h / 2.0,
        "ss": ss,
        "ls": ls,
        "3cd4": 16_200_000.0,
        "3cd8": 8_100_000.0,
        "5cd8": 13_500_000.0,
        "7cd8": 18_900_000.0,
        "cd2": 10_800_000.0,
        "cd4": 5_400_000.0,
        "cd8": 2_700_000.0,
    }
    for d in (2, 3, 4, 5, 6, 8, 10, 12, 16, 32):
        v[f"wd{d}"] = w / d
        v[f"hd{d}"] = h / d
        v[f"ssd{d}"] = ss / d
    return v


def _val(token: str, env: dict[str, float]) -> float:
    if token in env:
        return env[token]
    try:
        return float(token)
    except ValueError:
        return 0.0


def eval_formula(fmla: str, env: dict[str, float]) -> float:
    """Evaluate a single ECMA-376 guide formula expression."""
    parts = fmla.split()
    if not parts:
        return 0.0
    op = parts[0]
    a = lambda i: _val(parts[i], env) if i < len(parts) else 0.0  # noqa: E731

    if op == "val":
        return a(1)
    if op == "*/":
        denom = a(3)
        return (a(1) * a(2) / denom) if denom != 0.0 else 0.0
    if op == "+-":
        return a(1) + a(2) - a(3)
    if op == "+/":
        denom = a(3)
        return ((a(1) + a(2)) / denom) if denom != 0.0 else 0.0
    if op == "?:":
        return a(2) if a(1) > 0.0 else a(3)
    if op == "abs":
        return abs(a(1))
    if op == "at2":
        return math.atan2(a(2), a(1)) / _ANGLE_TO_RAD
    if op == "cat2":
        ang = math.atan2(a(3), a(2))
        return a(1) * math.cos(ang)
    if op == "cos":
        return a(1) * math.cos(a(2) * _ANGLE_TO_RAD)
    if op == "sin":
        return a(1) * math.sin(a(2) * _ANGLE_TO_RAD)
    if op == "tan":
        return a(1) * math.tan(a(2) * _ANGLE_TO_RAD)
    if op == "sat2":
        ang = math.atan2(a(3), a(2))
        return a(1) * math.sin(ang)
    if op == "max":
        return max(a(1), a(2))
    if op == "min":
        return min(a(1), a(2))
    if op == "mod":
        return math.sqrt(a(1) ** 2 + a(2) ** 2 + a(3) ** 2)
    if op == "pin":
        x, y, z = a(1), a(2), a(3)
        return x if y < x else (z if y > z else y)
    if op == "sqrt":
        x = a(1)
        return math.sqrt(x) if x > 0.0 else 0.0
    return 0.0


def _find_child(elem: etree._Element, name: str) -> etree._Element | None:
    for ch in elem:
        if local_name(ch.tag) == name:
            return ch
    return None


def _fmt(v: float) -> str:
    if abs(v) < 1e-6:
        return "0"
    s = f"{v:.3f}".rstrip("0").rstrip(".")
    return "0" if s == "-0" else s


def _arc_point(ex: float, ey: float, rx: float, ry: float, ang_60k: float) -> tuple[float, float]:
    """Convert DrawingML radial angle (60000ths deg) to point on ellipse."""
    rad = ang_60k * _ANGLE_TO_RAD
    # Parametric angle t satisfies tan(t) = (rx/ry) * tan(rad) in same quadrant
    t = math.atan2(rx * math.sin(rad), ry * math.cos(rad))
    return (ex + rx * math.cos(t), ey + ry * math.sin(t))


def _emit_arc(
    cmds: list[str],
    cx: float,
    cy: float,
    rx: float,
    ry: float,
    st_ang: float,
    sw_ang: float,
    sx: float,
    sy: float,
) -> tuple[float, float]:
    """Translate ECMA-376 ``<a:arcTo>`` from current point (cx, cy) into SVG arc command(s)."""
    rx = abs(rx)
    ry = abs(ry)
    if abs(sw_ang) < 1e-6 or (rx < 1e-6 and ry < 1e-6):
        return (cx, cy)
    if rx < 1e-6 or ry < 1e-6:
        # One radius is zero: degenerate ellipse collapses to a straight line segment
        st_rad = st_ang * _ANGLE_TO_RAD
        en_rad = (st_ang + sw_ang) * _ANGLE_TO_RAD
        nx = cx + rx * (math.cos(en_rad) - math.cos(st_rad))
        ny = cy + ry * (math.sin(en_rad) - math.sin(st_rad))
        cmds.append(f"L{_fmt(nx * sx)},{_fmt(ny * sy)}")
        return (nx, ny)

    # Ellipse center relative to starting radial angle
    st_rad = st_ang * _ANGLE_TO_RAD
    t0 = math.atan2(rx * math.sin(st_rad), ry * math.cos(st_rad))
    ex = cx - rx * math.cos(t0)
    ey = cy - ry * math.sin(t0)

    # Split full/near-full circles so SVG arc endpoints are distinct
    remaining = sw_ang
    cur_ang = st_ang
    sweep_flag = 1 if sw_ang >= 0 else 0
    s_rx = rx * sx
    s_ry = ry * sy
    while abs(remaining) > 1e-3:
        chunk = remaining
        if abs(chunk) >= _CD_FULL - 1000.0:
            chunk = 10_800_000.0 if remaining > 0 else -10_800_000.0
        elif abs(chunk) > 10_800_000.0:
            chunk = 10_800_000.0 if remaining > 0 else -10_800_000.0
        nxt_ang = cur_ang + chunk
        nx, ny = _arc_point(ex, ey, rx, ry, nxt_ang)
        large_arc = 1 if abs(chunk) > 10_800_000.0 else 0
        cmds.append(
            f"A{_fmt(s_rx)},{_fmt(s_ry)} 0 {large_arc},{sweep_flag} {_fmt(nx * sx)},{_fmt(ny * sy)}"
        )
        cx, cy = nx, ny
        cur_ang = nxt_ang
        remaining -= chunk
    return (cx, cy)


def evaluate_geometry(
    prst_geom: etree._Element | None,
    cust_geom: etree._Element | None,
    w: float,
    h: float,
) -> GeometryResult:
    """Evaluate a DrawingML ``prstGeom`` or ``custGeom`` into SVG paths + text rect."""
    def_elem: etree._Element | None = None
    override_av: etree._Element | None = None

    if cust_geom is not None:
        def_elem = cust_geom
    elif prst_geom is not None:
        prst_name = prst_geom.get("prst", "rect")
        presets = _load_presets()
        def_elem = presets.get(prst_name)
        if def_elem is None:
            def_elem = presets.get("rect")
        override_av = _find_child(prst_geom, "avLst")
    else:
        return GeometryResult(
            paths=[SvgPathSpec(d=f"M0,0 L{_fmt(w)},0 L{_fmt(w)},{_fmt(h)} L0,{_fmt(h)} Z")],
            text_rect=TextRect(0.0, 0.0, w, h),
        )

    if def_elem is None:
        return GeometryResult(
            paths=[SvgPathSpec(d=f"M0,0 L{_fmt(w)},0 L{_fmt(w)},{_fmt(h)} L0,{_fmt(h)} Z")],
            text_rect=TextRect(0.0, 0.0, w, h),
        )

    env = _builtin_vars(w, h)

    # 1. Default adjust values
    av_lst = _find_child(def_elem, "avLst")
    if av_lst is not None:
        for gd in av_lst:
            if local_name(gd.tag) == "gd" and gd.get("name"):
                env[gd.get("name", "")] = eval_formula(gd.get("fmla", ""), env)

    # 2. Instance overrides (shape's own <a:avLst>)
    if override_av is not None:
        for gd in override_av:
            if local_name(gd.tag) == "gd" and gd.get("name"):
                env[gd.get("name", "")] = eval_formula(gd.get("fmla", ""), env)

    # 3. Derived guide list (<a:gdLst>)
    gd_lst = _find_child(def_elem, "gdLst")
    if gd_lst is not None:
        for gd in gd_lst:
            if local_name(gd.tag) == "gd" and gd.get("name"):
                env[gd.get("name", "")] = eval_formula(gd.get("fmla", ""), env)

    # 4. Text bounding rectangle (<a:rect>)
    rect_el = _find_child(def_elem, "rect")
    if rect_el is not None:
        tr = TextRect(
            l=_val(rect_el.get("l", "l"), env),
            t=_val(rect_el.get("t", "t"), env),
            r=_val(rect_el.get("r", "r"), env),
            b=_val(rect_el.get("b", "b"), env),
        )
    else:
        tr = TextRect(0.0, 0.0, w, h)

    # 5. Path list (<a:pathLst>)
    paths: list[SvgPathSpec] = []
    path_lst = _find_child(def_elem, "pathLst")
    if path_lst is not None:
        for path_el in path_lst:
            if local_name(path_el.tag) != "path":
                continue
            pw = float(path_el.get("w")) if path_el.get("w") else 0.0
            ph = float(path_el.get("h")) if path_el.get("h") else 0.0
            sx = (w / pw) if pw > 0.0 else 1.0
            sy = (h / ph) if ph > 0.0 else 1.0
            fill_mode = path_el.get("fill", "norm")
            stroke_flag = path_el.get("stroke", "true") not in ("false", "0")

            cmds: list[str] = []
            cx = cy = 0.0
            for cmd in path_el:
                ctag = local_name(cmd.tag)
                if ctag == "moveTo":
                    pt = _find_child(cmd, "pt")
                    if pt is not None:
                        cx = _val(pt.get("x", "0"), env)
                        cy = _val(pt.get("y", "0"), env)
                        cmds.append(f"M{_fmt(cx * sx)},{_fmt(cy * sy)}")
                elif ctag == "lnTo":
                    pt = _find_child(cmd, "pt")
                    if pt is not None:
                        cx = _val(pt.get("x", "0"), env)
                        cy = _val(pt.get("y", "0"), env)
                        cmds.append(f"L{_fmt(cx * sx)},{_fmt(cy * sy)}")
                elif ctag == "quadBezTo":
                    pts = [p for p in cmd if local_name(p.tag) == "pt"]
                    if len(pts) >= 2:
                        x1 = _val(pts[0].get("x", "0"), env)
                        y1 = _val(pts[0].get("y", "0"), env)
                        cx = _val(pts[1].get("x", "0"), env)
                        cy = _val(pts[1].get("y", "0"), env)
                        cmds.append(
                            f"Q{_fmt(x1 * sx)},{_fmt(y1 * sy)} {_fmt(cx * sx)},{_fmt(cy * sy)}"
                        )
                elif ctag == "cubicBezTo":
                    pts = [p for p in cmd if local_name(p.tag) == "pt"]
                    if len(pts) >= 3:
                        x1 = _val(pts[0].get("x", "0"), env)
                        y1 = _val(pts[0].get("y", "0"), env)
                        x2 = _val(pts[1].get("x", "0"), env)
                        y2 = _val(pts[1].get("y", "0"), env)
                        cx = _val(pts[2].get("x", "0"), env)
                        cy = _val(pts[2].get("y", "0"), env)
                        cmds.append(
                            f"C{_fmt(x1 * sx)},{_fmt(y1 * sy)} {_fmt(x2 * sx)},{_fmt(y2 * sy)} {_fmt(cx * sx)},{_fmt(cy * sy)}"
                        )
                elif ctag == "arcTo":
                    w_r = _val(cmd.get("wR", "0"), env)
                    h_r = _val(cmd.get("hR", "0"), env)
                    st_a = _val(cmd.get("stAng", "0"), env)
                    sw_a = _val(cmd.get("swAng", "0"), env)
                    cx, cy = _emit_arc(cmds, cx, cy, w_r, h_r, st_a, sw_a, sx, sy)
                elif ctag == "close":
                    cmds.append("Z")
            if cmds:
                paths.append(SvgPathSpec(d=" ".join(cmds), fill_mode=fill_mode, stroke=stroke_flag))

    return GeometryResult(paths=paths, text_rect=tr)


def dash_array_css(prst_dash: str | None, stroke_px: float) -> str | None:
    """Return SVG ``stroke-dasharray`` for DrawingML ``prstDash`` values."""
    if not prst_dash or prst_dash == "solid":
        return None
    w = max(stroke_px, 1.0)
    mapping = {
        "dot": f"{w:.2f},{w * 2:.2f}",
        "dash": f"{w * 4:.2f},{w * 2:.2f}",
        "lgDash": f"{w * 8:.2f},{w * 2:.2f}",
        "dashDot": f"{w * 4:.2f},{w * 2:.2f},{w:.2f},{w * 2:.2f}",
        "lgDashDot": f"{w * 8:.2f},{w * 2:.2f},{w:.2f},{w * 2:.2f}",
        "lgDashDotDot": f"{w * 8:.2f},{w * 2:.2f},{w:.2f},{w * 2:.2f},{w:.2f},{w * 2:.2f}",
        "sysDot": f"{w:.2f},{w:.2f}",
        "sysDash": f"{w * 3:.2f},{w:.2f}",
        "sysDashDot": f"{w * 3:.2f},{w:.2f},{w:.2f},{w:.2f}",
        "sysDashDotDot": f"{w * 3:.2f},{w:.2f},{w:.2f},{w:.2f},{w:.2f},{w:.2f}",
    }
    return mapping.get(prst_dash)


def build_arrow_marker(
    marker_id: str,
    end_type: str,
    end_w: str,
    end_len: str,
    color_css: str,
    *,
    is_head: bool,
) -> str | None:
    """Build an SVG ``<marker>`` definition for DrawingML line arrowheads."""
    if not end_type or end_type == "none":
        return None
    scale_w = {"sm": 2.2, "med": 3.4, "lg": 4.8}.get(end_w, 3.4)
    scale_l = {"sm": 2.2, "med": 3.4, "lg": 4.8}.get(end_len, 3.4)
    # Use markerUnits="strokeWidth" so arrowheads scale proportionally with line width
    orient = "auto-start-reverse" if is_head else "auto"
    if end_type in ("triangle", "stealth"):
        if end_type == "stealth":
            d = f"M0,0 L{scale_l:.2f},{scale_w/2:.2f} L0,{scale_w:.2f} L{scale_l*0.25:.2f},{scale_w/2:.2f} Z"
        else:
            d = f"M0,0 L{scale_l:.2f},{scale_w/2:.2f} L0,{scale_w:.2f} Z"
        return (
            f'<marker id="{marker_id}" markerWidth="{scale_l:.2f}" markerHeight="{scale_w:.2f}" '
            f'refX="{scale_l:.2f}" refY="{scale_w/2:.2f}" orient="{orient}" markerUnits="strokeWidth">'
            f'<path d="{d}" fill="{color_css}"/></marker>'
        )
    if end_type == "arrow":
        return (
            f'<marker id="{marker_id}" markerWidth="{scale_l:.2f}" markerHeight="{scale_w:.2f}" '
            f'refX="{scale_l*0.85:.2f}" refY="{scale_w/2:.2f}" orient="{orient}" markerUnits="strokeWidth">'
            f'<path d="M0,0 L{scale_l*0.85:.2f},{scale_w/2:.2f} L0,{scale_w:.2f}" '
            f'fill="none" stroke="{color_css}" stroke-width="0.9" stroke-linejoin="round"/></marker>'
        )
    if end_type == "diamond":
        return (
            f'<marker id="{marker_id}" markerWidth="{scale_l:.2f}" markerHeight="{scale_w:.2f}" '
            f'refX="{scale_l/2:.2f}" refY="{scale_w/2:.2f}" orient="{orient}" markerUnits="strokeWidth">'
            f'<path d="M0,{scale_w/2:.2f} L{scale_l/2:.2f},0 L{scale_l:.2f},{scale_w/2:.2f} L{scale_l/2:.2f},{scale_w:.2f} Z" '
            f'fill="{color_css}"/></marker>'
        )
    if end_type == "oval":
        return (
            f'<marker id="{marker_id}" markerWidth="{scale_l:.2f}" markerHeight="{scale_w:.2f}" '
            f'refX="{scale_l/2:.2f}" refY="{scale_w/2:.2f}" orient="{orient}" markerUnits="strokeWidth">'
            f'<ellipse cx="{scale_l/2:.2f}" cy="{scale_w/2:.2f}" rx="{scale_l/2:.2f}" ry="{scale_w/2:.2f}" '
            f'fill="{color_css}"/></marker>'
        )
    return None

"""Standalone OOXML Chart (``ppt/charts/chart*.xml``) -> inline SVG renderer.

Supports ``barChart`` (column/bar, clustered/stacked/percentStacked),
``pieChart`` / ``doughnutChart``, ``lineChart``, ``areaChart``, and ``scatterChart``.
"""

from __future__ import annotations

import html
import math
from dataclasses import dataclass, field

from lxml import etree

from pptx_cli.package import NS, local_name
from pptx_cli.render.colors import Color, ThemeColors


def _esc(s: str) -> str:
    return html.escape(s, quote=True)


def _child(el: etree._Element | None, name: str) -> etree._Element | None:
    if el is None:
        return None
    for ch in el:
        if local_name(ch.tag) == name:
            return ch
    return None


def _read_str_cache(container: etree._Element | None) -> list[str]:
    if container is None:
        return []
    for cache_tag in ("strCache", "numCache"):
        for node in container.iter():
            if local_name(node.tag) == cache_tag:
                pts: list[tuple[int, str]] = []
                for pt in node:
                    if local_name(pt.tag) == "pt":
                        idx = int(pt.get("idx", "0"))
                        v = _child(pt, "v")
                        pts.append((idx, (v.text or "") if v is not None else ""))
                if pts:
                    max_i = max(i for i, _ in pts)
                    arr = [""] * (max_i + 1)
                    for i, val in pts:
                        arr[i] = val
                    return arr
    # Direct literal (<c:v> inside <c:tx>)
    v = _child(container, "v")
    if v is not None and v.text:
        return [v.text]
    return []


def _read_num_cache(container: etree._Element | None) -> list[float]:
    if container is None:
        return []
    for node in container.iter():
        if local_name(node.tag) == "numCache":
            pts: list[tuple[int, float]] = []
            for pt in node:
                if local_name(pt.tag) == "pt":
                    idx = int(pt.get("idx", "0"))
                    v = _child(pt, "v")
                    try:
                        pts.append((idx, float(v.text) if v is not None and v.text else 0.0))
                    except ValueError:
                        pts.append((idx, 0.0))
            if pts:
                max_i = max(i for i, _ in pts)
                arr = [0.0] * (max_i + 1)
                for i, val in pts:
                    arr[i] = val
                return arr
    return []


@dataclass
class _Series:
    name: str
    cats: list[str]
    vals: list[float]
    x_vals: list[float] = field(default_factory=list)
    fill: Color | None = None
    stroke: Color | None = None
    stroke_w: float = 1.5
    pt_fills: dict[int, Color] = field(default_factory=dict)
    pt_strokes: dict[int, tuple[Color, float]] = field(default_factory=dict)


def _extract_palette(theme: ThemeColors) -> list[Color]:
    cols: list[Color] = []
    for slot in ("accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "dk2", "lt2"):
        hx = theme.resolve_scheme_hex(slot)
        if hx and len(hx) == 6:
            cols.append(Color(int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16), 1.0))
    return cols or [Color(68, 114, 196), Color(237, 125, 49), Color(165, 165, 165), Color(255, 192, 0)]


def _parse_sppr(sppr: etree._Element | None, theme: ThemeColors) -> tuple[Color | None, Color | None, float]:
    fill = stroke = None
    sw = 1.0
    if sppr is None:
        return (None, None, sw)
    if _child(sppr, "noFill") is None:
        fill = theme.resolve_fill_color(sppr)
    ln = _child(sppr, "ln")
    if ln is not None and _child(ln, "noFill") is None:
        stroke = theme.resolve_fill_color(ln)
        if "w" in ln.attrib:
            sw = max(0.5, int(ln.attrib["w"]) / 9525.0)
    return (fill, stroke, sw)


def _extract_chart_title(chart_el: etree._Element) -> str:
    t = _child(chart_el, "title")
    if t is None:
        return ""
    texts = [el.text or "" for el in t.iter() if local_name(el.tag) in ("t", "v")]
    return "".join(texts).strip()


def _parse_series(plot_el: etree._Element, theme: ThemeColors, palette: list[Color]) -> list[_Series]:
    series_list: list[_Series] = []
    for idx_i, ser in enumerate(el for el in plot_el if local_name(el.tag) == "ser"):
        tx = _read_str_cache(_child(ser, "tx"))
        name = tx[0] if tx else f"Series {idx_i + 1}"
        cats = _read_str_cache(_child(ser, "cat"))
        vals = _read_num_cache(_child(ser, "val"))
        x_vals = _read_num_cache(_child(ser, "xVal"))
        if not vals:
            vals = _read_num_cache(_child(ser, "yVal"))
        sp_fill, sp_stroke, sp_sw = _parse_sppr(_child(ser, "spPr"), theme)
        default_col = palette[idx_i % len(palette)]
        pt_fills: dict[int, Color] = {}
        pt_strokes: dict[int, tuple[Color, float]] = {}
        for dpt in (c for c in ser if local_name(c.tag) == "dPt"):
            pi_el = _child(dpt, "idx")
            if pi_el is None or "val" not in pi_el.attrib:
                continue
            pi = int(pi_el.attrib["val"])
            pf, ps, psw = _parse_sppr(_child(dpt, "spPr"), theme)
            if pf is not None:
                pt_fills[pi] = pf
            if ps is not None:
                pt_strokes[pi] = (ps, psw)
        series_list.append(_Series(
            name=name, cats=cats, vals=vals, x_vals=x_vals,
            fill=sp_fill or default_col,
            stroke=sp_stroke,
            stroke_w=sp_sw,
            pt_fills=pt_fills,
            pt_strokes=pt_strokes,
        ))
    return series_list


def _nice_bounds(vmin: float, vmax: float) -> tuple[float, float, float]:
    if vmin == vmax:
        if vmin == 0:
            return (0.0, 1.0, 0.25)
        vmax = vmin + abs(vmin) * 0.2
        vmin = 0.0 if vmin > 0 else vmin - abs(vmin) * 0.2
    if vmin > 0 and vmin < vmax * 0.5:
        vmin = 0.0
    span = vmax - vmin
    raw_step = span / 5.0
    mag = 10.0 ** math.floor(math.log10(max(raw_step, 1e-12)))
    norm = raw_step / mag
    if norm <= 1.0:
        step = 1.0 * mag
    elif norm <= 2.0:
        step = 2.0 * mag
    elif norm <= 5.0:
        step = 5.0 * mag
    else:
        step = 10.0 * mag
    lo = math.floor(vmin / step) * step
    hi = math.ceil(vmax / step) * step
    return (lo, hi, step)


def _fmt_num(v: float) -> str:
    if abs(v) < 1e-9:
        return "0"
    if abs(v - round(v)) < 1e-6 and abs(v) < 1e7:
        return f"{int(round(v)):,}"
    return f"{v:.2g}"


def _legend_flags(plot_el: etree._Element) -> tuple[bool, bool, bool]:
    dl = _child(plot_el, "dLbls")
    if dl is None:
        return (False, False, False)
    def _on(tag: str) -> bool:
        e = _child(dl, tag)
        return e is not None and e.get("val", "0") in ("1", "true")
    return (_on("showVal"), _on("showPercent"), _on("showCatName"))


def _render_pie(
    svg: list[str],
    series_list: list[_Series],
    plot_el: etree._Element,
    palette: list[Color],
    x0: float, y0: float, pw: float, ph: float,
    is_doughnut: bool,
) -> None:
    if not series_list or not series_list[0].vals:
        return
    ser = series_list[0]
    vals = [max(0.0, v) for v in ser.vals]
    total = sum(vals)
    if total <= 0:
        return
    cx = x0 + pw / 2.0
    cy = y0 + ph / 2.0
    r = max(10.0, min(pw, ph) * 0.44)
    hole_r = 0.0
    if is_doughnut:
        hs = _child(plot_el, "holeSize")
        pct = float(hs.get("val", "50")) / 100.0 if hs is not None else 0.5
        hole_r = r * max(0.15, min(0.85, pct))

    show_val, show_pct, show_cat = _legend_flags(plot_el)
    ang = -math.pi / 2.0
    for i, val in enumerate(vals):
        frac = val / total
        if frac <= 0:
            continue
        sweep = frac * 2.0 * math.pi
        end_ang = ang + sweep
        col = ser.pt_fills.get(i, palette[i % len(palette)])
        sc, sw = ser.pt_strokes.get(i, (Color(255, 255, 255), 1.5))
        if frac >= 0.9999:
            svg.append(f'<circle cx="{cx:.2f}" cy="{cy:.2f}" r="{r:.2f}" fill="{col.to_css()}" stroke="{sc.to_css()}" stroke-width="{sw:.2f}"/>')
            if hole_r > 0:
                svg.append(f'<circle cx="{cx:.2f}" cy="{cy:.2f}" r="{hole_r:.2f}" fill="#ffffff"/>')
        else:
            x1 = cx + r * math.cos(ang)
            y1 = cy + r * math.sin(ang)
            x2 = cx + r * math.cos(end_ang)
            y2 = cy + r * math.sin(end_ang)
            la = 1 if sweep > math.pi else 0
            if hole_r > 0:
                ix1 = cx + hole_r * math.cos(end_ang)
                iy1 = cy + hole_r * math.sin(end_ang)
                ix2 = cx + hole_r * math.cos(ang)
                iy2 = cy + hole_r * math.sin(ang)
                d = f"M{x1:.2f},{y1:.2f} A{r:.2f},{r:.2f} 0 {la},1 {x2:.2f},{y2:.2f} L{ix1:.2f},{iy1:.2f} A{hole_r:.2f},{hole_r:.2f} 0 {la},0 {ix2:.2f},{iy2:.2f} Z"
            else:
                d = f"M{cx:.2f},{cy:.2f} L{x1:.2f},{y1:.2f} A{r:.2f},{r:.2f} 0 {la},1 {x2:.2f},{y2:.2f} Z"
            svg.append(f'<path d="{d}" fill="{col.to_css()}" stroke="{sc.to_css()}" stroke-width="{sw:.2f}"/>')
        if (show_val or show_pct or show_cat) and frac >= 0.025:
            mid = ang + sweep / 2.0
            lr = (r + hole_r) * 0.52 if hole_r > 0 else (r * 0.78 if frac < 0.08 else r * 0.65)
            lx = cx + lr * math.cos(mid)
            ly = cy + lr * math.sin(mid)
            parts = []
            if show_cat and i < len(ser.cats):
                parts.append(ser.cats[i])
            if show_val:
                parts.append(_fmt_num(val))
            if show_pct:
                parts.append(f"{frac * 100:.0f}%")
            lbl = " ".join(parts)
            # Choose readable contrast
            lum = 0.299 * col.r + 0.587 * col.g + 0.114 * col.b
            tc = "#000000" if lum > 155 else "#ffffff"
            fsz = 9 if frac < 0.08 else 11
            svg.append(f'<text x="{lx:.2f}" y="{ly:.2f}" text-anchor="middle" dominant-baseline="central" font-family="Arial,sans-serif" font-size="{fsz}" fill="{tc}">{_esc(lbl)}</text>')
        ang = end_ang


def _render_bars(
    svg: list[str],
    series_list: list[_Series],
    plot_el: etree._Element,
    x0: float, y0: float, pw: float, ph: float,
) -> None:
    if not series_list:
        return
    bar_dir_el = _child(plot_el, "barDir")
    is_horiz = bar_dir_el is not None and bar_dir_el.get("val") == "bar"
    grp_el = _child(plot_el, "grouping")
    grouping = grp_el.get("val", "clustered") if grp_el is not None else "clustered"
    is_stacked = grouping in ("stacked", "percentStacked")
    is_pct = grouping == "percentStacked"

    n_cats = max((len(s.vals) for s in series_list), default=0)
    if n_cats == 0:
        return
    cats = next((s.cats for s in series_list if len(s.cats) >= n_cats), [str(i + 1) for i in range(n_cats)])

    if is_pct:
        lo, hi, step = 0.0, 100.0, 25.0
    elif is_stacked:
        pos_max = max((sum(max(0.0, s.vals[i]) for s in series_list if i < len(s.vals)) for i in range(n_cats)), default=1.0)
        neg_min = min((sum(min(0.0, s.vals[i]) for s in series_list if i < len(s.vals)) for i in range(n_cats)), default=0.0)
        lo, hi, step = _nice_bounds(neg_min, pos_max)
    else:
        all_v = [v for s in series_list for v in s.vals]
        lo, hi, step = _nice_bounds(min(0.0, min(all_v)), max(0.0, max(all_v)))

    vspan = max(1e-9, hi - lo)
    t = lo
    while t <= hi + step * 0.01:
        frac = (t - lo) / vspan
        lbl = f"{int(round(t))}%" if is_pct else _fmt_num(t)
        if is_horiz:
            gx = x0 + frac * pw
            svg.append(f'<line x1="{gx:.2f}" y1="{y0:.2f}" x2="{gx:.2f}" y2="{y0 + ph:.2f}" stroke="#d9d9d9" stroke-width="1"/>')
            svg.append(f'<text x="{gx:.2f}" y="{y0 + ph + 14:.2f}" text-anchor="middle" font-family="Arial,sans-serif" font-size="10" fill="#595959">{_esc(lbl)}</text>')
        else:
            gy = y0 + ph - frac * ph
            svg.append(f'<line x1="{x0:.2f}" y1="{gy:.2f}" x2="{x0 + pw:.2f}" y2="{gy:.2f}" stroke="#d9d9d9" stroke-width="1"/>')
            svg.append(f'<text x="{x0 - 6:.2f}" y="{gy:.2f}" text-anchor="end" dominant-baseline="central" font-family="Arial,sans-serif" font-size="10" fill="#595959">{_esc(lbl)}</text>')
        t += step

    band = (ph if is_horiz else pw) / n_cats
    n_ser = len(series_list)
    pad_frac = 0.2
    for ci in range(n_cats):
        cat_lbl = cats[ci] if ci < len(cats) else str(ci + 1)
        if len(cat_lbl) > 16:
            cat_lbl = cat_lbl[:15] + "…"
        if is_horiz:
            cy = y0 + (ci + 0.5) * band
            svg.append(f'<text x="{x0 - 6:.2f}" y="{cy:.2f}" text-anchor="end" dominant-baseline="central" font-family="Arial,sans-serif" font-size="10" fill="#333333">{_esc(cat_lbl)}</text>')
        else:
            cx = x0 + (ci + 0.5) * band
            svg.append(f'<text x="{cx:.2f}" y="{y0 + ph + 14:.2f}" text-anchor="middle" font-family="Arial,sans-serif" font-size="10" fill="#333333">{_esc(cat_lbl)}</text>')

        pos_acc = 0.0
        neg_acc = 0.0
        cat_sum = sum(abs(s.vals[ci]) for s in series_list if ci < len(s.vals)) or 1.0
        bar_thick = band * (1.0 - pad_frac) / (1 if is_stacked else n_ser)
        group_start = ci * band + band * pad_frac / 2.0

        for si, ser in enumerate(series_list):
            if ci >= len(ser.vals):
                continue
            v = ser.vals[ci]
            if is_pct:
                v = (v / cat_sum) * 100.0
            col = ser.pt_fills.get(ci, ser.fill or Color(68, 114, 196))
            if is_stacked:
                if v >= 0:
                    v0, v1 = pos_acc, pos_acc + v
                    pos_acc = v1
                else:
                    v0, v1 = neg_acc + v, neg_acc
                    neg_acc = v0
                offset = group_start
            else:
                v0, v1 = (0.0, v) if v >= 0 else (v, 0.0)
                offset = group_start + si * bar_thick

            f0 = max(0.0, min(1.0, (v0 - lo) / vspan))
            f1 = max(0.0, min(1.0, (v1 - lo) / vspan))
            if is_horiz:
                bx = x0 + f0 * pw
                bw = max(0.5, (f1 - f0) * pw)
                by = y0 + offset
                svg.append(f'<rect x="{bx:.2f}" y="{by:.2f}" width="{bw:.2f}" height="{max(0.5, bar_thick):.2f}" fill="{col.to_css()}"/>')
            else:
                bx = x0 + offset
                by = y0 + ph - f1 * ph
                bh = max(0.5, (f1 - f0) * ph)
                svg.append(f'<rect x="{bx:.2f}" y="{by:.2f}" width="{max(0.5, bar_thick):.2f}" height="{bh:.2f}" fill="{col.to_css()}"/>')

    # Axis baseline
    if is_horiz:
        svg.append(f'<line x1="{x0:.2f}" y1="{y0:.2f}" x2="{x0:.2f}" y2="{y0 + ph:.2f}" stroke="#8c8c8c" stroke-width="1"/>')
    else:
        svg.append(f'<line x1="{x0:.2f}" y1="{y0 + ph:.2f}" x2="{x0 + pw:.2f}" y2="{y0 + ph:.2f}" stroke="#8c8c8c" stroke-width="1"/>')


def _render_lines_or_area(
    svg: list[str],
    series_list: list[_Series],
    x0: float, y0: float, pw: float, ph: float,
    *,
    is_area: bool = False,
) -> None:
    if not series_list:
        return
    n_cats = max((len(s.vals) for s in series_list), default=0)
    if n_cats == 0:
        return
    cats = next((s.cats for s in series_list if len(s.cats) >= n_cats), [str(i + 1) for i in range(n_cats)])
    all_v = [v for s in series_list for v in s.vals]
    lo, hi, step = _nice_bounds(min(0.0, min(all_v)) if is_area else min(all_v), max(all_v))
    vspan = max(1e-9, hi - lo)
    t = lo
    while t <= hi + step * 0.01:
        gy = y0 + ph - ((t - lo) / vspan) * ph
        svg.append(f'<line x1="{x0:.2f}" y1="{gy:.2f}" x2="{x0 + pw:.2f}" y2="{gy:.2f}" stroke="#d9d9d9" stroke-width="1"/>')
        svg.append(f'<text x="{x0 - 6:.2f}" y="{gy:.2f}" text-anchor="end" dominant-baseline="central" font-family="Arial,sans-serif" font-size="10" fill="#595959">{_esc(_fmt_num(t))}</text>')
        t += step

    dx = pw / max(1, n_cats - 1) if n_cats > 1 else pw
    for ci in range(n_cats):
        cx = x0 + (ci * dx if n_cats > 1 else pw / 2.0)
        lbl = cats[ci] if ci < len(cats) else str(ci + 1)
        if len(lbl) > 14:
            lbl = lbl[:13] + "…"
        if n_cats <= 14 or ci % max(1, n_cats // 10) == 0:
            svg.append(f'<text x="{cx:.2f}" y="{y0 + ph + 14:.2f}" text-anchor="middle" font-family="Arial,sans-serif" font-size="10" fill="#333333">{_esc(lbl)}</text>')

    for ser in series_list:
        pts: list[tuple[float, float]] = []
        for ci, v in enumerate(ser.vals):
            cx = x0 + (ci * dx if n_cats > 1 else pw / 2.0)
            cy = y0 + ph - ((v - lo) / vspan) * ph
            pts.append((cx, cy))
        if not pts:
            continue
        col = ser.stroke or ser.fill or Color(68, 114, 196)
        pstr = " ".join(f"{px:.2f},{py:.2f}" for px, py in pts)
        if is_area and len(pts) >= 2:
            by = y0 + ph
            area_d = f"M{pts[0][0]:.2f},{by:.2f} " + " ".join(f"L{px:.2f},{py:.2f}" for px, py in pts) + f" L{pts[-1][0]:.2f},{by:.2f} Z"
            svg.append(f'<path d="{area_d}" fill="{col.to_css()}" fill-opacity="0.45" stroke="{col.to_css()}" stroke-width="1.5"/>')
        else:
            svg.append(f'<polyline points="{pstr}" fill="none" stroke="{col.to_css()}" stroke-width="{max(1.5, ser.stroke_w):.2f}" stroke-linejoin="round"/>')
            for px, py in pts:
                svg.append(f'<circle cx="{px:.2f}" cy="{py:.2f}" r="3" fill="{col.to_css()}"/>')
    svg.append(f'<line x1="{x0:.2f}" y1="{y0 + ph:.2f}" x2="{x0 + pw:.2f}" y2="{y0 + ph:.2f}" stroke="#8c8c8c" stroke-width="1"/>')


def _render_scatter(
    svg: list[str],
    series_list: list[_Series],
    x0: float, y0: float, pw: float, ph: float,
) -> None:
    xs = [x for s in series_list for x in s.x_vals]
    ys = [y for s in series_list for y in s.vals]
    if not xs or not ys:
        return
    xlo, xhi, xstep = _nice_bounds(min(xs), max(xs))
    ylo, yhi, ystep = _nice_bounds(min(ys), max(ys))
    xspan = max(1e-9, xhi - xlo)
    yspan = max(1e-9, yhi - ylo)

    t = ylo
    while t <= yhi + ystep * 0.01:
        gy = y0 + ph - ((t - ylo) / yspan) * ph
        svg.append(f'<line x1="{x0:.2f}" y1="{gy:.2f}" x2="{x0 + pw:.2f}" y2="{gy:.2f}" stroke="#d9d9d9" stroke-width="1"/>')
        svg.append(f'<text x="{x0 - 6:.2f}" y="{gy:.2f}" text-anchor="end" dominant-baseline="central" font-family="Arial,sans-serif" font-size="10" fill="#595959">{_esc(_fmt_num(t))}</text>')
        t += ystep
    t = xlo
    while t <= xhi + xstep * 0.01:
        gx = x0 + ((t - xlo) / xspan) * pw
        svg.append(f'<line x1="{gx:.2f}" y1="{y0:.2f}" x2="{gx:.2f}" y2="{y0 + ph:.2f}" stroke="#d9d9d9" stroke-width="1"/>')
        svg.append(f'<text x="{gx:.2f}" y="{y0 + ph + 14:.2f}" text-anchor="middle" font-family="Arial,sans-serif" font-size="10" fill="#595959">{_esc(_fmt_num(t))}</text>')
        t += xstep

    for ser in series_list:
        col = ser.fill or ser.stroke or Color(68, 114, 196)
        n = min(len(ser.x_vals), len(ser.vals))
        for i in range(n):
            px = x0 + ((ser.x_vals[i] - xlo) / xspan) * pw
            py = y0 + ph - ((ser.vals[i] - ylo) / yspan) * ph
            svg.append(f'<circle cx="{px:.2f}" cy="{py:.2f}" r="3.5" fill="{col.to_css()}" fill-opacity="0.85"/>')
    svg.append(f'<line x1="{x0:.2f}" y1="{y0 + ph:.2f}" x2="{x0 + pw:.2f}" y2="{y0 + ph:.2f}" stroke="#8c8c8c" stroke-width="1"/>')
    svg.append(f'<line x1="{x0:.2f}" y1="{y0:.2f}" x2="{x0:.2f}" y2="{y0 + ph:.2f}" stroke="#8c8c8c" stroke-width="1"/>')


def render_chart_svg(chart_root: etree._Element, theme: ThemeColors, w: float, h: float) -> str:
    """Render an OOXML ``c:chartSpace`` XML root into an inline SVG string sized ``w × h``."""
    chart_el = _child(chart_root, "chart")
    if chart_el is None:
        return ""
    plot_area = _child(chart_el, "plotArea")
    if plot_area is None:
        return ""

    palette = _extract_palette(theme)
    title = _extract_chart_title(chart_el)
    has_legend = _child(chart_el, "legend") is not None
    legend_pos = "b"
    if has_legend:
        leg = _child(chart_el, "legend")
        lp = _child(leg, "legendPos")
        if lp is not None and lp.get("val"):
            legend_pos = lp.get("val", "b")

    plot_el = None
    plot_tag = ""
    for ch in plot_area:
        tn = local_name(ch.tag)
        if tn.endswith("Chart"):
            plot_el = ch
            plot_tag = tn
            break
    if plot_el is None:
        return ""

    series_list = _parse_series(plot_el, theme, palette)
    is_pie = plot_tag in ("pieChart", "doughnutChart")

    pad_t = 28.0 if title else 12.0
    pad_b = 34.0 if (has_legend and legend_pos == "b") else (16.0 if is_pie else 28.0)
    pad_l = 12.0 if is_pie else 48.0
    pad_r = 100.0 if (has_legend and legend_pos == "r") else 16.0
    if has_legend and legend_pos == "t":
        pad_t += 22.0
    if has_legend and legend_pos == "l":
        pad_l += 90.0

    pw = max(20.0, w - pad_l - pad_r)
    ph = max(20.0, h - pad_t - pad_b)

    svg: list[str] = [
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {w:.2f} {h:.2f}" '
        f'style="width:{w:.2f}px;height:{h:.2f}px;display:block;overflow:visible;">'
    ]
    # Background fill if explicit on chartSpace
    sp_fill, sp_stroke, sp_sw = _parse_sppr(_child(chart_root, "spPr"), theme)
    if sp_fill is not None:
        svg.append(f'<rect x="0" y="0" width="{w:.2f}" height="{h:.2f}" fill="{sp_fill.to_css()}"/>')

    if title:
        svg.append(
            f'<text x="{w / 2:.2f}" y="18" text-anchor="middle" font-family="Arial,sans-serif" '
            f'font-size="13" font-weight="600" fill="#222222">{_esc(title)}</text>'
        )

    if plot_tag in ("pieChart", "doughnutChart"):
        _render_pie(svg, series_list, plot_el, palette, pad_l, pad_t, pw, ph, is_doughnut=(plot_tag == "doughnutChart"))
    elif plot_tag in ("barChart", "bar3DChart"):
        _render_bars(svg, series_list, plot_el, pad_l, pad_t, pw, ph)
    elif plot_tag in ("lineChart", "line3DChart"):
        _render_lines_or_area(svg, series_list, pad_l, pad_t, pw, ph, is_area=False)
    elif plot_tag in ("areaChart", "area3DChart"):
        _render_lines_or_area(svg, series_list, pad_l, pad_t, pw, ph, is_area=True)
    elif plot_tag == "scatterChart":
        _render_scatter(svg, series_list, pad_l, pad_t, pw, ph)

    # Legend
    if has_legend and series_list:
        if is_pie and series_list[0].cats:
            items = [(series_list[0].cats[i], series_list[0].pt_fills.get(i, palette[i % len(palette)]))
                     for i in range(min(len(series_list[0].cats), 12))]
        else:
            items = [(s.name, s.fill or palette[i % len(palette)]) for i, s in enumerate(series_list[:12])]
        if items:
            if legend_pos in ("r", "l"):
                lx = w - pad_r + 8.0 if legend_pos == "r" else 8.0
                ly = pad_t + 6.0
                for lbl, col in items:
                    short = lbl[:14] + "…" if len(lbl) > 15 else lbl
                    svg.append(f'<rect x="{lx:.2f}" y="{ly - 4:.2f}" width="9" height="9" fill="{col.to_css()}"/>')
                    svg.append(f'<text x="{lx + 13:.2f}" y="{ly + 1:.2f}" dominant-baseline="central" font-family="Arial,sans-serif" font-size="10" fill="#333333">{_esc(short)}</text>')
                    ly += 15.0
            else:
                ly = h - 14.0 if legend_pos == "b" else (34.0 if title else 14.0)
                total_est = sum(min(len(lbl), 14) * 5.8 + 22 for lbl, _ in items)
                lx = max(8.0, (w - total_est) / 2.0)
                for lbl, col in items:
                    short = lbl[:14] + "…" if len(lbl) > 15 else lbl
                    svg.append(f'<rect x="{lx:.2f}" y="{ly - 4:.2f}" width="9" height="9" fill="{col.to_css()}"/>')
                    svg.append(f'<text x="{lx + 13:.2f}" y="{ly + 1:.2f}" dominant-baseline="central" font-family="Arial,sans-serif" font-size="10" fill="#333333">{_esc(short)}</text>')
                    lx += len(short) * 5.8 + 22.0

    if sp_stroke is not None:
        svg.append(f'<rect x="0.5" y="0.5" width="{max(0, w - 1):.2f}" height="{max(0, h - 1):.2f}" fill="none" stroke="{sp_stroke.to_css()}" stroke-width="{sp_sw:.2f}"/>')

    svg.append("</svg>")
    return "".join(svg)

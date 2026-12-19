"""Slide -> self-contained HTML5 + inline SVG compiler for near-faithful PPTX rendering."""

from __future__ import annotations

import base64
import html
import math
import mimetypes
import posixpath

from lxml import etree

from pptx_cli.package import NS, PptxPackage, R_NS, local_name
from pptx_cli.render.charts import render_chart_svg
from pptx_cli.render.colors import Color, ThemeColors
from pptx_cli.render.emf import convert_metafile_to_png
from pptx_cli.render.geometry import (
    build_arrow_marker,
    dash_array_css,
    evaluate_geometry,
)
from pptx_cli.render.inheritance import (
    BoxXfrm,
    find_placeholder,
    font_family_css,
    get_placeholder_info,
    resolve_body_props,
    resolve_para_props,
    resolve_run_props,
    resolve_xfrm,
)
from pptx_cli.render.omml import omml_to_html
from pptx_cli.render.table_styles import BorderSpec, TableStyleCatalog
from pptx_cli.units import EMU_PER_PX, angle_to_deg

_PX = EMU_PER_PX  # 9525 EMU = 1 CSS px at 96 DPI (so 1pt = 1.3333 CSS px exactly!)


def _px(emu: int | float) -> float:
    return float(emu) / _PX


def _esc(s: str) -> str:
    return html.escape(s, quote=True)


def _mime_for(path: str) -> str:
    ext = posixpath.splitext(path)[1].lower()
    if ext == ".svg":
        return "image/svg+xml"
    if ext == ".jpg":
        return "image/jpeg"
    if ext == ".webp":
        return "image/webp"
    if ext == ".gif":
        return "image/gif"
    if ext == ".png":
        return "image/png"
    guess, _ = mimetypes.guess_type(path)
    return guess or "application/octet-stream"


def _find_child(elem: etree._Element | None, name: str) -> etree._Element | None:
    if elem is None:
        return None
    for ch in elem:
        if local_name(ch.tag) == name:
            return ch
    return None


def _adjust_color_brightness(c: Color, mode: str) -> Color:
    """Apply OOXML path fill shade/tint modifier (lighten/darken/lightenLess/darkenLess)."""
    if mode == "lighten":
        f = 0.4
        return Color(int(c.r + (255 - c.r) * f), int(c.g + (255 - c.g) * f), int(c.b + (255 - c.b) * f), c.a)
    if mode == "lightenLess":
        f = 0.2
        return Color(int(c.r + (255 - c.r) * f), int(c.g + (255 - c.g) * f), int(c.b + (255 - c.b) * f), c.a)
    if mode == "darken":
        f = 0.6
        return Color(int(c.r * f), int(c.g * f), int(c.b * f), c.a)
    if mode == "darkenLess":
        f = 0.8
        return Color(int(c.r * f), int(c.g * f), int(c.b * f), c.a)
    return c


def _format_auto_num(auto_type: str, num: int) -> str:
    if auto_type == "arabicParenR":
        return f"{num})"
    if auto_type == "arabicParenBoth":
        return f"({num})"
    if auto_type == "alphaLcPeriod":
        return f"{chr(96 + ((num - 1) % 26) + 1)}."
    if auto_type == "alphaUcPeriod":
        return f"{chr(64 + ((num - 1) % 26) + 1)}."
    if auto_type == "romanLcPeriod":
        return f"{_to_roman(num).lower()}."
    if auto_type == "romanUcPeriod":
        return f"{_to_roman(num)}."
    return f"{num}."


def _to_roman(n: int) -> str:
    vals = [(1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"),
            (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")]
    out = []
    for v, s in vals:
        while n >= v:
            out.append(s)
            n -= v
    return "".join(out) or str(n)


class SlideHtmlBuilder:
    def __init__(self, pkg: PptxPackage):
        self.pkg = pkg
        self.pres_root = pkg.get_xml("ppt/presentation.xml")
        self.cx, self.cy = pkg.slide_size()
        self.css_w = _px(self.cx)
        self.css_h = _px(self.cy)
        self.first_slide_num = pkg.first_slide_num()
        ts_root = pkg.get_xml("ppt/tableStyles.xml") if pkg.has("ppt/tableStyles.xml") else None
        self.table_styles = TableStyleCatalog(ts_root)
        self._id_counter = 0

    def _next_uid(self, prefix: str = "el") -> str:
        self._id_counter += 1
        return f"{prefix}{self._id_counter}"

    def _media_data_uri(self, part_path: str, rid: str) -> str | None:
        target = self.pkg.resolve_rel(part_path, rid)
        if not target or not self.pkg.has(target):
            return None
        ext = posixpath.splitext(target)[1].lower()
        raw = self.pkg.get_bytes(target)
        if ext in (".emf", ".wmf"):
            png_bytes = convert_metafile_to_png(raw, ext)
            if png_bytes:
                return f"data:image/png;base64,{base64.b64encode(png_bytes).decode('ascii')}"
            return None
        mime = _mime_for(target)
        b64 = base64.b64encode(raw).decode("ascii")
        return f"data:{mime};base64,{b64}"

    def _resolve_gradient_css(self, grad_fill: etree._Element, theme: ThemeColors, ph_clr: Color | None = None) -> str | None:
        gs_lst = grad_fill.find("a:gsLst", NS)
        if gs_lst is None:
            return None
        stops: list[tuple[float, Color]] = []
        for gs in gs_lst.findall("a:gs", NS):
            pos = float(gs.get("pos", "0")) / 1000.0
            c = theme.resolve_element(gs, ph_clr=ph_clr)
            if c is not None:
                stops.append((pos, c))
        if not stops:
            return None
        stops.sort(key=lambda t: t[0])
        stops_css = ", ".join(f"{c.to_css()} {p:.1f}%" for p, c in stops)
        lin = grad_fill.find("a:lin", NS)
        if lin is not None:
            # DrawingML 0 deg = left->right; CSS 90 deg = left->right
            ang = (angle_to_deg(lin.get("ang", "0")) + 90.0) % 360.0
            return f"linear-gradient({ang:.1f}deg, {stops_css})"
        return f"radial-gradient(circle, {stops_css})"

    def _resolve_svg_gradient(
        self, grad_fill: etree._Element, grad_id: str, theme: ThemeColors, ph_clr: Color | None = None
    ) -> str | None:
        gs_lst = grad_fill.find("a:gsLst", NS)
        if gs_lst is None:
            return None
        stops: list[tuple[float, Color]] = []
        for gs in gs_lst.findall("a:gs", NS):
            pos = float(gs.get("pos", "0")) / 1000.0
            c = theme.resolve_element(gs, ph_clr=ph_clr)
            if c is not None:
                stops.append((pos, c))
        if not stops:
            return None
        stops.sort(key=lambda t: t[0])
        stop_tags = "".join(
            f'<stop offset="{p:.1f}%" stop-color="{c.to_hex()}" stop-opacity="{c.a:.4f}"/>'
            for p, c in stops
        )
        lin = grad_fill.find("a:lin", NS)
        if lin is not None:
            rad = math.radians(angle_to_deg(lin.get("ang", "0")))
            x1 = 50.0 - 50.0 * math.cos(rad)
            y1 = 50.0 - 50.0 * math.sin(rad)
            x2 = 50.0 + 50.0 * math.cos(rad)
            y2 = 50.0 + 50.0 * math.sin(rad)
            return f'<linearGradient id="{grad_id}" x1="{x1:.1f}%" y1="{y1:.1f}%" x2="{x2:.1f}%" y2="{y2:.1f}%">{stop_tags}</linearGradient>'
        return f'<radialGradient id="{grad_id}" cx="50%" cy="50%" r="50%">{stop_tags}</radialGradient>'

    def _render_background(
        self,
        slide_root: etree._Element,
        slide_path: str,
        layout_root: etree._Element | None,
        layout_path: str | None,
        master_root: etree._Element | None,
        master_path: str | None,
        theme_root: etree._Element | None,
        theme: ThemeColors,
    ) -> str:
        chain = [
            (slide_root, slide_path),
            (layout_root, layout_path),
            (master_root, master_path),
        ]
        for root, path in chain:
            if root is None or path is None:
                continue
            bg = root.find("p:cSld/p:bg", NS)
            if bg is None:
                continue
            bg_pr = bg.find("p:bgPr", NS)
            if bg_pr is not None:
                if bg_pr.find("a:noFill", NS) is not None:
                    continue
                sf = bg_pr.find("a:solidFill", NS)
                if sf is not None:
                    c = theme.resolve_element(sf)
                    if c is not None:
                        return f"background:{c.to_css()};"
                gf = bg_pr.find("a:gradFill", NS)
                if gf is not None:
                    css = self._resolve_gradient_css(gf, theme)
                    if css:
                        return f"background:{css};"
                bf = bg_pr.find("a:blipFill", NS)
                if bf is not None:
                    blip = bf.find("a:blip", NS)
                    if blip is not None:
                        rid = blip.get(f"{R_NS}embed")
                        if rid:
                            uri = self._media_data_uri(path, rid)
                            if uri:
                                return f'background:url("{uri}") center/cover no-repeat;'
            bg_ref = bg.find("p:bgRef", NS)
            if bg_ref is not None:
                ph_clr = theme.resolve_element(bg_ref)
                idx = int(bg_ref.get("idx", "1001"))
                if theme_root is not None:
                    bg_lst = theme_root.find(".//a:fmtScheme/a:bgFillStyleLst", NS)
                    if bg_lst is not None and 1001 <= idx <= 1000 + len(bg_lst):
                        style_el = bg_lst[idx - 1001]
                        sname = local_name(style_el.tag)
                        if sname == "solidFill":
                            c = theme.resolve_element(style_el, ph_clr=ph_clr)
                            if c is not None:
                                return f"background:{c.to_css()};"
                        elif sname == "gradFill":
                            css = self._resolve_gradient_css(style_el, theme, ph_clr=ph_clr)
                            if css:
                                return f"background:{css};"
                if ph_clr is not None:
                    return f"background:{ph_clr.to_css()};"
        return "background:#ffffff;"

    def _resolve_style_fill(
        self,
        sp: etree._Element,
        part_path: str,
        layout_ph: etree._Element | None,
        master_ph: etree._Element | None,
        theme_root: etree._Element | None,
        theme: ThemeColors,
    ) -> tuple[str, Color | None, etree._Element | None, Color | None, str | None]:
        """Return ``(kind, solid_color, grad_fill_el, ph_clr, blip_uri)`` where kind in none|solid|grad|blip."""
        for el in (sp, layout_ph, master_ph):
            if el is None:
                continue
            sp_pr = el.find("p:spPr", NS)
            if sp_pr is None:
                continue
            if sp_pr.find("a:noFill", NS) is not None:
                return ("none", None, None, None, None)
            sf = sp_pr.find("a:solidFill", NS)
            if sf is not None:
                return ("solid", theme.resolve_element(sf), None, None, None)
            gf = sp_pr.find("a:gradFill", NS)
            if gf is not None:
                return ("grad", None, gf, None, None)
            bf = sp_pr.find("a:blipFill", NS)
            if bf is not None:
                blip = bf.find("a:blip", NS)
                if blip is not None:
                    rid = blip.get(f"{R_NS}embed")
                    if rid:
                        uri = self._media_data_uri(part_path, rid)
                        if uri:
                            return ("blip", None, None, None, uri)

        # Fallback to p:style/a:fillRef across slide -> layout -> master
        for el in (sp, layout_ph, master_ph):
            if el is None:
                continue
            fref = el.find("p:style/a:fillRef", NS)
            if fref is not None and int(fref.get("idx", "0")) > 0:
                ph_clr = theme.resolve_element(fref)
                idx = int(fref.get("idx", "0"))
                if theme_root is not None:
                    lst = theme_root.find(".//a:fmtScheme/a:fillStyleLst", NS)
                    if lst is not None and 1 <= idx <= len(lst):
                        st = lst[idx - 1]
                        sname = local_name(st.tag)
                        if sname == "solidFill":
                            return ("solid", theme.resolve_element(st, ph_clr=ph_clr), None, ph_clr, None)
                        if sname == "gradFill":
                            return ("grad", None, st, ph_clr, None)
                if ph_clr is not None:
                    return ("solid", ph_clr, None, ph_clr, None)
        return ("none", None, None, None, None)

    def _resolve_style_line(
        self,
        sp: etree._Element,
        layout_ph: etree._Element | None,
        master_ph: etree._Element | None,
        theme_root: etree._Element | None,
        theme: ThemeColors,
    ) -> tuple[etree._Element | None, Color | None, int, str | None, str, str]:
        """Return ``(ln_el, color, width_emu, prst_dash, cap, join)``."""
        def _line_color(ln_node: etree._Element | None, ph_c: Color | None) -> Color | None:
            if ln_node is None:
                return None
            c = theme.resolve_fill_color(ln_node, ph_clr=ph_c)
            if c is not None:
                return c
            gf = ln_node.find("a:gradFill", NS)
            if gf is not None:
                gs = gf.find("a:gsLst/a:gs", NS)
                if gs is not None:
                    return theme.resolve_element(gs, ph_clr=ph_c)
            return None

        ln = None
        ln_ref = None
        for el in (sp, layout_ph, master_ph):
            if el is None:
                continue
            sp_pr = el.find("p:spPr", NS)
            cand_ln = sp_pr.find("a:ln", NS) if sp_pr is not None else None
            if cand_ln is not None and ln is None:
                ln = cand_ln
                break
        for el in (sp, layout_ph, master_ph):
            if el is None:
                continue
            cand_ref = el.find("p:style/a:lnRef", NS)
            if cand_ref is not None and int(cand_ref.get("idx", "0")) > 0:
                ln_ref = cand_ref
                break

        ph_clr: Color | None = None
        fallback_ln: etree._Element | None = None
        if ln_ref is not None:
            ph_clr = theme.resolve_element(ln_ref)
            idx = int(ln_ref.get("idx", "0"))
            if theme_root is not None:
                lst = theme_root.find(".//a:fmtScheme/a:lnStyleLst", NS)
                if lst is not None and 1 <= idx <= len(lst):
                    fallback_ln = lst[idx - 1]

        if ln is not None:
            if ln.find("a:noFill", NS) is not None:
                return (ln, None, 0, None, "butt", "miter")
            color = _line_color(ln, ph_clr)
            if color is None and fallback_ln is not None:
                color = _line_color(fallback_ln, ph_clr)
            if color is None and ln.find("a:solidFill", NS) is None and ln.find("a:gradFill", NS) is None and ln_ref is None:
                return (ln, None, 0, None, "butt", "miter")
            w_raw = ln.get("w") or (fallback_ln.get("w") if fallback_ln is not None else None)
            w_emu = int(w_raw) if w_raw is not None else 12_700
            dash_el = ln.find("a:prstDash", NS)
            dash = dash_el.get("val") if dash_el is not None else None
            cap_map = {"rnd": "round", "sq": "square", "flat": "butt"}
            cap = cap_map.get(ln.get("cap", "flat"), "butt")
            join = "miter"
            if ln.find("a:round", NS) is not None:
                join = "round"
            elif ln.find("a:bevel", NS) is not None:
                join = "bevel"
            return (ln, color, w_emu, dash, cap, join)

        if fallback_ln is not None:
            color = _line_color(fallback_ln, ph_clr)
            w_emu = int(fallback_ln.get("w", "9525"))
            dash_el = fallback_ln.find("a:prstDash", NS)
            dash = dash_el.get("val") if dash_el is not None else None
            return (fallback_ln, color, w_emu, dash, "butt", "miter")
        return (None, None, 0, None, "butt", "miter")

    def _render_paragraphs(
        self,
        tx_body: etree._Element,
        sp: etree._Element | None,
        layout_ph: etree._Element | None,
        master_ph: etree._Element | None,
        master_root: etree._Element | None,
        ph_type: str | None,
        theme: ThemeColors,
        slide_display_num: int,
        *,
        font_scale: float = 1.0,
        ln_spc_reduction: float = 0.0,
        table_tx_style: etree._Element | None = None,
        default_bold: bool | None = None,
        default_color: Color | None = None,
        default_algn: str = "l",
        wrap_text: bool = False,
    ) -> str:
        out: list[str] = []
        auto_counters: dict[int, int] = {}
        is_shape = sp is not None
        ln_red = max(0.0, min(0.9, ln_spc_reduction))

        for p_idx, p_el in enumerate(tx_body.findall("a:p", NS)):
            ppr_el = p_el.find("a:pPr", NS)
            lvl = int(ppr_el.get("lvl", "0")) if ppr_el is not None and ppr_el.get("lvl") else 0
            pp = resolve_para_props(
                ppr_el, tx_body, layout_ph, master_ph, master_root, self.pres_root, ph_type, theme,
                default_algn=default_algn, is_shape=is_shape,
            )

            algn_css = {"l": "left", "ctr": "center", "r": "right", "just": "justify", "dist": "justify"}.get(pp.algn, "left")
            p_styles = [f"text-align:{algn_css}", "margin:0", "padding:0"]
            if wrap_text:
                p_styles.append("white-space:pre-wrap;word-wrap:break-word")
            if pp.mar_l > 0:
                p_styles.append(f"margin-left:{_px(pp.mar_l):.2f}px")
            if pp.mar_r > 0:
                p_styles.append(f"margin-right:{_px(pp.mar_r):.2f}px")
            if pp.indent != 0:
                p_styles.append(f"text-indent:{_px(pp.indent):.2f}px")
            if pp.ln_spc_pct is not None:
                p_styles.append(f"line-height:{pp.ln_spc_pct * (1.0 - ln_red) * 1.15:.3f}")
            elif pp.ln_spc_pts is not None:
                p_styles.append(f"line-height:{pp.ln_spc_pts * (1.0 - ln_red) * font_scale:.2f}pt")
            else:
                p_styles.append(f"line-height:{(1.0 - ln_red) * 1.15:.3f}")

            # Runs & fields & line breaks & tabs
            inner: list[str] = []
            first_rp = None
            has_content = False

            for ch in p_el:
                ctag = local_name(ch.tag)
                if ctag == "r" or ctag == "fld":
                    rpr_el = ch.find("a:rPr", NS)
                    t_el = ch.find("a:t", NS)
                    if ctag == "fld" and ch.get("type", "").lower() == "slidenum":
                        txt = str(slide_display_num)
                    else:
                        txt = (t_el.text or "") if t_el is not None else ""
                    if txt:
                        has_content = True
                    rp = resolve_run_props(
                        rpr_el, ppr_el, sp, tx_body, layout_ph, master_ph, master_root, self.pres_root, ph_type, theme,
                        table_tx_style=table_tx_style,
                        default_bold=default_bold,
                        default_color=default_color,
                    )
                    if first_rp is None:
                        first_rp = rp
                    inner.append(self._format_span(txt, rp, font_scale))
                elif ctag == "br":
                    has_content = True
                    inner.append("<br/>")
                elif ctag == "tab":
                    has_content = True
                    inner.append('<span style="display:inline-block;width:2em;"></span>')
                elif ctag == "m":
                    has_content = True
                    rp_m = first_rp or resolve_run_props(
                        None, ppr_el, sp, tx_body, layout_ph, master_ph, master_root, self.pres_root, ph_type, theme,
                        table_tx_style=table_tx_style,
                        default_bold=default_bold,
                        default_color=default_color,
                    )
                    m_html = omml_to_html(ch, default_sz_pt=rp_m.sz_pt * font_scale, color_css=rp_m.color.to_css())
                    if m_html:
                        inner.append(m_html)
                elif ctag == "AlternateContent":
                    br_el = _find_child(ch, "Choice")
                    if br_el is None or _find_child(br_el, "m") is None:
                        fb_el = _find_child(ch, "Fallback")
                        if fb_el is not None:
                            br_el = fb_el
                    if br_el is not None:
                        m_el = _find_child(br_el, "m")
                        if m_el is not None:
                            has_content = True
                            rp_m = first_rp or resolve_run_props(
                                None, ppr_el, sp, tx_body, layout_ph, master_ph, master_root, self.pres_root, ph_type, theme,
                                table_tx_style=table_tx_style,
                                default_bold=default_bold,
                                default_color=default_color,
                            )
                            inner.append(omml_to_html(m_el, default_sz_pt=rp_m.sz_pt * font_scale, color_css=rp_m.color.to_css()))

            ref_rp = first_rp or resolve_run_props(
                p_el.find("a:endParaRPr", NS), ppr_el, sp, tx_body, layout_ph, master_ph, master_root, self.pres_root, ph_type, theme,
                table_tx_style=table_tx_style,
                default_bold=default_bold,
                default_color=default_color,
            )

            # Paragraph before/after spacing (PowerPoint omits spcBef on the first paragraph)
            if p_idx > 0:
                if pp.spc_bef_pts is not None and pp.spc_bef_pts > 0:
                    p_styles.append(f"margin-top:{pp.spc_bef_pts:.2f}pt")
                elif pp.spc_bef_pct is not None and pp.spc_bef_pct > 0:
                    p_styles.append(f"margin-top:{pp.spc_bef_pct * ref_rp.sz_pt * font_scale:.2f}pt")
            if pp.spc_aft_pts is not None and pp.spc_aft_pts > 0:
                p_styles.append(f"margin-bottom:{pp.spc_aft_pts:.2f}pt")
            elif pp.spc_aft_pct is not None and pp.spc_aft_pct > 0:
                p_styles.append(f"margin-bottom:{pp.spc_aft_pct * ref_rp.sz_pt * font_scale:.2f}pt")

            # Bullet prefix (skip on empty paragraphs)
            bullet_html = ""
            if has_content and not pp.bu_none:
                bu_txt: str | None = None
                if pp.bu_char:
                    bu_txt = pp.bu_char
                elif pp.bu_auto_type:
                    # Reset deeper nested list counters whenever a higher level increments
                    for k in [k for k in auto_counters if k > lvl]:
                        del auto_counters[k]
                    cur = auto_counters.get(lvl, pp.bu_auto_start - 1) + 1
                    auto_counters[lvl] = cur
                    bu_txt = _format_auto_num(pp.bu_auto_type, cur)
                if bu_txt:
                    bu_sz = (pp.bu_sz_pts if pp.bu_sz_pts else ref_rp.sz_pt * (pp.bu_sz_pct or 1.0)) * font_scale
                    bu_col = (pp.bu_color or ref_rp.color).to_css()
                    bu_font = f"'{pp.bu_font}', " if pp.bu_font else ""
                    bullet_html = (
                        f'<span style="font-family:{bu_font}{font_family_css(ref_rp)};'
                        f'font-size:{bu_sz:.2f}pt;color:{bu_col};margin-right:0.35em;">'
                        f'{_esc(bu_txt)}</span>'
                    )

            if not has_content:
                inner.append(f'<span style="font-size:{ref_rp.sz_pt * font_scale:.2f}pt;">&#8203;</span>')

            out.append(f'<p style="{";".join(p_styles)};">{bullet_html}{"".join(inner)}</p>')

        return "".join(out)

    @staticmethod
    def _format_span(text: str, rp, font_scale: float) -> str:
        if not text:
            return ""
        sz = rp.sz_pt * font_scale
        styles = [
            f"font-family:{font_family_css(rp)}",
            f"font-size:{sz:.2f}pt",
            f"color:{rp.color.to_css()}",
        ]
        if rp.bold:
            styles.append("font-weight:700")
        if rp.italic:
            styles.append("font-style:italic")
        if rp.highlight is not None:
            styles.append(f"background-color:{rp.highlight.to_css()}")
        if rp.outline_color is not None and rp.outline_pt > 0:
            styles.append(f"-webkit-text-stroke:{rp.outline_pt:.2f}pt {rp.outline_color.to_css()}")
        decor = []
        if rp.underline and rp.underline != "none":
            decor.append("underline")
        if rp.strike and rp.strike != "noStrike":
            decor.append("line-through")
        if decor:
            styles.append(f"text-decoration:{' '.join(decor)}")
        if rp.spc_pt:
            styles.append(f"letter-spacing:{rp.spc_pt:.2f}pt")
        if rp.cap == "all":
            styles.append("text-transform:uppercase")
        elif rp.cap == "small":
            styles.append("font-variant:small-caps")
        if rp.baseline > 0:
            styles.append("vertical-align:super;font-size:66%")
        elif rp.baseline < 0:
            styles.append("vertical-align:sub;font-size:66%")
        # Preserve runs of spaces faithfully
        escaped = _esc(text)
        return f'<span style="{";".join(styles)};">{escaped}</span>'

    def _render_shape(
        self,
        sp: etree._Element,
        part_path: str,
        layout_root: etree._Element | None,
        master_root: etree._Element | None,
        theme_root: etree._Element | None,
        theme: ThemeColors,
        slide_display_num: int,
        *,
        is_connector: bool = False,
        group_xfrm: BoxXfrm | None = None,
    ) -> str:
        ph_info = get_placeholder_info(sp)
        ph_type, ph_idx = ph_info if ph_info else (None, None)
        layout_ph = find_placeholder(layout_root, ph_type, ph_idx, prefer_type=False) if ph_info else None
        # Critical OOXML rule: master placeholders often have different idx than layout!
        # Match typed placeholders by type first so sldNum algn="r" / anchor="ctr" are inherited.
        master_ph = find_placeholder(master_root, ph_type, ph_idx, prefer_type=bool(ph_type)) if ph_info else None

        xf = resolve_xfrm(sp, layout_ph, master_ph)
        if xf is None:
            return ""

        x, y, w, h = _px(xf.x), _px(xf.y), _px(xf.cx), _px(xf.cy)
        rot_deg = angle_to_deg(xf.rot)

        sp_pr = sp.find("p:spPr", NS)
        prst_geom = sp_pr.find("a:prstGeom", NS) if sp_pr is not None else None
        cust_geom = sp_pr.find("a:custGeom", NS) if sp_pr is not None else None
        if prst_geom is None and cust_geom is None and layout_ph is not None:
            lsp = layout_ph.find("p:spPr", NS)
            if lsp is not None:
                prst_geom = lsp.find("a:prstGeom", NS)
                cust_geom = lsp.find("a:custGeom", NS)
        if prst_geom is None and cust_geom is None and master_ph is not None:
            msp = master_ph.find("p:spPr", NS)
            if msp is not None:
                prst_geom = msp.find("a:prstGeom", NS)
                cust_geom = msp.find("a:custGeom", NS)

        fill_kind, solid_clr, grad_el, grad_ph_clr, blip_uri = self._resolve_style_fill(
            sp, part_path, layout_ph, master_ph, theme_root, theme
        )
        ln_el, line_clr, line_w_emu, prst_dash, cap, join = self._resolve_style_line(
            sp, layout_ph, master_ph, theme_root, theme
        )
        stroke_px = _px(line_w_emu) if line_clr is not None and line_w_emu > 0 else 0.0

        has_visual_geom = (fill_kind != "none") or (stroke_px > 0) or is_connector or (cust_geom is not None)
        geom = evaluate_geometry(prst_geom, cust_geom, w, h)

        parts: list[str] = []
        tx_transform = f"transform:rotate({rot_deg:.3f}deg);transform-origin:center center;" if abs(rot_deg) > 0.01 else ""

        # --- SVG geometry layer ---
        if has_visual_geom and geom.paths:
            head_end = ln_el.find("a:headEnd", NS) if ln_el is not None else None
            tail_end = ln_el.find("a:tailEnd", NS) if ln_el is not None else None
            has_arrows = (head_end is not None and head_end.get("type", "none") != "none") or (
                tail_end is not None and tail_end.get("type", "none") != "none"
            )
            pad = max(stroke_px * 6.0 if has_arrows else stroke_px * 2.0, 2.0)
            # Zero-width or zero-height connectors need padding so they are never clipped
            svg_w = w + pad * 2
            svg_h = h + pad * 2

            defs: list[str] = []
            fill_attr_base = "none"
            if fill_kind == "solid" and solid_clr is not None and not is_connector:
                fill_attr_base = solid_clr.to_css()
            elif fill_kind == "grad" and grad_el is not None and not is_connector:
                gid = self._next_uid("g")
                gdef = self._resolve_svg_gradient(grad_el, gid, theme, ph_clr=grad_ph_clr)
                if gdef:
                    defs.append(gdef)
                    fill_attr_base = f"url(#{gid})"
            elif fill_kind == "blip" and blip_uri and not is_connector:
                pid = self._next_uid("pat")
                defs.append(
                    f'<pattern id="{pid}" patternUnits="userSpaceOnUse" width="{max(w, 1.0):.2f}" height="{max(h, 1.0):.2f}">'
                    f'<image href="{blip_uri}" width="{max(w, 1.0):.2f}" height="{max(h, 1.0):.2f}" preserveAspectRatio="none"/>'
                    f'</pattern>'
                )
                fill_attr_base = f"url(#{pid})"

            marker_attrs: list[str] = []
            if stroke_px > 0 and line_clr is not None:
                if head_end is not None and head_end.get("type", "none") != "none":
                    mid = self._next_uid("mh")
                    mdef = build_arrow_marker(
                        mid, head_end.get("type", ""), head_end.get("w", "med"), head_end.get("len", "med"),
                        line_clr.to_css(), is_head=True,
                    )
                    if mdef:
                        defs.append(mdef)
                        marker_attrs.append(f'marker-start="url(#{mid})"')
                if tail_end is not None and tail_end.get("type", "none") != "none":
                    mid = self._next_uid("mt")
                    mdef = build_arrow_marker(
                        mid, tail_end.get("type", ""), tail_end.get("w", "med"), tail_end.get("len", "med"),
                        line_clr.to_css(), is_head=False,
                    )
                    if mdef:
                        defs.append(mdef)
                        marker_attrs.append(f'marker-end="url(#{mid})"')

            dash = dash_array_css(prst_dash, stroke_px)
            dash_attr = f' stroke-dasharray="{dash}"' if dash else ""

            path_tags: list[str] = []
            for pspec in geom.paths:
                if pspec.fill_mode == "none" or fill_kind == "none" or is_connector:
                    p_fill = "none"
                elif fill_kind == "solid" and solid_clr is not None and pspec.fill_mode != "norm":
                    p_fill = _adjust_color_brightness(solid_clr, pspec.fill_mode).to_css()
                else:
                    p_fill = fill_attr_base

                if pspec.stroke and stroke_px > 0 and line_clr is not None:
                    p_stroke = (
                        f'stroke="{line_clr.to_css()}" stroke-width="{stroke_px:.2f}" '
                        f'stroke-linecap="{cap}" stroke-linejoin="{join}"{dash_attr}'
                    )
                    m_attr = (" " + " ".join(marker_attrs)) if marker_attrs else ""
                else:
                    p_stroke = 'stroke="none"'
                    m_attr = ""

                if p_fill == "none" and p_stroke == 'stroke="none"':
                    continue
                path_tags.append(f'<path d="{pspec.d}" fill="{p_fill}" {p_stroke}{m_attr}/>')

            if path_tags:
                flip_parts: list[str] = []
                if xf.flip_h or xf.flip_v:
                    sx = -1 if xf.flip_h else 1
                    sy = -1 if xf.flip_v else 1
                    flip_parts.append(f"translate({w / 2:.2f},{h / 2:.2f}) scale({sx},{sy}) translate({-w / 2:.2f},{-h / 2:.2f})")
                g_transform = f'transform="translate({pad:.2f},{pad:.2f}) {" ".join(flip_parts)}"'.strip()
                defs_html = f"<defs>{''.join(defs)}</defs>" if defs else ""
                # Rotate wrapper matches exact shape box center (x + w/2, y + h/2)
                svg_style = (
                    f"position:absolute;left:{x - pad:.2f}px;top:{y - pad:.2f}px;"
                    f"width:{svg_w:.2f}px;height:{svg_h:.2f}px;overflow:visible;pointer-events:none;{tx_transform}"
                )
                parts.append(
                    f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {svg_w:.2f} {svg_h:.2f}" style="{svg_style}">'
                    f'{defs_html}<g {g_transform}>{"".join(path_tags)}</g></svg>'
                )

        # --- Text layer ---
        tx_body = sp.find("p:txBody", NS)
        if tx_body is not None and not is_connector:
            # Check if there is any non-empty text, slidenum field, or OMML math
            has_text = (
                any((t.text or "") for t in tx_body.findall(".//a:t", NS))
                or any(f.get("type", "").lower() == "slidenum" for f in tx_body.findall(".//a:fld", NS))
                or any(local_name(el.tag) in ("oMath", "oMathPara") for el in tx_body.iter())
            )
            if has_text:
                bp = resolve_body_props(sp, layout_ph, master_ph)
                tr = geom.text_rect
                box_x = x + tr.l
                box_y = y + tr.t
                box_w = max(0.0, tr.r - tr.l)
                box_h = max(0.0, tr.b - tr.t)

                jc = {"t": "flex-start", "ctr": "center", "b": "flex-end"}.get(bp.anchor, "flex-start")
                l_pad, r_pad, t_pad, b_pad = _px(bp.l_ins), _px(bp.r_ins), _px(bp.t_ins), _px(bp.b_ins)

                tx_styles = [
                    "position:absolute",
                    f"left:{box_x:.2f}px",
                    f"top:{box_y:.2f}px",
                    f"width:{box_w:.2f}px",
                    f"height:{box_h:.2f}px",
                    "box-sizing:border-box",
                    f"padding:{t_pad:.2f}px {r_pad:.2f}px {b_pad:.2f}px {l_pad:.2f}px",
                    "display:flex",
                    "flex-direction:column",
                    f"justify-content:{jc}",
                    "overflow:visible",
                ]
                if bp.wrap == "none":
                    tx_styles.append("white-space:nowrap")
                    first_ppr = tx_body.find("a:p/a:pPr", NS)
                    f_pp = resolve_para_props(
                        first_ppr, tx_body, layout_ph, master_ph, master_root, self.pres_root, ph_type, theme, is_shape=True
                    )
                    ai = {"ctr": "center", "r": "flex-end"}.get(f_pp.algn, "flex-start")
                    tx_styles.append(f"align-items:{ai}")
                else:
                    tx_styles.append("white-space:pre-wrap")
                    tx_styles.append("word-wrap:break-word")

                if bp.num_col > 1:
                    tx_styles.append("display:block")
                    tx_styles.append(f"column-count:{bp.num_col}")
                    tx_styles.append(f"column-gap:{_px(bp.spc_col):.2f}px")

                total_rot = (rot_deg + angle_to_deg(bp.rot)) % 360.0
                if abs(total_rot) > 0.01:
                    orig_x = (x + w / 2.0) - box_x
                    orig_y = (y + h / 2.0) - box_y
                    tx_styles.append(f"transform:rotate({total_rot:.3f}deg);transform-origin:{orig_x:.2f}px {orig_y:.2f}px")

                if bp.vert == "eaVert" or bp.vert == "vert":
                    tx_styles.append("writing-mode:vertical-rl")
                elif bp.vert == "vert270":
                    tx_styles.append("writing-mode:vertical-lr")

                p_html = self._render_paragraphs(
                    tx_body, sp, layout_ph, master_ph, master_root, ph_type, theme, slide_display_num,
                    font_scale=bp.font_scale,
                    ln_spc_reduction=bp.ln_spc_reduction,
                )
                parts.append(f'<div style="{";".join(tx_styles)};">{p_html}</div>')

        return "".join(parts)

    def _render_pic(
        self,
        pic: etree._Element,
        part_path: str,
        theme: ThemeColors,
    ) -> str:
        xf = resolve_xfrm(pic, None, None)
        if xf is None:
            return ""
        blip = pic.find("p:blipFill/a:blip", NS)
        if blip is None:
            return ""
        rid = blip.get(f"{R_NS}embed")
        # Prefer embedded vector SVG (<asvg:svgBlip>) when present
        svg_rid = None
        ext_lst = blip.find("a:extLst", NS)
        if ext_lst is not None:
            for sub in ext_lst.iter():
                if local_name(sub.tag) == "svgBlip":
                    svg_rid = sub.get(f"{R_NS}embed")
                    if svg_rid:
                        break
        uri = self._media_data_uri(part_path, svg_rid) if svg_rid else None
        if not uri and rid:
            uri = self._media_data_uri(part_path, rid)
        if not uri:
            return ""

        x, y, w, h = _px(xf.x), _px(xf.y), _px(xf.cx), _px(xf.cy)
        transforms: list[str] = []
        rot_deg = angle_to_deg(xf.rot)
        if abs(rot_deg) > 0.01:
            transforms.append(f"rotate({rot_deg:.3f}deg)")
        if xf.flip_h or xf.flip_v:
            transforms.append(f"scale({-1 if xf.flip_h else 1},{-1 if xf.flip_v else 1})")

        container_styles = [
            "position:absolute",
            f"left:{x:.2f}px",
            f"top:{y:.2f}px",
            f"width:{w:.2f}px",
            f"height:{h:.2f}px",
            "overflow:hidden",
            "box-sizing:border-box",
        ]
        if transforms:
            container_styles.append(f"transform:{' '.join(transforms)};transform-origin:center center")

        # Opacity from alphaModFix
        amf = blip.find("a:alphaModFix", NS)
        if amf is not None and amf.get("amt"):
            op = float(amf.get("amt", "100000")) / 100_000.0
            container_styles.append(f"opacity:{op:.4f}")

        # Optional border
        sp_pr = pic.find("p:spPr", NS)
        if sp_pr is not None:
            ln = sp_pr.find("a:ln", NS)
            if ln is not None and ln.find("a:noFill", NS) is None:
                c = theme.resolve_fill_color(ln)
                if c is not None:
                    bw = _px(int(ln.get("w", "9525")))
                    container_styles.append(f"border:{bw:.2f}px solid {c.to_css()}")

            prst = sp_pr.find("a:prstGeom", NS)
            if prst is not None:
                pname = prst.get("prst", "rect")
                if pname == "ellipse":
                    container_styles.append("border-radius:50%")
                elif pname != "rect":
                    pgeom = evaluate_geometry(prst, None, w, h)
                    if pgeom.paths:
                        clip_d = " ".join(ps.d for ps in pgeom.paths if ps.fill_mode != "none") or pgeom.paths[0].d
                        container_styles.append(f"clip-path:path('{clip_d}')")

        # Crop (<a:srcRect l t r b> in 1/100000ths)
        src_rect = pic.find("p:blipFill/a:srcRect", NS)
        if src_rect is not None:
            l_f = float(src_rect.get("l", "0")) / 100_000.0
            t_f = float(src_rect.get("t", "0")) / 100_000.0
            r_f = float(src_rect.get("r", "0")) / 100_000.0
            b_f = float(src_rect.get("b", "0")) / 100_000.0
            vis_w = max(0.001, 1.0 - l_f - r_f)
            vis_h = max(0.001, 1.0 - t_f - b_f)
            img_styles = [
                "position:absolute",
                f"width:{100.0 / vis_w:.4f}%",
                f"height:{100.0 / vis_h:.4f}%",
                f"left:{-l_f / vis_w * 100.0:.4f}%",
                f"top:{-t_f / vis_h * 100.0:.4f}%",
                "max-width:none",
                "max-height:none",
                "display:block",
            ]
        else:
            img_styles = [
                "width:100%",
                "height:100%",
                "display:block",
            ]

        return f'<div style="{";".join(container_styles)};"><img src="{uri}" style="{";".join(img_styles)};" alt=""/></div>'

    def _render_graphic_frame(
        self,
        gf: etree._Element,
        part_path: str,
        master_root: etree._Element | None,
        theme_root: etree._Element | None,
        theme: ThemeColors,
        slide_display_num: int,
    ) -> str:
        # Dispatch embedded OOXML chart if present
        chart_el = gf.find(".//c:chart", NS)
        if chart_el is not None:
            xf = resolve_xfrm(gf, None, None)
            rid = chart_el.get(f"{R_NS}id")
            if xf is not None and rid:
                target = self.pkg.resolve_rel(part_path, rid)
                if target and self.pkg.has(target):
                    x, y, w, h = _px(xf.x), _px(xf.y), _px(xf.cx), _px(xf.cy)
                    chart_root = self.pkg.get_xml(target)
                    svg_str = render_chart_svg(chart_root, theme, max(w, 10.0), max(h, 10.0))
                    if svg_str:
                        return (
                            f'<div style="position:absolute;left:{x:.2f}px;top:{y:.2f}px;'
                            f'width:{w:.2f}px;height:{h:.2f}px;overflow:visible;">{svg_str}</div>'
                        )
            return ""
        return self._render_table(gf, master_root, theme_root, theme, slide_display_num)

    def _render_table(
        self,
        gf: etree._Element,
        master_root: etree._Element | None,
        theme_root: etree._Element | None,
        theme: ThemeColors,
        slide_display_num: int,
    ) -> str:
        xf = resolve_xfrm(gf, None, None)
        tbl = gf.find(".//a:tbl", NS)
        if xf is None or tbl is None:
            return ""

        x, y, w, h = _px(xf.x), _px(xf.y), _px(xf.cx), _px(xf.cy)
        tbl_pr = tbl.find("a:tblPr", NS)
        style_id_el = tbl_pr.find("a:tableStyleId", NS) if tbl_pr is not None else None
        style_id = style_id_el.text.strip() if style_id_el is not None and style_id_el.text else None

        grid_cols = [int(gc.get("w", "0")) for gc in tbl.findall("a:tblGrid/a:gridCol", NS)]
        rows = tbl.findall("a:tr", NS)
        num_rows = len(rows)
        num_cols = len(grid_cols) if grid_cols else (len(rows[0].findall("a:tc", NS)) if rows else 0)
        if num_rows == 0 or num_cols == 0:
            return ""

        # Compute col widths scaling if grid sums differently from xfrm cx
        grid_sum = sum(grid_cols)
        if grid_sum > 0 and xf.cx > 0 and abs(grid_sum - xf.cx) > 1000:
            col_px = [_px(cw * xf.cx / grid_sum) for cw in grid_cols]
        elif grid_cols:
            col_px = [_px(cw) for cw in grid_cols]
        else:
            col_px = [w / num_cols] * num_cols

        colgroup = "<colgroup>" + "".join(f'<col style="width:{cw:.2f}px;"/>' for cw in col_px) + "</colgroup>"

        def border_css(b: BorderSpec) -> str:
            if b.is_none or b.color is None:
                return "none"
            style = "solid"
            if b.dash in ("dot", "sysDot"):
                style = "dotted"
            elif b.dash and "dash" in b.dash.lower():
                style = "dashed"
            return f"{max(0.5, _px(b.width_emu)):.2f}px {style} {b.color.to_css()}"

        tbody_rows: list[str] = []
        for r_idx, tr in enumerate(rows):
            rh = _px(int(tr.get("h", "0")))
            cells_html: list[str] = []
            tcs = tr.findall("a:tc", NS)
            for c_idx, tc in enumerate(tcs):
                if tc.get("hMerge") in ("1", "true") or tc.get("vMerge") in ("1", "true"):
                    continue
                col_span = max(1, int(tc.get("gridSpan", "1")))
                row_span = max(1, int(tc.get("rowSpan", "1")))
                tc_pr = tc.find("a:tcPr", NS)

                cs = self.table_styles.resolve_cell(
                    style_id, tbl_pr, tc_pr, theme,
                    row_idx=r_idx, col_idx=c_idx,
                    num_rows=num_rows, num_cols=num_cols,
                    row_span=row_span, col_span=col_span,
                    theme_root=theme_root,
                )

                # Padding defaults per ECMA-376 ST_Coordinate32 for table cells
                mar_l = _px(int(tc_pr.get("marL", "91440"))) if tc_pr is not None and "marL" in tc_pr.attrib else _px(91440)
                mar_r = _px(int(tc_pr.get("marR", "91440"))) if tc_pr is not None and "marR" in tc_pr.attrib else _px(91440)
                mar_t = _px(int(tc_pr.get("marT", "45720"))) if tc_pr is not None and "marT" in tc_pr.attrib else _px(45720)
                mar_b = _px(int(tc_pr.get("marB", "45720"))) if tc_pr is not None and "marB" in tc_pr.attrib else _px(45720)
                anchor = tc_pr.get("anchor", "t") if tc_pr is not None else "t"
                v_algn = {"t": "top", "ctr": "middle", "b": "bottom"}.get(anchor, "top")

                td_styles = [
                    "box-sizing:border-box",
                    f"padding:{mar_t:.2f}px {mar_r:.2f}px {mar_b:.2f}px {mar_l:.2f}px",
                    f"vertical-align:{v_algn}",
                    f"border-left:{border_css(cs.left)}",
                    f"border-right:{border_css(cs.right)}",
                    f"border-top:{border_css(cs.top)}",
                    f"border-bottom:{border_css(cs.bottom)}",
                ]
                if cs.fill is not None:
                    td_styles.append(f"background:{cs.fill.to_css()}")

                spans = ""
                if col_span > 1:
                    spans += f' colspan="{col_span}"'
                if row_span > 1:
                    spans += f' rowspan="{row_span}"'

                tx_body = tc.find("a:txBody", NS)
                inner = ""
                if tx_body is not None:
                    inner = self._render_paragraphs(
                        tx_body, None, None, None, master_root, None, theme, slide_display_num,
                        table_tx_style=cs.tx_style,
                        default_bold=cs.default_bold,
                        default_color=cs.default_color,
                        wrap_text=True,
                    )
                cells_html.append(f'<td{spans} style="{";".join(td_styles)};">{inner}</td>')

            tr_style = f' style="height:{rh:.2f}px;"' if rh > 0 else ""
            tbody_rows.append(f'<tr{tr_style}>{"".join(cells_html)}</tr>')

        table_style = (
            f"position:absolute;left:{x:.2f}px;top:{y:.2f}px;width:{sum(col_px):.2f}px;"
            f"border-collapse:collapse;table-layout:fixed;"
        )
        return f'<table style="{table_style}">{colgroup}<tbody>{"".join(tbody_rows)}</tbody></table>'

    def _render_group(
        self,
        grp: etree._Element,
        part_path: str,
        layout_root: etree._Element | None,
        master_root: etree._Element | None,
        theme_root: etree._Element | None,
        theme: ThemeColors,
        slide_display_num: int,
    ) -> str:
        xf = grp.find("p:grpSpPr/a:xfrm", NS)
        if xf is None:
            inner = self._render_sp_tree_children(
                grp, part_path, layout_root, master_root, theme_root, theme, slide_display_num, skip_ph=False
            )
            return f'<div style="position:absolute;inset:0;">{inner}</div>'

        off = xf.find("a:off", NS)
        ext = xf.find("a:ext", NS)
        choff = xf.find("a:chOff", NS)
        chext = xf.find("a:chExt", NS)
        if off is None or ext is None:
            return ""
        gx, gy = _px(int(off.get("x", "0"))), _px(int(off.get("y", "0")))
        gw, gh = _px(int(ext.get("cx", "0"))), _px(int(ext.get("cy", "0")))
        cx0 = _px(int(choff.get("x", "0"))) if choff is not None else gx
        cy0 = _px(int(choff.get("y", "0"))) if choff is not None else gy
        cw0 = _px(int(chext.get("cx", "0"))) if chext is not None else gw
        ch0 = _px(int(chext.get("cy", "0"))) if chext is not None else gh

        sx = (gw / cw0) if cw0 > 0 else 1.0
        sy = (gh / ch0) if ch0 > 0 else 1.0
        rot_deg = angle_to_deg(xf.get("rot", "0"))
        flip_h = xf.get("flipH") in ("1", "true")
        flip_v = xf.get("flipV") in ("1", "true")

        outer_t = []
        if abs(rot_deg) > 0.01:
            outer_t.append(f"rotate({rot_deg:.3f}deg)")
        if flip_h or flip_v:
            outer_t.append(f"scale({-1 if flip_h else 1},{-1 if flip_v else 1})")
        outer_style = (
            f"position:absolute;left:{gx:.2f}px;top:{gy:.2f}px;width:{gw:.2f}px;height:{gh:.2f}px;"
            + (f"transform:{' '.join(outer_t)};transform-origin:center center;" if outer_t else "")
        )
        inner_style = (
            f"position:absolute;left:0;top:0;width:{cw0:.2f}px;height:{ch0:.2f}px;"
            f"transform:scale({sx:.5f},{sy:.5f}) translate({-cx0:.2f}px,{-cy0:.2f}px);transform-origin:0 0;"
        )
        inner = self._render_sp_tree_children(
            grp, part_path, layout_root, master_root, theme_root, theme, slide_display_num, skip_ph=False
        )
        return f'<div style="{outer_style}"><div style="{inner_style}">{inner}</div></div>'

    def _render_sp_tree_children(
        self,
        parent: etree._Element,
        part_path: str,
        layout_root: etree._Element | None,
        master_root: etree._Element | None,
        theme_root: etree._Element | None,
        theme: ThemeColors,
        slide_display_num: int,
        *,
        skip_ph: bool,
    ) -> str:
        out: list[str] = []
        for ch in parent:
            tag = local_name(ch.tag)
            if tag == "sp":
                if skip_ph and get_placeholder_info(ch) is not None:
                    continue
                out.append(self._render_shape(ch, part_path, layout_root, master_root, theme_root, theme, slide_display_num))
            elif tag == "cxnSp":
                out.append(
                    self._render_shape(ch, part_path, layout_root, master_root, theme_root, theme, slide_display_num, is_connector=True)
                )
            elif tag == "pic":
                out.append(self._render_pic(ch, part_path, theme))
            elif tag == "graphicFrame":
                out.append(self._render_graphic_frame(ch, part_path, master_root, theme_root, theme, slide_display_num))
            elif tag == "grpSp":
                out.append(self._render_group(ch, part_path, layout_root, master_root, theme_root, theme, slide_display_num))
            elif tag == "AlternateContent":
                choice = _find_child(ch, "Choice")
                fallback = _find_child(ch, "Fallback")
                # Prefer Choice when it contains OMML math equations (<a14:m>/<m:oMath>)
                has_math = choice is not None and any(
                    local_name(el.tag) in ("oMath", "oMathPara") for el in choice.iter()
                )
                if has_math:
                    branch = choice
                else:
                    branch = fallback if fallback is not None else choice
                if branch is not None:
                    out.append(
                        self._render_sp_tree_children(
                            branch, part_path, layout_root, master_root, theme_root, theme, slide_display_num, skip_ph=skip_ph
                        )
                    )
        return "".join(out)

    def render_slide_inner(self, slide_num: int) -> str:
        """Return HTML ``<div>`` representing a single slide at exact 96 DPI CSS dimensions."""
        slide_path = self.pkg.slide_path(slide_num)
        slide_root = self.pkg.get_xml(slide_path)
        layout_path = self.pkg.get_slide_layout(slide_path)
        layout_root = self.pkg.get_xml(layout_path) if layout_path and self.pkg.has(layout_path) else None
        master_path = self.pkg.get_slide_master(layout_path)
        master_root = self.pkg.get_xml(master_path) if master_path and self.pkg.has(master_path) else None
        theme_path = self.pkg.get_theme(master_path)
        theme_root = self.pkg.get_xml(theme_path) if theme_path and self.pkg.has(theme_path) else None

        master_clr_map = master_root.find("p:clrMap", NS) if master_root is not None else None
        layout_clr_map_ovr = layout_root.find("p:clrMapOvr", NS) if layout_root is not None else None
        slide_clr_map_ovr = slide_root.find("p:clrMapOvr", NS)
        theme = ThemeColors.from_xml(theme_root, master_clr_map, layout_clr_map_ovr, slide_clr_map_ovr)
        display_num = self.first_slide_num + slide_num - 1

        bg_css = self._render_background(
            slide_root, slide_path, layout_root, layout_path, master_root, master_path, theme_root, theme
        )
        layers: list[str] = []

        slide_show_master = slide_root.get("showMasterSp", "1") not in ("0", "false")
        layout_show_master = layout_root.get("showMasterSp", "1") not in ("0", "false") if layout_root is not None else True

        # 1. Master non-placeholder shapes
        if slide_show_master and layout_show_master and master_root is not None and master_path is not None:
            mst = master_root.find("p:cSld/p:spTree", NS)
            if mst is not None:
                layers.append(
                    self._render_sp_tree_children(
                        mst, master_path, None, None, theme_root, theme, display_num, skip_ph=True
                    )
                )

        # 2. Layout non-placeholder shapes
        if slide_show_master and layout_root is not None and layout_path is not None:
            lst = layout_root.find("p:cSld/p:spTree", NS)
            if lst is not None:
                layers.append(
                    self._render_sp_tree_children(
                        lst, layout_path, None, master_root, theme_root, theme, display_num, skip_ph=True
                    )
                )

        # 3. Slide shapes (with full placeholder inheritance)
        sst = slide_root.find("p:cSld/p:spTree", NS)
        if sst is not None:
            layers.append(
                self._render_sp_tree_children(
                    sst, slide_path, layout_root, master_root, theme_root, theme, display_num, skip_ph=False
                )
            )

        return (
            f'<div class="slide" style="position:relative;width:{self.css_w:.2f}px;height:{self.css_h:.2f}px;'
            f'overflow:hidden;{bg_css}">{"".join(layers)}</div>'
        )

    def build_slide_html(self, slide_num: int) -> str:
        inner = self.render_slide_inner(slide_num)
        return (
            "<!DOCTYPE html><html><head><meta charset=\"utf-8\">"
            "<style>"
            "*{box-sizing:border-box;}"
            "html,body{margin:0;padding:0;overflow:hidden;background:#ffffff;"
            "-webkit-font-smoothing:antialiased;text-rendering:geometricPrecision;}"
            "p{margin:0;padding:0;}"
            "</style></head><body>"
            f"{inner}</body></html>"
        )

    def build_grid_html(self, slide_nums: list[int], cols: int = 2, gap: int = 20, pad: int = 24) -> tuple[str, int, int]:
        """Return ``(html, css_width, css_height)`` for a contact sheet of slides."""
        cols = max(1, cols)
        rows = (len(slide_nums) + cols - 1) // cols
        label_h = 24
        cell_w = self.css_w
        cell_h = self.css_h + label_h
        # Render thumbnails scaled to ~640px wide per cell for clean layout
        thumb_w = 480.0
        thumb_scale = thumb_w / self.css_w
        thumb_h = self.css_h * thumb_scale

        total_w = int(math.ceil(pad * 2 + cols * thumb_w + (cols - 1) * gap))
        total_h = int(math.ceil(pad * 2 + rows * (thumb_h + label_h) + (rows - 1) * gap))

        cells: list[str] = []
        for snum in slide_nums:
            inner = self.render_slide_inner(snum)
            cells.append(
                f'<div style="width:{thumb_w:.2f}px;">'
                f'<div style="width:{thumb_w:.2f}px;height:{thumb_h:.2f}px;overflow:hidden;'
                f'background:#fff;box-shadow:0 1px 4px rgba(0,0,0,0.18);border:1px solid #d0d0d0;">'
                f'<div style="transform:scale({thumb_scale:.6f});transform-origin:0 0;">{inner}</div>'
                f'</div>'
                f'<div style="height:{label_h}px;line-height:{label_h}px;text-align:center;'
                f'font-family:Arial,sans-serif;font-size:13px;color:#333;">Slide {snum}</div>'
                f'</div>'
            )

        doc = (
            "<!DOCTYPE html><html><head><meta charset=\"utf-8\">"
            "<style>"
            "*{box-sizing:border-box;}"
            "html,body{margin:0;padding:0;background:#efefef;overflow:hidden;"
            "-webkit-font-smoothing:antialiased;}"
            "p{margin:0;padding:0;}"
            f".grid{{display:grid;grid-template-columns:repeat({cols},{thumb_w:.2f}px);"
            f"gap:{gap}px;padding:{pad}px;width:{total_w}px;}}"
            "</style></head><body>"
            f'<div class="grid">{"".join(cells)}</div></body></html>'
        )
        return doc, total_w, total_h

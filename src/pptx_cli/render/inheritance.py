"""Full 4-level OOXML placeholder & text style inheritance resolver.

Cascade order (highest to lowest priority):
  slide element -> layout placeholder -> master placeholder
    -> master txStyles (titleStyle / bodyStyle / otherStyle)
    -> presentation defaultTextStyle -> OOXML specification defaults.

Every property (position, bodyPr, pPr, rPr) merges *attribute-by-attribute*
rather than stopping at the first non-empty XML node.
"""

from __future__ import annotations

from dataclasses import dataclass, field

from lxml import etree

from pptx_cli.package import NS, local_name
from pptx_cli.render.colors import Color, ThemeColors


def _normalize_ph_type(ph_type: str | None) -> str | None:
    if not ph_type:
        return None
    if ph_type == "ctrTitle":
        return "title"
    if ph_type == "subTitle":
        return "body"
    return ph_type


def get_placeholder_info(sp: etree._Element) -> tuple[str | None, str | None] | None:
    ph = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
    if ph is None:
        return None
    return (ph.get("type"), ph.get("idx"))


def find_placeholder(
    container_root: etree._Element | None,
    ph_type: str | None,
    ph_idx: str | None,
    *,
    prefer_type: bool = False,
) -> etree._Element | None:
    """Locate matching placeholder ``<p:sp>`` inside a layout or master XML root."""
    if container_root is None:
        return None
    sp_tree = container_root.find("p:cSld/p:spTree", NS)
    if sp_tree is None:
        return None

    candidates: list[tuple[etree._Element, str | None, str | None]] = []
    for sp in sp_tree.findall("p:sp", NS):
        info = get_placeholder_info(sp)
        if info is not None:
            candidates.append((sp, info[0], info[1]))

    norm_type = _normalize_ph_type(ph_type)

    def match_by_idx() -> etree._Element | None:
        if ph_idx is None:
            return None
        for sp, _t, idx in candidates:
            if idx == ph_idx:
                return sp
        return None

    def match_by_type() -> etree._Element | None:
        if not ph_type:
            return None
        # Exact type match first
        for sp, t, _idx in candidates:
            if t == ph_type:
                return sp
        # Normalized match (ctrTitle <-> title, subTitle <-> body)
        for sp, t, _idx in candidates:
            if _normalize_ph_type(t) == norm_type:
                return sp
        return None

    if prefer_type:
        m = match_by_type()
        return m if m is not None else match_by_idx()
    m = match_by_idx()
    return m if m is not None else match_by_type()


def _get_tx_style_group(
    master_root: etree._Element | None,
    ph_type: str | None,
    *,
    is_shape: bool = True,
) -> etree._Element | None:
    if master_root is None:
        return None
    if ph_type is None and not is_shape:
        return None
    tx_styles = master_root.find("p:txStyles", NS)
    if tx_styles is None:
        return None
    if ph_type is None:
        return tx_styles.find("p:otherStyle", NS)
    norm = _normalize_ph_type(ph_type)
    if norm == "title":
        return tx_styles.find("p:titleStyle", NS)
    if norm == "body":
        return tx_styles.find("p:bodyStyle", NS)
    return tx_styles.find("p:otherStyle", NS)


def _find_child(elem: etree._Element | None, tag_local: str) -> etree._Element | None:
    if elem is None:
        return None
    for ch in elem:
        if local_name(ch.tag) == tag_local:
            return ch
    return None


def _lvl_tag(lvl: int) -> str:
    return f"lvl{max(1, min(9, lvl + 1))}pPr"


@dataclass
class BoxXfrm:
    x: int = 0
    y: int = 0
    cx: int = 0
    cy: int = 0
    rot: int = 0
    flip_h: bool = False
    flip_v: bool = False


def resolve_xfrm(
    sp: etree._Element,
    layout_ph: etree._Element | None,
    master_ph: etree._Element | None,
    *,
    is_group: bool = False,
) -> BoxXfrm | None:
    """Resolve transform from element -> layout placeholder -> master placeholder."""
    def extract(el: etree._Element | None) -> etree._Element | None:
        if el is None:
            return None
        if is_group:
            return el.find("p:grpSpPr/a:xfrm", NS)
        tag = local_name(el.tag)
        if tag == "graphicFrame":
            return el.find("p:xfrm", NS)
        return el.find("p:spPr/a:xfrm", NS)

    xf = extract(sp)
    if xf is None or xf.find("a:off", NS) is None or xf.find("a:ext", NS) is None:
        xf_l = extract(layout_ph)
        if xf_l is not None and xf_l.find("a:off", NS) is not None and xf_l.find("a:ext", NS) is not None:
            xf = xf_l
        else:
            xf_m = extract(master_ph)
            if xf_m is not None and xf_m.find("a:off", NS) is not None and xf_m.find("a:ext", NS) is not None:
                xf = xf_m
    if xf is None:
        return None
    off = xf.find("a:off", NS)
    ext = xf.find("a:ext", NS)
    if off is None or ext is None:
        return None
    return BoxXfrm(
        x=int(off.get("x", "0")),
        y=int(off.get("y", "0")),
        cx=int(ext.get("cx", "0")),
        cy=int(ext.get("cy", "0")),
        rot=int(xf.get("rot", "0")),
        flip_h=xf.get("flipH") in ("1", "true"),
        flip_v=xf.get("flipV") in ("1", "true"),
    )


@dataclass
class BodyProps:
    l_ins: int = 91_440   # 0.1 in
    r_ins: int = 91_440
    t_ins: int = 45_720   # 0.05 in
    b_ins: int = 45_720
    anchor: str = "t"     # t | ctr | b
    wrap: str = "square"  # square | none
    vert: str = "horz"    # horz | vert | vert270 | eaVert | mongolianVert
    rot: int = 0
    font_scale: float = 1.0
    ln_spc_reduction: float = 0.0
    num_col: int = 1
    spc_col: int = 0


def resolve_body_props(
    sp: etree._Element,
    layout_ph: etree._Element | None,
    master_ph: etree._Element | None,
) -> BodyProps:
    """Merge ``<a:bodyPr>`` attributes across master -> layout -> slide."""
    bp = BodyProps()
    chain = [master_ph, layout_ph, sp]
    for el in chain:
        if el is None:
            continue
        node = el.find("p:txBody/a:bodyPr", NS)
        if node is None:
            continue
        if "lIns" in node.attrib:
            bp.l_ins = int(node.attrib["lIns"])
        if "rIns" in node.attrib:
            bp.r_ins = int(node.attrib["rIns"])
        if "tIns" in node.attrib:
            bp.t_ins = int(node.attrib["tIns"])
        if "bIns" in node.attrib:
            bp.b_ins = int(node.attrib["bIns"])
        if "anchor" in node.attrib:
            bp.anchor = node.attrib["anchor"]
        if "wrap" in node.attrib:
            bp.wrap = node.attrib["wrap"]
        if "vert" in node.attrib:
            bp.vert = node.attrib["vert"]
        if "rot" in node.attrib:
            bp.rot = int(node.attrib["rot"])
        if "numCol" in node.attrib:
            bp.num_col = max(1, int(node.attrib["numCol"]))
        if "spcCol" in node.attrib:
            bp.spc_col = int(node.attrib["spcCol"])
        norm = node.find("a:normAutofit", NS)
        if norm is not None:
            if "fontScale" in norm.attrib:
                bp.font_scale = float(norm.attrib["fontScale"]) / 100_000.0
            if "lnSpcReduction" in norm.attrib:
                bp.ln_spc_reduction = float(norm.attrib["lnSpcReduction"]) / 100_000.0
    return bp


@dataclass
class ParaProps:
    algn: str = "l"               # l | ctr | r | just | dist
    mar_l: int = 0
    mar_r: int = 0
    indent: int = 0
    ln_spc_pct: float | None = None
    ln_spc_pts: float | None = None
    spc_bef_pts: float | None = None
    spc_bef_pct: float | None = None
    spc_aft_pts: float | None = None
    spc_aft_pct: float | None = None
    bu_none: bool = False
    bu_char: str | None = None
    bu_auto_type: str | None = None
    bu_auto_start: int = 1
    bu_font: str | None = None
    bu_color: Color | None = None
    bu_sz_pct: float | None = None
    bu_sz_pts: float | None = None


@dataclass
class RunProps:
    sz_pt: float = 18.0
    bold: bool = False
    italic: bool = False
    underline: str = "none"
    strike: str = "noStrike"
    baseline: int = 0
    spc_pt: float = 0.0
    cap: str = "none"
    color: Color = field(default_factory=lambda: Color(0, 0, 0, 1.0))
    latin_font: str | None = None
    ea_font: str | None = None
    cs_font: str | None = None
    highlight: Color | None = None
    outline_color: Color | None = None
    outline_pt: float = 0.0


def _style_chain_for_ppr(
    para_ppr: etree._Element | None,
    tx_body: etree._Element | None,
    layout_ph: etree._Element | None,
    master_ph: etree._Element | None,
    master_root: etree._Element | None,
    pres_root: etree._Element | None,
    ph_type: str | None,
    lvl: int,
    *,
    is_shape: bool = True,
) -> list[etree._Element]:
    """Return ordered list of ``pPr`` nodes from LOWEST to HIGHEST priority."""
    lt = _lvl_tag(lvl)
    low_to_high: list[etree._Element | None] = []

    if pres_root is not None:
        dts = pres_root.find("p:defaultTextStyle", NS)
        if dts is not None:
            low_to_high.append(dts.find("a:defPPr", NS))
            low_to_high.append(dts.find(f"a:{lt}", NS))

    tx_style = _get_tx_style_group(master_root, ph_type, is_shape=is_shape)
    if tx_style is not None:
        low_to_high.append(tx_style.find("a:defPPr", NS))
        low_to_high.append(tx_style.find(f"a:{lt}", NS))

    for el in (master_ph, layout_ph):
        if el is not None:
            ls = el.find("p:txBody/a:lstStyle", NS)
            if ls is not None:
                low_to_high.append(ls.find("a:defPPr", NS))
                low_to_high.append(ls.find(f"a:{lt}", NS))

    if tx_body is not None:
        ls = tx_body.find("a:lstStyle", NS)
        if ls is not None:
            low_to_high.append(ls.find("a:defPPr", NS))
            low_to_high.append(ls.find(f"a:{lt}", NS))

    low_to_high.append(para_ppr)
    return [n for n in low_to_high if n is not None]


def resolve_para_props(
    para_ppr: etree._Element | None,
    tx_body: etree._Element | None,
    layout_ph: etree._Element | None,
    master_ph: etree._Element | None,
    master_root: etree._Element | None,
    pres_root: etree._Element | None,
    ph_type: str | None,
    theme: ThemeColors,
    *,
    default_algn: str = "l",
    is_shape: bool = True,
) -> ParaProps:
    lvl = int(para_ppr.get("lvl", "0")) if para_ppr is not None and para_ppr.get("lvl") else 0
    pp = ParaProps(algn=default_algn)
    nodes = _style_chain_for_ppr(
        para_ppr, tx_body, layout_ph, master_ph, master_root, pres_root, ph_type, lvl, is_shape=is_shape
    )
    for node in nodes:
        if "algn" in node.attrib:
            pp.algn = node.attrib["algn"]
        if "marL" in node.attrib:
            pp.mar_l = int(node.attrib["marL"])
        if "marR" in node.attrib:
            pp.mar_r = int(node.attrib["marR"])
        if "indent" in node.attrib:
            pp.indent = int(node.attrib["indent"])

        ln_spc = _find_child(node, "lnSpc")
        if ln_spc is not None:
            sp = _find_child(ln_spc, "spcPct")
            if sp is not None and sp.get("val"):
                pp.ln_spc_pct = float(sp.get("val", "100000")) / 100_000.0
                pp.ln_spc_pts = None
            spt = _find_child(ln_spc, "spcPts")
            if spt is not None and spt.get("val"):
                pp.ln_spc_pts = float(spt.get("val", "0")) / 100.0
                pp.ln_spc_pct = None

        spc_bef = _find_child(node, "spcBef")
        if spc_bef is not None:
            spt = _find_child(spc_bef, "spcPts")
            if spt is not None and spt.get("val"):
                pp.spc_bef_pts = float(spt.get("val", "0")) / 100.0
                pp.spc_bef_pct = None
            sp = _find_child(spc_bef, "spcPct")
            if sp is not None and sp.get("val"):
                pp.spc_bef_pct = float(sp.get("val", "0")) / 100_000.0
                pp.spc_bef_pts = None

        spc_aft = _find_child(node, "spcAft")
        if spc_aft is not None:
            spt = _find_child(spc_aft, "spcPts")
            if spt is not None and spt.get("val"):
                pp.spc_aft_pts = float(spt.get("val", "0")) / 100.0
                pp.spc_aft_pct = None
            sp = _find_child(spc_aft, "spcPct")
            if sp is not None and sp.get("val"):
                pp.spc_aft_pct = float(sp.get("val", "0")) / 100_000.0
                pp.spc_aft_pts = None

        if _find_child(node, "buNone") is not None:
            pp.bu_none = True
            pp.bu_char = None
            pp.bu_auto_type = None
        bu_ch = _find_child(node, "buChar")
        if bu_ch is not None and bu_ch.get("char"):
            pp.bu_none = False
            pp.bu_char = bu_ch.get("char")
            pp.bu_auto_type = None
        bu_auto = _find_child(node, "buAutoNum")
        if bu_auto is not None:
            pp.bu_none = False
            pp.bu_char = None
            pp.bu_auto_type = bu_auto.get("type", "arabicPeriod")
            pp.bu_auto_start = int(bu_auto.get("startAt", "1"))
        bu_f = _find_child(node, "buFont")
        if bu_f is not None and bu_f.get("typeface"):
            pp.bu_font = bu_f.get("typeface")
        bu_c = _find_child(node, "buClr")
        if bu_c is not None:
            c = theme.resolve_fill_color(bu_c)
            if c is None:
                for ch in bu_c:
                    c = theme.resolve_element(ch)
                    if c is not None:
                        break
            if c is not None:
                pp.bu_color = c
        bu_sz_pct = _find_child(node, "buSzPct")
        if bu_sz_pct is not None and bu_sz_pct.get("val"):
            pp.bu_sz_pct = float(bu_sz_pct.get("val", "100000")) / 100_000.0
            pp.bu_sz_pts = None
        bu_sz_pts = _find_child(node, "buSzPts")
        if bu_sz_pts is not None and bu_sz_pts.get("val"):
            pp.bu_sz_pts = float(bu_sz_pts.get("val", "0")) / 100.0
            pp.bu_sz_pct = None

    return pp


def resolve_run_props(
    run_rpr: etree._Element | None,
    para_ppr: etree._Element | None,
    sp: etree._Element | None,
    tx_body: etree._Element | None,
    layout_ph: etree._Element | None,
    master_ph: etree._Element | None,
    master_root: etree._Element | None,
    pres_root: etree._Element | None,
    ph_type: str | None,
    theme: ThemeColors,
    *,
    table_tx_style: etree._Element | None = None,
    default_bold: bool | None = None,
    default_color: Color | None = None,
) -> RunProps:
    """Merge ``rPr`` attributes across full OOXML cascade (low -> high)."""
    tx1_hex = theme.resolve_scheme_hex("tx1")
    base_color = (
        Color(int(tx1_hex[0:2], 16), int(tx1_hex[2:4], 16), int(tx1_hex[4:6], 16), 1.0)
        if tx1_hex
        else Color(0, 0, 0, 1.0)
    )
    rp = RunProps(
        sz_pt=18.0,
        color=base_color,
        latin_font=theme.resolve_font("+mn-lt"),
        ea_font=theme.resolve_font("+mn-ea", script="Jpan"),
        cs_font=theme.resolve_font("+mn-cs"),
    )
    lvl = int(para_ppr.get("lvl", "0")) if para_ppr is not None and para_ppr.get("lvl") else 0
    lt = _lvl_tag(lvl)
    is_shape = sp is not None

    def apply_rpr_node(node: etree._Element) -> None:
        if "sz" in node.attrib:
            rp.sz_pt = float(node.attrib["sz"]) / 100.0
        if "b" in node.attrib:
            rp.bold = node.attrib["b"] in ("1", "true")
        if "i" in node.attrib:
            rp.italic = node.attrib["i"] in ("1", "true")
        if "u" in node.attrib:
            rp.underline = node.attrib["u"]
        if "strike" in node.attrib:
            rp.strike = node.attrib["strike"]
        if "baseline" in node.attrib:
            rp.baseline = int(node.attrib["baseline"])
        if "spc" in node.attrib:
            rp.spc_pt = float(node.attrib["spc"]) / 100.0
        if "cap" in node.attrib:
            rp.cap = node.attrib["cap"]
        has_explicit_fill = False
        if _find_child(node, "noFill") is not None:
            rp.color = Color(0, 0, 0, 0.0)
            has_explicit_fill = True
        else:
            c = theme.resolve_fill_color(node)
            if c is not None:
                rp.color = c
                has_explicit_fill = True
        if _find_child(node, "hlinkClick") is not None:
            if not has_explicit_fill:
                hl_hex = theme.resolve_scheme_hex("hlink")
                if hl_hex:
                    rp.color = Color(int(hl_hex[0:2], 16), int(hl_hex[2:4], 16), int(hl_hex[4:6], 16), 1.0)
            if "u" not in node.attrib:
                rp.underline = "sng"
        latin = _find_child(node, "latin")
        if latin is not None and latin.get("typeface"):
            rp.latin_font = theme.resolve_font(latin.get("typeface"))
        ea = _find_child(node, "ea")
        if ea is not None and ea.get("typeface"):
            rp.ea_font = theme.resolve_font(ea.get("typeface"), script="Jpan")
        cs = _find_child(node, "cs")
        if cs is not None and cs.get("typeface"):
            rp.cs_font = theme.resolve_font(cs.get("typeface"))
        hl = _find_child(node, "highlight")
        if hl is not None:
            for ch in hl:
                hc = theme.resolve_element(ch)
                if hc is not None:
                    rp.highlight = hc
                    break
        ln = _find_child(node, "ln")
        if ln is not None:
            if _find_child(ln, "noFill") is not None:
                rp.outline_color = None
                rp.outline_pt = 0.0
            else:
                oc = theme.resolve_fill_color(ln)
                if oc is not None:
                    rp.outline_color = oc
                    rp.outline_pt = int(ln.get("w", "9525")) / 12_700.0

    def apply_ppr_list_def_rpr(pnodes: list[etree._Element | None]) -> None:
        for pn in pnodes:
            if pn is not None:
                def_rpr = _find_child(pn, "defRPr")
                if def_rpr is not None:
                    apply_rpr_node(def_rpr)

    # 1. Presentation defaultTextStyle
    if pres_root is not None:
        dts = pres_root.find("p:defaultTextStyle", NS)
        if dts is not None:
            apply_ppr_list_def_rpr([dts.find("a:defPPr", NS), dts.find(f"a:{lt}", NS)])

    # 2. Master txStyles (only for shapes — placeholders and non-placeholder shapes)
    tx_style = _get_tx_style_group(master_root, ph_type, is_shape=is_shape)
    if tx_style is not None:
        apply_ppr_list_def_rpr([tx_style.find("a:defPPr", NS), tx_style.find(f"a:{lt}", NS)])

    # 3. Shape p:style/a:fontRef (above defaultTextStyle/otherStyle so e.g. lt1 white text on dark shape wins!)
    if sp is not None:
        fref = sp.find("p:style/a:fontRef", NS)
        if fref is not None:
            idx = fref.get("idx", "minor")
            if idx == "major":
                rp.latin_font = theme.resolve_font("+mj-lt")
                rp.ea_font = theme.resolve_font("+mj-ea", script="Jpan")
            elif idx == "minor":
                rp.latin_font = theme.resolve_font("+mn-lt")
                rp.ea_font = theme.resolve_font("+mn-ea", script="Jpan")
            c = theme.resolve_element(fref)
            if c is not None:
                rp.color = c

    # 4. Table style tcTxStyle + built-in catalog defaults (above defaultTextStyle!)
    if table_tx_style is not None:
        if table_tx_style.get("b") == "on":
            rp.bold = True
        elif table_tx_style.get("b") == "off":
            rp.bold = False
        if table_tx_style.get("i") == "on":
            rp.italic = True
        elif table_tx_style.get("i") == "off":
            rp.italic = False
        for ch in table_tx_style:
            cname = local_name(ch.tag)
            if cname == "fontRef":
                idx = ch.get("idx", "minor")
                if idx == "major":
                    rp.latin_font = theme.resolve_font("+mj-lt")
                    rp.ea_font = theme.resolve_font("+mj-ea", script="Jpan")
                elif idx == "minor":
                    rp.latin_font = theme.resolve_font("+mn-lt")
                    rp.ea_font = theme.resolve_font("+mn-ea", script="Jpan")
                fc = theme.resolve_element(ch)
                if fc is not None:
                    rp.color = fc
            elif cname in ("schemeClr", "srgbClr", "prstClr", "sysClr", "scrgbClr", "hslClr"):
                fc = theme.resolve_element(ch)
                if fc is not None:
                    rp.color = fc
    if default_bold is not None:
        rp.bold = default_bold
    if default_color is not None:
        rp.color = default_color

    # 5. Master placeholder lstStyle -> layout placeholder lstStyle -> slide lstStyle -> para pPr defRPr -> run rPr
    high_pnodes: list[etree._Element | None] = []
    for el in (master_ph, layout_ph):
        if el is not None:
            ls = el.find("p:txBody/a:lstStyle", NS)
            if ls is not None:
                high_pnodes.append(ls.find("a:defPPr", NS))
                high_pnodes.append(ls.find(f"a:{lt}", NS))
    if tx_body is not None:
        ls = tx_body.find("a:lstStyle", NS)
        if ls is not None:
            high_pnodes.append(ls.find("a:defPPr", NS))
            high_pnodes.append(ls.find(f"a:{lt}", NS))
    high_pnodes.append(para_ppr)
    apply_ppr_list_def_rpr(high_pnodes)

    if run_rpr is not None:
        apply_rpr_node(run_rpr)

    return rp


def font_family_css(rp: RunProps) -> str:
    """Build clean CSS font-family stack with sensible fallbacks."""
    parts: list[str] = []
    for f in (rp.latin_font, rp.ea_font, rp.cs_font):
        if f and f not in parts:
            parts.append(f)
    if not parts:
        parts.append("Arial")
    # Append CJK + generic sans fallback so Japanese/Unicode glyphs never break
    quoted = [f"'{p}'" if (" " in p or not p.isascii()) else p for p in parts]
    quoted.extend(["'Hiragino Sans'", "'Yu Gothic UI'", "'Meiryo'", "sans-serif"])
    return ", ".join(quoted)

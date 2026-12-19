"""PowerPoint table style parser and built-in Office style catalog.

Resolves table cell fills, borders, and text styles across:
  wholeTbl -> band1H/band2H/band1V/band2V -> firstCol/lastCol
    -> firstRow/lastRow -> explicit cell <a:tcPr> overrides.

Includes built-in PowerPoint table style GUIDs that PowerPoint often omits
from ``ppt/tableStyles.xml`` (most notably ``{5940675A-B579-460E-94D1-54222C63F5DA}``
"No Style, Table Grid").
"""

from __future__ import annotations

from dataclasses import dataclass, field

from lxml import etree

from pptx_cli.package import NS, local_name
from pptx_cli.render.colors import Color, ThemeColors


@dataclass
class BorderSpec:
    width_emu: int = 0
    color: Color | None = None
    dash: str | None = None

    @property
    def is_none(self) -> bool:
        return self.color is None or self.width_emu <= 0


@dataclass
class ResolvedCellStyle:
    fill: Color | None = None
    left: BorderSpec = field(default_factory=BorderSpec)
    right: BorderSpec = field(default_factory=BorderSpec)
    top: BorderSpec = field(default_factory=BorderSpec)
    bottom: BorderSpec = field(default_factory=BorderSpec)
    tx_style: etree._Element | None = None
    default_bold: bool | None = None
    default_color: Color | None = None


def _parse_ln_border(ln: etree._Element | None, theme: ThemeColors) -> BorderSpec | None:
    """Parse an ``<a:ln>`` border element. Returns ``None`` if absent."""
    if ln is None:
        return None
    for ch in ln:
        if local_name(ch.tag) == "noFill":
            return BorderSpec(width_emu=0, color=None)
    w = int(ln.get("w", "12700"))  # default 1pt if solidFill present without w
    col = theme.resolve_fill_color(ln)
    if col is None:
        return BorderSpec(width_emu=0, color=None)
    dash_el = ln.find("a:prstDash", NS)
    dash = dash_el.get("val") if dash_el is not None else None
    return BorderSpec(width_emu=w, color=col, dash=dash)


def _resolve_fill_ref(
    fill_ref: etree._Element | None,
    theme: ThemeColors,
    theme_root: etree._Element | None,
) -> Color | None:
    if fill_ref is None:
        return None
    idx = int(fill_ref.get("idx", "0"))
    if idx <= 0:
        return None
    ph_clr = theme.resolve_element(fill_ref)
    if theme_root is not None:
        lst = theme_root.find(".//a:fmtScheme/a:fillStyleLst", NS)
        if lst is not None and 1 <= idx <= len(lst):
            st = lst[idx - 1]
            c = theme.resolve_element(st, ph_clr=ph_clr)
            if c is not None:
                return c
            if local_name(st.tag) == "gradFill":
                gs = st.find("a:gsLst/a:gs", NS)
                if gs is not None:
                    return theme.resolve_element(gs, ph_clr=ph_clr)
    return ph_clr


def _resolve_ln_ref(
    ln_ref: etree._Element | None,
    theme: ThemeColors,
    theme_root: etree._Element | None,
) -> BorderSpec | None:
    if ln_ref is None:
        return None
    idx = int(ln_ref.get("idx", "0"))
    if idx <= 0:
        return None
    ph_clr = theme.resolve_element(ln_ref)
    if theme_root is not None:
        lst = theme_root.find(".//a:fmtScheme/a:lnStyleLst", NS)
        if lst is not None and 1 <= idx <= len(lst):
            ln = lst[idx - 1]
            w = int(ln.get("w", "12700"))
            col = theme.resolve_fill_color(ln, ph_clr=ph_clr) or ph_clr
            dash_el = ln.find("a:prstDash", NS)
            dash = dash_el.get("val") if dash_el is not None else None
            if col is not None:
                return BorderSpec(width_emu=w, color=col, dash=dash)
    if ph_clr is not None:
        return BorderSpec(width_emu=12_700, color=ph_clr)
    return None


def _apply_tc_style(
    cs: ResolvedCellStyle,
    tc_style: etree._Element | None,
    theme: ThemeColors,
    theme_root: etree._Element | None,
    *,
    is_first_row: bool,
    is_last_row: bool,
    is_first_col: bool,
    is_last_col: bool,
) -> None:
    if tc_style is None:
        return
    fill_el = tc_style.find("a:fill", NS)
    if fill_el is not None:
        if fill_el.find("a:noFill", NS) is not None:
            cs.fill = None
        else:
            c = theme.resolve_fill_color(fill_el)
            if c is not None:
                cs.fill = c
    else:
        fill_ref = tc_style.find("a:fillRef", NS)
        if fill_ref is not None:
            if int(fill_ref.get("idx", "0")) == 0:
                cs.fill = None
            else:
                c = _resolve_fill_ref(fill_ref, theme, theme_root)
                if c is not None:
                    cs.fill = c
    bdr = tc_style.find("a:tcBdr", NS)
    if bdr is not None:
        def _side(tag: str) -> BorderSpec | None:
            side_el = bdr.find(f"a:{tag}", NS)
            if side_el is None:
                return None
            ln = side_el.find("a:ln", NS)
            if ln is not None:
                return _parse_ln_border(ln, theme)
            ln_ref = side_el.find("a:lnRef", NS)
            if ln_ref is not None:
                if int(ln_ref.get("idx", "0")) == 0:
                    return BorderSpec(width_emu=0, color=None)
                return _resolve_ln_ref(ln_ref, theme, theme_root)
            return None

        b_left = _side("left")
        b_right = _side("right")
        b_top = _side("top")
        b_bot = _side("bottom")
        b_inh = _side("insideH")
        b_inv = _side("insideV")

        if is_first_col and b_left is not None:
            cs.left = b_left
        elif not is_first_col and b_inv is not None:
            cs.left = b_inv
        elif b_left is not None:
            cs.left = b_left

        if is_last_col and b_right is not None:
            cs.right = b_right
        elif not is_last_col and b_inv is not None:
            cs.right = b_inv
        elif b_right is not None:
            cs.right = b_right

        if is_first_row and b_top is not None:
            cs.top = b_top
        elif not is_first_row and b_inh is not None:
            cs.top = b_inh
        elif b_top is not None:
            cs.top = b_top

        if is_last_row and b_bot is not None:
            cs.bottom = b_bot
        elif not is_last_row and b_inh is not None:
            cs.bottom = b_inh
        elif b_bot is not None:
            cs.bottom = b_bot


# Built-in PowerPoint table style catalog: GUID -> (kind, accent_slot)
_BUILTIN_NO_GRID = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
_BUILTIN_TABLE_GRID = "{5940675A-B579-460E-94D1-54222C63F5DA}"

_BUILTIN_MEDIUM_2: dict[str, str] = {
    "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}": "accent1",
    "{21E4AEA4-8DFA-4A89-87EB-49C32662AFE0}": "accent2",
    "{F5AB1C69-6EDB-4FF4-983F-18BD219EF322}": "accent3",
    "{00A15C55-8517-42AA-B614-E9B94910E393}": "accent4",
    "{7DF18680-E054-41AD-8BC1-D1AEF772440D}": "accent5",
    "{93296810-A885-4BE3-A3E7-6D5BEEA58F35}": "accent6",
}

_BUILTIN_LIGHT_1: dict[str, str] = {
    "{3C2FFA5D-87B4-456A-9821-1D502468CF0F}": "accent1",
    "{284E427A-3D55-4303-BF80-6455036E1DE7}": "accent2",
    "{69C7853C-536D-4A76-A0AE-DD22124D55A5}": "accent3",
    "{775DCB02-9BB8-47FD-8907-85C794F793BA}": "accent4",
    "{35758FB7-9AC5-4552-8A53-C91805E547FA}": "accent5",
    "{08FB837D-C827-4EFA-A057-4D05807E0F7C}": "accent6",
}

_BUILTIN_LIGHT_2: dict[str, str] = {
    "{616DA210-FB5B-4158-B5E0-FEB733F419BA}": "accent1",
    "{BC89EF96-8CEA-46FF-86C4-4CE0E7609802}": "accent2",
    "{5DA37D80-6434-44D0-A028-1B22A696006F}": "accent3",
    "{8799B23B-EC83-4686-B30A-512413B5E67A}": "accent4",
    "{ED083AE6-46FA-4A59-8FB0-9F97EB10719F}": "accent5",
    "{BDBED569-4797-4DF1-A0F4-6AAB3CD982D8}": "accent6",
}

_BUILTIN_LIGHT_3: dict[str, str] = {
    "{3B4B98B0-60AC-42C2-AFA5-B58CD77FA1E5}": "accent1",
    "{0E3FDE45-AF77-4B5C-9715-49D594BDF05E}": "accent2",
    "{C083E6E3-FA7D-4D7B-A595-EF9225AFEA82}": "accent3",
    "{D27102A9-8310-4765-A935-A1911B00CA55}": "accent4",
    "{5FD0F851-EC5A-4D38-B0AD-8093EC10F338}": "accent5",
    "{68D230F3-CF80-4859-8CE7-A43EE81993B5}": "accent6",
}

_BUILTIN_MEDIUM_1: dict[str, str] = {
    "{2D5ABB26-0587-4C30-8999-92F81FD0307C}": "",
    "{9D7B26C5-4107-4FEC-AEDC-1716B250A1EF}": "accent1",
    "{6E25E649-3F16-4E02-A733-19D2CDBF48F0}": "accent2",
    "{85BE263C-DBD7-4A20-BB59-AAB30ACAA65A}": "accent3",
    "{EB344D84-9AFB-497E-A393-DC336BA19D2E}": "accent4",
    "{EB9631B5-78F2-41C9-869B-9F39066F8104}": "accent5",
    "{74C1A8A3-306A-4EB7-A6B1-4F7E0EB9C5D6}": "accent6",
}

_BUILTIN_DARK_1: dict[str, str] = {
    "{E8034E78-7F5D-4C2E-B375-FC64B27BC917}": "accent1",
    "{125E5076-3810-47DD-B79F-674D7AD40C01}": "accent2",
    "{37CE84F3-28C3-443E-9E96-99CF82512B78}": "accent3",
    "{D03447BB-5D67-496B-8E87-E561075AD55C}": "accent4",
    "{E929F9F4-A4F8-44C4-B82F-4F18B9558B6F}": "accent5",
    "{46F890A9-2807-4EBB-B815-B2AA6288E8EB}": "accent6",
}

_BUILTIN_DARK_2: dict[str, str] = {
    "{7E9639D4-E3E2-4D34-9284-5A2195B3D0D7}": "accent1",
    "{69012ECD-51FC-41F1-AA8D-1B2483CD663E}": "accent2",
    "{72833802-FEF1-4C79-8D5D-14CF1EAF98D9}": "accent3",
    "{F2DE63D5-997A-4646-A377-4702673A728D}": "accent4",
    "{17292A2E-F333-43FB-9621-5CBBE7FDCDCB}": "accent5",
    "{5A111915-BE36-4E01-A7E5-04B1672EAD32}": "accent6",
}


def _hex_to_color(hx: str | None, default: Color) -> Color:
    if not hx:
        return default
    h = hx.lstrip("#")
    if len(h) != 6:
        return default
    return Color(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16), 1.0)


def _tint_color(c: Color, factor: float) -> Color:
    """Blend toward white: factor=0.2 gives 20% color + 80% white."""
    r = int(round(255 - (255 - c.r) * factor))
    g = int(round(255 - (255 - c.g) * factor))
    b = int(round(255 - (255 - c.b) * factor))
    return Color(r, g, b, c.a)


class TableStyleCatalog:
    def __init__(self, table_styles_root: etree._Element | None, theme_root: etree._Element | None = None):
        self.styles: dict[str, etree._Element] = {}
        self.default_id: str | None = None
        self.theme_root = theme_root
        if table_styles_root is not None:
            self.default_id = table_styles_root.get("def")
            for el in table_styles_root.findall("a:tblStyle", NS):
                sid = el.get("styleId")
                if sid:
                    self.styles[sid.upper()] = el

    def resolve_cell(
        self,
        style_id: str | None,
        tbl_pr: etree._Element | None,
        tc_pr: etree._Element | None,
        theme: ThemeColors,
        *,
        row_idx: int,
        col_idx: int,
        num_rows: int,
        num_cols: int,
        row_span: int = 1,
        col_span: int = 1,
        theme_root: etree._Element | None = None,
    ) -> ResolvedCellStyle:
        cs = ResolvedCellStyle()
        sid = (style_id or "").upper()
        tr_xml = theme_root if theme_root is not None else self.theme_root

        # Table-level solidFill as base fill before table style & cell overrides
        if tbl_pr is not None:
            base_fill = theme.resolve_fill_color(tbl_pr)
            if base_fill is not None:
                cs.fill = base_fill

        first_row_on = tbl_pr is not None and tbl_pr.get("firstRow") in ("1", "true")
        last_row_on = tbl_pr is not None and tbl_pr.get("lastRow") in ("1", "true")
        first_col_on = tbl_pr is not None and tbl_pr.get("firstCol") in ("1", "true")
        last_col_on = tbl_pr is not None and tbl_pr.get("lastCol") in ("1", "true")
        band_row_on = tbl_pr is not None and tbl_pr.get("bandRow") in ("1", "true")
        band_col_on = tbl_pr is not None and tbl_pr.get("bandCol") in ("1", "true")

        is_first_row = row_idx == 0
        is_last_row = row_idx + row_span - 1 == num_rows - 1
        is_first_col = col_idx == 0
        is_last_col = col_idx + col_span - 1 == num_cols - 1

        tx1 = _hex_to_color(theme.resolve_scheme_hex("tx1"), Color(0, 0, 0))
        lt1 = _hex_to_color(theme.resolve_scheme_hex("bg1"), Color(255, 255, 255))

        xml_style = self.styles.get(sid)
        if xml_style is not None:
            def apply_part(part_name: str) -> None:
                part = xml_style.find(f"a:{part_name}", NS)
                if part is None:
                    return
                txs = part.find("a:tcTxStyle", NS)
                if txs is not None:
                    cs.tx_style = txs
                _apply_tc_style(
                    cs,
                    part.find("a:tcStyle", NS),
                    theme,
                    tr_xml,
                    is_first_row=is_first_row,
                    is_last_row=is_last_row,
                    is_first_col=is_first_col,
                    is_last_col=is_last_col,
                )

            apply_part("wholeTbl")
            if band_row_on and not (first_row_on and is_first_row) and not (last_row_on and is_last_row):
                band_idx = row_idx - (1 if first_row_on else 0)
                apply_part("band1H" if band_idx % 2 == 0 else "band2H")
            if band_col_on and not (first_col_on and is_first_col) and not (last_col_on and is_last_col):
                band_idx = col_idx - (1 if first_col_on else 0)
                apply_part("band1V" if band_idx % 2 == 0 else "band2V")
            if first_col_on and is_first_col:
                apply_part("firstCol")
            if last_col_on and is_last_col:
                apply_part("lastCol")
            if first_row_on and is_first_row:
                apply_part("firstRow")
            if last_row_on and is_last_row:
                apply_part("lastRow")
        elif sid == _BUILTIN_TABLE_GRID:
            # PowerPoint "No Style, Table Grid": crisp 1pt solid tx1 border on all sides, no fill
            b = BorderSpec(width_emu=12_700, color=tx1)
            cs.left = b
            cs.right = b
            cs.top = b
            cs.bottom = b
        elif sid in _BUILTIN_MEDIUM_2:
            acc = _hex_to_color(theme.resolve_scheme_hex(_BUILTIN_MEDIUM_2[sid]), Color(68, 114, 196))
            w_bdr = BorderSpec(width_emu=12_700, color=lt1)
            cs.left = w_bdr
            cs.right = w_bdr
            cs.top = w_bdr
            cs.bottom = w_bdr
            if first_row_on and is_first_row:
                cs.fill = acc
                cs.default_bold = True
                cs.default_color = lt1
            elif last_row_on and is_last_row:
                cs.fill = _tint_color(acc, 0.25)
                cs.default_bold = True
            elif band_row_on:
                band_idx = row_idx - (1 if first_row_on else 0)
                cs.fill = _tint_color(acc, 0.20) if band_idx % 2 == 0 else _tint_color(acc, 0.10)
            else:
                cs.fill = _tint_color(acc, 0.15)
            if first_col_on and is_first_col and not (first_row_on and is_first_row):
                cs.default_bold = True
        elif sid in _BUILTIN_LIGHT_1:
            acc = _hex_to_color(theme.resolve_scheme_hex(_BUILTIN_LIGHT_1[sid]), Color(68, 114, 196))
            h_bdr = BorderSpec(width_emu=12_700, color=acc)
            if is_first_row and first_row_on:
                cs.top = h_bdr
                cs.bottom = BorderSpec(width_emu=25_400, color=acc)
                cs.default_bold = True
            elif is_last_row:
                cs.bottom = h_bdr
            if band_row_on and not (first_row_on and is_first_row):
                band_idx = row_idx - (1 if first_row_on else 0)
                if band_idx % 2 == 0:
                    cs.fill = _tint_color(acc, 0.20)
        elif sid in _BUILTIN_LIGHT_2:
            acc = _hex_to_color(theme.resolve_scheme_hex(_BUILTIN_LIGHT_2[sid]), Color(68, 114, 196))
            h_bdr = BorderSpec(width_emu=12_700, color=acc)
            cs.top = h_bdr
            cs.bottom = h_bdr
            if is_first_row and first_row_on:
                cs.bottom = BorderSpec(width_emu=25_400, color=acc)
                cs.default_bold = True
            if band_row_on and not (first_row_on and is_first_row):
                band_idx = row_idx - (1 if first_row_on else 0)
                if band_idx % 2 == 0:
                    cs.fill = _tint_color(acc, 0.15)
        elif sid in _BUILTIN_LIGHT_3:
            acc = _hex_to_color(theme.resolve_scheme_hex(_BUILTIN_LIGHT_3[sid]), Color(68, 114, 196))
            bdr_c = BorderSpec(width_emu=12_700, color=acc)
            cs.left = bdr_c
            cs.right = bdr_c
            cs.top = bdr_c
            cs.bottom = bdr_c
            if is_first_row and first_row_on:
                cs.fill = _tint_color(acc, 0.25)
                cs.default_bold = True
            elif band_row_on:
                band_idx = row_idx - (1 if first_row_on else 0)
                if band_idx % 2 == 0:
                    cs.fill = _tint_color(acc, 0.12)
        elif sid in _BUILTIN_MEDIUM_1 and _BUILTIN_MEDIUM_1[sid]:
            acc = _hex_to_color(theme.resolve_scheme_hex(_BUILTIN_MEDIUM_1[sid]), Color(68, 114, 196))
            cs.top = BorderSpec(width_emu=12_700, color=acc)
            cs.bottom = BorderSpec(width_emu=12_700, color=acc)
            if first_row_on and is_first_row:
                cs.fill = acc
                cs.default_bold = True
                cs.default_color = lt1
            elif band_row_on:
                band_idx = row_idx - (1 if first_row_on else 0)
                if band_idx % 2 == 0:
                    cs.fill = _tint_color(acc, 0.20)
        elif sid in _BUILTIN_DARK_1:
            acc = _hex_to_color(theme.resolve_scheme_hex(_BUILTIN_DARK_1[sid]), Color(68, 114, 196))
            cs.default_color = lt1
            if first_row_on and is_first_row:
                cs.fill = tx1
                cs.default_bold = True
            elif band_row_on:
                band_idx = row_idx - (1 if first_row_on else 0)
                cs.fill = _tint_color(acc, 0.70) if band_idx % 2 == 0 else _tint_color(acc, 0.85)
            else:
                cs.fill = acc
        elif sid in _BUILTIN_DARK_2:
            acc = _hex_to_color(theme.resolve_scheme_hex(_BUILTIN_DARK_2[sid]), Color(68, 114, 196))
            w_bdr = BorderSpec(width_emu=12_700, color=lt1)
            cs.top = w_bdr
            cs.bottom = w_bdr
            if first_row_on and is_first_row:
                cs.fill = acc
                cs.default_bold = True
                cs.default_color = lt1
            elif band_row_on:
                band_idx = row_idx - (1 if first_row_on else 0)
                cs.fill = _tint_color(acc, 0.35) if band_idx % 2 == 0 else _tint_color(acc, 0.20)
            else:
                cs.fill = _tint_color(acc, 0.25)
        elif sid == _BUILTIN_NO_GRID:
            pass

        # Explicit cell <a:tcPr> overrides always win
        if tc_pr is not None:
            if tc_pr.find("a:noFill", NS) is not None:
                cs.fill = None
            else:
                c = theme.resolve_fill_color(tc_pr)
                if c is not None:
                    cs.fill = c
            for attr, tag in (("left", "lnL"), ("right", "lnR"), ("top", "lnT"), ("bottom", "lnB")):
                ln = tc_pr.find(f"a:{tag}", NS)
                parsed = _parse_ln_border(ln, theme)
                if parsed is not None:
                    setattr(cs, attr, parsed)

        return cs

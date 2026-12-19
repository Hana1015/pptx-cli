"""DrawingML color resolution and transform engine."""

from __future__ import annotations

import colorsys
from dataclasses import dataclass

from lxml import etree

from pptx_cli.package import local_name

# Complete DrawingML/CSS preset colors (ECMA-376 ST_PresetColorVal)
PRESET_COLORS: dict[str, str] = {
    "aliceBlue": "F0F8FF", "antiqueWhite": "FAEBD7", "aqua": "00FFFF", "aquamarine": "7FFFD4",
    "azure": "F0FFFF", "beige": "F5F5DC", "bisque": "FFE4C4", "black": "000000",
    "blanchedAlmond": "FFEBCD", "blue": "0000FF", "blueViolet": "8A2BE2", "brown": "A52A2A",
    "burlyWood": "DEB887", "cadetBlue": "5F9EA0", "chartreuse": "7FFF00", "chocolate": "D2691E",
    "coral": "FF7F50", "cornflowerBlue": "6495ED", "cornsilk": "FFF8DC", "crimson": "DC143C",
    "cyan": "00FFFF", "darkBlue": "00008B", "darkCyan": "008B8B", "darkGoldenrod": "B8860B",
    "darkGray": "A9A9A9", "darkGreen": "006400", "darkGrey": "A9A9A9", "darkKhaki": "BDB76B",
    "darkMagenta": "8B008B", "darkOliveGreen": "556B2F", "darkOrange": "FF8C00", "darkOrchid": "9932CC",
    "darkRed": "8B0000", "darkSalmon": "E9967A", "darkSeaGreen": "8FBC8F", "darkSlateBlue": "483D8B",
    "darkSlateGray": "2F4F4F", "darkSlateGrey": "2F4F4F", "darkTurquoise": "00CED1", "darkViolet": "9400D3",
    "deepPink": "FF1493", "deepSkyBlue": "00BFFF", "dimGray": "696969", "dimGrey": "696969",
    "dkBlue": "00008B", "dkCyan": "008B8B", "dkGoldenrod": "B8860B", "dkGray": "A9A9A9",
    "dkGreen": "006400", "dkGrey": "A9A9A9", "dkKhaki": "BDB76B", "dkMagenta": "8B008B",
    "dkOliveGreen": "556B2F", "dkOrange": "FF8C00", "dkOrchid": "9932CC", "dkRed": "8B0000",
    "dkSalmon": "E9967A", "dkSeaGreen": "8FBC8F", "dkSlateBlue": "483D8B", "dkSlateGray": "2F4F4F",
    "dkSlateGrey": "2F4F4F", "dkTurquoise": "00CED1", "dkViolet": "9400D3", "dodgerBlue": "1E90FF",
    "firebrick": "B22222", "floralWhite": "FFFAF0", "forestGreen": "228B22", "fuchsia": "FF00FF",
    "gainsboro": "DCDCDC", "ghostWhite": "F8F8FF", "gold": "FFD700", "goldenrod": "DAA520",
    "gray": "808080", "green": "008000", "greenYellow": "ADFF2F", "grey": "808080",
    "honeydew": "F0FFF0", "hotPink": "FF69B4", "indianRed": "CD5C5C", "indigo": "4B0082",
    "ivory": "FFFFF0", "khaki": "F0E68C", "lavender": "E6E6FA", "lavenderBlush": "FFF0F5",
    "lawnGreen": "7CFC00", "lemonChiffon": "FFFACD", "lightBlue": "ADD8E6", "lightCoral": "F08080",
    "lightCyan": "E0FFFF", "lightGoldenrodYellow": "FAFAD2", "lightGray": "D3D3D3", "lightGreen": "90EE90",
    "lightGrey": "D3D3D3", "lightPink": "FFB6C1", "lightSalmon": "FFA07A", "lightSeaGreen": "20B2AA",
    "lightSkyBlue": "87CEFA", "lightSlateGray": "778899", "lightSlateGrey": "778899", "lightSteelBlue": "B0C4DE",
    "lightYellow": "FFFFE0", "lime": "00FF00", "limeGreen": "32CD32", "linen": "FAF0E6",
    "ltBlue": "ADD8E6", "ltCoral": "F08080", "ltCyan": "E0FFFF", "ltGoldenrodYellow": "FAFAD2",
    "ltGray": "D3D3D3", "ltGreen": "90EE90", "ltGrey": "D3D3D3", "ltPink": "FFB6C1",
    "ltSalmon": "FFA07A", "ltSeaGreen": "20B2AA", "ltSkyBlue": "87CEFA", "ltSlateGray": "778899",
    "ltSlateGrey": "778899", "ltSteelBlue": "B0C4DE", "ltYellow": "FFFFE0", "magenta": "FF00FF",
    "maroon": "800000", "medAquamarine": "66CDAA", "medBlue": "0000CD", "medOrchid": "BA55D3",
    "medPurple": "9370DB", "medSeaGreen": "3CB371", "medSlateBlue": "7B68EE", "medSpringGreen": "00FA9A",
    "medTurquoise": "48D1CC", "medVioletRed": "C71585", "mediumAquamarine": "66CDAA", "mediumBlue": "0000CD",
    "mediumOrchid": "BA55D3", "mediumPurple": "9370DB", "mediumSeaGreen": "3CB371", "mediumSlateBlue": "7B68EE",
    "mediumSpringGreen": "00FA9A", "mediumTurquoise": "48D1CC", "mediumVioletRed": "C71585", "midnightBlue": "191970",
    "mintCream": "F5FFFA", "mistyRose": "FFE4E1", "moccasin": "FFE4B5", "navajoWhite": "FFDEAD",
    "navy": "000080", "oldLace": "FDF5E6", "olive": "808000", "oliveDrab": "6B8E23",
    "orange": "FFA500", "orangeRed": "FF4500", "orchid": "DA70D6", "paleGoldenrod": "EEE8AA",
    "paleGreen": "98FB98", "paleTurquoise": "AFEEEE", "paleVioletRed": "DB7093", "papayaWhip": "FFEFD5",
    "peachPuff": "FFDAB9", "peru": "CD853F", "pink": "FFC0CB", "plum": "DDA0DD",
    "powderBlue": "B0E0E6", "purple": "800080", "red": "FF0000", "rosyBrown": "BC8F8F",
    "royalBlue": "4169E1", "saddleBrown": "8B4513", "salmon": "FA8072", "sandyBrown": "F4A460",
    "seaGreen": "2E8B57", "seaShell": "FFF5EE", "sienna": "A0522D", "silver": "C0C0C0",
    "skyBlue": "87CEEB", "slateBlue": "6A5ACD", "slateGray": "708090", "slateGrey": "708090",
    "snow": "FFFAFA", "springGreen": "00FF7F", "steelBlue": "4682B4", "tan": "D2B48C",
    "teal": "008080", "thistle": "D8BFD8", "tomato": "FF6347", "turquoise": "40E0D0",
    "violet": "EE82EE", "wheat": "F5DEB3", "white": "FFFFFF", "whiteSmoke": "F5F5F5",
    "yellow": "FFFF00", "yellowGreen": "9ACD32",
}

DEFAULT_COLOR_MAP: dict[str, str] = {
    "bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2",
    "accent1": "accent1", "accent2": "accent2", "accent3": "accent3",
    "accent4": "accent4", "accent5": "accent5", "accent6": "accent6",
    "hlink": "hlink", "folHlink": "folHlink",
}

DEFAULT_THEME_COLORS: dict[str, str] = {
    "dk1": "000000", "lt1": "FFFFFF", "dk2": "44546A", "lt2": "E7E6E6",
    "accent1": "4472C4", "accent2": "ED7D31", "accent3": "A5A5A5",
    "accent4": "FFC000", "accent5": "5B9BD5", "accent6": "70AD47",
    "hlink": "0563C1", "folHlink": "954F72",
}


def _clamp01(x: float) -> float:
    return 0.0 if x < 0.0 else (1.0 if x > 1.0 else x)


def _clamp255(x: float) -> int:
    return max(0, min(255, int(round(x))))


def _hex_to_rgb(h: str) -> tuple[float, float, float]:
    h = h.strip().lstrip("#")
    if len(h) == 3:
        h = "".join(c * 2 for c in h)
    if len(h) != 6:
        return (0.0, 0.0, 0.0)
    return (int(h[0:2], 16) / 255.0, int(h[2:4], 16) / 255.0, int(h[4:6], 16) / 255.0)


@dataclass(frozen=True)
class Color:
    r: int  # 0..255
    g: int  # 0..255
    b: int  # 0..255
    a: float = 1.0  # 0..1

    def to_hex(self) -> str:
        return f"#{self.r:02x}{self.g:02x}{self.b:02x}"

    def to_css(self) -> str:
        if self.a >= 0.999:
            return self.to_hex()
        return f"rgba({self.r},{self.g},{self.b},{self.a:.4f})"


class ThemeColors:
    """Resolved theme color scheme + color map for a slide."""

    def __init__(
        self,
        scheme: dict[str, str] | None = None,
        color_map: dict[str, str] | None = None,
        major_fonts: dict[str, str] | None = None,
        minor_fonts: dict[str, str] | None = None,
    ):
        self.scheme = dict(DEFAULT_THEME_COLORS)
        if scheme:
            self.scheme.update(scheme)
        self.color_map = dict(DEFAULT_COLOR_MAP)
        if color_map:
            self.color_map.update(color_map)
        self.major_fonts = major_fonts or {"latin": "Calibri Light"}
        self.minor_fonts = minor_fonts or {"latin": "Calibri"}

    @classmethod
    def from_xml(
        cls,
        theme_root: etree._Element | None,
        master_clr_map: etree._Element | None = None,
        layout_clr_map_ovr: etree._Element | None = None,
        slide_clr_map_ovr: etree._Element | None = None,
    ) -> ThemeColors:
        scheme: dict[str, str] = {}
        major_fonts: dict[str, str] = {}
        minor_fonts: dict[str, str] = {}
        if theme_root is not None:
            for cs in theme_root.iter():
                if local_name(cs.tag) == "clrScheme":
                    for slot in cs:
                        slot_name = local_name(slot.tag)
                        for ch in slot:
                            t = local_name(ch.tag)
                            if t == "srgbClr" and ch.get("val"):
                                scheme[slot_name] = ch.get("val", "")
                            elif t == "sysClr":
                                scheme[slot_name] = ch.get("lastClr") or ch.get("val") or "000000"
                    break
            for fs in theme_root.iter():
                if local_name(fs.tag) == "fontScheme":
                    for group in fs:
                        gname = local_name(group.tag)
                        target = major_fonts if gname == "majorFont" else (minor_fonts if gname == "minorFont" else None)
                        if target is None:
                            continue
                        for ch in group:
                            cname = local_name(ch.tag)
                            if cname in ("latin", "ea", "cs"):
                                tf = ch.get("typeface", "")
                                if tf:
                                    target[cname] = tf
                            elif cname == "font" and ch.get("script") and ch.get("typeface"):
                                target[f"script:{ch.get('script')}"] = ch.get("typeface", "")
                    break

        cmap = dict(DEFAULT_COLOR_MAP)
        if master_clr_map is not None:
            for k, v in master_clr_map.attrib.items():
                cmap[k] = v
        for ovr in (layout_clr_map_ovr, slide_clr_map_ovr):
            if ovr is not None:
                for ch in ovr:
                    if local_name(ch.tag) == "overrideClrMapping":
                        for k, v in ch.attrib.items():
                            cmap[k] = v
        return cls(scheme=scheme, color_map=cmap, major_fonts=major_fonts, minor_fonts=minor_fonts)

    def resolve_font(self, typeface: str | None, script: str | None = None) -> str | None:
        if not typeface:
            return None
        if typeface.startswith("+mj-"):
            sub = typeface[4:]
            if sub == "ea" and script and self.major_fonts.get(f"script:{script}"):
                return self.major_fonts[f"script:{script}"]
            return self.major_fonts.get(sub) or self.major_fonts.get("latin")
        if typeface.startswith("+mn-"):
            sub = typeface[4:]
            if sub == "ea" and script and self.minor_fonts.get(f"script:{script}"):
                return self.minor_fonts[f"script:{script}"]
            return self.minor_fonts.get(sub) or self.minor_fonts.get("latin")
        return typeface

    def resolve_scheme_hex(self, name: str, ph_clr: Color | None = None) -> str | None:
        if name == "phClr":
            if ph_clr is not None:
                return f"{ph_clr.r:02x}{ph_clr.g:02x}{ph_clr.b:02x}"
            return self.scheme.get("accent1", "4472C4")
        mapped = self.color_map.get(name, name)
        return self.scheme.get(mapped) or self.scheme.get(name)

    def resolve_element(self, elem: etree._Element | None, ph_clr: Color | None = None) -> Color | None:
        """Resolve a DrawingML color child element (srgbClr/schemeClr/prstClr/sysClr/scrgbClr/hslClr)."""
        if elem is None:
            return None
        tag = local_name(elem.tag)
        if tag in ("solidFill", "gs", "fontRef", "fillRef", "lnRef", "effectRef", "bgRef"):
            for ch in elem:
                c = self.resolve_element(ch, ph_clr=ph_clr)
                if c is not None:
                    return c
            return None

        r = g = b = 0.0
        a = 1.0
        if tag == "srgbClr":
            r, g, b = _hex_to_rgb(elem.get("val", "000000"))
        elif tag == "schemeClr":
            name = elem.get("val", "tx1")
            if name == "phClr" and ph_clr is not None:
                r, g, b, a = ph_clr.r / 255.0, ph_clr.g / 255.0, ph_clr.b / 255.0, ph_clr.a
            else:
                hx = self.resolve_scheme_hex(name, ph_clr=ph_clr)
                if hx is None:
                    return None
                r, g, b = _hex_to_rgb(hx)
        elif tag == "prstClr":
            val = elem.get("val", "black")
            hx = PRESET_COLORS.get(val) or PRESET_COLORS.get(val.lower())
            if hx is None:
                return None
            r, g, b = _hex_to_rgb(hx)
        elif tag == "sysClr":
            hx = elem.get("lastClr") or elem.get("val") or "000000"
            if len(hx) != 6:
                hx = "000000"
            r, g, b = _hex_to_rgb(hx)
        elif tag == "scrgbClr":
            r = _clamp01(float(elem.get("r", "0")) / 100_000.0)
            g = _clamp01(float(elem.get("g", "0")) / 100_000.0)
            b = _clamp01(float(elem.get("b", "0")) / 100_000.0)
        elif tag == "hslClr":
            hue = (float(elem.get("hue", "0")) / 60_000.0 / 360.0) % 1.0
            sat = _clamp01(float(elem.get("sat", "0")) / 100_000.0)
            lum = _clamp01(float(elem.get("lum", "0")) / 100_000.0)
            r, g, b = colorsys.hls_to_rgb(hue, lum, sat)
        else:
            return None

        # Apply DrawingML transforms in document order
        for mod in elem:
            mtag = local_name(mod.tag)
            raw = mod.get("val")
            val = float(raw) / 100_000.0 if raw is not None else 0.0
            if mtag == "tint":
                # Toward white in sRGB space (PowerPoint matches this closely for text/UI fills)
                r = 1.0 - (1.0 - r) * val
                g = 1.0 - (1.0 - g) * val
                b = 1.0 - (1.0 - b) * val
            elif mtag == "shade":
                r = r * val
                g = g * val
                b = b * val
            elif mtag == "lumMod":
                h, l, s = colorsys.rgb_to_hls(r, g, b)
                l = _clamp01(l * val)
                r, g, b = colorsys.hls_to_rgb(h, l, s)
            elif mtag == "lumOff":
                h, l, s = colorsys.rgb_to_hls(r, g, b)
                l = _clamp01(l + val)
                r, g, b = colorsys.hls_to_rgb(h, l, s)
            elif mtag == "satMod":
                h, l, s = colorsys.rgb_to_hls(r, g, b)
                s = _clamp01(s * val)
                r, g, b = colorsys.hls_to_rgb(h, l, s)
            elif mtag == "satOff":
                h, l, s = colorsys.rgb_to_hls(r, g, b)
                s = _clamp01(s + val)
                r, g, b = colorsys.hls_to_rgb(h, l, s)
            elif mtag == "hueMod":
                h, l, s = colorsys.rgb_to_hls(r, g, b)
                h = (h * val) % 1.0
                r, g, b = colorsys.hls_to_rgb(h, l, s)
            elif mtag == "hueOff":
                h, l, s = colorsys.rgb_to_hls(r, g, b)
                h = (h + (float(raw or "0") / 21_600_000.0)) % 1.0
                r, g, b = colorsys.hls_to_rgb(h, l, s)
            elif mtag == "alpha":
                a = _clamp01(val)
            elif mtag == "alphaMod":
                a = _clamp01(a * val)
            elif mtag == "alphaOff":
                a = _clamp01(a + val)
            elif mtag == "inv":
                r, g, b = 1.0 - r, 1.0 - g, 1.0 - b
            elif mtag == "comp":
                h, l, s = colorsys.rgb_to_hls(r, g, b)
                h = (h + 0.5) % 1.0
                r, g, b = colorsys.hls_to_rgb(h, l, s)
            elif mtag == "gray":
                gy = 0.2126 * r + 0.7152 * g + 0.0722 * b
                r = g = b = gy

        return Color(_clamp255(r * 255.0), _clamp255(g * 255.0), _clamp255(b * 255.0), a)

    def resolve_fill_color(self, container: etree._Element | None, ph_clr: Color | None = None) -> Color | None:
        """Find first <a:solidFill> child on a container and resolve it."""
        if container is None:
            return None
        for ch in container:
            if local_name(ch.tag) == "solidFill":
                return self.resolve_element(ch, ph_clr=ph_clr)
        return None

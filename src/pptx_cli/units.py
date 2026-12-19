"""Unit conversion helpers for OOXML DrawingML lengths, angles, and slide specs."""

from __future__ import annotations

import re

EMU_PER_INCH = 914_400
EMU_PER_PT = 12_700
EMU_PER_CM = 360_000
EMU_PER_MM = 36_000
EMU_PER_PX = 9_525  # 96 DPI: 914400 / 96

ANGLE_PER_DEG = 60_000

_LEN_RE = re.compile(r"^\s*([+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)\s*([a-zA-Z%]*)\s*$")


def parse_length(val: str | int | float, *, default_unit: str = "in", ref_emu: int | None = None) -> int:
    """Parse a length string into EMU.

    Supported suffixes: ``in``, ``pt``, ``cm``, ``mm``, ``px``, ``emu``, ``%``.
    Bare numbers use ``default_unit``.
    """
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return _convert(float(val), default_unit, ref_emu)
    m = _LEN_RE.match(str(val))
    if not m:
        raise ValueError(f"Invalid length: {val!r}")
    num = float(m.group(1))
    unit = (m.group(2) or default_unit).lower()
    return _convert(num, unit, ref_emu)


def _convert(num: float, unit: str, ref_emu: int | None) -> int:
    if unit == "in":
        return int(round(num * EMU_PER_INCH))
    if unit == "pt":
        return int(round(num * EMU_PER_PT))
    if unit == "cm":
        return int(round(num * EMU_PER_CM))
    if unit == "mm":
        return int(round(num * EMU_PER_MM))
    if unit == "px":
        return int(round(num * EMU_PER_PX))
    if unit == "emu":
        return int(round(num))
    if unit == "%":
        if ref_emu is None:
            raise ValueError("Percentage length requires a reference dimension")
        return int(round(num / 100.0 * ref_emu))
    raise ValueError(f"Unknown length unit: {unit!r}")


def emu_to_px(emu: int | float, scale: float = 1.0) -> float:
    return (float(emu) / EMU_PER_PX) * scale


def emu_to_in(emu: int | float) -> float:
    return float(emu) / EMU_PER_INCH


def emu_to_pt(emu: int | float) -> float:
    return float(emu) / EMU_PER_PT


def angle_to_deg(raw: str | int | float | None) -> float:
    if raw is None:
        return 0.0
    return float(raw) / ANGLE_PER_DEG


def deg_to_angle(deg: float) -> int:
    return int(round((deg % 360.0) * ANGLE_PER_DEG))


def parse_slide_spec(spec: str | None, total: int) -> list[int]:
    """Parse 1-based slide spec like ``'3'``, ``'3-4'``, ``'1,3-5'`` into sorted unique list."""
    if total <= 0:
        return []
    if not spec or spec.strip().lower() in ("all", "*"):
        return list(range(1, total + 1))
    result: set[int] = set()
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            bounds = part.split("-", 1)
            start = int(bounds[0].strip()) if bounds[0].strip() else 1
            end = int(bounds[1].strip()) if bounds[1].strip() else total
            if start > end:
                start, end = end, start
            for i in range(max(1, start), min(total, end) + 1):
                result.add(i)
        else:
            idx = int(part)
            if 1 <= idx <= total:
                result.add(idx)
    return sorted(result)

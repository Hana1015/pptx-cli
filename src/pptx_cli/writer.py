"""High-level PPTX writer, inspector, and safe direct OOXML manipulation."""

from __future__ import annotations

import copy
import csv
import io
import json
import posixpath
import re
import struct
from pathlib import Path
from typing import Any

from lxml import etree

from pptx_cli.package import (
    A_NS,
    CT_SLIDE,
    MIME_EXT_MAP,
    NS,
    P_NS,
    REL_TYPE_IMAGE,
    REL_TYPE_LAYOUT,
    REL_TYPE_NOTES,
    REL_TYPE_SLIDE,
    R_NS,
    PptxPackage,
    local_name,
    rels_path_for,
    resolve_part_shortcut,
)
from pptx_cli.data.blank_template import blank_slide_xml
from pptx_cli.units import angle_to_deg, deg_to_angle, emu_to_in, parse_length


# --- Image header dimension detection (zero external deps) ---

def _image_dimensions(data: bytes, ext: str) -> tuple[int, int] | None:
    ext = ext.lower()
    if ext == ".png" and len(data) >= 24 and data[:8] == b"\x89PNG\r\n\x1a\n":
        w, h = struct.unpack(">II", data[16:24])
        return (w, h)
    if ext == ".gif" and len(data) >= 10 and data[:6] in (b"GIF87a", b"GIF89a"):
        w, h = struct.unpack("<HH", data[6:10])
        return (w, h)
    if ext in (".jpg", ".jpeg") and data[:2] == b"\xff\xd8":
        i = 2
        while i + 9 < len(data):
            if data[i] != 0xFF:
                i += 1
                continue
            marker = data[i + 1]
            if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                h, w = struct.unpack(">HH", data[i + 5 : i + 9])
                return (w, h)
            if marker in (0xD8, 0xD9, 0x01) or 0xD0 <= marker <= 0xD7:
                i += 2
                continue
            seg_len = struct.unpack(">H", data[i + 2 : i + 4])[0]
            i += 2 + seg_len
    if ext == ".webp" and len(data) >= 30 and data[:4] == b"RIFF" and data[8:12] == b"WEBP":
        chunk = data[12:16]
        if chunk == b"VP8X":
            w = 1 + int.from_bytes(data[24:27], "little")
            h = 1 + int.from_bytes(data[27:30], "little")
            return (w, h)
        if chunk == b"VP8 " and len(data) >= 30:
            w, h = struct.unpack("<HH", data[26:30])
            return (w & 0x3FFF, h & 0x3FFF)
        if chunk == b"VP8L" and len(data) >= 25:
            bits = struct.unpack("<I", data[21:25])[0]
            w = (bits & 0x3FFF) + 1
            h = ((bits >> 14) & 0x3FFF) + 1
            return (w, h)
    if ext == ".svg":
        text = data[:4096].decode("utf-8", errors="ignore")
        mw = re.search(r'width=["\']([0-9.]+)', text)
        mh = re.search(r'height=["\']([0-9.]+)', text)
        if mw and mh:
            return (int(round(float(mw.group(1)))), int(round(float(mh.group(1)))))
        mv = re.search(r'viewBox=["\'][0-9.\s-]+\s+([0-9.]+)\s+([0-9.]+)', text)
        if mv:
            return (int(round(float(mv.group(1)))), int(round(float(mv.group(2)))))
    return None


def _next_shape_id(sp_tree: etree._Element) -> int:
    max_id = 1
    for cnv in sp_tree.findall(".//p:cNvPr", NS):
        raw = cnv.get("id", "")
        if raw.isdigit():
            max_id = max(max_id, int(raw))
    return max_id + 1


def _next_slide_part_name(pkg: PptxPackage) -> str:
    existing = set(pkg.names())
    n = 1
    while f"ppt/slides/slide{n}.xml" in existing:
        n += 1
    return f"ppt/slides/slide{n}.xml"


def _next_media_part_name(pkg: PptxPackage, ext: str) -> str:
    existing = set(pkg.names())
    n = 1
    ext = ext.lower()
    while f"ppt/media/image{n}{ext}" in existing:
        n += 1
    return f"ppt/media/image{n}{ext}"


def _next_slide_id(pres: etree._Element) -> int:
    max_id = 255
    for el in pres.findall("p:sldIdLst/p:sldId", NS):
        raw = el.get("id", "")
        if raw.isdigit():
            max_id = max(max_id, int(raw))
    return max_id + 1


def _clean_hex(color: str) -> str:
    hx = color.strip().lstrip("#").upper()
    if len(hx) == 3:
        hx = "".join(c * 2 for c in hx)
    if len(hx) != 6 or not all(c in "0123456789ABCDEF" for c in hx):
        raise ValueError(f"Invalid hex color: {color!r}")
    return hx


def _sp_elements(slide_root: etree._Element) -> list[etree._Element]:
    sp_tree = slide_root.find("p:cSld/p:spTree", NS)
    if sp_tree is None:
        return []
    return [ch for ch in sp_tree if local_name(ch.tag) in ("sp", "cxnSp", "pic", "graphicFrame", "grpSp")]


def _element_meta(el: etree._Element, idx: int) -> dict[str, Any]:
    tag = local_name(el.tag)
    cnv = el.find(".//p:cNvPr", NS)
    el_id = cnv.get("id", "") if cnv is not None else ""
    name = cnv.get("name", "") if cnv is not None else ""
    kind = tag
    preset = ""
    if tag == "sp":
        ph = el.find("p:nvSpPr/p:nvPr/p:ph", NS)
        if ph is not None:
            kind = f"ph:{ph.get('type', 'body')}"
        else:
            kind = "shape"
        pg = el.find("p:spPr/a:prstGeom", NS)
        if pg is not None:
            preset = pg.get("prst", "")
    elif tag == "cxnSp":
        kind = "connector"
        pg = el.find("p:spPr/a:prstGeom", NS)
        if pg is not None:
            preset = pg.get("prst", "")
    elif tag == "graphicFrame":
        tbl = el.find(".//a:tbl", NS)
        if tbl is not None:
            rows = tbl.findall("a:tr", NS)
            cols = tbl.findall("a:tblGrid/a:gridCol", NS)
            kind = f"table({len(rows)}x{len(cols)})"
    elif tag == "grpSp":
        kind = "group"

    xf = el.find("p:xfrm", NS) if tag == "graphicFrame" else (
        el.find("p:grpSpPr/a:xfrm", NS) if tag == "grpSp" else el.find("p:spPr/a:xfrm", NS)
    )
    pos: dict[str, float] | None = None
    rot = 0.0
    if xf is not None:
        off = xf.find("a:off", NS)
        ext = xf.find("a:ext", NS)
        if off is not None and ext is not None:
            pos = {
                "x": round(emu_to_in(int(off.get("x", "0"))), 3),
                "y": round(emu_to_in(int(off.get("y", "0"))), 3),
                "w": round(emu_to_in(int(ext.get("cx", "0"))), 3),
                "h": round(emu_to_in(int(ext.get("cy", "0"))), 3),
            }
        rot = round(angle_to_deg(xf.get("rot")), 1)

    text = "".join(t.text or "" for t in el.findall(".//a:t", NS)).strip()
    if len(text) > 60:
        text = text[:57] + "..."
    return {
        "idx": idx,
        "id": el_id,
        "kind": kind,
        "name": name,
        "preset": preset,
        "pos": pos,
        "rot": rot,
        "text": text,
    }


def find_element(slide_root: etree._Element, target: str) -> etree._Element:
    """Resolve target by 1-based element index, numeric shape id, or exact name."""
    els = _sp_elements(slide_root)
    if target.isdigit():
        num = int(target)
        # Prefer 1-based element index matching `inspect`
        if 1 <= num <= len(els):
            return els[num - 1]
        for el in els:
            cnv = el.find(".//p:cNvPr", NS)
            if cnv is not None and cnv.get("id") == target:
                return el
    if target.startswith("#") and target[1:].isdigit():
        want_id = target[1:]
        for el in els:
            cnv = el.find(".//p:cNvPr", NS)
            if cnv is not None and cnv.get("id") == want_id:
                return el
    for el in els:
        cnv = el.find(".//p:cNvPr", NS)
        if cnv is not None and cnv.get("name") == target:
            return el
    raise KeyError(f"Element not found: {target!r}")


# --- Inspection ---

def inspect_presentation(pkg: PptxPackage, slide_num: int | None = None) -> dict[str, Any]:
    cx, cy = pkg.slide_size()
    paths = pkg.slide_paths()
    if slide_num is not None:
        sp = pkg.slide_path(slide_num)
        root = pkg.get_xml(sp)
        layout = pkg.get_slide_layout(sp) or ""
        elements = [_element_meta(el, i) for i, el in enumerate(_sp_elements(root), 1)]
        return {
            "slide": slide_num,
            "part": sp,
            "layout": posixpath.basename(layout),
            "size_in": [round(emu_to_in(cx), 3), round(emu_to_in(cy), 3)],
            "elements": elements,
        }

    slides_summary = []
    for i, sp in enumerate(paths, 1):
        root = pkg.get_xml(sp)
        els = _sp_elements(root)
        title = ""
        n_sp = n_pic = n_tbl = n_cxn = 0
        for el in els:
            t = local_name(el.tag)
            if t == "pic":
                n_pic += 1
            elif t == "cxnSp":
                n_cxn += 1
            elif t == "graphicFrame" and el.find(".//a:tbl", NS) is not None:
                n_tbl += 1
            elif t == "sp":
                n_sp += 1
                ph = el.find("p:nvSpPr/p:nvPr/p:ph", NS)
                if not title and ph is not None and ph.get("type") in ("title", "ctrTitle"):
                    title = "".join(x.text or "" for x in el.findall(".//a:t", NS)).strip()
        if not title:
            for el in els:
                txt = "".join(x.text or "" for x in el.findall(".//a:t", NS)).strip()
                if txt:
                    title = txt[:48]
                    break
        layout = pkg.get_slide_layout(sp) or ""
        slides_summary.append({
            "slide": i,
            "part": sp,
            "layout": posixpath.basename(layout),
            "shapes": n_sp,
            "connectors": n_cxn,
            "images": n_pic,
            "tables": n_tbl,
            "title": title,
        })
    return {
        "slide_count": len(paths),
        "size_in": [round(emu_to_in(cx), 3), round(emu_to_in(cy), 3)],
        "first_slide_num": pkg.first_slide_num(),
        "slides": slides_summary,
    }


def format_inspect_text(info: dict[str, Any]) -> str:
    lines: list[str] = []
    if "elements" in info:
        lines.append(
            f"Slide {info['slide']} ({info['part']}, layout={info['layout']}, "
            f"{info['size_in'][0]}x{info['size_in'][1]}in)"
        )
        lines.append(f"{'Idx':>3} {'ID':>4} {'Kind':<14} {'Preset':<18} {'Box (x,y,w,h in)':<26} {'Rot':>5}  Name / Text")
        for e in info["elements"]:
            p = e["pos"]
            box = f"{p['x']:.2f},{p['y']:.2f},{p['w']:.2f},{p['h']:.2f}" if p else "inherited"
            label = e["name"] + (f" | {e['text']}" if e["text"] else "")
            lines.append(
                f"{e['idx']:>3} {e['id']:>4} {e['kind']:<14} {e['preset']:<18} {box:<26} {e['rot']:>5.1f}  {label}"
            )
    else:
        lines.append(
            f"Slides: {info['slide_count']} | Size: {info['size_in'][0]}x{info['size_in'][1]}in "
            f"| FirstNum: {info['first_slide_num']}"
        )
        for s in info["slides"]:
            lines.append(
                f"  [{s['slide']:>2}] {s['layout']:<18} "
                f"sp={s['shapes']} cxn={s['connectors']} img={s['images']} tbl={s['tables']}  {s['title']}"
            )
    return "\n".join(lines)


# --- Slide operations ---

def slide_add(pkg: PptxPackage, *, layout_num: int = 1, after: int | None = None) -> int:
    pres = pkg.get_xml("ppt/presentation.xml")
    sld_id_lst = pres.find("p:sldIdLst", NS)
    if sld_id_lst is None:
        sld_id_lst = etree.SubElement(pres, f"{P_NS}sldIdLst")
    layout_part = f"ppt/slideLayouts/slideLayout{layout_num}.xml"
    if not pkg.has(layout_part):
        layouts = sorted(n for n in pkg.names() if n.startswith("ppt/slideLayouts/slideLayout") and n.endswith(".xml"))
        if not layouts:
            raise ValueError("No slide layouts found in package")
        layout_part = layouts[0]

    part = _next_slide_part_name(pkg)
    pkg.set_bytes(part, blank_slide_xml())
    rel_target = "../slideLayouts/" + posixpath.basename(layout_part)
    pkg.add_rel(part, REL_TYPE_LAYOUT, rel_target)
    pkg.set_content_type_override(part, CT_SLIDE)

    pres_rel_target = "slides/" + posixpath.basename(part)
    rid = pkg.add_rel("ppt/presentation.xml", REL_TYPE_SLIDE, pres_rel_target)
    new_el = etree.Element(f"{P_NS}sldId", {"id": str(_next_slide_id(pres)), f"{R_NS}id": rid})
    insert_pos = len(sld_id_lst) if after is None else max(0, min(len(sld_id_lst), after))
    sld_id_lst.insert(insert_pos, new_el)
    pkg.mark_dirty("ppt/presentation.xml")
    return insert_pos + 1


def slide_clone(pkg: PptxPackage, src_num: int, *, after: int | None = None) -> int:
    src_part = pkg.slide_path(src_num)
    pres = pkg.get_xml("ppt/presentation.xml")
    sld_id_lst = pres.find("p:sldIdLst", NS)
    assert sld_id_lst is not None

    new_part = _next_slide_part_name(pkg)
    cloned_xml = copy.deepcopy(pkg.get_xml(src_part))
    pkg.set_xml(new_part, cloned_xml)
    pkg.set_content_type_override(new_part, CT_SLIDE)

    # Copy relationships except notesSlide (avoid two slides sharing one notesSlide)
    for _rid, (rtype, target, mode) in pkg.get_rels(src_part).items():
        if rtype == REL_TYPE_NOTES:
            continue
        pkg.add_rel(new_part, rtype, target, target_mode=mode or None)

    pres_rel_target = "slides/" + posixpath.basename(new_part)
    rid = pkg.add_rel("ppt/presentation.xml", REL_TYPE_SLIDE, pres_rel_target)
    new_el = etree.Element(f"{P_NS}sldId", {"id": str(_next_slide_id(pres)), f"{R_NS}id": rid})
    insert_pos = src_num if after is None else max(0, min(len(sld_id_lst), after))
    sld_id_lst.insert(insert_pos, new_el)
    pkg.mark_dirty("ppt/presentation.xml")

    # Refresh cached slidenum text
    first_num = pkg.first_slide_num()
    for i, sp in enumerate(pkg.slide_paths(), 1):
        sroot = pkg.get_xml(sp)
        changed = False
        for fld in sroot.findall(".//a:fld", NS):
            if fld.get("type", "").lower() == "slidenum":
                t = fld.find("a:t", NS)
                if t is not None and t.text != str(first_num + i - 1):
                    t.text = str(first_num + i - 1)
                    changed = True
        if changed:
            pkg.mark_dirty(sp)
    return insert_pos + 1


def slide_delete(pkg: PptxPackage, slide_num: int) -> str:
    pres = pkg.get_xml("ppt/presentation.xml")
    sld_id_lst = pres.find("p:sldIdLst", NS)
    assert sld_id_lst is not None
    items = list(sld_id_lst)
    if slide_num < 1 or slide_num > len(items):
        raise IndexError(f"Slide {slide_num} out of range (1..{len(items)})")
    el = items[slide_num - 1]
    rid = el.get(f"{R_NS}id", "")
    target = pkg.resolve_rel("ppt/presentation.xml", rid)
    sld_id_lst.remove(el)
    pkg.mark_dirty("ppt/presentation.xml")

    # Remove presentation relationship
    pr_path = rels_path_for("ppt/presentation.xml")
    if pkg.has(pr_path):
        pr_root = pkg.get_xml(pr_path)
        for rel in list(pr_root):
            if rel.get("Id") == rid:
                pr_root.remove(rel)
                pkg.mark_dirty(pr_path)
    if target:
        pkg.delete_part(target)
        pkg.delete_part(rels_path_for(target))
        pkg.remove_content_type_override(target)
    return target or ""


def slide_move(pkg: PptxPackage, src_num: int, dst_num: int) -> None:
    pres = pkg.get_xml("ppt/presentation.xml")
    sld_id_lst = pres.find("p:sldIdLst", NS)
    assert sld_id_lst is not None
    items = list(sld_id_lst)
    if src_num < 1 or src_num > len(items) or dst_num < 1 or dst_num > len(items):
        raise IndexError(f"Slide index out of range (1..{len(items)})")
    el = items[src_num - 1]
    sld_id_lst.remove(el)
    sld_id_lst.insert(dst_num - 1, el)
    pkg.mark_dirty("ppt/presentation.xml")


# --- Element creation & editing ---

def _build_tx_body(
    text: str,
    *,
    font: str = "Arial",
    size_pt: float = 18.0,
    color: str = "000000",
    bold: bool = False,
    italic: bool = False,
    align: str = "l",
    valign: str = "t",
    wrap: str = "square",
) -> etree._Element:
    tx_body = etree.Element(f"{P_NS}txBody")
    body_pr = etree.SubElement(tx_body, f"{A_NS}bodyPr", {"wrap": wrap, "anchor": valign})
    if wrap == "none":
        etree.SubElement(body_pr, f"{A_NS}spAutoFit")
    etree.SubElement(tx_body, f"{A_NS}lstStyle")
    hx = _clean_hex(color)
    for line in text.split("\n"):
        p = etree.SubElement(tx_body, f"{A_NS}p")
        etree.SubElement(p, f"{A_NS}pPr", {"algn": align})
        if line:
            r = etree.SubElement(p, f"{A_NS}r")
            rpr_attr = {"lang": "en-US", "sz": str(int(round(size_pt * 100)))}
            if bold:
                rpr_attr["b"] = "1"
            if italic:
                rpr_attr["i"] = "1"
            rpr = etree.SubElement(r, f"{A_NS}rPr", rpr_attr)
            sf = etree.SubElement(rpr, f"{A_NS}solidFill")
            etree.SubElement(sf, f"{A_NS}srgbClr", {"val": hx})
            etree.SubElement(rpr, f"{A_NS}latin", {"typeface": font})
            etree.SubElement(rpr, f"{A_NS}cs", {"typeface": font})
            t = etree.SubElement(r, f"{A_NS}t")
            t.text = line
        else:
            etree.SubElement(p, f"{A_NS}endParaRPr", {"lang": "en-US", "sz": str(int(round(size_pt * 100)))})
    return tx_body


def add_text(
    pkg: PptxPackage,
    slide_num: int,
    *,
    text: str,
    x: str | int | float,
    y: str | int | float,
    w: str | int | float,
    h: str | int | float,
    font: str = "Arial",
    size_pt: float = 18.0,
    color: str = "000000",
    bold: bool = False,
    italic: bool = False,
    align: str = "l",
    valign: str = "t",
    rot_deg: float = 0.0,
    fill: str | None = None,
    wrap: str = "square",
    name: str | None = None,
) -> int:
    sp_path = pkg.slide_path(slide_num)
    root = pkg.get_xml(sp_path)
    sp_tree = root.find("p:cSld/p:spTree", NS)
    assert sp_tree is not None
    sid = _next_shape_id(sp_tree)
    cx, cy = pkg.slide_size()

    sp = etree.SubElement(sp_tree, f"{P_NS}sp")
    nv = etree.SubElement(sp, f"{P_NS}nvSpPr")
    etree.SubElement(nv, f"{P_NS}cNvPr", {"id": str(sid), "name": name or f"TextBox {sid}"})
    etree.SubElement(nv, f"{P_NS}cNvSpPr", {"txBox": "1"})
    etree.SubElement(nv, f"{P_NS}nvPr")

    sp_pr = etree.SubElement(sp, f"{P_NS}spPr")
    xf_attr = {"rot": str(deg_to_angle(rot_deg))} if abs(rot_deg) > 1e-4 else {}
    xf = etree.SubElement(sp_pr, f"{A_NS}xfrm", xf_attr)
    etree.SubElement(xf, f"{A_NS}off", {"x": str(parse_length(x, ref_emu=cx)), "y": str(parse_length(y, ref_emu=cy))})
    etree.SubElement(xf, f"{A_NS}ext", {"cx": str(parse_length(w, ref_emu=cx)), "cy": str(parse_length(h, ref_emu=cy))})
    pg = etree.SubElement(sp_pr, f"{A_NS}prstGeom", {"prst": "rect"})
    etree.SubElement(pg, f"{A_NS}avLst")
    if fill:
        sf = etree.SubElement(sp_pr, f"{A_NS}solidFill")
        etree.SubElement(sf, f"{A_NS}srgbClr", {"val": _clean_hex(fill)})
    else:
        etree.SubElement(sp_pr, f"{A_NS}noFill")

    sp.append(
        _build_tx_body(
            text, font=font, size_pt=size_pt, color=color, bold=bold, italic=italic,
            align=align, valign=valign, wrap=wrap,
        )
    )
    pkg.mark_dirty(sp_path)
    return sid


def add_shape(
    pkg: PptxPackage,
    slide_num: int,
    *,
    preset: str = "rect",
    x: str | int | float,
    y: str | int | float,
    w: str | int | float,
    h: str | int | float,
    fill: str | None = None,
    stroke: str | None = "000000",
    stroke_pt: float = 1.5,
    rot_deg: float = 0.0,
    adj: dict[str, int] | None = None,
    text: str | None = None,
    font: str = "Arial",
    size_pt: float = 16.0,
    color: str = "000000",
    name: str | None = None,
) -> int:
    sp_path = pkg.slide_path(slide_num)
    root = pkg.get_xml(sp_path)
    sp_tree = root.find("p:cSld/p:spTree", NS)
    assert sp_tree is not None
    sid = _next_shape_id(sp_tree)
    cx, cy = pkg.slide_size()

    sp = etree.SubElement(sp_tree, f"{P_NS}sp")
    nv = etree.SubElement(sp, f"{P_NS}nvSpPr")
    etree.SubElement(nv, f"{P_NS}cNvPr", {"id": str(sid), "name": name or f"{preset} {sid}"})
    etree.SubElement(nv, f"{P_NS}cNvSpPr")
    etree.SubElement(nv, f"{P_NS}nvPr")

    sp_pr = etree.SubElement(sp, f"{P_NS}spPr")
    xf_attr = {"rot": str(deg_to_angle(rot_deg))} if abs(rot_deg) > 1e-4 else {}
    xf = etree.SubElement(sp_pr, f"{A_NS}xfrm", xf_attr)
    etree.SubElement(xf, f"{A_NS}off", {"x": str(parse_length(x, ref_emu=cx)), "y": str(parse_length(y, ref_emu=cy))})
    etree.SubElement(xf, f"{A_NS}ext", {"cx": str(parse_length(w, ref_emu=cx)), "cy": str(parse_length(h, ref_emu=cy))})
    pg = etree.SubElement(sp_pr, f"{A_NS}prstGeom", {"prst": preset})
    av = etree.SubElement(pg, f"{A_NS}avLst")
    if adj:
        for k, v in adj.items():
            etree.SubElement(av, f"{A_NS}gd", {"name": k, "fmla": f"val {v}"})

    if fill and fill.lower() != "none":
        sf = etree.SubElement(sp_pr, f"{A_NS}solidFill")
        etree.SubElement(sf, f"{A_NS}srgbClr", {"val": _clean_hex(fill)})
    else:
        etree.SubElement(sp_pr, f"{A_NS}noFill")

    if stroke and stroke.lower() != "none" and stroke_pt > 0:
        ln = etree.SubElement(sp_pr, f"{A_NS}ln", {"w": str(int(round(stroke_pt * 12_700)))})
        lsf = etree.SubElement(ln, f"{A_NS}solidFill")
        etree.SubElement(lsf, f"{A_NS}srgbClr", {"val": _clean_hex(stroke)})
    else:
        ln = etree.SubElement(sp_pr, f"{A_NS}ln")
        etree.SubElement(ln, f"{A_NS}noFill")

    if text is not None:
        sp.append(_build_tx_body(text, font=font, size_pt=size_pt, color=color, align="ctr", valign="ctr"))
    pkg.mark_dirty(sp_path)
    return sid


def add_image(
    pkg: PptxPackage,
    slide_num: int,
    *,
    src: str | Path,
    x: str | int | float,
    y: str | int | float,
    w: str | int | float | None = None,
    h: str | int | float | None = None,
    crop: tuple[float, float, float, float] | None = None,
    rot_deg: float = 0.0,
    name: str | None = None,
) -> int:
    src_path = Path(src)
    data = src_path.read_bytes()
    ext = src_path.suffix.lower()
    if ext not in MIME_EXT_MAP:
        raise ValueError(f"Unsupported image extension: {ext}")
    media_part = _next_media_part_name(pkg, ext)
    pkg.set_bytes(media_part, data)
    pkg.ensure_content_type_default(ext, MIME_EXT_MAP[ext])

    sp_path = pkg.slide_path(slide_num)
    root = pkg.get_xml(sp_path)
    sp_tree = root.find("p:cSld/p:spTree", NS)
    assert sp_tree is not None
    sid = _next_shape_id(sp_tree)
    cx, cy = pkg.slide_size()

    dims = _image_dimensions(data, ext)
    w_emu = parse_length(w, ref_emu=cx) if w is not None else None
    h_emu = parse_length(h, ref_emu=cy) if h is not None else None
    if w_emu is None and h_emu is None:
        if dims:
            # Default to 96 DPI pixel size capped to 6 in width
            w_emu = dims[0] * 9_525
            h_emu = dims[1] * 9_525
        else:
            w_emu = 4 * 914_400
            h_emu = 3 * 914_400
    elif w_emu is None and h_emu is not None:
        w_emu = int(round(h_emu * (dims[0] / dims[1]))) if dims and dims[1] else h_emu
    elif h_emu is None and w_emu is not None:
        h_emu = int(round(w_emu * (dims[1] / dims[0]))) if dims and dims[0] else w_emu

    rid = pkg.add_rel(sp_path, REL_TYPE_IMAGE, "../media/" + posixpath.basename(media_part))

    pic = etree.SubElement(sp_tree, f"{P_NS}pic")
    nv = etree.SubElement(pic, f"{P_NS}nvPicPr")
    etree.SubElement(nv, f"{P_NS}cNvPr", {"id": str(sid), "name": name or src_path.name})
    cnv_pic = etree.SubElement(nv, f"{P_NS}cNvPicPr")
    etree.SubElement(cnv_pic, f"{A_NS}picLocks", {"noChangeAspect": "1"})
    etree.SubElement(nv, f"{P_NS}nvPr")

    bf = etree.SubElement(pic, f"{P_NS}blipFill")
    etree.SubElement(bf, f"{A_NS}blip", {f"{R_NS}embed": rid})
    if crop is not None:
        l, t, r, b = crop
        etree.SubElement(bf, f"{A_NS}srcRect", {
            "l": str(int(round(l * 100_000))),
            "t": str(int(round(t * 100_000))),
            "r": str(int(round(r * 100_000))),
            "b": str(int(round(b * 100_000))),
        })
    stretch = etree.SubElement(bf, f"{A_NS}stretch")
    etree.SubElement(stretch, f"{A_NS}fillRect")

    sp_pr = etree.SubElement(pic, f"{P_NS}spPr")
    xf_attr = {"rot": str(deg_to_angle(rot_deg))} if abs(rot_deg) > 1e-4 else {}
    xf = etree.SubElement(sp_pr, f"{A_NS}xfrm", xf_attr)
    etree.SubElement(xf, f"{A_NS}off", {"x": str(parse_length(x, ref_emu=cx)), "y": str(parse_length(y, ref_emu=cy))})
    etree.SubElement(xf, f"{A_NS}ext", {"cx": str(w_emu), "cy": str(h_emu)})
    pg = etree.SubElement(sp_pr, f"{A_NS}prstGeom", {"prst": "rect"})
    etree.SubElement(pg, f"{A_NS}avLst")

    pkg.mark_dirty(sp_path)
    return sid


def _parse_table_data(raw: str) -> list[list[str]]:
    if raw.startswith("@"):
        p = Path(raw[1:])
        text = p.read_text(encoding="utf-8")
        if p.suffix.lower() == ".csv":
            return list(csv.reader(io.StringIO(text)))
        return [[str(c) for c in row] for row in json.loads(text)]
    stripped = raw.strip()
    if stripped.startswith("["):
        return [[str(c) for c in row] for row in json.loads(stripped)]
    return list(csv.reader(io.StringIO(raw)))


def add_table(
    pkg: PptxPackage,
    slide_num: int,
    *,
    data: str | list[list[str]],
    x: str | int | float,
    y: str | int | float,
    w: str | int | float,
    h: str | int | float | None = None,
    font: str = "Arial",
    size_pt: float = 14.0,
    border_color: str = "000000",
    header_fill: str | None = None,
    name: str | None = None,
) -> int:
    rows_data = _parse_table_data(data) if isinstance(data, str) else [[str(c) for c in r] for r in data]
    if not rows_data or not rows_data[0]:
        raise ValueError("Table data cannot be empty")
    n_rows = len(rows_data)
    n_cols = max(len(r) for r in rows_data)

    sp_path = pkg.slide_path(slide_num)
    root = pkg.get_xml(sp_path)
    sp_tree = root.find("p:cSld/p:spTree", NS)
    assert sp_tree is not None
    sid = _next_shape_id(sp_tree)
    cx, cy = pkg.slide_size()

    w_emu = parse_length(w, ref_emu=cx)
    h_emu = parse_length(h, ref_emu=cy) if h is not None else n_rows * int(round((size_pt + 12) * 12_700))
    col_w = w_emu // n_cols
    row_h = h_emu // n_rows

    gf = etree.SubElement(sp_tree, f"{P_NS}graphicFrame")
    nv = etree.SubElement(gf, f"{P_NS}nvGraphicFramePr")
    etree.SubElement(nv, f"{P_NS}cNvPr", {"id": str(sid), "name": name or f"Table {sid}"})
    cnv = etree.SubElement(nv, f"{P_NS}cNvGraphicFramePr")
    etree.SubElement(cnv, f"{A_NS}graphicLocks", {"noGrp": "1"})
    etree.SubElement(nv, f"{P_NS}nvPr")

    xf = etree.SubElement(gf, f"{P_NS}xfrm")
    etree.SubElement(xf, f"{A_NS}off", {"x": str(parse_length(x, ref_emu=cx)), "y": str(parse_length(y, ref_emu=cy))})
    etree.SubElement(xf, f"{A_NS}ext", {"cx": str(w_emu), "cy": str(h_emu)})

    graphic = etree.SubElement(gf, f"{A_NS}graphic")
    gdata = etree.SubElement(graphic, f"{A_NS}graphicData", {"uri": "http://schemas.openxmlformats.org/drawingml/2006/table"})
    tbl = etree.SubElement(gdata, f"{A_NS}tbl")
    tbl_pr = etree.SubElement(tbl, f"{A_NS}tblPr")
    tsid = etree.SubElement(tbl_pr, f"{A_NS}tableStyleId")
    tsid.text = "{5940675A-B579-460E-94D1-54222C63F5DA}"

    grid = etree.SubElement(tbl, f"{A_NS}tblGrid")
    for _ in range(n_cols):
        etree.SubElement(grid, f"{A_NS}gridCol", {"w": str(col_w)})

    b_hx = _clean_hex(border_color)
    hf_hx = _clean_hex(header_fill) if header_fill else None

    for r_idx, row in enumerate(rows_data):
        tr = etree.SubElement(tbl, f"{A_NS}tr", {"h": str(row_h)})
        for c_idx in range(n_cols):
            val = row[c_idx] if c_idx < len(row) else ""
            tc = etree.SubElement(tr, f"{A_NS}tc")
            tx = etree.SubElement(tc, f"{A_NS}txBody")
            etree.SubElement(tx, f"{A_NS}bodyPr")
            etree.SubElement(tx, f"{A_NS}lstStyle")
            p = etree.SubElement(tx, f"{A_NS}p")
            etree.SubElement(p, f"{A_NS}pPr", {"algn": "ctr"})
            if val:
                r = etree.SubElement(p, f"{A_NS}r")
                rpr = etree.SubElement(r, f"{A_NS}rPr", {
                    "lang": "en-US",
                    "sz": str(int(round(size_pt * 100))),
                    **({"b": "1"} if r_idx == 0 and hf_hx else {}),
                })
                etree.SubElement(rpr, f"{A_NS}latin", {"typeface": font})
                etree.SubElement(rpr, f"{A_NS}cs", {"typeface": font})
                t = etree.SubElement(r, f"{A_NS}t")
                t.text = val
            else:
                etree.SubElement(p, f"{A_NS}endParaRPr", {"lang": "en-US", "sz": str(int(round(size_pt * 100)))})

            tc_pr = etree.SubElement(tc, f"{A_NS}tcPr", {"anchor": "ctr"})
            for tag in ("lnL", "lnR", "lnT", "lnB"):
                ln = etree.SubElement(tc_pr, f"{A_NS}{tag}", {"w": "12700"})
                lsf = etree.SubElement(ln, f"{A_NS}solidFill")
                etree.SubElement(lsf, f"{A_NS}srgbClr", {"val": b_hx})
            if r_idx == 0 and hf_hx:
                sf = etree.SubElement(tc_pr, f"{A_NS}solidFill")
                etree.SubElement(sf, f"{A_NS}srgbClr", {"val": hf_hx})

    pkg.mark_dirty(sp_path)
    return sid


def set_text(
    pkg: PptxPackage,
    slide_num: int,
    target: str,
    text: str,
    *,
    cell: tuple[int, int] | None = None,
) -> None:
    """Replace text while preserving existing run & paragraph formatting."""
    sp_path = pkg.slide_path(slide_num)
    root = pkg.get_xml(sp_path)
    el = find_element(root, target)

    if cell is not None:
        r_idx, c_idx = cell
        tbl = el.find(".//a:tbl", NS)
        if tbl is None:
            raise ValueError(f"Element {target!r} is not a table")
        rows = tbl.findall("a:tr", NS)
        tcs = rows[r_idx - 1].findall("a:tc", NS)
        tx_body = tcs[c_idx - 1].find("a:txBody", NS)
    else:
        tx_body = el.find("p:txBody", NS)

    if tx_body is None:
        raise ValueError(f"Element {target!r} has no text body")

    existing_p = tx_body.find("a:p", NS)
    sample_ppr = copy.deepcopy(existing_p.find("a:pPr", NS)) if existing_p is not None and existing_p.find("a:pPr", NS) is not None else None
    sample_rpr = None
    if existing_p is not None:
        r0 = existing_p.find("a:r/a:rPr", NS)
        if r0 is None:
            r0 = existing_p.find("a:endParaRPr", NS)
        if r0 is not None:
            sample_rpr = copy.deepcopy(r0)
            if local_name(sample_rpr.tag) == "endParaRPr":
                sample_rpr.tag = f"{A_NS}rPr"

    for p in list(tx_body.findall("a:p", NS)):
        tx_body.remove(p)

    for line in text.split("\n"):
        p = etree.SubElement(tx_body, f"{A_NS}p")
        if sample_ppr is not None:
            p.append(copy.deepcopy(sample_ppr))
        r = etree.SubElement(p, f"{A_NS}r")
        if sample_rpr is not None:
            r.append(copy.deepcopy(sample_rpr))
        else:
            etree.SubElement(r, f"{A_NS}rPr", {"lang": "en-US"})
        t = etree.SubElement(r, f"{A_NS}t")
        t.text = line

    pkg.mark_dirty(sp_path)


def set_pos(
    pkg: PptxPackage,
    slide_num: int,
    target: str,
    *,
    x: str | int | float | None = None,
    y: str | int | float | None = None,
    w: str | int | float | None = None,
    h: str | int | float | None = None,
    rot_deg: float | None = None,
) -> None:
    sp_path = pkg.slide_path(slide_num)
    root = pkg.get_xml(sp_path)
    el = find_element(root, target)
    tag = local_name(el.tag)
    cx, cy = pkg.slide_size()

    if tag == "graphicFrame":
        parent = el
        xf = el.find("p:xfrm", NS)
        if xf is None:
            xf = etree.SubElement(parent, f"{P_NS}xfrm")
    elif tag == "grpSp":
        parent = el.find("p:grpSpPr", NS)
        xf = parent.find("a:xfrm", NS)
        if xf is None:
            xf = etree.SubElement(parent, f"{A_NS}xfrm")
    else:
        parent = el.find("p:spPr", NS)
        if parent is None:
            parent = etree.SubElement(el, f"{P_NS}spPr")
        xf = parent.find("a:xfrm", NS)
        if xf is None:
            xf = etree.SubElement(parent, f"{A_NS}xfrm")

    off = xf.find("a:off", NS)
    if off is None:
        off = etree.SubElement(xf, f"{A_NS}off", {"x": "0", "y": "0"})
    ext = xf.find("a:ext", NS)
    if ext is None:
        ext = etree.SubElement(xf, f"{A_NS}ext", {"cx": "0", "cy": "0"})

    if x is not None:
        off.set("x", str(parse_length(x, ref_emu=cx)))
    if y is not None:
        off.set("y", str(parse_length(y, ref_emu=cy)))
    if w is not None:
        ext.set("cx", str(parse_length(w, ref_emu=cx)))
    if h is not None:
        ext.set("cy", str(parse_length(h, ref_emu=cy)))
    if rot_deg is not None:
        xf.set("rot", str(deg_to_angle(rot_deg)))
    pkg.mark_dirty(sp_path)


def delete_element(pkg: PptxPackage, slide_num: int, target: str) -> None:
    sp_path = pkg.slide_path(slide_num)
    root = pkg.get_xml(sp_path)
    el = find_element(root, target)
    parent = el.getparent()
    if parent is not None:
        parent.remove(el)
    pkg.mark_dirty(sp_path)


def apply_patch(pkg: PptxPackage, ops: list[dict[str, Any]]) -> list[str]:
    """Execute a list of JSON edit/slide operations atomically in one save cycle."""
    log: list[str] = []
    for op in ops:
        action = op.get("op", "")
        if action == "slide-add":
            n = slide_add(pkg, layout_num=int(op.get("layout", 1)), after=op.get("after"))
            log.append(f"added slide {n}")
        elif action == "slide-clone":
            n = slide_clone(pkg, int(op["slide"]), after=op.get("after"))
            log.append(f"cloned slide {op['slide']} -> {n}")
        elif action == "slide-delete":
            slide_delete(pkg, int(op["slide"]))
            log.append(f"deleted slide {op['slide']}")
        elif action == "slide-move":
            slide_move(pkg, int(op["from"]), int(op["to"]))
            log.append(f"moved slide {op['from']} -> {op['to']}")
        elif action == "add-text":
            sid = add_text(
                pkg, int(op["slide"]), text=op["text"], x=op["x"], y=op["y"], w=op["w"], h=op["h"],
                font=op.get("font", "Arial"), size_pt=float(op.get("size", 18)),
                color=op.get("color", "000000"), bold=bool(op.get("bold", False)),
                italic=bool(op.get("italic", False)), align=op.get("align", "l"),
                valign=op.get("valign", "t"), rot_deg=float(op.get("rot", 0)),
                fill=op.get("fill"), wrap=op.get("wrap", "square"), name=op.get("name"),
            )
            log.append(f"add-text id={sid}")
        elif action == "add-shape":
            sid = add_shape(
                pkg, int(op["slide"]), preset=op.get("preset", "rect"),
                x=op["x"], y=op["y"], w=op["w"], h=op["h"],
                fill=op.get("fill"), stroke=op.get("stroke", "000000"),
                stroke_pt=float(op.get("stroke_w", 1.5)), rot_deg=float(op.get("rot", 0)),
                adj=op.get("adj"), text=op.get("text"), name=op.get("name"),
            )
            log.append(f"add-shape id={sid}")
        elif action == "add-image":
            crop = tuple(op["crop"]) if "crop" in op and op["crop"] is not None else None
            sid = add_image(
                pkg, int(op["slide"]), src=op["src"], x=op["x"], y=op["y"],
                w=op.get("w"), h=op.get("h"), crop=crop, rot_deg=float(op.get("rot", 0)),
                name=op.get("name"),
            )
            log.append(f"add-image id={sid}")
        elif action == "add-table":
            sid = add_table(
                pkg, int(op["slide"]), data=op["data"], x=op["x"], y=op["y"], w=op["w"],
                h=op.get("h"), font=op.get("font", "Arial"), size_pt=float(op.get("size", 14)),
                border_color=op.get("border", "000000"), header_fill=op.get("header_fill"),
                name=op.get("name"),
            )
            log.append(f"add-table id={sid}")
        elif action == "set-text":
            cell = tuple(op["cell"]) if "cell" in op and op["cell"] is not None else None
            set_text(pkg, int(op["slide"]), str(op["target"]), op["text"], cell=cell)
            log.append(f"set-text slide={op['slide']} target={op['target']}")
        elif action == "set-pos":
            set_pos(
                pkg, int(op["slide"]), str(op["target"]),
                x=op.get("x"), y=op.get("y"), w=op.get("w"), h=op.get("h"),
                rot_deg=float(op["rot"]) if "rot" in op and op["rot"] is not None else None,
            )
            log.append(f"set-pos slide={op['slide']} target={op['target']}")
        elif action == "delete":
            delete_element(pkg, int(op["slide"]), str(op["target"]))
            log.append(f"delete slide={op['slide']} target={op['target']}")
        else:
            raise ValueError(f"Unknown patch op: {action!r}")
    return log


# --- Direct XML access ---

def xml_list(pkg: PptxPackage) -> list[str]:
    return [n for n in pkg.names() if n.endswith((".xml", ".rels"))]


def xml_get(pkg: PptxPackage, part_alias: str) -> str:
    part = resolve_part_shortcut(part_alias)
    if not pkg.has(part):
        raise FileNotFoundError(f"Part not found: {part}")
    elem = pkg.get_xml(part)
    return etree.tostring(elem, pretty_print=True, encoding="unicode")


def xml_set(pkg: PptxPackage, part_alias: str, content: str) -> str:
    part = resolve_part_shortcut(part_alias)
    # Validate well-formed XML before modifying package
    elem = etree.fromstring(content.encode("utf-8"), parser=etree.XMLParser(resolve_entities=False, huge_tree=True))
    pkg.set_xml(part, elem)
    return part


def xml_xpath(pkg: PptxPackage, part_alias: str, expr: str) -> list[str]:
    part = resolve_part_shortcut(part_alias)
    if not pkg.has(part):
        raise FileNotFoundError(f"Part not found: {part}")
    root = pkg.get_xml(part)
    matches = root.xpath(expr, namespaces=NS)
    out: list[str] = []
    for m in matches:
        if isinstance(m, etree._Element):
            out.append(etree.tostring(m, pretty_print=True, encoding="unicode").rstrip())
        else:
            out.append(str(m))
    return out

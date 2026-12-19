"""Atomic OOXML ZIP package loader, navigator, and saver."""

from __future__ import annotations

import os
import posixpath
import tempfile
import zipfile
from pathlib import Path

from lxml import etree

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
    "a14": "http://schemas.microsoft.com/office/drawing/2010/main",
    "a16": "http://schemas.microsoft.com/office/drawing/2014/main",
    "p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
}

A_NS = f"{{{NS['a']}}}"
P_NS = f"{{{NS['p']}}}"
R_NS = f"{{{NS['r']}}}"
REL_NS = f"{{{NS['rel']}}}"
CT_NS = f"{{{NS['ct']}}}"

REL_TYPE_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
REL_TYPE_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
REL_TYPE_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
REL_TYPE_THEME = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
REL_TYPE_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
REL_TYPE_NOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"

CT_SLIDE = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"

MIME_EXT_MAP = {
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".gif": "image/gif",
    ".svg": "image/svg+xml",
    ".webp": "image/webp",
    ".bmp": "image/bmp",
    ".tif": "image/tiff",
    ".tiff": "image/tiff",
    ".emf": "image/x-emf",
    ".wmf": "image/x-wmf",
}


def qname(prefix: str, local: str) -> str:
    return f"{{{NS[prefix]}}}{local}"


def local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


def rels_path_for(part_path: str) -> str:
    norm = part_path.lstrip("/")
    d, f = posixpath.split(norm)
    if d:
        return posixpath.join(d, "_rels", f + ".rels")
    return posixpath.join("_rels", f + ".rels")


def resolve_target(source_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    base = posixpath.dirname(source_part.lstrip("/"))
    return posixpath.normpath(posixpath.join(base, target))


def resolve_part_shortcut(name: str) -> str:
    """Resolve short aliases like 'slide3', 'layout2', 'master1', 'theme1', 'presentation'."""
    s = name.strip().lstrip("/")
    low = s.lower()
    if low in ("presentation", "pres"):
        return "ppt/presentation.xml"
    if low in ("tablestyles", "table_styles"):
        return "ppt/tableStyles.xml"
    if low in ("content_types", "contenttypes", "[content_types].xml"):
        return "[Content_Types].xml"
    if low.startswith("slide") and low[5:].isdigit():
        return f"ppt/slides/slide{low[5:]}.xml"
    if low.startswith("layout") and low[6:].isdigit():
        return f"ppt/slideLayouts/slideLayout{low[6:]}.xml"
    if low.startswith("master") and low[6:].isdigit():
        return f"ppt/slideMasters/slideMaster{low[6:]}.xml"
    if low.startswith("theme") and low[5:].isdigit():
        return f"ppt/theme/theme{low[5:]}.xml"
    if low.startswith("notes") and low[5:].isdigit():
        return f"ppt/notesSlides/notesSlide{low[5:]}.xml"
    return s


class PptxPackage:
    """In-memory OOXML PPTX package preserving untouched entries byte-for-byte."""

    def __init__(self, path: str | Path | None = None, entries: dict[str, bytes] | None = None):
        self.path = Path(path) if path is not None else None
        self._entries: dict[str, bytes] = {}
        self._xml_cache: dict[str, etree._Element] = {}
        self._dirty_xml: set[str] = set()
        if entries is not None:
            self._entries = {k.lstrip("/"): v for k, v in entries.items()}
        elif self.path is not None:
            with zipfile.ZipFile(self.path, "r") as zf:
                for info in zf.infolist():
                    name = info.filename.lstrip("/")
                    if name and not name.endswith("/"):
                        self._entries[name] = zf.read(info.filename)

    @classmethod
    def open(cls, path: str | Path) -> PptxPackage:
        return cls(path=path)

    def names(self) -> list[str]:
        return sorted(set(self._entries.keys()) | set(self._xml_cache.keys()))

    def has(self, part: str) -> bool:
        p = part.lstrip("/")
        return p in self._entries or p in self._xml_cache

    def get_bytes(self, part: str) -> bytes:
        p = part.lstrip("/")
        if p in self._dirty_xml:
            return self._serialize_xml(self._xml_cache[p])
        return self._entries[p]

    def set_bytes(self, part: str, data: bytes) -> None:
        p = part.lstrip("/")
        self._entries[p] = data
        self._xml_cache.pop(p, None)
        self._dirty_xml.discard(p)

    def delete_part(self, part: str) -> None:
        p = part.lstrip("/")
        self._entries.pop(p, None)
        self._xml_cache.pop(p, None)
        self._dirty_xml.discard(p)

    def get_xml(self, part: str) -> etree._Element:
        p = part.lstrip("/")
        if p not in self._xml_cache:
            parser = etree.XMLParser(resolve_entities=False, huge_tree=True)
            self._xml_cache[p] = etree.fromstring(self._entries[p], parser=parser)
        return self._xml_cache[p]

    def set_xml(self, part: str, elem: etree._Element) -> None:
        p = part.lstrip("/")
        self._xml_cache[p] = elem
        self._dirty_xml.add(p)

    def mark_dirty(self, part: str) -> None:
        p = part.lstrip("/")
        if p in self._xml_cache:
            self._dirty_xml.add(p)

    @staticmethod
    def _serialize_xml(elem: etree._Element) -> bytes:
        return etree.tostring(elem, xml_declaration=True, encoding="UTF-8", standalone=True)

    def save(self, out_path: str | Path | None = None) -> Path:
        target = Path(out_path) if out_path is not None else self.path
        if target is None:
            raise ValueError("No output path specified")
        target = target.resolve()
        target.parent.mkdir(parents=True, exist_ok=True)

        # Flush dirty XML entries into bytes snapshot
        payload: dict[str, bytes] = dict(self._entries)
        for p in self._dirty_xml:
            payload[p] = self._serialize_xml(self._xml_cache[p])

        fd, tmp_name = tempfile.mkstemp(prefix=".pptx_cli_", suffix=".tmp", dir=str(target.parent))
        os.close(fd)
        try:
            with zipfile.ZipFile(tmp_name, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                for name in payload:
                    zf.writestr(name, payload[name])
            os.replace(tmp_name, target)
        except Exception:
            try:
                os.unlink(tmp_name)
            except OSError:
                pass
            raise
        self._entries = payload
        self._dirty_xml.clear()
        self.path = target
        return target

    # --- Relationships & Presentation Navigation ---

    def get_rels(self, part: str) -> dict[str, tuple[str, str, str]]:
        """Return ``{rId: (type_uri, target, target_mode)}`` for a part."""
        rp = rels_path_for(part)
        if not self.has(rp):
            return {}
        root = self.get_xml(rp)
        rels: dict[str, tuple[str, str, str]] = {}
        for el in root:
            if local_name(el.tag) == "Relationship":
                rid = el.get("Id", "")
                rels[rid] = (
                    el.get("Type", ""),
                    el.get("Target", ""),
                    el.get("TargetMode", ""),
                )
        return rels

    def resolve_rel(self, part: str, rid: str) -> str | None:
        rels = self.get_rels(part)
        info = rels.get(rid)
        if info is None or info[2].lower() == "external":
            return None
        return resolve_target(part, info[1])

    def find_rel_by_type(self, part: str, type_substr: str) -> str | None:
        for _rid, (rtype, target, mode) in self.get_rels(part).items():
            if mode.lower() != "external" and type_substr in rtype:
                return resolve_target(part, target)
        return None

    def next_rid(self, part: str) -> str:
        rels = self.get_rels(part)
        max_n = 0
        for rid in rels:
            if rid.startswith("rId") and rid[3:].isdigit():
                max_n = max(max_n, int(rid[3:]))
        return f"rId{max_n + 1}"

    def add_rel(self, part: str, type_uri: str, target: str, target_mode: str | None = None) -> str:
        rp = rels_path_for(part)
        if self.has(rp):
            root = self.get_xml(rp)
        else:
            root = etree.Element(f"{REL_NS}Relationships", nsmap={None: NS["rel"]})
            self.set_xml(rp, root)
        rid = self.next_rid(part)
        attrib = {"Id": rid, "Type": type_uri, "Target": target}
        if target_mode:
            attrib["TargetMode"] = target_mode
        etree.SubElement(root, f"{REL_NS}Relationship", attrib)
        self.mark_dirty(rp)
        return rid

    def ensure_content_type_default(self, ext: str, mime: str) -> None:
        ext_clean = ext.lstrip(".").lower()
        ct = self.get_xml("[Content_Types].xml")
        for el in ct:
            if local_name(el.tag) == "Default" and el.get("Extension", "").lower() == ext_clean:
                return
        etree.SubElement(ct, f"{CT_NS}Default", {"Extension": ext_clean, "ContentType": mime})
        self.mark_dirty("[Content_Types].xml")

    def set_content_type_override(self, part: str, mime: str) -> None:
        part_name = "/" + part.lstrip("/")
        ct = self.get_xml("[Content_Types].xml")
        for el in ct:
            if local_name(el.tag) == "Override" and el.get("PartName") == part_name:
                el.set("ContentType", mime)
                self.mark_dirty("[Content_Types].xml")
                return
        etree.SubElement(ct, f"{CT_NS}Override", {"PartName": part_name, "ContentType": mime})
        self.mark_dirty("[Content_Types].xml")

    def remove_content_type_override(self, part: str) -> None:
        part_name = "/" + part.lstrip("/")
        ct = self.get_xml("[Content_Types].xml")
        for el in list(ct):
            if local_name(el.tag) == "Override" and el.get("PartName") == part_name:
                ct.remove(el)
                self.mark_dirty("[Content_Types].xml")

    def slide_paths(self) -> list[str]:
        """Return slide part paths in presentation ``<p:sldIdLst>`` order."""
        pres = self.get_xml("ppt/presentation.xml")
        paths: list[str] = []
        for sld_id in pres.findall("p:sldIdLst/p:sldId", NS):
            rid = sld_id.get(f"{R_NS}id", "")
            target = self.resolve_rel("ppt/presentation.xml", rid)
            if target and self.has(target):
                paths.append(target)
        return paths

    def slide_path(self, slide_num: int) -> str:
        paths = self.slide_paths()
        if slide_num < 1 or slide_num > len(paths):
            raise IndexError(f"Slide {slide_num} out of range (1..{len(paths)})")
        return paths[slide_num - 1]

    def slide_size(self) -> tuple[int, int]:
        pres = self.get_xml("ppt/presentation.xml")
        sz = pres.find("p:sldSz", NS)
        if sz is None:
            return (12_192_000, 6_858_000)  # 16:9 default
        return (int(sz.get("cx", "12192000")), int(sz.get("cy", "6858000")))

    def first_slide_num(self) -> int:
        pres = self.get_xml("ppt/presentation.xml")
        raw = pres.get("firstSlideNum")
        return int(raw) if raw is not None else 1

    def get_slide_layout(self, slide_path: str) -> str | None:
        return self.find_rel_by_type(slide_path, "/slideLayout")

    def get_slide_master(self, layout_path: str | None) -> str | None:
        if not layout_path:
            return None
        return self.find_rel_by_type(layout_path, "/slideMaster")

    def get_theme(self, master_path: str | None) -> str | None:
        if master_path:
            t = self.find_rel_by_type(master_path, "/theme")
            if t and self.has(t):
                return t
        if self.has("ppt/theme/theme1.xml"):
            return "ppt/theme/theme1.xml"
        return None

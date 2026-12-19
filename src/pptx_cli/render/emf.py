"""Zero-dependency EMF/WMF -> PNG converter.

On Windows, uses built-in ``gdiplus.dll`` via stdlib ``ctypes``.
On macOS/Linux, uses ``magick`` / ``convert`` / ``inkscape`` if installed.
"""

from __future__ import annotations

import shutil
import subprocess
import sys
import tempfile
from pathlib import Path


def convert_metafile_to_png(raw: bytes, ext: str) -> bytes | None:
    """Convert raw ``.emf`` or ``.wmf`` bytes to PNG bytes, or ``None`` if unavailable."""
    ext = ext.lower()
    if ext not in (".emf", ".wmf"):
        return None
    if sys.platform == "win32":
        png = _convert_windows_gdiplus(raw, ext)
        if png:
            return png
    return _convert_external_tool(raw, ext)


def _convert_windows_gdiplus(raw: bytes, ext: str) -> bytes | None:
    try:
        import ctypes
        from ctypes import wintypes

        class _GdiplusStartupInput(ctypes.Structure):
            _fields_ = [
                ("GdiplusVersion", ctypes.c_uint32),
                ("DebugEventCallback", ctypes.c_void_p),
                ("SuppressBackgroundThread", wintypes.BOOL),
                ("SuppressExternalCodecs", wintypes.BOOL),
            ]

        class _GUID(ctypes.Structure):
            _fields_ = [
                ("Data1", ctypes.c_uint32),
                ("Data2", ctypes.c_uint16),
                ("Data3", ctypes.c_uint16),
                ("Data4", ctypes.c_ubyte * 8),
            ]

        # PNG encoder CLSID: {557CF406-1A04-11D3-9A73-0000F81EF32E}
        png_clsid = _GUID(
            0x557CF406, 0x1A04, 0x11D3,
            (ctypes.c_ubyte * 8)(0x9A, 0x73, 0x00, 0x00, 0xF8, 0x1E, 0xF3, 0x2E),
        )

        gdiplus = ctypes.WinDLL("gdiplus")
        token = ctypes.c_ulonglong(0)
        si = _GdiplusStartupInput(1, None, False, False)
        if gdiplus.GdiplusStartup(ctypes.byref(token), ctypes.byref(si), None) != 0:
            return None

        try:
            with tempfile.TemporaryDirectory(prefix="pptx_cli_emf_") as td:
                in_path = Path(td) / f"in{ext}"
                out_path = Path(td) / "out.png"
                in_path.write_bytes(raw)

                img = ctypes.c_void_p()
                st = gdiplus.GdipLoadImageFromFile(str(in_path), ctypes.byref(img))
                if st != 0 or not img.value:
                    return None
                try:
                    st2 = gdiplus.GdipSaveImageToFile(
                        img, str(out_path), ctypes.byref(png_clsid), None
                    )
                    if st2 != 0 or not out_path.is_file():
                        return None
                    return out_path.read_bytes()
                finally:
                    gdiplus.GdipDisposeImage(img)
        finally:
            gdiplus.GdiplusShutdown(token)
    except Exception:
        return None


def _convert_external_tool(raw: bytes, ext: str) -> bytes | None:
    tool = shutil.which("magick") or shutil.which("inkscape") or shutil.which("convert")
    if not tool:
        return None
    try:
        with tempfile.TemporaryDirectory(prefix="pptx_cli_emf_") as td:
            in_path = Path(td) / f"in{ext}"
            out_path = Path(td) / "out.png"
            in_path.write_bytes(raw)
            name = Path(tool).name.lower()
            if "inkscape" in name:
                cmd = [tool, str(in_path), "--export-type=png", f"--export-filename={out_path}"]
            else:
                cmd = [tool, str(in_path), str(out_path)]
            subprocess.run(cmd, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=20)
            if out_path.is_file() and out_path.stat().st_size > 0:
                return out_path.read_bytes()
    except Exception:
        return None
    return None

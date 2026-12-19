"""Zero-dependency headless Chrome/Edge/Chromium screenshot capture.

Primary path: launches a single headless Chromium instance with a remote
debugging port and captures all requested slides via pure-Python RFC 6455
WebSocket CDP messages (no Playwright or Selenium dependency).

Fallback path: ``--headless=new --screenshot=...`` per file.
"""

from __future__ import annotations

import base64
import hashlib
import json
import os
import re
import shutil
import socket
import struct
import subprocess
import tempfile
import threading
import time
import urllib.request
from pathlib import Path


def find_browser(explicit: str | None = None) -> str | None:
    """Locate a Chrome, Edge, or Chromium executable on Windows/macOS/Linux."""
    candidates: list[str] = []
    if explicit:
        candidates.append(explicit)
    env_b = os.environ.get("PPTX_CLI_BROWSER")
    if env_b:
        candidates.append(env_b)

    for cmd in ("google-chrome", "chromium", "chromium-browser", "microsoft-edge", "msedge", "chrome"):
        found = shutil.which(cmd)
        if found:
            candidates.append(found)

    # Platform standard locations
    if os.name == "nt":
        prog = os.environ.get("PROGRAMFILES", r"C:\Program Files")
        prog86 = os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)")
        local = os.environ.get("LOCALAPPDATA", "")
        candidates.extend([
            os.path.join(prog, r"Google\Chrome\Application\chrome.exe"),
            os.path.join(prog86, r"Google\Chrome\Application\chrome.exe"),
            os.path.join(local, r"Google\Chrome\Application\chrome.exe"),
            os.path.join(prog86, r"Microsoft\Edge\Application\msedge.exe"),
            os.path.join(prog, r"Microsoft\Edge\Application\msedge.exe"),
        ])
    else:
        candidates.extend([
            "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
            "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
            "/Applications/Chromium.app/Contents/MacOS/Chromium",
            "/usr/bin/google-chrome",
            "/usr/bin/chromium",
            "/usr/bin/chromium-browser",
            "/usr/bin/microsoft-edge",
        ])

    # Check Playwright cache if nothing else found
    pw_cache = Path.home() / ".cache" / "ms-playwright"
    if pw_cache.is_dir():
        for pattern in ("chrome-*/chrome-*/chrome", "chromium-*/chrome-linux/chrome"):
            for p in pw_cache.glob(pattern):
                candidates.append(str(p))

    for c in candidates:
        if c and Path(c).is_file():
            return c
    return None


class _MiniWebSocket:
    """Minimal pure-Python RFC 6455 client for local CDP WebSocket endpoints."""

    def __init__(self, ws_url: str, timeout: float = 30.0):
        m = re.match(r"^ws://([^:/]+):(\d+)(/.*)$", ws_url)
        if not m:
            raise ValueError(f"Unsupported WebSocket URL: {ws_url}")
        host, port, path = m.group(1), int(m.group(2)), m.group(3)
        self._sock = socket.create_connection((host, port), timeout=timeout)
        self._sock.settimeout(timeout)
        self._buf = bytearray()
        self._handshake(host, port, path)

    def _handshake(self, host: str, port: int, path: str) -> None:
        key = base64.b64encode(os.urandom(16)).decode("ascii")
        req = (
            f"GET {path} HTTP/1.1\r\n"
            f"Host: {host}:{port}\r\n"
            "Upgrade: websocket\r\n"
            "Connection: Upgrade\r\n"
            f"Sec-WebSocket-Key: {key}\r\n"
            "Sec-WebSocket-Version: 13\r\n\r\n"
        )
        self._sock.sendall(req.encode("ascii"))
        while b"\r\n\r\n" not in self._buf:
            chunk = self._sock.recv(4096)
            if not chunk:
                raise ConnectionError("WebSocket handshake closed")
            self._buf.extend(chunk)
        header_end = self._buf.index(b"\r\n\r\n") + 4
        headers = bytes(self._buf[:header_end]).decode("latin-1")
        del self._buf[:header_end]
        if "101" not in headers.splitlines()[0]:
            raise ConnectionError(f"WebSocket handshake rejected: {headers.splitlines()[0]}")
        expected = base64.b64encode(
            hashlib.sha1((key + "258EAFA5-E914-47DA-95CA-C5AB0DC85B11").encode("ascii")).digest()
        ).decode("ascii")
        if expected not in headers:
            raise ConnectionError("Invalid Sec-WebSocket-Accept header")

    def _read_exact(self, n: int) -> bytes:
        while len(self._buf) < n:
            chunk = self._sock.recv(max(4096, n - len(self._buf)))
            if not chunk:
                raise ConnectionError("WebSocket connection closed")
            self._buf.extend(chunk)
        out = bytes(self._buf[:n])
        del self._buf[:n]
        return out

    def send_text(self, text: str) -> None:
        payload = text.encode("utf-8")
        header = bytearray([0x81])  # FIN + text
        length = len(payload)
        if length < 126:
            header.append(0x80 | length)
        elif length < 65536:
            header.append(0x80 | 126)
            header.extend(struct.pack("!H", length))
        else:
            header.append(0x80 | 127)
            header.extend(struct.pack("!Q", length))
        mask = os.urandom(4)
        header.extend(mask)
        masked = bytes(b ^ mask[i & 3] for i, b in enumerate(payload))
        self._sock.sendall(bytes(header) + masked)

    def recv_text(self) -> str:
        msg = bytearray()
        while True:
            b0, b1 = self._read_exact(2)
            fin = bool(b0 & 0x80)
            opcode = b0 & 0x0F
            masked = bool(b1 & 0x80)
            length = b1 & 0x7F
            if length == 126:
                length = struct.unpack("!H", self._read_exact(2))[0]
            elif length == 127:
                length = struct.unpack("!Q", self._read_exact(8))[0]
            mask = self._read_exact(4) if masked else None
            payload = self._read_exact(length)
            if mask is not None:
                payload = bytes(b ^ mask[i & 3] for i, b in enumerate(payload))
            if opcode == 0x8:
                raise ConnectionError("WebSocket closed by peer")
            if opcode == 0x9:  # ping -> pong
                self._send_pong(payload)
                continue
            if opcode == 0xA:  # pong
                continue
            if opcode in (0x0, 0x1, 0x2):
                msg.extend(payload)
                if fin:
                    return msg.decode("utf-8")

    def _send_pong(self, payload: bytes) -> None:
        header = bytearray([0x8A, 0x80 | len(payload)])
        mask = os.urandom(4)
        header.extend(mask)
        masked = bytes(b ^ mask[i & 3] for i, b in enumerate(payload))
        self._sock.sendall(bytes(header) + masked)

    def close(self) -> None:
        try:
            self._sock.close()
        except OSError:
            pass


class _CdpSession:
    def __init__(self, ws_url: str):
        self._ws = _MiniWebSocket(ws_url, timeout=45.0)
        self._next_id = 0
        self._events: list[dict] = []

    def clear_events(self) -> None:
        self._events.clear()

    def call(self, method: str, params: dict | None = None) -> dict:
        self._next_id += 1
        cid = self._next_id
        msg = {"id": cid, "method": method}
        if params is not None:
            msg["params"] = params
        self._ws.send_text(json.dumps(msg))
        while True:
            raw = json.loads(self._ws.recv_text())
            if raw.get("id") == cid:
                if "error" in raw:
                    raise RuntimeError(f"CDP {method} error: {raw['error']}")
                return raw.get("result", {})
            if "method" in raw:
                self._events.append(raw)

    def wait_event(self, event_name: str, timeout: float = 20.0) -> dict:
        for i, ev in enumerate(self._events):
            if ev.get("method") == event_name:
                self._events.pop(i)
                return ev.get("params", {})
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            raw = json.loads(self._ws.recv_text())
            if raw.get("method") == event_name:
                return raw.get("params", {})
            if "method" in raw:
                self._events.append(raw)
        raise TimeoutError(f"Timed out waiting for CDP event {event_name}")

    def close(self) -> None:
        self._ws.close()


def _wait_for_cdp_port(proc: subprocess.Popen, timeout: float = 15.0) -> int:
    port_holder: list[int] = []
    err_lines: list[str] = []

    def reader() -> None:
        assert proc.stderr is not None
        for line in proc.stderr:
            err_lines.append(line)
            m = re.search(r"DevTools listening on ws://[^:]+:(\d+)/", line)
            if m and not port_holder:
                port_holder.append(int(m.group(1)))

    t = threading.Thread(target=reader, daemon=True)
    t.start()
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        if port_holder:
            return port_holder[0]
        if proc.poll() is not None:
            break
        time.sleep(0.05)
    raise RuntimeError(f"Chrome CDP failed to start. stderr: {''.join(err_lines)[-600:]}")


def _capture_via_cdp(
    browser: str,
    jobs: list[tuple[Path, Path, int, int, float]],
) -> None:
    """Capture ``[(html_path, png_path, css_w, css_h, dpr), ...]`` in one browser launch."""
    profile_dir = tempfile.mkdtemp(prefix="pptx_cli_cdp_")
    args = [
        browser,
        "--headless=new",
        "--remote-debugging-port=0",
        f"--user-data-dir={profile_dir}",
        "--disable-gpu",
        "--no-sandbox",
        "--hide-scrollbars",
        "--allow-file-access-from-files",
        "--disable-extensions",
        "--no-first-run",
        "--no-default-browser-check",
        "--disable-background-networking",
        "--disable-sync",
        "about:blank",
    ]
    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if os.name == "nt" else 0
    proc = subprocess.Popen(
        args,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.PIPE,
        text=True,
        encoding="utf-8",
        errors="replace",
        creationflags=creationflags,
    )
    session: _CdpSession | None = None
    try:
        port = _wait_for_cdp_port(proc)
        # Find or create a page target
        ws_url: str | None = None
        for _ in range(20):
            try:
                with urllib.request.urlopen(f"http://127.0.0.1:{port}/json/list", timeout=5) as r:
                    targets = json.loads(r.read())
                for t in targets:
                    if t.get("type") == "page" and t.get("webSocketDebuggerUrl"):
                        ws_url = t["webSocketDebuggerUrl"]
                        break
                if ws_url:
                    break
            except Exception:
                pass
            time.sleep(0.1)
        if not ws_url:
            raise RuntimeError("No CDP page target available")

        session = _CdpSession(ws_url)
        session.call("Page.enable")
        session.call("Runtime.enable")

        for html_path, png_path, css_w, css_h, dpr in jobs:
            session.call(
                "Emulation.setDeviceMetricsOverride",
                {
                    "width": int(round(css_w)),
                    "height": int(round(css_h)),
                    "deviceScaleFactor": float(dpr),
                    "mobile": False,
                },
            )
            url = html_path.resolve().as_uri()
            session.clear_events()
            session.call("Page.navigate", {"url": url})
            session.wait_event("Page.loadEventFired", timeout=20.0)
            # Wait for web/system fonts and images to decode
            session.call(
                "Runtime.evaluate",
                {
                    "expression": (
                        "Promise.all([document.fonts.ready, "
                        "...Array.from(document.images).map(i => i.complete ? null : i.decode().catch(()=>null))])"
                    ),
                    "awaitPromise": True,
                },
            )
            res = session.call(
                "Page.captureScreenshot",
                {
                    "format": "png",
                    "clip": {
                        "x": 0,
                        "y": 0,
                        "width": float(css_w),
                        "height": float(css_h),
                        "scale": 1.0,
                    },
                },
            )
            data = base64.b64decode(res["data"])
            png_path.parent.mkdir(parents=True, exist_ok=True)
            png_path.write_bytes(data)
    finally:
        if session is not None:
            session.close()
        try:
            proc.terminate()
            proc.wait(timeout=5)
        except Exception:
            try:
                proc.kill()
            except Exception:
                pass
        shutil.rmtree(profile_dir, ignore_errors=True)


def _capture_via_cli_fallback(
    browser: str,
    jobs: list[tuple[Path, Path, int, int, float]],
) -> None:
    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if os.name == "nt" else 0
    for html_path, png_path, css_w, css_h, dpr in jobs:
        png_path.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(prefix="pptx_cli_shot_") as prof:
            cmd = [
                browser,
                "--headless=new",
                "--disable-gpu",
                "--no-sandbox",
                "--hide-scrollbars",
                f"--user-data-dir={prof}",
                f"--window-size={int(round(css_w))},{int(round(css_h))}",
                f"--force-device-scale-factor={dpr:.4f}",
                f"--screenshot={str(png_path.resolve())}",
                html_path.resolve().as_uri(),
            ]
            subprocess.run(
                cmd,
                check=True,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                timeout=45,
                creationflags=creationflags,
            )


def render_html_jobs_to_png(
    jobs: list[tuple[Path, Path, int, int, float]],
    *,
    browser_path: str | None = None,
) -> str:
    """Render HTML files to PNG using headless Chrome/Edge/Chromium.

    Each job is ``(html_path, png_path, css_w, css_h, device_scale_factor)``.
    Returns the backend string used (``"cdp"`` or ``"screenshot"``).
    """
    browser = find_browser(browser_path)
    if not browser:
        raise RuntimeError(
            "No Chromium-based browser (Chrome/Edge/Chromium) found. "
            "Install one or pass --browser / set PPTX_CLI_BROWSER."
        )
    try:
        _capture_via_cdp(browser, jobs)
        return "cdp"
    except PermissionError:
        raise
    except Exception:
        _capture_via_cli_fallback(browser, jobs)
        for _hp, png_path, *_ in jobs:
            if not png_path.is_file() or png_path.stat().st_size == 0:
                raise RuntimeError(f"Browser screenshot failed to write output: {png_path}")
        return "screenshot"

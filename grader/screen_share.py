#!/usr/bin/env python3
"""Chiếu màn hình giáo viên xuống trình duyệt sinh viên trong mạng LAN (chỉ hình, không tiếng).

Do server/screen.js khởi chạy và quản lý; chương trình chỉ nghe 127.0.0.1, máy chủ Node
chuyển tiếp luồng cho sinh viên qua /api/stream/live (cùng cổng web, có kiểm tra đăng nhập).

Cách hoạt động: chia màn hình thành các ô vuông, chỉ gửi những ô đã thay đổi dưới dạng JPEG.
Mỗi người xem giữ một tập "ô chưa nhận" riêng, nên máy chậm tự bỏ qua các khung trung gian
thay vì làm trễ cả lớp, và người vào sau nhận đủ màn hình ngay.

Làm nét dần: ô vừa đổi được gửi ngay bằng JPEG nhẹ để giữ độ trễ thấp; khi ô đứng yên
REFINE_DELAY_SECONDS thì gửi lại bản nét (PNG cho chữ/giao diện ít màu, JPEG chất lượng cao
cho ảnh). Trình duyệt nhận biết PNG/JPEG qua byte đầu của dữ liệu ô.

Luồng /stream là chuỗi thông điệp [loại: 1 byte][độ dài: 4 byte][dữ liệu]
(số nguyên big-endian), giải mã bởi server/public/stream-player.js.
"""

from __future__ import annotations

import argparse
import ctypes
import io
import json
import os
import struct
import sys
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlsplit

import mss
import numpy as np
from PIL import Image

DEFAULT_PORT = 8890
TILE = 128  # Cạnh ô, tính bằng pixel.
PING_SECONDS = 2.0  # Trình duyệt coi kết nối đã chết nếu quá 8 giây không có dữ liệu.
SEND_TIMEOUT_SECONDS = 20  # Ngắt người xem không nhận dữ liệu trong khoảng này.
IDLE_INTERVAL_SECONDS = 1.0  # Không có người xem: chỉ chụp để biết màn hình còn chụp được.
MONITOR_REFRESH_SECONDS = 2.0  # Tần suất phát hiện đổi độ phân giải (cắm máy chiếu...).
CURSOR_HIDDEN = 0xFFFF
REFINE_DELAY_SECONDS = 0.3  # Ô đứng yên lâu chừng này thì gửi lại bản nét.
REFINE_BATCH = 48  # Số ô làm nét tối đa mỗi vòng chụp, tránh dồn cục khi cả màn hình vừa đổi.
REFINE_PNG_COLORS = 256  # Ô có không quá chừng này màu (chữ, bảng tính) gửi PNG.
REFINE_JPEG_QUALITY = 92

# mss >= 10 dùng mss.MSS, bản cũ dùng mss.mss
MSS = getattr(mss, "MSS", None) or mss.mss

MSG_PING, MSG_HELLO, MSG_TILE, MSG_COMMIT, MSG_CURSOR, MSG_LIVE = range(6)


def message(kind: int, payload: bytes = b"") -> bytes:
    return struct.pack(">BI", kind, len(payload)) + payload


class Viewer:
    """Những gì một người xem chưa nhận."""

    def __init__(self) -> None:
        self.geometry: tuple[int, int] | None = None
        self.cursor: tuple[int, int] | None = None
        self.live: bool | None = None
        self.dirty: set[tuple[int, int]] = set()


class Hub:
    """Chia sẻ trạng thái giữa luồng chụp và các luồng người xem."""

    def __init__(self) -> None:
        self.cond = threading.Condition()
        self.viewers: set[Viewer] = set()
        self.tiles: dict[tuple[int, int], bytes] = {}
        self.geometry: tuple[int, int] | None = None
        self.cursor: tuple[int, int] = (CURSOR_HIDDEN, CURSOR_HIDDEN)
        self.live = False
        self.error: str | None = None
        self.fps = 0.0
        self.kbps = 0
        self.bytes_sent = 0

    def add_viewer(self) -> Viewer:
        viewer = Viewer()
        with self.cond:
            self.viewers.add(viewer)
            self.cond.notify_all()
        return viewer

    def remove_viewer(self, viewer: Viewer) -> None:
        with self.cond:
            self.viewers.discard(viewer)

    def publish(self, geometry: tuple[int, int], tiles: dict[tuple[int, int], bytes]) -> None:
        with self.cond:
            if geometry != self.geometry:
                self.geometry = geometry
                self.tiles = {}
                for viewer in self.viewers:
                    viewer.dirty.clear()
            self.tiles.update(tiles)
            for viewer in self.viewers:
                viewer.dirty.update(tiles)
            self.cond.notify_all()

    def set_cursor(self, cursor: tuple[int, int]) -> None:
        with self.cond:
            if cursor != self.cursor:
                self.cursor = cursor
                self.cond.notify_all()

    def set_live(self, live: bool, error: str | None = None) -> None:
        with self.cond:
            self.error = error
            if live != self.live:
                self.live = live
                self.cond.notify_all()

    def sleep(self, seconds: float, idle: bool) -> None:
        """Ngủ tới khung kế tiếp; khi đang rảnh thì thức ngay nếu có người xem mới."""
        if not idle:
            time.sleep(seconds)
            return
        with self.cond:
            self.cond.wait_for(lambda: self.viewers, timeout=seconds)

    def _has_news(self, viewer: Viewer) -> bool:
        return bool(
            viewer.dirty
            or viewer.geometry != self.geometry
            or viewer.cursor != self.cursor
            or viewer.live != self.live
        )

    def next_payload(self, viewer: Viewer) -> bytes:
        """Chờ tới khi có thay đổi rồi gói mọi thứ người xem này còn thiếu."""
        parts: list[bytes] = []
        with self.cond:
            self.cond.wait_for(lambda: self._has_news(viewer), timeout=PING_SECONDS)
            if viewer.live != self.live:
                viewer.live = self.live
                parts.append(message(MSG_LIVE, bytes([self.live])))
            if viewer.geometry != self.geometry and self.geometry is not None:
                viewer.geometry = self.geometry
                viewer.dirty = set(self.tiles)
                parts.append(message(MSG_HELLO, struct.pack(">HH", *self.geometry)))
            if viewer.dirty and viewer.geometry is not None:
                for key in viewer.dirty:
                    parts.append(message(MSG_TILE, struct.pack(">HH", *key) + self.tiles[key]))
                parts.append(message(MSG_COMMIT))
                viewer.dirty = set()
            if viewer.cursor != self.cursor:
                viewer.cursor = self.cursor
                parts.append(message(MSG_CURSOR, struct.pack(">HH", *self.cursor)))
        payload = b"".join(parts) or message(MSG_PING)
        self.bytes_sent += len(payload)  # Chỉ dùng để thống kê, sai lệch nhỏ không ảnh hưởng.
        return payload


def encode_tile(image: Image.Image, x: int, y: int, quality: int) -> bytes:
    buffer = io.BytesIO()
    # subsampling=0 giữ màu nguyên độ phân giải: chữ màu trong Word/Excel vẫn sắc nét.
    image.crop((x, y, x + TILE, y + TILE)).save(buffer, "JPEG", quality=quality, subsampling=0)
    return buffer.getvalue()


def encode_sharp_tile(image: Image.Image, x: int, y: int) -> bytes:
    """Bản nét của ô đã đứng yên: PNG cho nội dung ít màu, JPEG chất lượng cao cho ảnh."""
    tile = image.crop((x, y, x + TILE, y + TILE))
    buffer = io.BytesIO()
    if tile.getcolors(REFINE_PNG_COLORS) is not None:
        tile.save(buffer, "PNG", compress_level=1)  # Nén nhẹ: nhanh, LAN dư băng thông.
    else:
        tile.save(buffer, "JPEG", quality=REFINE_JPEG_QUALITY, subsampling=0)
    return buffer.getvalue()


def cursor_position() -> tuple[int, int] | None:
    """Vị trí chuột trên toàn màn hình ảo. mss chụp không kèm con trỏ nên gửi riêng."""
    if os.name != "nt":
        return None

    class Point(ctypes.Structure):
        _fields_ = [("x", ctypes.c_long), ("y", ctypes.c_long)]

    point = Point()
    if not ctypes.windll.user32.GetCursorPos(ctypes.byref(point)):
        return None
    return point.x, point.y


def windows_service_session() -> bool:
    """Session 0 là phiên dịch vụ của Windows, không có màn hình để chụp."""
    if os.name != "nt":
        return False
    session = ctypes.c_ulong()
    ok = ctypes.windll.kernel32.ProcessIdToSessionId(os.getpid(), ctypes.byref(session))
    return bool(ok) and session.value == 0


def list_monitors() -> list[dict]:
    with MSS() as sct:
        return [
            {"index": i, "width": m["width"], "height": m["height"], "primary": bool(m.get("is_primary"))}
            for i, m in enumerate(sct.monitors[1:], 1)
        ]


def capture_loop(hub: Hub, args: argparse.Namespace) -> None:
    if windows_service_session():
        hub.set_live(False, "Máy chủ đang chạy dạng Windows Service nên không chụp được màn hình. "
                            "Hãy chạy hệ thống bằng scripts\\start.bat (hoặc Task Scheduler) trong phiên đăng nhập.")
        return

    previous_raw = previous_pixels = current_image = None
    changed_at: dict[tuple[int, int], float] = {}  # Lần cuối mỗi ô thay đổi.
    unrefined: set[tuple[int, int]] = set()  # Ô đang hiển thị bản JPEG nhẹ.
    next_stats = time.monotonic() + 1
    stats_frames = stats_bytes = 0

    while True:
        # Mở lại định kỳ để nhận độ phân giải mới; lỗi khi màn hình khóa/UAC cũng phục hồi tại đây.
        try:
            with MSS() as sct:
                monitors = sct.monitors
                if args.monitor >= len(monitors):
                    hub.set_live(False, f"Không có màn hình số {args.monitor}.")
                    time.sleep(MONITOR_REFRESH_SECONDS)
                    continue
                monitor = monitors[args.monitor]
                reopen_at = time.monotonic() + MONITOR_REFRESH_SECONDS

                while time.monotonic() < reopen_at:
                    started = time.monotonic()
                    idle = not hub.viewers
                    shot = sct.grab(monitor)
                    raw = shot.raw
                    width, height = shot.size.width, shot.size.height
                    scale = min(1.0, args.max_width / width)
                    size = (round(width * scale), round(height * scale))

                    if raw != previous_raw:
                        image = Image.frombuffer("RGB", (width, height), raw, "raw", "BGRX", width * 4, 1)
                        if scale < 1.0:
                            # HAMMING: nét hơn BILINEAR khi thu nhỏ, tốc độ tương đương (LANCZOS chậm gấp đôi).
                            image = image.resize(size, Image.Resampling.HAMMING)
                        pixels = np.asarray(image)
                        same_size = previous_pixels is not None and previous_pixels.shape == pixels.shape
                        changed = {
                            (x, y): encode_tile(image, x, y, args.quality)
                            for y in range(0, size[1], TILE)
                            for x in range(0, size[0], TILE)
                            if not same_size or not np.array_equal(
                                pixels[y:y + TILE, x:x + TILE],
                                previous_pixels[y:y + TILE, x:x + TILE],
                            )
                        }
                        previous_raw, previous_pixels, current_image = raw, pixels, image
                        if not same_size:
                            changed_at.clear()
                            unrefined.clear()
                        changed_time = time.monotonic()
                        for key in changed:
                            changed_at[key] = changed_time
                        unrefined.update(changed)
                        hub.publish(size, changed)

                    if unrefined and current_image is not None:
                        now = time.monotonic()
                        ready = [key for key in unrefined if now - changed_at[key] >= REFINE_DELAY_SECONDS]
                        ready = ready[:REFINE_BATCH]
                        if ready:
                            unrefined.difference_update(ready)
                            hub.publish(current_image.size, {
                                key: encode_sharp_tile(current_image, *key) for key in ready
                            })

                    hub.set_live(True)
                    cursor = cursor_position()
                    if cursor is not None:
                        x = int((cursor[0] - monitor["left"]) * scale)
                        y = int((cursor[1] - monitor["top"]) * scale)
                        inside = 0 <= x < size[0] and 0 <= y < size[1]
                        hub.set_cursor((x, y) if inside else (CURSOR_HIDDEN, CURSOR_HIDDEN))

                    stats_frames += 1
                    now = time.monotonic()
                    if now >= next_stats:
                        elapsed = now - next_stats + 1
                        hub.fps = round(stats_frames / elapsed, 1)
                        hub.kbps = int((hub.bytes_sent - stats_bytes) * 8 / 1000 / elapsed)
                        stats_frames, stats_bytes = 0, hub.bytes_sent
                        next_stats = now + 1

                    interval = IDLE_INTERVAL_SECONDS if idle else 1 / args.fps
                    hub.sleep(max(0.0, interval - (time.monotonic() - started)), idle)
        except Exception as exc:  # Gồm ScreenShotError khi khóa màn hình hoặc hiện hộp thoại UAC.
            hub.set_live(False, f"Không chụp được màn hình: {exc}")
            time.sleep(1)


def make_handler(hub: Hub, args: argparse.Namespace) -> type[BaseHTTPRequestHandler]:
    started_at = time.time()

    class Handler(BaseHTTPRequestHandler):
        protocol_version = "HTTP/1.0"  # Kết thúc bằng đóng kết nối, hợp với luồng không biết trước độ dài.
        disable_nagle_algorithm = True
        timeout = SEND_TIMEOUT_SECONDS

        def log_message(self, *_: object) -> None:
            pass

        def _json(self, data: dict) -> None:
            body = json.dumps(data, ensure_ascii=False).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-cache")
            self.end_headers()
            self.wfile.write(body)

        def do_GET(self) -> None:
            path = urlsplit(self.path).path
            try:
                if path == "/stream":
                    self._stream()
                elif path == "/status":
                    self._json({
                        "live": hub.live,
                        "error": hub.error,
                        "viewers": len(hub.viewers),
                        "fps": hub.fps,
                        "kbps": hub.kbps,
                        "size": hub.geometry,
                        "monitor": args.monitor,
                        "pid": os.getpid(),
                        "uptime_seconds": int(time.time() - started_at),
                    })
                else:
                    self.send_error(404)
            except OSError:
                pass  # Người xem đóng trang hoặc mất mạng.

        def _stream(self) -> None:
            self.send_response(200)
            self.send_header("Content-Type", "application/octet-stream")
            self.send_header("Cache-Control", "no-store")
            self.end_headers()

            viewer = hub.add_viewer()
            try:
                while True:
                    self.wfile.write(hub.next_payload(viewer))
            finally:
                hub.remove_viewer(viewer)

    return Handler


class Server(ThreadingHTTPServer):
    daemon_threads = True
    request_queue_size = 128  # Cả lớp có thể mở trang cùng lúc.
    # Trên Windows, SO_REUSEADDR cho hai tiến trình cùng giữ một cổng; tắt để lần chạy thứ hai báo lỗi rõ ràng.
    allow_reuse_address = False


def exit_when_parent_dies() -> None:
    """Node giữ stdin của tiến trình này; stdin đóng (Node tắt/treo) thì tự thoát, không để lại tiến trình mồ côi giữ cổng."""
    def watch() -> None:
        try:
            while sys.stdin.buffer.read(1024):
                pass
        except (OSError, ValueError):
            pass
        os._exit(0)

    threading.Thread(target=watch, daemon=True).start()


def main(argv: list[str]) -> int:
    for output in (sys.stdout, sys.stderr):
        if hasattr(output, "reconfigure"):
            output.reconfigure(encoding="utf-8", errors="replace")

    parser = argparse.ArgumentParser(description="Chiếu màn hình giáo viên cho sinh viên trong mạng LAN.")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=DEFAULT_PORT)
    parser.add_argument("--monitor", type=int, default=1, help="Số thứ tự màn hình, bắt đầu từ 1.")
    parser.add_argument("--fps", type=int, default=15, help="Số khung hình tối đa mỗi giây.")
    parser.add_argument("--quality", type=int, default=75, help="Chất lượng JPEG, từ 1 đến 95.")
    parser.add_argument("--max-width", type=int, default=1920, help="Thu nhỏ màn hình rộng hơn mức này.")
    parser.add_argument("--list-monitors", action="store_true", help="In danh sách màn hình dạng JSON rồi thoát.")
    parser.add_argument("--watch-stdin", action="store_true", help="Tự thoát khi stdin đóng (dùng khi Node khởi chạy).")
    args = parser.parse_args(argv)

    if args.list_monitors:
        print(json.dumps(list_monitors(), ensure_ascii=False))
        return 0

    args.fps = max(1, min(60, args.fps))
    args.quality = max(1, min(95, args.quality))
    args.max_width = max(320, args.max_width)

    if args.watch_stdin:
        exit_when_parent_dies()

    hub = Hub()
    try:
        server = Server((args.host, args.port), make_handler(hub, args))
    except OSError as exc:
        print(f"Không mở được cổng {args.port}: {exc}", file=sys.stderr, flush=True)
        return 1

    threading.Thread(target=capture_loop, args=(hub, args), daemon=True).start()
    print(f"Đang chiếu màn hình {args.monitor} tại http://{args.host}:{args.port}/stream", flush=True)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))

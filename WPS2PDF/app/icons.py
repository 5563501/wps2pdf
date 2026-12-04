"""用纯 Python 生成抗锯齿的复选框 / 单选按钮图标（RGBA PNG -> tk.PhotoImage）。

Tk 8.6 原生支持 PNG，因此无需 Pillow，也能在任意 DPI 下保持清晰。
"""
from __future__ import annotations

import base64
import math
import struct
import tkinter as tk
import zlib

ACCENT = (37, 99, 235)
BORDER = (176, 184, 196)
WHITE = (255, 255, 255)


def _chunk(tag: bytes, data: bytes) -> bytes:
    return (struct.pack(">I", len(data)) + tag + data
            + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF))


def _png(width: int, height: int, pixels: bytearray) -> bytes:
    rows = []
    stride = width * 4
    for y in range(height):
        rows.append(b"\x00" + bytes(pixels[y * stride:(y + 1) * stride]))
    return (b"\x89PNG\r\n\x1a\n"
            + _chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 6, 0, 0, 0))
            + _chunk(b"IDAT", zlib.compress(b"".join(rows), 9))
            + _chunk(b"IEND", b""))


def _sdf_round_rect(px, py, x0, y0, x1, y1, radius):
    cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
    hw, hh = (x1 - x0) / 2 - radius, (y1 - y0) / 2 - radius
    dx = abs(px - cx) - hw
    dy = abs(py - cy) - hh
    ax, ay = max(dx, 0.0), max(dy, 0.0)
    return math.hypot(ax, ay) + min(max(dx, dy), 0.0) - radius


def _dist_segment(px, py, ax, ay, bx, by):
    vx, vy = bx - ax, by - ay
    wx, wy = px - ax, py - ay
    length2 = vx * vx + vy * vy
    t = 0.0 if length2 == 0 else max(0.0, min(1.0, (wx * vx + wy * vy) / length2))
    return math.hypot(px - (ax + t * vx), py - (ay + t * vy))


def _coverage(distance: float) -> float:
    return max(0.0, min(1.0, 0.5 - distance))


def _compose(size: int, layers) -> bytearray:
    """layers: [(mask_fn -> alpha, (r,g,b))]，按顺序叠加到透明画布。"""
    buf = bytearray(size * size * 4)
    for y in range(size):
        for x in range(size):
            px, py = x + 0.5, y + 0.5
            r = g = b = 0.0
            a = 0.0
            for mask, color in layers:
                cov = mask(px, py)
                if cov <= 0.004:
                    continue
                sa = cov
                na = sa + a * (1 - sa)
                if na <= 0:
                    continue
                r = (color[0] * sa + r * a * (1 - sa)) / na
                g = (color[1] * sa + g * a * (1 - sa)) / na
                b = (color[2] * sa + b * a * (1 - sa)) / na
                a = na
            idx = (y * size + x) * 4
            buf[idx] = int(round(r))
            buf[idx + 1] = int(round(g))
            buf[idx + 2] = int(round(b))
            buf[idx + 3] = int(round(a * 255))
    return buf


def _photo(size: int, pixels: bytearray) -> tk.PhotoImage:
    data = base64.b64encode(_png(size, size, pixels)).decode("ascii")
    return tk.PhotoImage(data=data)


def checkbox(size: int, checked: bool) -> tk.PhotoImage:
    pad = size * 0.09
    stroke = max(1.2, size * 0.10)
    radius = size * 0.24
    box = (pad, pad, size - pad, size - pad)

    def box_mask(px, py):
        return _coverage(_sdf_round_rect(px, py, *box, radius))

    def ring_mask(px, py):
        d = _sdf_round_rect(px, py, *box, radius)
        return _coverage(d) * _coverage(-(d + stroke))

    def check_mask(px, py):
        w = stroke * 0.95
        pts = [(size * 0.28, size * 0.52), (size * 0.44, size * 0.68), (size * 0.73, size * 0.33)]
        d = min(_dist_segment(px, py, *pts[0], *pts[1]),
                _dist_segment(px, py, *pts[1], *pts[2]))
        return _coverage(d - w / 2)

    if checked:
        layers = [(box_mask, ACCENT), (check_mask, WHITE)]
    else:
        layers = [(box_mask, WHITE), (ring_mask, BORDER)]
    return _photo(size, _compose(size, layers))


def radiobutton(size: int, checked: bool) -> tk.PhotoImage:
    pad = size * 0.10
    stroke = max(1.2, size * 0.11)
    cx = cy = size / 2
    outer = size / 2 - pad
    inner = outer - stroke - size * 0.16

    def disc_mask(radius):
        def mask(px, py):
            return _coverage(math.hypot(px - cx, py - cy) - radius)
        return mask

    def ring_mask(px, py):
        d = math.hypot(px - cx, py - cy) - outer
        return _coverage(d) * _coverage(-(d + stroke))

    if checked:
        layers = [(disc_mask(outer), ACCENT), (disc_mask(inner), WHITE)]
    else:
        layers = [(disc_mask(outer), WHITE), (ring_mask, BORDER)]
    return _photo(size, _compose(size, layers))

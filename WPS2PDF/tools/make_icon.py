"""生成应用图标 assets/app.ico（纯 Python，无需额外依赖）。"""
import os
import struct

import fitz

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ASSETS = os.path.join(ROOT, "assets")
os.makedirs(ASSETS, exist_ok=True)


def render(size: int) -> bytes:
    doc = fitz.open()
    page = doc.new_page(width=size, height=size)
    page.draw_rect(fitz.Rect(0, 0, size, size), color=None, fill=(0.145, 0.388, 0.922),
                   radius=0.22, width=0)
    text = "PDF"
    fontsize = size * 0.34
    width = fitz.get_text_length(text, fontname="helv", fontsize=fontsize)
    x = (size - width) / 2
    y = size / 2 + fontsize * 0.35
    page.insert_text(fitz.Point(x, y), text, fontname="hebo", fontsize=fontsize,
                     color=(1, 1, 1))
    # 白色折角标记，暗示文档
    pix = page.get_pixmap(dpi=72, alpha=False)
    data = pix.tobytes("png")
    doc.close()
    return data


def build_ico(path: str, sizes=(256, 64, 48, 32, 16)) -> None:
    images = [render(s) for s in sizes]
    header = struct.pack("<HHH", 0, 1, len(images))
    entries, offset = b"", 6 + 16 * len(images)
    for size, img in zip(sizes, images):
        w = 0 if size >= 256 else size
        entries += struct.pack("<BBBBHHII", w, w, 0, 0, 1, 32, len(img), offset)
        offset += len(img)
    with open(path, "wb") as f:
        f.write(header + entries + b"".join(images))
    print("saved", path, os.path.getsize(path), "bytes")


if __name__ == "__main__":
    build_ico(os.path.join(ASSETS, "app.ico"))

"""直接从 OOXML 文档里解析标题结构，不依赖 Office 自动化。

背景：把书签交给 Word 的导出参数 `CreateBookmarks` 会在 WPS 上失效；改用
`Find` 按样式查找又因为「仅格式匹配」不推进搜索位置而重复命中同一段
（实测 214 条结果全是同一个标题）。逐段读 COM 属性虽然准，但每段 10~17ms，
长文档要十几秒。

直接读 document.xml 是最优解：一次解压 + 一次遍历，几十毫秒拿到完整
「层级 + 顺序 + 文本」，对 WPS 另存的 docx 同样有效。
"""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
import zipfile

W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

MAX_HEADINGS = 2000
MAX_TITLE_CHARS = 120
HEADING_NAME_RE = re.compile(r"^(?:heading|标题)\s*([1-9])$", re.IGNORECASE)
TITLE_NAMES = {"title", "标题", "subtitle", "副标题"}

# 这些容器里的段落要跳过：文本框内容会与正文重复计数
SKIP_TAGS = {W_NS + "txbxContent", "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent"}
# 这些容器里的段落属于正文，需要继续向下递归
DESCEND_TAGS = {
    W_NS + "tbl", W_NS + "tr", W_NS + "tc",
    W_NS + "sdt", W_NS + "sdtContent", W_NS + "customXml",
}


def extract_headings(path: str) -> list[dict]:
    """返回 [{'text': str, 'level': int}, ...]，按文档顺序排列。失败返回空列表。"""
    try:
        with zipfile.ZipFile(path) as archive:
            names = set(archive.namelist())
            if "word/document.xml" not in names:
                return []
            document = archive.read("word/document.xml")
            styles = archive.read("word/styles.xml") if "word/styles.xml" in names else b""
    except (zipfile.BadZipFile, KeyError, OSError, RuntimeError):
        return []

    try:
        levels = _style_levels(styles)
        root = ET.fromstring(document)
    except (ET.ParseError, ValueError):
        return []

    body = root.find(W_NS + "body")
    if body is None:
        return []

    headings: list[dict] = []
    for paragraph in _iter_paragraphs(body):
        if len(headings) >= MAX_HEADINGS:
            break
        level = _paragraph_level(paragraph, levels)
        if not level:
            continue
        text = _paragraph_text(paragraph)
        if not text or len(text) > MAX_TITLE_CHARS * 2:
            continue
        headings.append({"text": text, "level": level})
    return headings


def _style_levels(styles_xml: bytes) -> dict[str, int]:
    """styleId -> 标题级别（1 起，0 表示不是标题）。"""
    if not styles_xml:
        return {}
    try:
        root = ET.fromstring(styles_xml)
    except ET.ParseError:
        return {}

    raw: dict[str, dict] = {}
    for style in root.findall(W_NS + "style"):
        if style.get(W_NS + "type") not in (None, "paragraph"):
            continue
        style_id = style.get(W_NS + "styleId") or ""
        if not style_id:
            continue
        name_el = style.find(W_NS + "name")
        name = (name_el.get(W_NS + "val") if name_el is not None else "") or ""
        based_el = style.find(W_NS + "basedOn")
        based = based_el.get(W_NS + "val") if based_el is not None else None
        ppr = style.find(W_NS + "pPr")
        outline = None
        if ppr is not None:
            lvl_el = ppr.find(W_NS + "outlineLvl")
            if lvl_el is not None:
                try:
                    outline = int(lvl_el.get(W_NS + "val") or 9) + 1
                except (TypeError, ValueError):
                    outline = None
        raw[style_id] = {"name": name, "based": based, "outline": outline}

    def resolve(style_id: str, depth: int = 0) -> int:
        info = raw.get(style_id)
        if not info or depth > 6:
            return 0
        if info["outline"] and 1 <= info["outline"] <= 9:
            return info["outline"]
        match = HEADING_NAME_RE.match((info["name"] or "").strip())
        if match:
            return int(match.group(1))
        if (info["name"] or "").strip().lower() in TITLE_NAMES:
            return 1
        return resolve(info["based"] or "", depth + 1) if info["based"] else 0

    return {style_id: resolve(style_id) for style_id in raw}


def _paragraph_level(paragraph, levels: dict[str, int]) -> int:
    ppr = paragraph.find(W_NS + "pPr")
    if ppr is None:
        return 0
    # 段落上直接写的大纲级别优先
    direct = ppr.find(W_NS + "outlineLvl")
    if direct is not None:
        try:
            value = int(direct.get(W_NS + "val") or 9) + 1
        except (TypeError, ValueError):
            value = 0
        if 1 <= value <= 9:
            return value
    style_el = ppr.find(W_NS + "pStyle")
    if style_el is None:
        return 0
    style_id = style_el.get(W_NS + "val") or ""
    level = levels.get(style_id, 0)
    if level:
        return level
    # styles.xml 里查不到时（部分 WPS/第三方生成器会省略定义）按 styleId 兜底
    match = HEADING_NAME_RE.match(style_id.strip())
    return int(match.group(1)) if match else 0


def _paragraph_text(paragraph) -> str:
    parts: list[str] = []
    for node in paragraph.iter():
        tag = node.tag
        if tag == W_NS + "t":
            parts.append(node.text or "")
        elif tag in (W_NS + "tab", W_NS + "br", W_NS + "cr"):
            parts.append(" ")
    text = "".join(parts).replace("\u00a0", " ")
    text = re.sub(r"\s+", " ", text).strip()
    return text[:MAX_TITLE_CHARS]


def _iter_paragraphs(node):
    """按文档顺序遍历段落，深入表格但跳过文本框与兼容性容器。"""
    for child in node:
        tag = child.tag
        if tag == W_NS + "p":
            yield child
        elif tag in DESCEND_TAGS:
            yield from _iter_paragraphs(child)

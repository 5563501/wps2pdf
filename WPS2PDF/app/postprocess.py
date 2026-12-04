"""PDF 后处理：内容保留项裁剪、批注补写、文档信息清理、密码与权限加密。"""
from __future__ import annotations

import os
import secrets

import fitz

# 属于"批注/标记"类注释，不含链接与表单域
COMMENT_ANNOT_TYPES = {
    "Text", "FreeText", "Highlight", "Underline", "Squiggly", "StrikeOut",
    "Stamp", "Ink", "Square", "Circle", "Line", "Polygon", "PolyLine",
    "Caret", "FileAttachment", "Sound", "Movie", "Redact", "Popup",
}

PERM_ALL = (fitz.PDF_PERM_PRINT | fitz.PDF_PERM_PRINT_HQ | fitz.PDF_PERM_MODIFY
            | fitz.PDF_PERM_COPY | fitz.PDF_PERM_ANNOTATE | fitz.PDF_PERM_ACCESSIBILITY)


class PostProcessError(Exception):
    pass


def permissions_from(opts: dict) -> int:
    perm = fitz.PDF_PERM_ACCESSIBILITY
    if opts.get("allow_modify", True):
        perm |= fitz.PDF_PERM_MODIFY
    if opts.get("allow_copy", True):
        perm |= fitz.PDF_PERM_COPY
    if opts.get("allow_annotate", True):
        perm |= fitz.PDF_PERM_ANNOTATE
    mode = opts.get("print_mode", "full")
    if mode == "full":
        perm |= fitz.PDF_PERM_PRINT | fitz.PDF_PERM_PRINT_HQ
    elif mode == "low":
        perm |= fitz.PDF_PERM_PRINT
    return perm


def finalize(temp_pdf: str, dst: str, opts: dict, comments: list[dict] | None = None,
             headings: list[dict] | None = None) -> dict:
    """把导出的临时 PDF 处理后写到 dst，返回统计信息。"""
    stats = {"pages": 0, "annots_removed": 0, "links_removed": 0,
             "comments_added": 0, "encrypted": False, "bookmarks": 0}
    try:
        doc = fitz.open(temp_pdf)
    except Exception as exc:  # noqa: BLE001
        raise PostProcessError(f"生成的 PDF 无法打开：{exc}") from exc

    try:
        stats["pages"] = doc.page_count
        keep_comments = bool(opts.get("keep_comments", True))
        keep_links = bool(opts.get("keep_links", True))
        keep_fn = bool(opts.get("keep_footnote_links", True))

        for page in doc:
            if not keep_comments:
                for annot in list(page.annots() or []):
                    try:
                        if annot.type[1] in COMMENT_ANNOT_TYPES:
                            page.delete_annot(annot)
                            stats["annots_removed"] += 1
                    except Exception:
                        continue
            if not keep_links or not keep_fn:
                for link in page.get_links() or []:
                    try:
                        is_external = link.get("kind") == fitz.LINK_URI
                        if (is_external and not keep_links) or (not is_external and not keep_fn):
                            page.delete_link(link)
                            stats["links_removed"] += 1
                    except Exception:
                        continue

        # 「标题生成书签」独立生效：即使不保留源文档书签，也按标题重建
        if opts.get("heading_bookmarks", True) and headings:
            # 自己按标题重建大纲：不依赖导出参数，WPS 与手工排版标题同样有效
            try:
                toc = build_outline(doc, headings)
                # 定位成功率过低时保留引擎自带大纲，避免越做越差
                if toc and len(toc) >= max(1, int(len(headings) * 0.6)):
                    doc.set_toc(toc)
                    stats["bookmarks"] = len(toc)
                else:
                    stats["bookmarks"] = len(doc.get_toc())
            except Exception:
                pass
        elif not opts.get("keep_bookmarks", True):
            try:
                if doc.get_toc():
                    doc.set_toc([])
            except Exception:
                pass
            stats["bookmarks"] = 0
        else:
            try:
                stats["bookmarks"] = len(doc.get_toc())
            except Exception:
                pass

        if not opts.get("keep_docinfo", True):
            try:
                doc.set_metadata({})
                doc.del_xml_metadata()
            except Exception:
                pass

        if keep_comments and comments:
            stats["comments_added"] = _inject_comments(doc, comments)

        user_pw = (opts.get("password") or "").strip()
        perm = permissions_from(opts)
        need_encrypt = bool(user_pw) or perm != PERM_ALL
        save_kwargs = {"garbage": 3, "deflate": True}
        if need_encrypt:
            save_kwargs.update(
                encryption=fitz.PDF_ENCRYPT_AES_256,
                owner_pw=secrets.token_urlsafe(18),
                user_pw=user_pw,
                permissions=perm,
            )
            stats["encrypted"] = True

        try:
            doc.save(dst, **save_kwargs)
        except Exception as exc:  # noqa: BLE001
            msg = str(exc)
            if "Permission" in msg or "denied" in msg.lower():
                raise PostProcessError(
                    f"无法写入《{os.path.basename(dst)}》，目标文件可能正被其它程序打开。") from exc
            raise PostProcessError(f"写入 PDF 失败：{msg[:200]}") from exc
    finally:
        doc.close()
    return stats


def _locate_page(doc, text: str, start: int, window: int = 30) -> int | None:
    """按标题文字在前文之后查找所在页（1 起）。"""
    probes = [text[:60], text[:32], text[:16]]
    limit = min(doc.page_count, start + window)
    for probe in probes:
        probe = probe.strip()
        if len(probe) < 2:
            continue
        for index in range(start, limit):
            try:
                if doc[index].search_for(probe):
                    return index + 1
            except Exception:
                continue
    return None


def build_outline(doc, headings: list[dict]) -> list[list]:
    """把标题列表转成 PDF 大纲（层级、标题、页码）。

    层级会做归一化：文档若从「标题 2」开始（常见于按章成册的模板），
    大纲仍从 1 级起排，与 Word 自身导出的效果一致。
    """
    toc: list[list] = []
    cursor = 0
    base = 9
    for item in headings:
        try:
            base = min(base, max(1, min(int(item.get("level") or 1), 9)))
        except (TypeError, ValueError):
            continue
    base = max(1, min(base, 9))
    for item in headings:
        text = (item.get("text") or "").strip()
        if not text:
            continue
        try:
            level = int(item.get("level") or 1)
        except (TypeError, ValueError):
            level = 1
        level = max(1, min(level - base + 1, 6))
        page = item.get("page")
        exact = bool(item.get("exact"))
        if exact and page:
            # 幻灯片与页码一一对应，直接采用
            try:
                pageno = min(max(int(page), 1), doc.page_count)
            except (TypeError, ValueError):
                continue
        else:
            # 优先按标题文字在 PDF 里定位，避开分节重新编号导致的页码错位
            located = _locate_page(doc, text, cursor)
            if located is not None:
                pageno = located
                cursor = pageno - 1
            elif page:
                try:
                    pageno = min(max(int(page), 1), doc.page_count)
                except (TypeError, ValueError):
                    continue
            else:
                continue
        toc.append([level, text, pageno])
    return toc


def _inject_comments(doc, comments: list[dict]) -> int:
    """把文档批注写成 PDF 便签注释，尽量锚定到原文字位置。"""
    added = 0
    per_page_count: dict[int, int] = {}
    total = doc.page_count
    for item in comments:
        text = (item.get("text") or "").strip()
        if not text:
            continue
        try:
            page_no = int(item.get("page") or 1)
        except (TypeError, ValueError):
            page_no = 1
        page_no = min(max(page_no, 1), total)
        page = doc[page_no - 1]
        point = None
        scope = (item.get("scope") or "").strip()
        if scope:
            probes = [scope[:60], scope[:30], scope[:14]]
            for probe in probes:
                probe = probe.strip()
                if len(probe) < 2:
                    continue
                try:
                    hits = page.search_for(probe)
                except Exception:
                    hits = []
                if hits:
                    point = hits[0].tl
                    break
        if point is None:
            offset = per_page_count.get(page_no, 0)
            point = fitz.Point(page.rect.x0 + 24, page.rect.y0 + 24 + offset * 22)
            per_page_count[page_no] = offset + 1
        try:
            annot = page.add_text_annot(point, text, icon="Comment")
            author = (item.get("author") or "").strip()
            info = {"content": text}
            if author:
                info["title"] = author
            annot.set_info(**info)
            annot.update()
            added += 1
        except Exception:
            continue
    return added

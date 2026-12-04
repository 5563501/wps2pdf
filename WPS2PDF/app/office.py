"""通过 COM 调用 WPS Office / Microsoft Office 将文档导出为 PDF。

本模块只应在 worker 子进程中调用（COM 初始化、异常隔离）。
"""
from __future__ import annotations

import os
import re
import shutil
import tempfile
import time

import pythoncom
import win32com.client as win32

from . import formats, outline

WD_FORMAT_PDF = 17
PP_SAVEAS_PDF = 32
XL_TYPE_PDF = 0
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3

WD_OUTLINE_BODY = 10          # wdOutlineLevelBodyText，正文
HEADING_SCAN_BUDGET = 8.0     # 读取标题的最长耗时（秒），超时即停止，保证不拖垮批量
HEADING_SCAN_LIMIT = 1200     # 兜底扫描时最多检查的段落数
STYLE_LEVEL_RE = re.compile(r"(\d)")
HEADING_STYLE_NAMES = (
    [f"标题 {i}" for i in range(1, 10)]
    + [f"标题{i}" for i in range(1, 10)]
    + [f"Heading {i}" for i in range(1, 10)]
    + ["标题", "Title", "副标题", "Subtitle"]
)

OOXML_EXTS = {".docx", ".docm", ".dotx", ".xlsx", ".xlsm", ".pptx", ".pptm",
              ".ppsx", ".potx"}

ENCRYPT_HINT = "文件可能设置了打开密码，或已损坏，请先在 WPS/Office 中取消密码后重试。"


class ConvertError(Exception):
    """可直接展示给用户的转换错误。"""

    def __init__(self, message: str, detail: str = ""):
        super().__init__(message)
        self.detail = detail


def _com_text(exc: BaseException) -> str:
    text = str(exc)
    try:
        info = getattr(exc, "excepinfo", None)
        if info:
            parts = [str(x) for x in info[2:5] if x]
            if parts:
                text += " | " + " | ".join(parts)
    except Exception:
        pass
    return text


def _friendly(exc: BaseException, src: str) -> ConvertError:
    raw = _com_text(exc)
    low = raw.lower()
    name = os.path.basename(src)
    if "密码" in raw or "password" in low:
        return ConvertError(f"《{name}》需要密码才能打开，已跳过。", raw)
    if "损坏" in raw or "corrupt" in low or "无法打开" in raw:
        return ConvertError(f"《{name}》无法打开，文件可能已损坏。", raw)
    if "正在使用" in raw or "in use" in low or "锁定" in low or "locked" in low:
        return ConvertError(f"《{name}》正被其它程序占用，请关闭后重试。", raw)
    if "找不到" in raw or "cannot be found" in low or "does not exist" in low:
        return ConvertError(f"《{name}》路径无效或文件已被移动。", raw)
    return ConvertError(f"《{name}》转换失败：{raw[:200]}", raw)


def _clean_heading(text: str) -> str:
    """标题文本归一化：去掉段落标记、单元格标记与多余空白。"""
    text = (text or "").replace("\r", " ").replace("\x07", " ").replace("\x0b", " ")
    text = re.sub(r"\s+", " ", text).strip()
    return text[:120]


def _scan_paragraphs_for_headings(doc, deadline: float) -> list[dict]:
    """没有使用标题样式时的兜底：把「加粗 + 字号较大」的短段落当作标题。"""
    entries: list[dict] = []
    try:
        total = min(int(doc.Paragraphs.Count), HEADING_SCAN_LIMIT)
    except Exception:
        return entries
    for index in range(1, total + 1):
        if time.time() > deadline or len(entries) >= 300:
            break
        try:
            para = doc.Paragraphs(index)
            text = _clean_heading(para.Range.Text)
        except Exception:
            continue
        if not text or len(text) > 60:
            continue
        try:
            font = para.Range.Font
            bold = font.Bold
            size = float(font.Size)
        except Exception:
            continue
        if bold not in (-1, True) or not (13.5 <= size <= 40):
            continue
        entries.append({"text": text, "level": 1 if size >= 17 else 2,
                        "page": None, "exact": False})
    return entries


def _collect_word_headings(doc, src: str = "") -> list[dict]:
    """读取标题结构，供后处理阶段重建 PDF 书签。

    三条路径，按可靠性从高到低：
    1. 直接解析 OOXML（十几毫秒拿到完整层级与顺序，WPS 另存的 docx 同样有效）；
    2. 老格式（doc/wps/rtf）让 Word 另存一份临时 docx 再解析 —— 0.2 秒，层级准确；
    3. 兜底：逐段扫描「加粗 + 字号较大」的段落。
    """
    entries = outline.extract_headings(src) if src else []
    if len(entries) >= 2:
        return entries

    scratch = None
    try:
        scratch = tempfile.mkdtemp(prefix="w2p_outline_")
        converted = os.path.join(scratch, "outline.docx")
        doc.SaveAs2(converted, 16)          # wdFormatDocumentDefault
        entries = outline.extract_headings(converted)
        if len(entries) >= 2:
            return entries
    except Exception:
        pass
    finally:
        if scratch:
            shutil.rmtree(scratch, ignore_errors=True)

    deadline = time.time() + HEADING_SCAN_BUDGET
    manual = _scan_paragraphs_for_headings(doc, deadline)
    return manual if len(manual) > len(entries) else entries


def _collect_slide_titles(pres) -> list[dict]:
    """按幻灯片标题生成书签；没有标题占位符时退回第一个有文字的文本框。"""
    entries: list[dict] = []
    try:
        total = int(pres.Slides.Count)
    except Exception:
        return entries
    for index in range(1, total + 1):
        title = ""
        try:
            slide = pres.Slides(index)
        except Exception:
            break
        try:
            shape = slide.Shapes.Title
            if shape is not None:
                title = _clean_heading(shape.TextFrame.TextRange.Text)
        except Exception:
            title = ""
        if not title:
            try:
                for j in range(1, int(slide.Shapes.Count) + 1):
                    shape = slide.Shapes(j)
                    try:
                        if not shape.TextFrame.HasText:
                            continue
                        candidate = _clean_heading(shape.TextFrame.TextRange.Text)
                    except Exception:
                        continue
                    if candidate:
                        title = candidate[:60]
                        break
            except Exception:
                title = ""
        entries.append({"text": title or f"第 {index} 页", "level": 1, "page": index,
                        "exact": True})
    return entries


def _check_ooxml(path: str) -> None:
    """OOXML 加密后是 OLE 复合文档，魔数不是 PK，提前拦截避免弹密码框卡死。"""
    if formats.ext_of(path) not in OOXML_EXTS:
        return
    try:
        with open(path, "rb") as f:
            head = f.read(4)
    except OSError as exc:
        raise ConvertError(f"无法读取《{os.path.basename(path)}》：{exc}") from exc
    if head[:2] != b"PK":
        raise ConvertError(f"《{os.path.basename(path)}》" + ENCRYPT_HINT)


def _ensure_pdf(dst: str, src: str) -> None:
    if not os.path.exists(dst) or os.path.getsize(dst) < 1024:
        raise ConvertError(f"《{os.path.basename(src)}》导出后未生成有效 PDF。")


class OfficeEngine:
    """持有 COM 应用实例，按类别复用，出错时重建。"""

    def __init__(self, preference: str = "auto"):
        self.preference = preference
        self._apps: dict[str, tuple[object, bool, str, float]] = {}
        self.used_progid = ""

    # ---------- 应用实例管理 ----------
    def _launch(self, kind: str):
        errors = []
        for progid in formats.progid_candidates(kind, self.preference):
            owned = True
            try:
                try:
                    app = win32.DispatchEx(progid)
                except pythoncom.com_error:
                    app = win32.Dispatch(progid)
                    owned = False
                self._prepare(app, kind)
                self._apps[kind] = (app, owned, progid, time.time())
                self.used_progid = progid
                return app
            except pythoncom.com_error as exc:
                errors.append(f"{progid}: {_com_text(exc)[:120]}")
                continue
        raise ConvertError(
            "未找到可用的转换引擎（WPS Office / Microsoft Office），"
            "请确认已安装并至少手动启动过一次。",
            " ; ".join(errors),
        )

    @staticmethod
    def _prepare(app, kind: str) -> None:
        attempts = (("Visible", 0), ("AutomationSecurity", MSO_AUTOMATION_SECURITY_FORCE_DISABLE))
        if kind == formats.KIND_SHEET:
            attempts += (("DisplayAlerts", False), ("ScreenUpdating", False), ("EnableEvents", False))
        else:
            attempts += (("DisplayAlerts", 0),)
        for attr, value in attempts:
            try:
                setattr(app, attr, value)
            except Exception:
                pass
        if kind == formats.KIND_WORD:
            try:
                app.Options.UpdateLinksAtOpen = False
            except Exception:
                pass

    def _app(self, kind: str):
        entry = self._apps.get(kind)
        if entry is not None:
            # 复用已启动的实例时也要同步标识，否则界面会显示上一次调用过的引擎
            self.used_progid = entry[2] or self.used_progid
            return entry[0]
        return self._launch(kind)

    def _drop(self, kind: str, quit_app: bool = True) -> None:
        entry = self._apps.pop(kind, None)
        if not entry:
            return
        app, owned, _progid, _ts = entry
        if quit_app:
            try:
                app.Quit()
            except Exception:
                pass
        del app

    def shutdown(self) -> None:
        for kind in list(self._apps):
            self._drop(kind, quit_app=True)

    # ---------- 转换 ----------
    def convert(self, src: str, dst: str, opts: dict) -> dict:
        kind, _label, wps_only = formats.describe(src)
        _check_ooxml(src)
        if wps_only and not formats.probe_engines().get("wps", {}).get(kind):
            raise ConvertError(
                f"《{os.path.basename(src)}》是 WPS 专有格式，需要安装 WPS Office 才能转换。")
        if kind == formats.KIND_WORD:
            return self._convert_word(src, dst, opts)
        if kind == formats.KIND_SHEET:
            return self._convert_sheet(src, dst, opts)
        return self._convert_slide(src, dst, opts)

    # --- Word ---
    def _convert_word(self, src: str, dst: str, opts: dict) -> dict:
        app = self._app(formats.KIND_WORD)
        doc = None
        try:
            doc = app.Documents.Open(src, False, True, False, "")
            # 让引擎也按标题生成书签；WPS 常忽略该参数，后处理会再自己重建一次
            if opts.get("heading_bookmarks", True):
                bm = 1
            elif opts.get("keep_bookmarks", True):
                bm = 2          # 源文档里手工插入的书签
            else:
                bm = 0
            args = (dst, WD_FORMAT_PDF, False, 0, 0, 0, 0, 0,
                    bool(opts.get("keep_docinfo", True)), True, bm, True, True, False)
            try:
                doc.ExportAsFixedFormat(*args)
            except pythoncom.com_error:
                doc.SaveAs2(dst, WD_FORMAT_PDF)
            _ensure_pdf(dst, src)
            comments = self._read_word_comments(doc)
            headings = []
            if opts.get("heading_bookmarks", True):
                headings = _collect_word_headings(doc, src)
            try:
                pages = int(doc.ComputeStatistics(2))
            except Exception:
                pages = 0
            return {"pages": pages, "comments": comments, "headings": headings,
                    "warnings": []}
        except ConvertError:
            raise
        except pythoncom.com_error as exc:
            raise _friendly(exc, src) from exc
        except Exception as exc:  # noqa: BLE001
            raise ConvertError(f"《{os.path.basename(src)}》转换失败：{exc}") from exc
        finally:
            if doc is not None:
                try:
                    doc.Close(0)
                except Exception:
                    self._drop(formats.KIND_WORD, quit_app=False)

    @staticmethod
    def _read_word_comments(doc) -> list[dict]:
        """读出批注，供后处理阶段写成 PDF 便签注释。"""
        items: list[dict] = []
        try:
            total = int(doc.Comments.Count)
        except Exception:
            return items
        for i in range(1, min(total, 500) + 1):
            try:
                c = doc.Comments(i)
                scope = c.Scope
                try:
                    page = int(scope.Information(3))  # wdActiveEndPageNumber
                except Exception:
                    page = 1
                items.append({
                    "text": str(c.Range.Text or ""),
                    "scope": str(scope.Text or ""),
                    "page": page,
                    "author": str(getattr(c, "Author", "") or ""),
                    "initials": str(getattr(c, "Initial", "") or ""),
                })
            except Exception:
                continue
        return items

    # --- Excel ---
    def _convert_sheet(self, src: str, dst: str, opts: dict) -> dict:
        app = self._app(formats.KIND_SHEET)
        wb = None
        errors: list[str] = []
        try:
            wb = app.Workbooks.Open(src, 0, False)
            strategies = (
                lambda: wb.ExportAsFixedFormat(XL_TYPE_PDF, dst, 0,
                                               bool(opts.get("keep_docinfo", True)), True),
                lambda: wb.SaveAs(dst, 57),      # xlPDF，部分版本只支持这个入口
            )
            for index, action in enumerate(strategies):
                try:
                    action()
                    if os.path.exists(dst) and os.path.getsize(dst) > 512:
                        break
                except pythoncom.com_error as exc:
                    errors.append(f"策略{index + 1}: {_com_text(exc)[:140]}")
            _ensure_pdf(dst, src)
            return {"pages": 0, "comments": [], "warnings": []}
        except ConvertError:
            if errors:
                raise ConvertError(
                    f"《{os.path.basename(src)}》导出 PDF 失败：Excel 的 PDF 导出组件不可用，"
                    "请尝试修复 Office（控制面板 → 更改 → 快速修复）或改用 WPS 转换。",
                    " ; ".join(errors)) from None
            raise
        except pythoncom.com_error as exc:
            raise _friendly(exc, src) from exc
        except Exception as exc:  # noqa: BLE001
            raise ConvertError(f"《{os.path.basename(src)}》转换失败：{exc}") from exc
        finally:
            if wb is not None:
                try:
                    wb.Close(False)
                except Exception:
                    self._drop(formats.KIND_SHEET, quit_app=False)

    # --- PowerPoint ---
    def _convert_slide(self, src: str, dst: str, opts: dict) -> dict:
        app = self._app(formats.KIND_SLIDE)
        pres = None
        try:
            pres = app.Presentations.Open(src, True, False, False)
            try:
                pres.SaveAs(dst, PP_SAVEAS_PDF)
            except pythoncom.com_error:
                pres.ExportAsFixedFormat(dst, 2, 2)
            _ensure_pdf(dst, src)
            try:
                pages = int(pres.Slides.Count)
            except Exception:
                pages = 0
            headings = []
            if opts.get("keep_bookmarks", True) and opts.get("heading_bookmarks", True):
                headings = _collect_slide_titles(pres)
            return {"pages": pages, "comments": [], "headings": headings,
                    "warnings": []}
        except ConvertError:
            raise
        except pythoncom.com_error as exc:
            raise _friendly(exc, src) from exc
        except Exception as exc:  # noqa: BLE001
            raise ConvertError(f"《{os.path.basename(src)}》转换失败：{exc}") from exc
        finally:
            if pres is not None:
                try:
                    pres.Close()
                except Exception:
                    self._drop(formats.KIND_SLIDE, quit_app=False)

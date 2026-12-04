"""格式识别与转换引擎可用性探测。

WPS 产出的文档扩展名：docx / doc / wps / wpt（文字），et / ett / xlsx / xls（表格），
dps / dpt / pptx / ppt（演示）。其中 .wps/.et/.dps 为金山私有格式，只能由 WPS Office 打开。
"""
from __future__ import annotations

import os
import winreg

KIND_WORD = "word"
KIND_SHEET = "sheet"
KIND_SLIDE = "slide"

# 扩展名 -> (类别, 显示标签, 是否仅 WPS 可读)
FORMATS = {
    ".docx": (KIND_WORD, "Word 文档", False),
    ".doc": (KIND_WORD, "Word 文档", False),
    ".docm": (KIND_WORD, "Word 文档", False),
    ".dotx": (KIND_WORD, "Word 模板", False),
    ".dot": (KIND_WORD, "Word 模板", False),
    ".rtf": (KIND_WORD, "RTF 文档", False),
    ".wps": (KIND_WORD, "WPS 文字", True),
    ".wpt": (KIND_WORD, "WPS 文字模板", True),
    ".xlsx": (KIND_SHEET, "Excel 表格", False),
    ".xls": (KIND_SHEET, "Excel 表格", False),
    ".xlsm": (KIND_SHEET, "Excel 表格", False),
    ".csv": (KIND_SHEET, "CSV 表格", False),
    ".et": (KIND_SHEET, "WPS 表格", True),
    ".ett": (KIND_SHEET, "WPS 表格模板", True),
    ".pptx": (KIND_SLIDE, "PPT 演示", False),
    ".ppt": (KIND_SLIDE, "PPT 演示", False),
    ".pptm": (KIND_SLIDE, "PPT 演示", False),
    ".pps": (KIND_SLIDE, "PPT 放映", False),
    ".ppsx": (KIND_SLIDE, "PPT 放映", False),
    ".pot": (KIND_SLIDE, "PPT 模板", False),
    ".potx": (KIND_SLIDE, "PPT 模板", False),
    ".dps": (KIND_SLIDE, "WPS 演示", True),
    ".dpt": (KIND_SLIDE, "WPS 演示模板", True),
}

# 每类文档可用的 COM 组件，前者为 WPS，后者为 Microsoft Office
PROGIDS = {
    KIND_WORD: ("KWPS.Application", ("WPS.Application",), "Word.Application"),
    KIND_SHEET: ("KET.Application", ("ET.Application",), "Excel.Application"),
    KIND_SLIDE: ("KWPP.Application", ("WPP.Application",), "PowerPoint.Application"),
}

ENGINE_LABELS = {KIND_WORD: "文字", KIND_SHEET: "表格", KIND_SLIDE: "演示"}

FILE_DIALOG_TYPES = [
    ("WPS / Office 文档", "*.docx *.doc *.docm *.dotx *.dot *.rtf *.wps *.wpt "
                        "*.xlsx *.xls *.xlsm *.csv *.et *.ett "
                        "*.pptx *.ppt *.pptm *.pps *.ppsx *.pot *.potx *.dps *.dpt"),
    ("WPS 文字", "*.wps *.wpt *.docx *.doc *.docm"),
    ("WPS 表格", "*.et *.ett *.xlsx *.xls *.xlsm *.csv"),
    ("WPS 演示", "*.dps *.dpt *.pptx *.ppt *.pps *.ppsx"),
    ("所有文件", "*.*"),
]


def ext_of(path: str) -> str:
    return os.path.splitext(path)[1].lower()


def is_supported(path: str) -> bool:
    return ext_of(path) in FORMATS


def describe(path: str) -> tuple[str, str, bool]:
    """返回 (类别, 标签, 是否仅 WPS)。不支持时抛 KeyError。"""
    return FORMATS[ext_of(path)]


def _progid_registered(progid: str) -> bool:
    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, progid + r"\CLSID"):
            return True
    except OSError:
        return False


_PROBE_CACHE: dict[str, dict[str, bool]] | None = None


def probe_engines(refresh: bool = False) -> dict[str, dict[str, bool]]:
    """检测本机可用的 COM 引擎。

    返回 {'wps': {...}, 'office': {...}, 'wps_installed': bool, 'office_installed': bool}
    其中 wps/office 子字典为 {kind: 是否可用}。
    """
    global _PROBE_CACHE
    if _PROBE_CACHE is not None and not refresh:
        return _PROBE_CACHE

    result: dict[str, object] = {"wps": {}, "office": {}}
    for kind, (wps_id, wps_alts, office_id) in PROGIDS.items():
        result["wps"][kind] = any(_progid_registered(p) for p in (wps_id, *wps_alts))
        result["office"][kind] = _progid_registered(office_id)
    result["wps_installed"] = all(result["wps"].values())
    result["office_installed"] = all(result["office"].values())
    _PROBE_CACHE = result  # type: ignore[assignment]
    return result  # type: ignore[return-value]


def engine_summary() -> str:
    info = probe_engines()
    wps, office = info["wps"], info["office"]  # type: ignore[index]
    names = []
    if any(wps.values()):
        names.append("WPS Office")
    if any(office.values()):
        names.append("Microsoft Office")
    if not names:
        return "未检测到可用引擎"
    missing = []
    for kind, label in ENGINE_LABELS.items():
        if not (wps.get(kind) or office.get(kind)):
            missing.append(label)
    text = " / ".join(names) + " 已就绪"
    if missing:
        text += "（缺少：" + "、".join(missing) + "）"
    return text


def progid_candidates(kind: str, preference: str = "auto") -> list[str]:
    """按优先级返回该类别可尝试的 ProgID 列表。"""
    wps_id, wps_alts, office_id = PROGIDS[kind]
    wps = [wps_id, *wps_alts]
    if preference == "office":
        return [office_id, *wps]
    if preference == "wps":
        return [*wps, office_id]
    return [*wps, office_id]


def human_size(num: int) -> str:
    size = float(num)
    for unit in ("B", "KB", "MB", "GB"):
        if size < 1024 or unit == "GB":
            if unit == "B":
                return f"{int(size)} {unit}"
            return f"{size:.1f} {unit}"
        size /= 1024
    return f"{size:.1f} GB"

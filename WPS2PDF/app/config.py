"""用户配置的持久化。"""
from __future__ import annotations

import json
import os
from dataclasses import asdict, dataclass, fields

from . import paths

CONFIG_FILE = os.path.join(paths.data_dir(), "settings.json")

PRINT_FULL = "full"
PRINT_LOW = "low"
PRINT_NONE = "none"


@dataclass
class Settings:
    # 输出
    out_dir: str = ""
    same_as_source: bool = False
    overwrite: bool = False
    # 输入
    recursive: bool = True
    engine: str = "auto"  # auto | wps | office
    # 内容保留
    keep_docinfo: bool = True
    keep_comments: bool = True
    keep_links: bool = True
    keep_footnote_links: bool = True
    keep_bookmarks: bool = True
    heading_bookmarks: bool = True
    # 安全
    allow_modify: bool = True
    allow_copy: bool = True
    allow_annotate: bool = True
    print_mode: str = PRINT_FULL
    # 其它
    last_input_dir: str = ""

    # 密码不落盘
    password: str = ""

    def job_options(self) -> dict:
        return {
            "keep_docinfo": self.keep_docinfo,
            "keep_comments": self.keep_comments,
            "keep_links": self.keep_links,
            "keep_footnote_links": self.keep_footnote_links,
            "keep_bookmarks": self.keep_bookmarks,
            "heading_bookmarks": self.heading_bookmarks,
            "allow_modify": self.allow_modify,
            "allow_copy": self.allow_copy,
            "allow_annotate": self.allow_annotate,
            "print_mode": self.print_mode,
            "password": self.password,
            "engine": self.engine,
        }

    def has_protection(self) -> bool:
        return bool(self.password) or not (
            self.allow_modify
            and self.allow_copy
            and self.allow_annotate
            and self.print_mode == PRINT_FULL
        )


def load_settings() -> Settings:
    st = Settings()
    try:
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
    except (OSError, ValueError):
        return st
    known = {f.name for f in fields(Settings)}
    for key, value in data.items():
        if key in known and key != "password" and isinstance(value, type(getattr(st, key))):
            setattr(st, key, value)
    return st


def save_settings(st: Settings) -> None:
    data = asdict(st)
    data.pop("password", None)
    try:
        os.makedirs(os.path.dirname(CONFIG_FILE), exist_ok=True)
        tmp = CONFIG_FILE + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        os.replace(tmp, CONFIG_FILE)
    except OSError:
        pass

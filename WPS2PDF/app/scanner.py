"""输入文件的收集与过滤。"""
from __future__ import annotations

import os
from dataclasses import dataclass, field

from . import formats


@dataclass
class InputFile:
    path: str
    kind: str
    label: str
    size: int
    wps_only: bool
    status: str = "pending"  # pending | running | done | failed | cancelled
    error: str = ""
    detail: str = ""
    output: str = ""
    pages: int = 0
    bookmarks: int = 0
    comments: int = 0
    warnings: list[str] = field(default_factory=list)

    @property
    def name(self) -> str:
        return os.path.basename(self.path)

    @property
    def folder(self) -> str:
        return os.path.dirname(self.path)


def make_input(path: str) -> InputFile | None:
    try:
        kind, label, wps_only = formats.describe(path)
    except KeyError:
        return None
    try:
        size = os.path.getsize(path)
    except OSError:
        size = 0
    return InputFile(path=os.path.normpath(os.path.abspath(path)), kind=kind,
                     label=label, size=size, wps_only=wps_only)


def scan_folder(folder: str, recursive: bool, skip: set[str] | None = None) -> list[InputFile]:
    skip = skip or set()
    found: list[InputFile] = []
    if not os.path.isdir(folder):
        return found
    if recursive:
        walker = os.walk(folder)
    else:
        walker = [(folder, [], os.listdir(folder))]
    for root, _dirs, files in walker:
        for name in sorted(files):
            if name.startswith("~$"):  # Office 临时锁文件
                continue
            full = os.path.join(root, name)
            key = os.path.normcase(os.path.abspath(full))
            if key in skip:
                continue
            item = make_input(full)
            if item is not None:
                found.append(item)
    return found

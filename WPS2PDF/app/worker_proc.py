"""转换工作进程：从 stdin 逐行读取任务，向 stdout 逐行返回 JSON 结果。

独立进程运行的价值：
- COM/Office 崩溃、弹窗卡死只影响本进程，主界面与其它文件不受牵连；
- 进程被父进程强杀后即完全释放 Office 资源，避免内存堆积。
"""
from __future__ import annotations

import gc
import json
import os
import sys
import tempfile
import time
import traceback
import uuid

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from app import formats, paths, postprocess  # noqa: E402
from app.office import ConvertError, OfficeEngine  # noqa: E402

_engine: OfficeEngine | None = None
_count = 0


def _get_engine(preference: str) -> OfficeEngine:
    global _engine
    if _engine is None or _engine.preference != preference:
        if _engine is not None:
            _engine.shutdown()
        _engine = OfficeEngine(preference)
    return _engine


def _reset_engine() -> None:
    global _engine
    if _engine is not None:
        try:
            _engine.shutdown()
        except Exception:
            pass
    _engine = None


def _reply(payload: dict) -> None:
    sys.stdout.write(json.dumps(payload, ensure_ascii=False, default=str) + "\n")
    sys.stdout.flush()


def _do_convert(job: dict) -> None:
    global _count
    job_id = job.get("id")
    src = job.get("src") or ""
    dst = job.get("dst") or ""
    opts = job.get("opts") or {}
    started = time.time()

    if not os.path.isfile(src):
        _reply({"id": job_id, "ok": False, "error": "源文件不存在或已被移动。"})
        return

    os.makedirs(os.path.dirname(dst) or ".", exist_ok=True)
    temp_pdf = os.path.join(paths.temp_dir(), f"w2p_{uuid.uuid4().hex}.pdf")
    try:
        engine = _get_engine(opts.get("engine", "auto"))
        info = engine.convert(src, temp_pdf, opts)
        stats = postprocess.finalize(temp_pdf, dst, opts, info.get("comments") or [],
                                     info.get("headings") or [])
        _count += 1
        if _count % 15 == 0:
            gc.collect()
        _reply({
            "id": job_id,
            "ok": True,
            "pages": stats.get("pages") or info.get("pages") or 0,
            "encrypted": stats.get("encrypted", False),
            "comments_added": stats.get("comments_added", 0),
            "bookmarks": stats.get("bookmarks", 0),
            "links_removed": stats.get("links_removed", 0),
            "annots_removed": stats.get("annots_removed", 0),
            "engine": engine.used_progid,
            "seconds": round(time.time() - started, 2),
        })
    except ConvertError as exc:
        _reply({"id": job_id, "ok": False, "error": str(exc), "detail": exc.detail})
    except postprocess.PostProcessError as exc:
        _reply({"id": job_id, "ok": False, "error": str(exc), "detail": ""})
    except Exception as exc:  # noqa: BLE001  未预期异常：重建引擎
        _reset_engine()
        _reply({
            "id": job_id,
            "ok": False,
            "error": f"转换时发生未预期错误：{type(exc).__name__}: {exc}",
            "detail": traceback.format_exc(limit=6),
        })
    finally:
        try:
            if os.path.exists(temp_pdf):
                os.remove(temp_pdf)
        except OSError:
            pass


def main() -> None:
    try:
        sys.stdin.reconfigure(encoding="utf-8", errors="replace")
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

    import pythoncom  # noqa: PLC0415

    paths.normalize_cwd()
    pythoncom.CoInitialize()
    _reply({"event": "ready", "pid": os.getpid()})
    try:
        for line in sys.stdin:
            line = line.strip()
            if not line:
                continue
            try:
                job = json.loads(line)
            except ValueError:
                _reply({"id": None, "ok": False, "error": "任务参数解析失败。"})
                continue
            cmd = job.get("cmd", "convert")
            if cmd == "quit":
                break
            if cmd == "ping":
                _reply({"id": job.get("id"), "ok": True, "pong": True})
                continue
            if cmd == "info":
                _reply({"id": job.get("id"), "ok": True, "engines": formats.probe_engines(refresh=True)})
                continue
            if cmd == "reset":
                _reset_engine()
                _reply({"id": job.get("id"), "ok": True, "reset": True})
                continue
            _do_convert(job)
    finally:
        _reset_engine()
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


if __name__ == "__main__":
    main()

"""批量转换调度：管理 worker 子进程、派发任务、汇报进度、超时与崩溃恢复。"""
from __future__ import annotations

import json
import os
import queue
import subprocess
import sys
import threading
import time

from . import paths

CREATE_NO_WINDOW = 0x08000000


class WorkerTimeout(Exception):
    pass


class WorkerCrashed(Exception):
    pass


def worker_command() -> list[str]:
    if getattr(sys, "frozen", False):
        return [sys.executable, "--worker"]
    return [sys.executable, "-m", "app.worker_proc"]


def worker_env() -> dict:
    env = os.environ.copy()
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONUTF8"] = "1"
    root = paths.app_root()
    env["PYTHONPATH"] = root + (os.pathsep + env["PYTHONPATH"] if env.get("PYTHONPATH") else "")
    return env


class WorkerManager:
    """一次只派发一个任务的单线程协议客户端。"""

    def __init__(self):
        self.proc: subprocess.Popen | None = None
        self._q: queue.Queue = queue.Queue()
        self._id = 0
        self._lock = threading.Lock()

    # ---------- 生命周期 ----------
    def start(self) -> None:
        if self.proc and self.proc.poll() is None:
            return
        self._q = queue.Queue()
        creationflags = CREATE_NO_WINDOW if os.name == "nt" else 0
        self.proc = subprocess.Popen(
            worker_command(),
            cwd=paths.app_root(),
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.DEVNULL,
            text=True,
            encoding="utf-8",
            errors="replace",
            bufsize=1,
            env=worker_env(),
            creationflags=creationflags,
        )
        threading.Thread(target=self._reader, args=(self.proc, self._q), daemon=True).start()

    @staticmethod
    def _reader(proc: subprocess.Popen, sink: queue.Queue) -> None:
        try:
            assert proc.stdout is not None
            for line in proc.stdout:
                line = line.strip()
                if not line:
                    continue
                try:
                    sink.put(json.loads(line))
                except ValueError:
                    continue
        except Exception:
            pass
        finally:
            sink.put({"event": "eof"})

    def stop(self) -> None:
        proc, self.proc = self.proc, None
        if not proc:
            return
        try:
            if proc.poll() is None and proc.stdin:
                proc.stdin.write('{"cmd":"quit"}\n')
                proc.stdin.flush()
                proc.wait(timeout=4)
        except Exception:
            pass
        try:
            if proc.poll() is None:
                proc.kill()
                proc.wait(timeout=4)
        except Exception:
            pass
        self._q.put({"event": "eof"})

    def restart(self) -> None:
        self.stop()
        self.start()

    # ---------- 请求 ----------
    def request(self, payload: dict, timeout: float) -> dict:
        with self._lock:
            for attempt in (0, 1):
                try:
                    return self._request_once(payload, timeout)
                except (WorkerTimeout, WorkerCrashed):
                    self.restart()
                    if attempt == 1:
                        raise

    def _request_once(self, payload: dict, timeout: float) -> dict:
        self.start()
        assert self.proc and self.proc.stdin
        self._id += 1
        payload = dict(payload)
        payload["id"] = self._id
        try:
            self.proc.stdin.write(json.dumps(payload, ensure_ascii=False) + "\n")
            self.proc.stdin.flush()
        except (BrokenPipeError, OSError) as exc:
            raise WorkerCrashed(f"转换进程已退出：{exc}") from exc

        deadline = time.monotonic() + timeout
        while True:
            remain = deadline - time.monotonic()
            if remain <= 0:
                raise WorkerTimeout(f"单个文件处理超过 {int(timeout)} 秒")
            try:
                msg = self._q.get(timeout=min(remain, 1.0))
            except queue.Empty:
                if self.proc.poll() is not None:
                    raise WorkerCrashed("转换进程已退出")
                continue
            if msg.get("event") == "eof":
                raise WorkerCrashed("转换进程意外退出")
            if msg.get("id") == payload["id"]:
                return msg
            # 其它消息（ready / 上一条的残留）忽略


def resolve_target(src: str, out_dir: str, same_as_source: bool,
                   overwrite: bool, used: set[str]) -> str:
    stem = os.path.splitext(os.path.basename(src))[0]
    folder = os.path.dirname(src) if same_as_source else out_dir
    candidate = os.path.join(folder, stem + ".pdf")
    key = os.path.normcase(candidate)
    # 覆盖模式只覆盖磁盘上的同名文件；本批次内两个同名源文件仍需各自区分
    if overwrite and key not in used:
        used.add(key)
        return candidate
    index = 1
    while os.path.normcase(candidate) in used or (not overwrite and os.path.exists(candidate)):
        candidate = os.path.join(folder, f"{stem} ({index}).pdf")
        index += 1
    used.add(os.path.normcase(candidate))
    return candidate


class BatchRunner(threading.Thread):
    """在后台线程中串行转换，通过 events 队列向界面汇报。"""

    def __init__(self, jobs: list[dict], events: queue.Queue):
        super().__init__(daemon=True)
        self.jobs = jobs
        self.events = events
        self.cancel = threading.Event()
        self.worker = WorkerManager()
        self._current_id: int | None = None

    def emit(self, kind: str, **payload) -> None:
        payload["type"] = kind
        self.events.put(payload)

    def stop(self) -> None:
        self.cancel.set()

    def run(self) -> None:
        total = len(self.jobs)
        done = 0
        ok = 0
        failed = 0
        started = time.time()
        try:
            self.emit("begin", total=total)
            for job in self.jobs:
                if self.cancel.is_set():
                    break
                idx = job["index"]
                self._current_id = idx
                self.emit("start", index=idx, name=os.path.basename(job["src"]),
                          done=done, total=total)
                payload = {"cmd": "convert", "src": job["src"], "dst": job["dst"],
                           "opts": job["opts"]}
                timeout = 600 if job.get("size", 0) > 20 * 1024 * 1024 else 240
                try:
                    res = self.worker.request(payload, timeout)
                    if res.get("ok"):
                        ok += 1
                        self.emit("done", index=idx, result=res, done=done + 1, total=total)
                    else:
                        failed += 1
                        self.emit("fail", index=idx, error=res.get("error", "未知错误"),
                                  detail=res.get("detail", ""), done=done + 1, total=total)
                except WorkerTimeout as exc:
                    failed += 1
                    self.emit("fail", index=idx,
                              error=f"处理超时（{int(timeout)} 秒），已跳过：{exc}",
                              detail="", done=done + 1, total=total)
                except WorkerCrashed:
                    # 进程崩溃后自动重启并重试一次，尽量不丢文件
                    if self.cancel.is_set():
                        break
                    self.emit("log", text="转换进程异常退出，正在重启并重试当前文件…")
                    try:
                        res = self.worker.request(payload, timeout)
                        if res.get("ok"):
                            ok += 1
                            self.emit("done", index=idx, result=res, done=done + 1, total=total)
                        else:
                            failed += 1
                            self.emit("fail", index=idx, error=res.get("error", "未知错误"),
                                      detail=res.get("detail", ""), done=done + 1, total=total)
                    except Exception as exc:  # noqa: BLE001
                        failed += 1
                        self.emit("fail", index=idx, error=f"转换进程异常：{exc}", detail="",
                                  done=done + 1, total=total)
                except Exception as exc:  # noqa: BLE001
                    failed += 1
                    self.emit("fail", index=idx, error=f"内部错误：{exc}", detail="",
                              done=done + 1, total=total)
                done += 1
        finally:
            self.worker.stop()
            self.emit("finish", total=total, done=done, ok=ok, failed=failed,
                      cancelled=self.cancel.is_set(),
                      seconds=round(time.time() - started, 1))

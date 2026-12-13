"""話題ごとの鍵: 1 つの話題に同時に書く実行は 1 つだけ。作業フォルダの鍵ファイルを O_EXCL で作る（pid と開始時刻つき）。

2 つ目の持ち手は理由つきで失敗する。持ち主が死んでいる古い鍵は「古い」と報告して止まり、黙って奪わない（人が確かめて消す）。
標準ライブラリだけ。
"""

from __future__ import annotations

import json
import os
import uuid
from datetime import datetime, timezone
from pathlib import Path

LOCK_NAME = ".topic.lock"


class LockError(Exception):
    pass


def _pid_alive(pid: int) -> bool:
    try:
        os.kill(pid, 0)
    except ProcessLookupError:
        return False
    except PermissionError:
        return True
    return True


class TopicLock:
    def __init__(self, work_dir: Path):
        self.path = Path(work_dir) / LOCK_NAME
        self._token = uuid.uuid4().hex

    def __enter__(self) -> "TopicLock":
        info = {"pid": os.getpid(), "started_at": datetime.now(timezone.utc).isoformat(timespec="seconds"), "token": self._token}
        try:
            fd = os.open(self.path, os.O_CREAT | os.O_EXCL | os.O_WRONLY, 0o644)
        except FileExistsError:
            raise LockError(self._describe_existing()) from None
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(info, f)
        return self

    def __exit__(self, *exc) -> None:
        try:
            held = json.loads(self.path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return
        if isinstance(held, dict) and held.get("token") == self._token:  # 自分の鍵だけを外す
            try:
                self.path.unlink()
            except OSError:
                pass

    def _describe_existing(self) -> str:
        try:
            held = json.loads(self.path.read_text(encoding="utf-8"))
            pid, started = int(held["pid"]), str(held.get("started_at", "?"))
        except (OSError, ValueError, KeyError, TypeError):
            return f"鍵ファイルがあるが読めない。別の実行が書き込み中かもしれない。人が確かめて消す: {self.path}"
        if _pid_alive(pid):
            return f"同じ話題に別の実行が書き込み中（pid {pid}、開始 {started}）。終わるのを待つ: {self.path}"
        return f"古い鍵が残っている（pid {pid} は存在しない、開始 {started}）。奪わずに止まる。確かめて人が消す: {self.path}"

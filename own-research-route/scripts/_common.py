"""この skill の道具が共有する小さな部品（標準ライブラリだけ）。"""

from __future__ import annotations

import hashlib
import os
import tempfile
from pathlib import Path


DRAFT_NAME = "report.draft.md"
LEGACY_REPORT = "report.md"  # 旧い配置の名前。読まない（警告だけ出す）


def legacy_warning(work: Path) -> str | None:
    """旧い配置の <work>/report.md が残っていれば、無視する旨の 1 行。消さない。"""
    if (Path(work) / LEGACY_REPORT).exists():
        return f"作業フォルダの {LEGACY_REPORT} は旧い配置の名前。読まずに無視する（vault の調査報告書と同じ中身なら消してよい）"
    return None


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def atomic_write_bytes(path: Path, data: bytes) -> None:
    """同じフォルダの一時ファイルへ書いてから置き換える。途中で落ちても古い中身か新しい中身のどちらかが残る。"""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(dir=str(path.parent), prefix=f".{path.name}.tmp-")
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(data)
        os.replace(tmp, path)
    except BaseException:
        if os.path.exists(tmp):
            os.unlink(tmp)
        raise


def atomic_write_text(path: Path, text: str) -> None:
    atomic_write_bytes(path, text.encode("utf-8"))

"""この skill の道具が共有する小さな部品（標準ライブラリだけ）。"""

from __future__ import annotations

import hashlib
import os
import re
import tempfile
from pathlib import Path


DRAFT_NAME = "report.draft.md"
LEGACY_REPORT = "report.md"  # 旧い配置の名前。読まない（警告だけ出す）


def legacy_warning(work: Path) -> str | None:
    """旧い配置の <work>/report.md が残っていれば、無視する旨の 1 行。消さない。"""
    if (Path(work) / LEGACY_REPORT).exists():
        return f"作業フォルダの {LEGACY_REPORT} は旧い配置の名前。読まずに無視する（vault の調査報告書と同じ中身なら消してよい）"
    return None


DRAFT_MARKER_HEAD = b"<!-- own-research-route:draft"
_DRAFT_MARKER = re.compile(rb"^<!-- own-research-route:draft base=([0-9a-f]{64}) -->\n")


class DraftMarkerError(ValueError):
    pass


def draft_bytes(base: str | None, body: bytes) -> bytes:
    """ドラフトの中身。base（checkout 時の vault の調査報告書の sha256）があれば先頭 1 行にマーカーを付ける。"""
    if base is None:
        return body
    return b"<!-- own-research-route:draft base=" + base.encode("ascii") + b" -->\n" + body


def split_draft(data: bytes) -> tuple[str | None, bytes]:
    """ドラフトを (base または None, マーカー行を除いた本文) に分ける。ドラフトを読む道具はすべてこれを通す。
    マーカーが無ければ (None, data)。形が違うマーカー（16 進でない・1 行目以外・余分な文字）は DraftMarkerError。"""
    m = _DRAFT_MARKER.match(data)
    if m:
        body = data[m.end():]
        if body.startswith(DRAFT_MARKER_HEAD) or b"\n" + DRAFT_MARKER_HEAD in body:
            raise DraftMarkerError("マーカーが 2 つ以上ある、または 1 行目以外にもある")
        return m.group(1).decode("ascii"), body
    if data.startswith(DRAFT_MARKER_HEAD) or b"\n" + DRAFT_MARKER_HEAD in data or b"own-research-route:draft base" in data.split(b"\n", 1)[0]:
        raise DraftMarkerError("先頭のマーカー行の形が違う（<!-- own-research-route:draft base=<小文字 64 桁の 16 進> --> でなければならない）か、1 行目以外にマーカーがある")
    return None, data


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

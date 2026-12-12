"""imozuru の fetch-log.jsonl（取得の正本）を、黙って間違えずに読む共通部品。

読めない・欠けている・矛盾している入力は LedgerError にする。呼び手は表や完了判定を作らずに止まる。
標準ライブラリだけ。
"""

from __future__ import annotations

import hashlib
import json
from pathlib import Path

LEDGER_NAME = "fetch-log.jsonl"
SOURCES_NAME = "sources"
GENERATED_REPORT_PREFIX = "gemini-report-"  # 生成レポートの命名規則。この接頭辞のファイルだけが生成レポート
STATUSES = ("OK", "FAIL")
REQUIRED_OK_FIELDS = ("url", "name", "status", "at", "file", "sha256")


class LedgerError(Exception):
    """記録の形が読めない・行が欠けている・ファイルが無い・矛盾している。"""


def is_generated_report(file_name: str) -> bool:
    return file_name.startswith(GENERATED_REPORT_PREFIX)


def file_sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def read_rows(topic_dir: Path) -> list[dict]:
    """fetch-log.jsonl の全行（空行を除く）。1 行でも JSON のオブジェクトで読めなければ止まる。"""
    ledger = topic_dir / LEDGER_NAME
    if not ledger.is_file():
        raise LedgerError(f"{LEDGER_NAME} が無い: {ledger}")
    try:
        text = ledger.read_text(encoding="utf-8")
    except (OSError, UnicodeDecodeError) as exc:
        raise LedgerError(f"{LEDGER_NAME} を読めない: {exc}") from exc
    rows: list[dict] = []
    for lineno, line in enumerate(text.splitlines(), 1):
        if not line.strip():
            continue
        try:
            row = json.loads(line)
        except json.JSONDecodeError as exc:
            raise LedgerError(f"{LEDGER_NAME} の {lineno} 行目が JSON として読めない: {exc.msg}") from exc
        if not isinstance(row, dict):
            raise LedgerError(f"{LEDGER_NAME} の {lineno} 行目が JSON のオブジェクトではない")
        row["_line"] = lineno
        rows.append(row)
    return rows


def _need_string(row: dict, key: str, *, allow_empty: bool = False) -> str:
    lineno = row["_line"]
    if key not in row:
        raise LedgerError(f"{LEDGER_NAME} の {lineno} 行目に必須の欄 {key} が無い")
    value = row[key]
    if not isinstance(value, str) or (not allow_empty and not value.strip()):
        raise LedgerError(f"{LEDGER_NAME} の {lineno} 行目の {key} が空か文字列でない")
    return value


def checked_ok_rows(topic_dir: Path, rows: list[dict] | None = None) -> list[dict]:
    """status が OK の行だけを、形・ファイルの実在・ハッシュまで確かめて返す（出現順）。

    同じファイル名で同じハッシュの重複行は 1 件にまとめる。違うハッシュなら止まる。
    FAIL の行は数えず、表にも出さない。status が OK でも FAIL でもない行は止まる。
    """
    rows = read_rows(topic_dir) if rows is None else rows
    sources = topic_dir / SOURCES_NAME
    out: list[dict] = []
    by_file: dict[str, dict] = {}
    for row in rows:
        status = _need_string(row, "status")
        if status not in STATUSES:
            raise LedgerError(f"{LEDGER_NAME} の {row['_line']} 行目の status が不明: {status}")
        if status != "OK":
            continue
        for key in REQUIRED_OK_FIELDS:
            # 生成レポートは元の URL を持たないことがある（url は空でよい）。原文は空を許さない
            allow_empty = key == "url" and key in row and is_generated_report(str(row.get("file", "")))
            _need_string(row, key, allow_empty=allow_empty)
        file_name = row["file"]
        if "/" in file_name or "\\" in file_name or file_name in (".", "..") or Path(file_name).name != file_name:
            raise LedgerError(f"{LEDGER_NAME} の {row['_line']} 行目の file が sources/ 直下の名前でない: {file_name}")
        path = sources / file_name
        if not path.is_file():
            raise LedgerError(f"{LEDGER_NAME} の {row['_line']} 行目のファイルが sources/ に無い: {file_name}")
        previous = by_file.get(file_name)
        if previous is not None:
            if previous["sha256"] != row["sha256"]:
                raise LedgerError(
                    f"同じファイル名 {file_name} に違うハッシュの行がある"
                    f"（{previous['_line']} 行目と {row['_line']} 行目）。別の資料が上書きした可能性がある"
                )
            continue
        actual = file_sha256(path)
        if actual != row["sha256"]:
            raise LedgerError(f"{file_name} の内容が記録の sha256 と合わない（{row['_line']} 行目）。保存後に変わった")
        by_file[file_name] = row
        out.append(row)
    return out

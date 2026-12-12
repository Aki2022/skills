"""Shared helpers: build a topic folder (sources/ + fetch-log.jsonl + optional map.md) in tmp_path."""

import hashlib
import json
import sys
from pathlib import Path

SCRIPTS = Path(__file__).resolve().parents[1]
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))


def sha(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def ok_row(name, file, body, url=None, at="2026-12-12T13:00:00+00:00", **extra):
    row = {
        "url": url if url is not None else f"https://example.com/{name}",
        "name": name,
        "status": "OK",
        "at": at,
        "file": file,
        "sha256": sha(body),
    }
    row.update(extra)
    return row


def fail_row(name="bad", url="https://example.com/bad"):
    return {"url": url, "name": name, "status": "FAIL", "at": "2026-12-12T13:01:00+00:00", "reason": "URLError"}


def make_topic(tmp_path, files=None, rows=None, map_md=None, ledger_text=None, topic="20261212_demo"):
    """files: {file name: bytes} written into sources/. rows: list of dicts -> fetch-log.jsonl."""
    topic_dir = tmp_path / "research" / topic
    (topic_dir / "sources").mkdir(parents=True)
    for fname, body in (files or {}).items():
        (topic_dir / "sources" / fname).write_bytes(body)
    if ledger_text is not None:
        (topic_dir / "fetch-log.jsonl").write_text(ledger_text, encoding="utf-8")
    elif rows is not None:
        (topic_dir / "fetch-log.jsonl").write_text(
            "".join(json.dumps(r, ensure_ascii=False) + "\n" for r in rows), encoding="utf-8"
        )
    if map_md is not None:
        (topic_dir / "map.md").write_text(map_md, encoding="utf-8")
    return topic_dir

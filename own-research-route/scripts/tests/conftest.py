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


# --- 新しい保存の形（データの根・作業フォルダ・話題フォルダ）のための部品 ----------------------------------

TOPIC = "20261212_demo"


def make_data_root(tmp_path, *, marker=True, attachments=True, vault=True):
    """tmp_path の下にデータの根を作る（実際の vault には触れない）。<root>/vault/.obsidian と <root>/attachments。"""
    root = tmp_path / "data"
    root.mkdir()
    if vault:
        (root / "vault").mkdir()
        if marker:
            (root / "vault" / ".obsidian").mkdir()
    if attachments:
        (root / "attachments").mkdir()
    return root


def make_work(root, files=None, rows=None, topic=TOPIC, draft=None):
    """作業フォルダ <root>/attachments/research/<topic>/ に sources/ と fetch-log.jsonl を作る。"""
    work = root / "attachments" / "research" / topic
    (work / "sources").mkdir(parents=True)
    for fname, body in (files or {}).items():
        (work / "sources" / fname).write_bytes(body)
    if rows is not None:
        (work / "fetch-log.jsonl").write_text(
            "".join(json.dumps(r, ensure_ascii=False) + "\n" for r in rows), encoding="utf-8"
        )
    if draft is not None:
        (work / "report.draft.md").write_text(draft, encoding="utf-8")
    return work


def fake_scanner(tmp_path, *, deny=(), log=True):
    """vibe-guard の代わりの検査器（scan-text <file> --source-path P --source-root R）。
    ファイルの中身に deny の文字列があれば終了コード 1。呼び出しは scanner.log に残す。返すのは --scanner に渡す文字列。"""
    script = tmp_path / "fake_scanner.py"
    script.write_text(
        "import sys, pathlib\n"
        "args = sys.argv[1:]\n"
        "assert args[0] == 'scan-text', args\n"
        "path = pathlib.Path(args[1])\n"
        "opts = dict(zip(args[2::2], args[3::2]))\n"
        f"pathlib.Path({str(tmp_path / 'scanner.log')!r}).open('a').write(opts['--source-path'] + '|' + opts['--source-root'] + '\\n')\n"
        f"deny = {list(deny)!r}\n"
        "text = path.read_text(encoding='utf-8', errors='replace')\n"
        "if any(d in text for d in deny):\n"
        "    print('secret-like text found', file=sys.stderr)\n"
        "    sys.exit(1)\n",
        encoding="utf-8",
    )
    return f"{sys.executable} {script}"


A_BODY = b"# Alpha\n\nalpha body text. The quick brown fox.\n"
B_TXT = b"extracted pdf text about beta.\n"
G_BODY = b"# Generated report\n\ngenerated text.\n"


def report_md(topic=TOPIC, claims=None, extra="", repos="[]", front=None, kind="research-report"):
    """検査を通る調査報告書（作業フォルダの report.draft.md、または vault の報告書）の文面。claims は (主張, 状態, 根拠, 引用) の並び。"""
    if claims is None:
        claims = [("alpha は本文にある", "確認済み", f"{topic}#1", "alpha body text")]
    rows = "\n".join(f"| {c} | {s} | {sid} | {q} |" for c, s, sid, q in claims)
    fm = {"title": "デモ", "kind": kind, "question": "何を調べたか", "date": "2026-12-12", "methods": "[imozuru]", "status": "complete"}
    fm.update(front or {})
    fm_lines = "\n".join(f"{k}: {v}" for k, v in fm.items() if v is not None)
    return (
        f"---\n{fm_lines}\nrepos: {repos}\n---\n\n# デモ\n\n"
        "## 使い方の注意\n\n生成レポートを根拠にしない。答えは原文で確かめ、原文のファイル名を添える。\n\n"
        "## 実行の記録\n\n| 実行 | 開始 | 終了 | 使った調査手段 | 状態 | 会話の URL |\n|---|---|---|---|---|---|\n"
        "| 1 | 2026-12-12 | 2026-12-12 | imozuru | 完了 | — |\n\n"
        "## まとめ\n\nまとめ。\n\n## 論点ごとの結果\n\n結果。\n\n"
        f"## 主張の表\n\n| 主張 | 状態 | 根拠 | 引用 |\n|---|---|---|---|\n{rows}\n\n"
        f"## 未解決の点\n\n- なし\n{extra}\n## 参照と資料パス\n\n（表）\n"
    )


def standard_work(tmp_path, root, *, draft=None, extra_files=None, extra_rows=None, topic=TOPIC):
    """a.md（原文）・b.txt+b.pdf（PDF の本文）・gemini-report-x.md（生成レポート）を持つ作業フォルダ。"""
    files = {"a.md": A_BODY, "b.txt": B_TXT, "b.pdf": b"%PDF-1.4 binary", "gemini-report-x.md": G_BODY}
    files.update(extra_files or {})
    rows = [
        ok_row("a", "a.md", A_BODY, url="https://example.com/a"),
        ok_row("b", "b.txt", B_TXT, url="https://example.com/b.pdf"),
        ok_row("gemini-report-x", "gemini-report-x.md", G_BODY, url="", via="user-browser"),
    ] + list(extra_rows or [])
    return make_work(root, files=files, rows=rows, topic=topic, draft=draft if draft is not None else report_md(topic))

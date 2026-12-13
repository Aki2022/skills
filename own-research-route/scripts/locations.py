#!/usr/bin/env python3
"""調査の保存先（データの根・作業フォルダ・話題フォルダ）を解決して検査する。

  locations.py [<topic>] [--create-work]

データの根の解決順: 環境変数 OBSIDIAN_DATA_ROOT → obsidian_code の checkout で `mise exec -- printenv OBSIDIAN_DATA_ROOT`。
checkout の場所は own-obsidian-research の code_path.local があればその中身、なければ $HOME/code/obsidian_code。
vault の場所はどこにも書かない。解決できない・vault の目印が無い・作業フォルダが vault の中・話題フォルダが外へ出る、のどれでも
終了コード 1 で止まり、何も作らない。--create-work は作業フォルダだけを作る（話題フォルダは publish.py が作る）。
標準ライブラリだけ。
"""

from __future__ import annotations

import argparse
import os
import re
import subprocess
import sys
from dataclasses import dataclass
from pathlib import Path

ENV_NAME = "OBSIDIAN_DATA_ROOT"
TOPIC_RE = re.compile(r"^[0-9]{8}_[a-z0-9-]+$")
TOPIC_MAX = 120
CODE_PATH_FILE = Path(".agents") / "skills" / "own-obsidian-research" / "code_path.local"
DEFAULT_CHECKOUT = Path("code") / "obsidian_code"
MISE_TIMEOUT = 60


class LocationError(Exception):
    """保存先を解決できない・検査に合わない。呼び手は何も書かずに止まる。"""


@dataclass(frozen=True)
class Locations:
    root: Path
    work_root: Path  # <root>/attachments/research
    vault_root: Path  # <root>/vault/research


def _checkout_path(home: Path, code_path_file: Path | None) -> Path:
    file = code_path_file if code_path_file is not None else home / CODE_PATH_FILE
    try:
        text = file.read_text(encoding="utf-8").strip()
    except OSError:
        text = ""
    return Path(text) if text else home / DEFAULT_CHECKOUT


def resolve_data_root(env=None, runner=subprocess.run, home: Path | None = None, code_path_file: Path | None = None) -> Path:
    env = os.environ if env is None else env
    home = Path(home) if home is not None else Path(env.get("HOME") or Path.home())
    value = (env.get(ENV_NAME) or "").strip()
    if value:
        return Path(value)
    checkout = _checkout_path(home, code_path_file)
    problem = f"{checkout} で mise exec -- printenv {ENV_NAME} を実行できない"
    if checkout.is_dir():
        try:
            out = runner(
                ["mise", "exec", "--", "printenv", ENV_NAME], cwd=str(checkout), capture_output=True, text=True, timeout=MISE_TIMEOUT
            )
        except (OSError, subprocess.SubprocessError):
            out = None
        if out is not None and out.returncode == 0 and out.stdout.strip():
            return Path(out.stdout.strip().splitlines()[0].strip())
        problem = f"{checkout} の mise が {ENV_NAME} を返さない"
    raise LocationError(
        f"データの根を解決できない（{ENV_NAME} が未設定で、{problem}）。home・一時フォルダ・repo へ勝手に保存せず、止まる"
    )


def _inside(path: Path, base: Path) -> bool:
    real, real_base = os.path.realpath(path), os.path.realpath(base)
    try:
        return os.path.commonpath([real, real_base]) == real_base
    except ValueError:
        return False


def validate_root(root: Path) -> Locations:
    root = Path(root)
    vault, attachments = root / "vault", root / "attachments"
    if not root.is_dir():
        raise LocationError(f"データの根がフォルダでない: {root}")
    if not vault.is_dir():
        raise LocationError(f"vault/ が無い（データの根ではない）: {root}")
    if not (vault / ".obsidian").is_dir():
        raise LocationError(f"vault の目印 vault/.obsidian が無い。保存せずに止まる: {root}")
    if not attachments.is_dir():
        raise LocationError(f"attachments/ が無い: {root}")
    if _inside(attachments, vault) or _inside(vault, attachments):
        raise LocationError("作業フォルダ（attachments/）は vault の外でなければならない（vault と入れ子になっている）")
    return Locations(root=root, work_root=attachments / "research", vault_root=vault / "research")


def check_topic_name(name: str) -> str:
    if not isinstance(name, str) or len(name) > TOPIC_MAX or not TOPIC_RE.match(name):
        raise LocationError(f"話題の名前が決まりに合わない（yyyymmdd_<英小文字・数字・ハイフン>、{TOPIC_MAX} 字以内）: {name!r}")
    return name


def topic_paths(loc: Locations, topic: str) -> tuple[Path, Path]:
    """(作業フォルダ, 話題フォルダ)。それぞれの側の外へ出る（シンボリックリンクを含む）なら止まる。"""
    check_topic_name(topic)
    work, vault = loc.work_root / topic, loc.vault_root / topic
    if not _inside(work, loc.root / "attachments"):
        raise LocationError(f"作業フォルダが attachments/ の外へ出ている: {work}")
    if not _inside(vault, loc.root / "vault"):
        raise LocationError(f"話題フォルダが vault/ の外へ出ている: {vault}")
    return work, vault


def resolve(topic: str | None = None, **kwargs) -> tuple[Locations, Path | None, Path | None]:
    """解決と検査をまとめて行う（各道具の入口）。topic が None なら (loc, None, None)。"""
    loc = validate_root(resolve_data_root(**kwargs))
    if topic is None:
        return loc, None, None
    work, vault = topic_paths(loc, topic)
    return loc, work, vault


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="調査の保存先を解決して検査し、パスを出す")
    parser.add_argument("topic", nargs="?")
    parser.add_argument("--create-work", action="store_true", help="作業フォルダ（sources/ つき）だけを作る")
    args = parser.parse_args(argv)
    if args.create_work and not args.topic:
        print("ERROR: --create-work には話題の名前が要る", file=sys.stderr)
        return 1
    try:
        loc, work, vault = resolve(args.topic)
    except LocationError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1
    print(f"work_root={loc.work_root}")
    print(f"vault_root={loc.vault_root}")
    if work is not None:
        print(f"work={work}")
        print(f"vault={vault}")
        if args.create_work:
            existed = work.exists()
            (work / "sources").mkdir(parents=True, exist_ok=True)
            print("created_work=" + ("no（既にある。上書きしない。続きとして足すか別の名前にするかを決める）" if existed else "yes"))
    return 0


if __name__ == "__main__":
    sys.exit(main())

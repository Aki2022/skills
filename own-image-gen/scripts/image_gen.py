#!/usr/bin/env python3
"""image_gen.py — 画像生成の完結した窓口（組み立て → 実行 → 回収 → 完了判定）。

使い方:
  image_gen.py --fields <fields.json> --out <path1> [<path2> ...]
               [--anchor <img> ...] [--take-latest|--take-first]
               [--workdir <dir>] [--dry-run]

codex は毎回、repo の外の新しい一時 dir（--cd）で動かす。workspace-write で書ける場所に
呼び出し側の repo が入らないので、頼まれていない画像を repo に置けない（2026-12-08 の LP 試行で
本番フォルダに置かれた実例がある）。一時 dir は git の外なので `--skip-git-repo-check` は常に付く。
アンカーは一時 dir の anchors/ へ写してから渡す（プロンプトにローカルの絶対パスを書かない）。
--workdir は見張る場所: 実行の前後でその git repo（git の外ならその dir の下）を比べ、
--out と窓口の記録以外の画像が増えた・変わったら exit 1 で名前を出す（消さない）。
画像以外の変化は並行する他の作業かもしれないので警告だけにする。
`--skip-git-check` は互換のために受け付けるだけ（常に付くので効果は無い）。

fields.json は器の10ラベルをキーに持つ object（値は文字列）:
  Use case / Asset type / Style references / Style / House structure /
  Composition / Content / Color palette / Constraints / Avoid

なぜ窓口にするか: 生成の指示だけを書いて実行と回収を呼び出し側に任せると、
(a) プロンプトの「Xとして保存して」を保存の証拠にする、(b) 旧成果物が残ったまま成功に見える、
(c) 並列セッションの生成物を掴む、(d) stdin を閉じずハングする、が繰り返し起きた。
どれも呼び出し側の規律に依存する形だったので、窓口の内側に閉じ込める。

exit: 0 全枚数が揃って回収できた / 1 不足・回収失敗・codex 失敗・頼まれていない画像の書き込み
      （成果物を使ってはいけない）
      2 入力不備（fields のキー欠落・JSON 不正・--out が0件・禁止フラグの混入。判定していない）

scope: 本スクリプトは器の組み立てと実行機構・回収・完了判定だけを持つ。
スタイルや配色の値（ブランド軸）と媒体適合の制約（媒体軸）は持たず、呼び出し側が渡す。
生成物の品質評価も行わない（own-output-eval が持つ）。
"""
from __future__ import annotations

import argparse
import json
import os
import shlex
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

FIELD_ORDER = [
    "Use case", "Asset type", "Style references", "Style", "House structure",
    "Composition", "Content", "Color palette", "Constraints", "Avoid",
]
# このフラグは窓口が組み立てるコマンドに現れてはならない。安全モードで image_gen は動作し、
# かつ Claude Code の分類器がハードブロックするため AI からは実行できない。
FORBIDDEN = "--dangerously-bypass-approvals-and-sandbox"

# 頼まれていない書き込みのうち、exit 1 にする拡張子（それ以外は警告だけ）。
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".gif", ".avif", ".bmp", ".tif", ".tiff",
              ".heic", ".svg", ".ico"}
# git の外を歩くときの上限。超えたら検出を諦めて、そう言う（黙って空振りしない）。
WALK_LIMIT = 20000
WALK_PRUNE = {".git", "node_modules"}
CODEX_WORKDIR_LABEL = "<一時dir>"

SCOPE = (
    "scope: image_gen — 器の組み立て・codex 実行・回収・完了判定までを1つの窓口で通す。"
    "スタイルや配色の値・生成の要否・生成後の配置・品質評価は判定しない。"
)


class InputError(Exception):
    """入力不備。exit 2（判定は行われていない）。"""


def resolve_codex_bin() -> list[str]:
    """実行コマンドを解決する。テストは IMAGE_GEN_CODEX_BIN で差し替える。

    codex2 は CODEX_HOME=~/.codex-seat2 で同じバイナリを起動する別シートのラッパー。
    シートごとに利用枠が分かれるため、あればそちらを優先する。
    """
    injected = os.environ.get("IMAGE_GEN_CODEX_BIN")
    if injected:
        return shlex.split(injected)
    for name in ("codex2", "codex"):
        found = shutil.which(name)
        if found:
            return [found]
    raise InputError("codex コマンドが見つからない（codex2 も codex も PATH に無い）")


def load_fields(path: Path) -> dict[str, str]:
    try:
        data = json.loads(path.read_text())
    except Exception as e:  # noqa: BLE001
        raise InputError(f"{path.name}: JSON として読めない ({e})") from None
    if not isinstance(data, dict):
        raise InputError(f"{path.name}: トップレベルが object でない")
    missing = [k for k in FIELD_ORDER if k not in data]
    if missing:
        raise InputError(f"{path.name}: 器のフィールドが欠落 {missing}")
    extra = [k for k in data if k not in FIELD_ORDER]
    if extra:
        raise InputError(f"{path.name}: 器に無いキー {extra}（器は10フィールド固定）")
    for k, v in data.items():
        if not isinstance(v, str):
            raise InputError(f"{path.name}: {k} の値が文字列でない")
        if FORBIDDEN in v:
            raise InputError(
                f"{path.name}: {k} の値に禁止フラグ {FORBIDDEN} が含まれる"
                "（フィールド値経由でコマンドに混入させることはできない）"
            )
    return {k: data[k] for k in FIELD_ORDER}


def anchor_names(anchors: list[str]) -> list[str]:
    """codex の作業 dir（一時 dir）から見たアンカーの置き場。順序を保ち、同名でも衝突させない。"""
    return [f"anchors/{i:02d}-{Path(a).name}" for i, a in enumerate(anchors)]


def build_prompt(fields: dict[str, str], anchors: list[str]) -> str:
    f = dict(fields)
    if anchors:
        # アンカーは edit-mode で渡す。view_image を先に踏ませないと参照が無視されることがある。
        # 写しの名前で読ませ、元のパス（呼び出し側が渡したまま）を追跡用に添える。
        listing = ", ".join(f"{n} (from {a})" for n, a in zip(anchor_names(anchors), anchors))
        f["Style references"] = (
            f"First view these style_ref images with view_image, then generate in edit-mode: "
            f"{listing}. Match their visual style exactly — same treatment, same annotation "
            f"devices, same density, same color roles."
        )
    return "\n".join(f"{label}: {f[label]}" for label in FIELD_ORDER)


def git_toplevel(d: Path) -> Path | None:
    r = subprocess.run(["git", "-C", str(d), "rev-parse", "--show-toplevel"],
                       capture_output=True, text=True)
    return Path(r.stdout.strip()).resolve() if r.returncode == 0 and r.stdout.strip() else None


def _sig(p: Path):
    try:
        st = p.stat()
    except OSError:
        return None  # 消えた
    return (st.st_mtime_ns, st.st_size)


def watch_roots(dirs: list[Path]) -> tuple[list[Path], list[Path]]:
    """見張る場所。git の中ならその repo 全体、外ならその dir の下だけ（$HOME 全体を歩かない）。"""
    git, plain = [], []
    for d in dirs:
        top = git_toplevel(d)
        if top is not None:
            if top not in git:
                git.append(top)
        elif d not in plain:
            plain.append(d)
    return git, plain


def snapshot(git_roots: list[Path], plain_roots: list[Path]) -> tuple[dict, list[str]]:
    """path -> (mtime_ns, size)。git は変更・未追跡のファイルだけ（追跡済みで変化なしは数えない）。

    見ていない範囲（.gitignore された場所、歩く上限を超えた dir）は notes で返して表に出す。
    """
    snap, notes = {}, []
    for root in git_roots:
        r = subprocess.run(["git", "-C", str(root), "status", "--porcelain=v1", "-z",
                            "--untracked-files=all"], capture_output=True, text=True)
        if r.returncode != 0:
            notes.append(f"{root}: git status が失敗したので見ていない")
            continue
        parts = r.stdout.split("\0")
        i = 0
        while i < len(parts):
            entry = parts[i]
            i += 1
            if len(entry) < 4:
                continue
            if entry[0] in "RC":
                i += 1  # 改名・複製は元のパスが続く
            p = (root / entry[3:]).resolve()
            snap[p] = _sig(p)
    for root in plain_roots:
        count = 0
        part = {}
        for dirpath, dirnames, filenames in os.walk(root):
            dirnames[:] = [n for n in dirnames if n not in WALK_PRUNE]
            for n in filenames:
                p = (Path(dirpath) / n).resolve()
                part[p] = _sig(p)
                count += 1
            if count > WALK_LIMIT:
                break
        if count > WALK_LIMIT:
            notes.append(f"{root}: {WALK_LIMIT} 件を超えたので見ていない（git の外）")
        else:
            snap.update(part)
    return snap, notes


def codex_image_dirs() -> list[Path]:
    """codex 自身の保存先（<CODEX_HOME>/generated_images）。回収元なので頼まれていない書き込みに数えない。"""
    homes = [os.environ["CODEX_HOME"]] if os.environ.get("CODEX_HOME") else []
    homes += [str(h) for h in sorted(Path.home().glob(".codex*"))]
    return [(Path(h) / "generated_images").resolve() for h in homes]


def stray_writes(before: dict, after: dict, allowed: set[Path],
                 allowed_dirs: list[Path] = ()) -> list[Path]:
    """実行の前後で増えた・変わった・消えたファイル（allowed と allowed_dirs の下を除く）。"""
    changed = []
    for p in sorted(set(before) | set(after)):
        if p in allowed or any(d in p.parents for d in allowed_dirs):
            continue
        if before.get(p, "absent") != after.get(p, "absent"):
            changed.append(p)
    return changed


def show(p: Path) -> str:
    try:
        return os.path.relpath(p, Path.cwd().resolve()) if Path.cwd().resolve() in p.parents else str(p)
    except ValueError:
        return str(p)


def build_command(codex_bin: list[str], codex_dir: str, prompt: str) -> list[str]:
    """安全モード固定。フルバイパスは組み立てない。

    --cd は repo の外の新しい一時 dir。workspace-write で書ける場所に呼び出し側の repo を入れない。
    一時 dir は git の外なので --skip-git-repo-check は常に付ける。
    """
    cmd = [
        *codex_bin, "exec",
        "--sandbox", "workspace-write",
        "-c", "sandbox_workspace_write.network_access=true",
        "--cd", codex_dir,
        "--skip-git-repo-check",
    ]
    cmd.append(prompt)
    assert FORBIDDEN not in cmd, "禁止フラグが組み立てに載った"
    return cmd


def stash_existing(outs: list[Path]) -> list[Path]:
    """完了判定3原則(1): 実行前に旧成果物を .stale へ退避する。

    退避しないと生成が失敗しても旧ファイルが残り成功に見える（stale pass-through）。
    退避したファイルは成果物パスとして返さない。
    """
    stashed = []
    for o in outs:
        if o.exists():
            dst = o.with_name(o.name + ".stale")
            if dst.exists():
                dst.unlink()
            o.rename(dst)
            stashed.append(dst)
    return stashed


def main(argv=None) -> int:
    print(SCOPE)
    ap = argparse.ArgumentParser(add_help=True)
    ap.add_argument("--fields", required=True)
    ap.add_argument("--out", nargs="+", required=True)
    ap.add_argument("--anchor", action="append", default=[])
    ap.add_argument("--take-latest", action="store_true")
    ap.add_argument("--take-first", action="store_true")
    ap.add_argument("--workdir", default=".",
                    help="見張る場所（頼まれていない書き込みを調べる repo / dir）。codex は一時 dir で動く")
    ap.add_argument("--skip-git-check", action="store_true",
                    help="互換のために受け付けるだけ（--skip-git-repo-check は常に付く）")
    ap.add_argument("--dry-run", action="store_true")
    a = ap.parse_args(argv)

    try:
        if a.take_latest and a.take_first:
            raise InputError("--take-latest と --take-first は同時に指定できない")
        outs = [Path(p) for p in a.out]
        fields = load_fields(Path(a.fields))
        for anchor in a.anchor:
            if not Path(anchor).is_file():
                raise InputError(f"アンカー画像が無い: {anchor}")
        workdir = Path(a.workdir).resolve()
        # codex は --cd の先が無いと裸の "No such file" で落ちる。窓口が作る（呼び出し側に事前の mkdir を要求しない）。
        workdir.mkdir(parents=True, exist_ok=True)
        codex_bin = resolve_codex_bin()
        prompt = build_prompt(fields, a.anchor)
        cmd = build_command(codex_bin, CODEX_WORKDIR_LABEL, prompt)
    except InputError as e:
        print(f"image_gen: 入力不備 — {e}", file=sys.stderr)
        return 2

    outdir = outs[0].parent
    outdir.mkdir(parents=True, exist_ok=True)
    # 記録は出力ごとに 1 組（先頭の出力名を使う）。固定名だと同じ dir への 2 回目の生成が 1 回目を上書きする。
    stem = outs[0].stem
    prompt_path = outdir / f"{stem}.prompt.txt"
    prompt_path.write_text(prompt)
    log_path = outdir / f"{stem}.run.log"

    if a.dry_run:
        print(f"prompt: {prompt_path}")
        print("command: " + " ".join(shlex.quote(c) for c in cmd[:-1]) + " <prompt>")
        print(f"outputs({len(outs)}): " + ", ".join(str(o) for o in outs))
        return 0

    stashed = stash_existing(outs)
    if stashed:
        print(f"stashed: {len(stashed)} 件を .stale へ退避した（成果物としては返さない）")

    # 頼まれていない書き込みの検出: 実行の前後で見張る場所を比べる。
    git_roots, plain_roots = watch_roots([Path.cwd().resolve(), workdir, outdir.resolve()])
    allowed = {p.resolve() for o in outs for p in (o, o.with_name(o.name + ".stale"))}
    allowed |= {prompt_path.resolve(), log_path.resolve()}
    before, notes = snapshot(git_roots, plain_roots)

    codex_dir = Path(tempfile.mkdtemp(prefix="image-gen-"))
    try:
        for src, name in zip(a.anchor, anchor_names(a.anchor)):
            (codex_dir / name).parent.mkdir(parents=True, exist_ok=True)
            shutil.copy(src, codex_dir / name)
        run_cmd = [str(codex_dir) if c == CODEX_WORKDIR_LABEL else c for c in cmd]
        # < /dev/null は必須。stdin を閉じないと codex がハングする。
        with open(log_path, "w") as lf, open(os.devnull) as devnull:
            proc = subprocess.run(run_cmd, stdout=lf, stderr=subprocess.STDOUT, stdin=devnull,
                                  cwd=codex_dir)
    finally:
        shutil.rmtree(codex_dir, ignore_errors=True)
    print(f"codex: exit={proc.returncode} (log: {log_path})")

    after, more = snapshot(git_roots, plain_roots)
    for n in dict.fromkeys(notes + more):
        print(f"note: 頼まれていない書き込みの検出 — {n}", file=sys.stderr)
    strays = stray_writes(before, after, allowed, codex_image_dirs())
    images = [p for p in strays if p.suffix.lower() in IMAGE_EXTS]
    others = [p for p in strays if p not in images]
    for p in others:
        # 並行する他の作業かもしれないので止めない。名前は必ず出す。
        print(f"警告: 実行中に変わったファイル（画像以外。並行する作業かもしれない）: {show(p)}",
              file=sys.stderr)
    if images:
        for p in images:
            state = "増えた・変わった" if p.exists() else "消えた"
            print(f"image_gen: 頼まれていない画像が{state}: {show(p)}", file=sys.stderr)
        print("image_gen: --out 以外の画像の書き込みを見つけた。消していない — 残すか消すかは"
              "呼び出し側が決める。成果物は使ってはいけない", file=sys.stderr)
        return 1
    if proc.returncode != 0:
        print("image_gen: codex が失敗した。成果物は使ってはいけない", file=sys.stderr)
        return 1

    collect = Path(__file__).resolve().parent / "collect_codex_images.py"
    take = ["--take-latest"] if a.take_latest else (["--take-first"] if a.take_first else [])
    r = subprocess.run(
        ["python3", str(collect), *take, str(log_path), *[str(o) for o in outs]],
        capture_output=True, text=True,
    )
    sys.stdout.write(r.stdout)
    sys.stderr.write(r.stderr)
    if r.returncode != 0:
        # 完了判定3原則(2): 不足は救済しない。埋めると「成功に見えて中身が違う」になる。
        print("image_gen: 回収に失敗した（枚数不足は埋めない）。成果物は使ってはいけない",
              file=sys.stderr)
        return 1

    missing = [o for o in outs if not o.exists()]
    if missing:
        print(f"image_gen: 回収は成功を返したが出力が無い: {missing}", file=sys.stderr)
        return 1
    print("artifacts:")
    for o in outs:
        print(f"  - {o}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

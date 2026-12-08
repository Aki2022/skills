"""image_gen.py — 完結した窓口。陽性対照を先に書き、実装前に赤を見る。

codex は呼ばない。IMAGE_GEN_CODEX_BIN でダミーに差し替えて、窓口のロジックだけを検証する。
"""
from __future__ import annotations

import json
import os
import subprocess
import textwrap
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

SCRIPTS = Path(__file__).resolve().parents[1]
IMAGE_GEN = SCRIPTS / "image_gen.py"

FIELDS = {
    "Use case": "infographic-diagram",
    "Asset type": "illustration (1:1)",
    "Style references": "",
    "Style": "flat, no gradients",
    "House structure": "single subject centered",
    "Composition": "one object, generous margin",
    "Content": "a paper airplane",
    "Color palette": "#0F62FE (blue), #F4F4F4 (light grey)",
    "Constraints": "no text",
    "Avoid": "photorealism, drop shadows",
}

# 生成枚数を環境変数で決めるダミー codex。session dir を作り png を置き、
# ログに `session id: <uuid>` を出す（本物と同じ形）。
DUMMY_CODEX = textwrap.dedent(
    """\
    #!/usr/bin/env python3
    import os, sys, pathlib, uuid
    n = int(os.environ.get("DUMMY_N_IMAGES", "0"))
    fail = os.environ.get("DUMMY_FAIL", "0") == "1"
    if os.environ.get("DUMMY_STRICT_CD") == "1":  # 本物の codex と同じく、--cd の先が無ければ即終了する
        cd = sys.argv[sys.argv.index("--cd") + 1]
        if not os.path.isdir(cd):
            print(f"No such file or directory: {cd}")
            sys.exit(1)
    if "--cd" in sys.argv:  # 本物の codex と同じく --cd の先へ移ってから動く
        os.chdir(sys.argv[sys.argv.index("--cd") + 1])
    if os.environ.get("DUMMY_ARGV_FILE"):  # 起動のされ方を記録する（--cd と作業 dir の検査用）
        pathlib.Path(os.environ["DUMMY_ARGV_FILE"]).write_text(
            chr(10).join([os.getcwd(), *sys.argv[1:-1]]))
    # 頼まれていない書き込みの再現（2026-12-08 の LP 試行で実際に起きた）。
    # 絶対パス: サンドボックスを越えて書けたとみなす。相対パス: 作業 dir（--cd）へ書く。
    for p in filter(None, os.environ.get("DUMMY_STRAY", "").split(os.pathsep)):
        q = pathlib.Path(p)
        q.parent.mkdir(parents=True, exist_ok=True)
        q.write_bytes(b"STRAY")
    if os.environ.get("DUMMY_CHECK_ANCHORS") == "1":  # プロンプトのアンカーが作業 dir から読めるか
        prompt = sys.argv[-1]
        listing = prompt.split("edit-mode: ", 1)[1].split(". Match", 1)[0]
        for a in listing.split(", "):
            a = a.split(" (from ", 1)[0]
            if not os.path.isfile(a):
                print(f"anchor not readable from cwd: {a}")
                sys.exit(1)
    sid = os.environ.get("DUMMY_SID") or str(uuid.uuid4())
    home = pathlib.Path(os.environ["DUMMY_CODEX_HOME"])
    d = home / "generated_images" / sid
    d.mkdir(parents=True, exist_ok=True)
    for i in range(n):
        (d / f"ig_{i:03d}.png").write_bytes(b"\\x89PNG" + bytes([i]))
    print(f"session id: {sid}")
    print("done")
    sys.exit(1 if fail else 0)
    """
)


class ImageGenTest(unittest.TestCase):
    def _setup(self, tmp: Path, n_images: int, fail: bool = False):
        """ダミー codex と fields.json を用意し、環境変数を返す。"""
        dummy = tmp / "dummy_codex.py"
        dummy.write_text(DUMMY_CODEX)
        fields = tmp / "fields.json"
        fields.write_text(json.dumps(FIELDS, ensure_ascii=False))
        env = dict(
            os.environ,
            IMAGE_GEN_CODEX_BIN=f"python3 {dummy}",
            DUMMY_N_IMAGES=str(n_images),
            DUMMY_FAIL="1" if fail else "0",
            DUMMY_CODEX_HOME=str(tmp / "codexhome"),
            CODEX_HOME=str(tmp / "codexhome"),
        )
        return fields, env

    # 窓口は必ず1行目に scope 行を出す。これを検査に使うことで、
    # 「スクリプトが無いので python3 が rc=2 を返し、rc!=0 を見るテストが勝手に通る」
    # という空振りを塞ぐ（実装前にこの形で3件が緑になったのを実測して直した）。
    MARKER = "scope: image_gen"

    def _run(self, args, env, cwd=None, expect_ran=True):
        r = subprocess.run(
            ["python3", str(IMAGE_GEN), *args],
            capture_output=True, text=True, env=env, cwd=cwd,
        )
        out = r.stdout + r.stderr
        if expect_ran:
            assert self.MARKER in out, (
                f"窓口が動いた証拠（{self.MARKER!r}）が出力に無い。"
                f"スクリプト不在・起動失敗を『不合格』と読み違えないための検査。\n{out}"
            )
        return r.returncode, out

    def test_script_exists(self):
        """空振り防止: 被検査物が実在することを独立に確かめる。"""
        self.assertTrue(IMAGE_GEN.is_file(), f"{IMAGE_GEN} が無い")

    # --- AC(1): 出力名3件・生成2枚 → exit≠0 かつ3件目が作られない ---
    def test_shortfall_stops_and_does_not_fabricate(self):
        with TemporaryDirectory() as t:
            tmp = Path(t)
            fields, env = self._setup(tmp, n_images=2)
            outs = [str(tmp / "out" / f"a{i}.png") for i in range(3)]
            rc, log = self._run(["--fields", str(fields), "--out", *outs,
                                 "--workdir", str(tmp), "--skip-git-check"], env)
            self.assertNotEqual(rc, 0, log)
            self.assertFalse(Path(outs[2]).exists(), "3件目を作ってはいけない")
            # 埋めないので、そもそも1件も成果物として置かない
            self.assertFalse(Path(outs[0]).exists(), "枚数不足なら部分成果物も置かない")

    # --- AC(2): .stale 退避後に回収失敗 → 旧ファイルが成果物パスとして返らない ---
    def test_stale_not_returned_as_artifact(self):
        with TemporaryDirectory() as t:
            tmp = Path(t)
            fields, env = self._setup(tmp, n_images=0, fail=True)
            out = tmp / "out" / "a0.png"
            out.parent.mkdir(parents=True)
            out.write_bytes(b"OLD-ARTIFACT")
            rc, log = self._run(["--fields", str(fields), "--out", str(out),
                                 "--workdir", str(tmp), "--skip-git-check"], env)
            self.assertNotEqual(rc, 0, log)
            self.assertTrue((tmp / "out" / "a0.png.stale").exists(), ".stale へ退避すること")
            self.assertFalse(out.exists(), "旧ファイルを成果物パスに残してはいけない")
            self.assertNotIn(str(out), log.splitlines(), "旧ファイルを成果物として報告してはいけない")

    # --- AC(3): 禁止フラグが組み立てられたコマンドに現れない ---
    def test_bypass_flag_never_in_assembled_command(self):
        BAD = "--dangerously-bypass-approvals-and-sandbox"
        with TemporaryDirectory() as t:
            tmp = Path(t)
            fields, env = self._setup(tmp, n_images=1)
            out = str(tmp / "out" / "a0.png")
            rc, log = self._run(["--fields", str(fields), "--out", out,
                                 "--workdir", str(tmp), "--skip-git-check", "--dry-run"], env)
            self.assertEqual(rc, 0, log)
            self.assertNotIn(BAD, log, "dry-run が出すコマンドに禁止フラグが現れてはいけない")
            self.assertIn("--sandbox workspace-write", log)
            self.assertIn("sandbox_workspace_write.network_access=true", log)

    def test_bypass_flag_smuggled_through_field_value_is_rejected(self):
        """陽性対照: フィールド値に紛れ込ませても組み立てに載らない（exit 2 で拒否する）。"""
        BAD = "--dangerously-bypass-approvals-and-sandbox"
        with TemporaryDirectory() as t:
            tmp = Path(t)
            _, env = self._setup(tmp, n_images=1)
            f = dict(FIELDS, Content=f"a paper airplane {BAD}")
            fields = tmp / "smuggled.json"   # _setup が書く fields.json と別名にする
            fields.write_text(json.dumps(f, ensure_ascii=False))
            out = str(tmp / "out" / "a0.png")
            rc, log = self._run(["--fields", str(fields), "--out", out,
                                 "--workdir", str(tmp), "--skip-git-check", "--dry-run"], env)
            self.assertEqual(rc, 2, log)
            # 拒否理由の文はフラグ名を引用してよい（それが説明）。見たいのは
            # 「コマンドが1つも組み立てられていない」こと。
            self.assertNotIn("command:", log, "拒否したのにコマンドを組み立ててはいけない")
            self.assertIn("禁止フラグ", log)

    # --- 正常系と入力不備 ---
    def test_happy_path_returns_artifacts_and_leaves_prompt_and_log(self):
        with TemporaryDirectory() as t:
            tmp = Path(t)
            fields, env = self._setup(tmp, n_images=2)
            outs = [str(tmp / "out" / f"a{i}.png") for i in range(2)]
            rc, log = self._run(["--fields", str(fields), "--out", *outs,
                                 "--workdir", str(tmp), "--skip-git-check"], env)
            self.assertEqual(rc, 0, log)
            for o in outs:
                self.assertTrue(Path(o).exists(), f"{o} が無い")
            self.assertTrue((tmp / "out" / "a0.prompt.txt").exists(), "出力ごとの a0.prompt.txt を残すこと")
            self.assertTrue((tmp / "out" / "a0.run.log").exists(), "出力ごとの a0.run.log を残すこと")

    def test_prompt_has_ten_fields_in_fixed_order(self):
        with TemporaryDirectory() as t:
            tmp = Path(t)
            fields, env = self._setup(tmp, n_images=1)
            out = str(tmp / "out" / "a0.png")
            self._run(["--fields", str(fields), "--out", out,
                       "--workdir", str(tmp), "--skip-git-check", "--dry-run"], env)
            prompt = (tmp / "out" / "a0.prompt.txt").read_text()
            labels = ["Use case", "Asset type", "Style references", "Style", "House structure",
                      "Composition", "Content", "Color palette", "Constraints", "Avoid"]
            positions = [prompt.index(f"{l}:") for l in labels]
            self.assertEqual(positions, sorted(positions), "10フィールドの順序が固定されていない")

    def test_missing_field_key_is_exit2(self):
        with TemporaryDirectory() as t:
            tmp = Path(t)
            _, env = self._setup(tmp, n_images=1)
            f = dict(FIELDS); del f["Avoid"]
            fields = tmp / "incomplete.json"  # _setup が書く fields.json と別名にする
            fields.write_text(json.dumps(f, ensure_ascii=False))
            rc, log = self._run(["--fields", str(fields), "--out", str(tmp / "out" / "a.png"),
                                 "--workdir", str(tmp), "--skip-git-check"], env)
            self.assertEqual(rc, 2, log)
            self.assertIn("Avoid", log)

    def test_skip_git_repo_check_is_added_automatically_outside_repo(self):
        """窓口が呼び出し側の規律に依存しないこと: --skip-git-check を渡さなくても、
        workdir が git リポジトリ外なら --skip-git-repo-check が自動で載る。"""
        with TemporaryDirectory() as t:
            tmp = Path(t)
            fields, env = self._setup(tmp, n_images=1)
            out = str(tmp / "out" / "a0.png")
            rc, log = self._run(["--fields", str(fields), "--out", out,
                                 "--workdir", str(tmp), "--dry-run"], env)
            self.assertEqual(rc, 0, log)
            self.assertIn("--skip-git-repo-check", log)

    def test_skip_git_repo_check_present_even_inside_repo(self):
        """codex は毎回 git の外の新しい一時 dir で動くので、repo の中から呼んでも
        --skip-git-repo-check が載る（載らないと「Not inside a trusted directory」で即終了する）。"""
        with TemporaryDirectory() as t:
            tmp = Path(t)
            subprocess.run(["git", "init", "-q", str(tmp)], check=True)
            fields, env = self._setup(tmp, n_images=1)
            out = str(tmp / "out" / "a0.png")
            rc, log = self._run(["--fields", str(fields), "--out", out,
                                 "--workdir", str(tmp), "--dry-run"], env)
            self.assertEqual(rc, 0, log)
            self.assertIn("--skip-git-repo-check", log)

    def test_no_out_is_exit2(self):
        with TemporaryDirectory() as t:
            tmp = Path(t)
            fields, env = self._setup(tmp, n_images=1)
            rc, log = self._run(["--fields", str(fields), "--out",
                                 "--workdir", str(tmp)], env)
            self.assertEqual(rc, 2, log)

    # --- 作業 dir と記録（初回の実行で見つかった環境の穴） ---
    def test_workdir_that_does_not_exist_is_created(self):
        """--workdir を窓口が作る。作らないと codex が裸の "No such file" で落ち、原因が分からない。"""
        with TemporaryDirectory() as t:
            tmp = Path(t)
            fields, env = self._setup(tmp, n_images=1)
            env["DUMMY_STRICT_CD"] = "1"
            work = tmp / "not" / "yet" / "there"
            out = str(tmp / "out" / "a0.png")
            rc, log = self._run(["--fields", str(fields), "--out", out, "--workdir", str(work)], env)
            self.assertEqual(rc, 0, log)
            self.assertTrue(work.is_dir(), "workdir が作られていない")
            self.assertTrue(Path(out).exists())

    def test_workdir_missing_is_red_when_the_dummy_is_strict_and_dir_is_not_made(self):
        """陽性対照: 厳格なダミーは、dir が無ければ本当に落ちる（上のテストが空振りでないことの証拠）。"""
        with TemporaryDirectory() as t:
            tmp = Path(t)
            fields, env = self._setup(tmp, n_images=1)
            env["DUMMY_STRICT_CD"] = "1"
            r = subprocess.run(["python3", str(tmp / "dummy_codex.py"), "exec", "--cd", str(tmp / "nope")],
                               capture_output=True, text=True, env=env)
            self.assertEqual(r.returncode, 1)

    def test_second_generation_in_the_same_dir_keeps_the_first_prompt_and_log(self):
        """同じ出力 dir に 2 回続けて作っても、1 回目の組み立て済みプロンプトと実行ログが消えない（出力ごとに 1 組）。"""
        with TemporaryDirectory() as t:
            tmp = Path(t)
            fields, env = self._setup(tmp, n_images=1)
            first = str(tmp / "out" / "hero.png")
            rc, log = self._run(["--fields", str(fields), "--out", first, "--workdir", str(tmp), "--skip-git-check"], env)
            self.assertEqual(rc, 0, log)
            second_fields = dict(FIELDS, Content="a second, different asset")
            f2 = tmp / "fields2.json"
            f2.write_text(json.dumps(second_fields, ensure_ascii=False))
            env2 = dict(env, DUMMY_SID="second-session")
            second = str(tmp / "out" / "how.png")
            rc, log = self._run(["--fields", str(f2), "--out", second, "--workdir", str(tmp), "--skip-git-check"], env2)
            self.assertEqual(rc, 0, log)
            self.assertIn("a paper airplane", (tmp / "out" / "hero.prompt.txt").read_text())
            self.assertIn("a second, different asset", (tmp / "out" / "how.prompt.txt").read_text())
            self.assertTrue((tmp / "out" / "hero.run.log").exists() and (tmp / "out" / "how.run.log").exists())
            self.assertIn("second-session", (tmp / "out" / "how.run.log").read_text())
            self.assertNotIn("second-session", (tmp / "out" / "hero.run.log").read_text())


def _git(repo: Path, *args: str) -> None:
    subprocess.run(["git", "-C", str(repo), *args], check=True, capture_output=True)


def _make_repo(root: Path) -> Path:
    """呼び出し側の repo を模す。本番フォルダに追跡済みの画像が 1 枚ある。"""
    repo = root / "repo"
    images = repo / "apps" / "landing-page" / "images"
    images.mkdir(parents=True)
    (images / "application-review.png").write_bytes(b"ORIGINAL")
    _git(repo, "init", "-q")
    _git(repo, "-c", "user.name=t", "-c", "user.email=t", "add", ".")
    _git(repo, "-c", "user.name=t", "-c", "user.email=t", "commit", "-qm", "init")
    return repo


class StrayWriteTest(unittest.TestCase):
    """頼まれていない書き込み（2026-12-08 の LP 試行）: codex が --out 以外の画像を
    呼び出し側 repo の本番フォルダへ書き、窓口は --out だけを回収したので誰も気づかなかった。

    防ぐ: codex は毎回 repo の外の新しい一時 dir で動かす（workspace-write の書ける場所に repo が入らない）。
    気づく: 実行の前後で repo を比べ、--out と窓口自身の記録以外の画像が増えた・変わったら exit 1。
    消さずに名前を出す（消すかどうかは呼び出し側が決める）。
    """

    MARKER = ImageGenTest.MARKER
    _setup = ImageGenTest._setup
    _run = ImageGenTest._run

    def _run_in_repo(self, tmp: Path, repo: Path, env, extra=()):
        fields = tmp / "fields.json"
        out = repo / "out" / "a0.png"
        return self._run(["--fields", str(fields), "--out", str(out), "--workdir", ".", *extra],
                         env, cwd=repo), out

    def test_codex_runs_in_a_fresh_temp_dir_outside_the_repo(self):
        """防ぐ: codex の --cd と実際の作業 dir が repo の外にあり、終わったら片付いている。"""
        with TemporaryDirectory() as t:
            tmp = Path(t)
            repo = _make_repo(tmp)
            _, env = self._setup(tmp, n_images=1)
            env["DUMMY_ARGV_FILE"] = str(tmp / "argv.txt")
            (rc, log), out = self._run_in_repo(tmp, repo, env)
            self.assertEqual(rc, 0, log)
            lines = (tmp / "argv.txt").read_text().splitlines()
            cwd, args = Path(lines[0]).resolve(), lines[1:]
            cd = Path(args[args.index("--cd") + 1]).resolve()
            self.assertEqual(cwd, cd)
            for p in (repo.resolve(), out.parent.resolve()):
                self.assertFalse(cd == p or p in cd.parents, f"--cd {cd} が {p} の中にある")
            self.assertIn("--skip-git-repo-check", args)
            self.assertFalse(cd.exists(), "一時 dir を残してはいけない")

    def test_relative_stray_write_does_not_land_in_the_repo(self):
        """防ぐ: codex が作業 dir に相対パスで書いても、repo には落ちない。"""
        with TemporaryDirectory() as t:
            tmp = Path(t)
            repo = _make_repo(tmp)
            _, env = self._setup(tmp, n_images=1)
            env["DUMMY_STRAY"] = "apps/landing-page/images/hero-program-office.webp"
            (rc, log), out = self._run_in_repo(tmp, repo, env)
            self.assertEqual(rc, 0, log)
            self.assertFalse((repo / "apps/landing-page/images/hero-program-office.webp").exists(),
                             "codex の書き込みが repo の本番フォルダに落ちた")
            self.assertTrue(out.exists())

    def test_stray_image_writes_in_repo_fail_loudly_and_are_kept(self):
        """気づく: サンドボックスを越えて repo に画像が増えた・変わったら exit 1、各ファイル名を出し、消さない。"""
        with TemporaryDirectory() as t:
            tmp = Path(t)
            repo = _make_repo(tmp)
            _, env = self._setup(tmp, n_images=1)
            new = repo / "apps/landing-page/images/hero-program-office.webp"
            changed = repo / "apps/landing-page/images/application-review.png"
            env["DUMMY_STRAY"] = os.pathsep.join([str(new), str(changed)])
            (rc, log), out = self._run_in_repo(tmp, repo, env)
            self.assertEqual(rc, 1, log)
            self.assertIn("apps/landing-page/images/hero-program-office.webp", log)
            self.assertIn("apps/landing-page/images/application-review.png", log)
            self.assertTrue(new.exists(), "頼まれていない書き込みを勝手に消してはいけない")
            self.assertEqual(changed.read_bytes(), b"STRAY", "勝手に戻してはいけない")
            self.assertNotIn("artifacts:", log, "失敗なのに成果物を報告してはいけない")

    def test_already_dirty_files_are_not_flagged(self):
        """陰性対照: 実行前から変わっていた画像・未追跡の画像、--out と記録は数えない。"""
        with TemporaryDirectory() as t:
            tmp = Path(t)
            repo = _make_repo(tmp)
            (repo / "apps/landing-page/images/application-review.png").write_bytes(b"EDITED-BEFORE")
            (repo / "draft.webp").write_bytes(b"UNTRACKED-BEFORE")
            _, env = self._setup(tmp, n_images=1)
            (rc, log), out = self._run_in_repo(tmp, repo, env)
            self.assertEqual(rc, 0, log)
            self.assertIn("artifacts:", log)

    def test_stray_non_image_write_is_a_warning_not_a_failure(self):
        """並行して repo を触る他の作業を誤って止めないため、画像以外は警告だけ（名前は出す）。"""
        with TemporaryDirectory() as t:
            tmp = Path(t)
            repo = _make_repo(tmp)
            _, env = self._setup(tmp, n_images=1)
            env["DUMMY_STRAY"] = str(repo / "notes" / "todo.txt")
            (rc, log), out = self._run_in_repo(tmp, repo, env)
            self.assertEqual(rc, 0, log)
            self.assertIn("notes/todo.txt", log)
            self.assertIn("警告", log)

    def test_stray_image_write_outside_git_is_also_detected(self):
        """気づく: --workdir が git の外でも、その下に増えた画像で exit 1。"""
        with TemporaryDirectory() as t:
            tmp = Path(t)
            work = tmp / "site"
            work.mkdir()
            _, env = self._setup(tmp, n_images=1)
            stray = work / "images" / "hero.webp"
            env["DUMMY_STRAY"] = str(stray)
            rc, log = self._run(["--fields", str(tmp / "fields.json"), "--out", str(work / "out" / "a0.png"),
                                 "--workdir", str(work)], env, cwd=work)
            self.assertEqual(rc, 1, log)
            self.assertIn("images/hero.webp", log)
            self.assertTrue(stray.exists())

    def test_relative_anchor_is_readable_from_the_codex_work_dir(self):
        """codex を一時 dir で動かしても、repo 相対で渡したアンカーを読める。プロンプトにローカルの絶対パスを書かない。"""
        with TemporaryDirectory() as t:
            tmp = Path(t)
            repo = _make_repo(tmp)
            _, env = self._setup(tmp, n_images=2)
            env["DUMMY_CHECK_ANCHORS"] = "1"
            anchor = "apps/landing-page/images/application-review.png"
            (rc, log), out = self._run_in_repo(tmp, repo, env, extra=("--anchor", anchor, "--take-latest"))
            self.assertEqual(rc, 0, log)
            prompt = (repo / "out" / "a0.prompt.txt").read_text()
            self.assertNotIn(str(tmp), prompt, "プロンプトにローカルの絶対パスを書いてはいけない")
            self.assertNotIn(str(tmp.resolve()), prompt)


if __name__ == "__main__":
    unittest.main()

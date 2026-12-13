"""resolve_gcloud が mise のシムを避けて、実体の gcloud を返すことを固定する。

2026-12-13 に分かった不具合: PATH 先頭の `gcloud` が mise のシム（`.../mise/shims/gcloud`）のとき、
re-auth.sh はそれを gcloud として使っていた。シムは実行のたびにカレントの `.mise.toml` の
[env] を読み直すので、スクリプトが `env -u GOOGLE_APPLICATION_CREDENTIALS` で消した変数が
yorisoi_kaigo など repo の中では復活した。その結果、ADC 用ログインに「GOOGLE_APPLICATION_CREDENTIALS が
設定されている。続けますか」という確認が出て、`mise run` のタスク（TTY なし）では答えられず失敗した。
これは mise の設定（SSOT）が間違っているのではなく、スクリプトがシム経由で実行していたのが原因。次を固定する:
  1. PATH にシムと実体が両方あれば、実体を返す（シムが先頭でも）
  2. シムが無ければ、PATH の gcloud をそのまま返す
  3. シムしか無いときは、`mise which gcloud` が指す実体を返す
  4. シムしか無く、実体も見つからなければ失敗する（シムを黙って使わない）
  5. re-auth.sh は、シムが先頭にあっても、シムを一度も呼ばない
"""
import os
import stat
import subprocess
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

SKILL = Path(__file__).resolve().parents[2]
LIB = SKILL / "resolve_gcloud.sh"
RE_AUTH = SKILL / "re-auth.sh"

SHIM = """#!/bin/sh
# mise のシムの代役。呼ばれたら目印を残す（本物のシムは .mise.toml の [env] を再注入する）
echo called >> "$SHIM_MARK"
exit 99
"""
REAL = """#!/bin/sh
echo "$*" >> "$REAL_LOG"
case "$*" in
  "auth print-access-token"|"auth application-default print-access-token") exit 0 ;;
  "config get-value auth/impersonate_service_account") exit 0 ;;
esac
exit 0
"""


def _exe(path: Path, body: str) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(body)
    path.chmod(path.stat().st_mode | stat.S_IEXEC)
    return path


class ResolveGcloudTest(unittest.TestCase):
    def setUp(self):
        self._tmp = TemporaryDirectory()
        self.root = Path(self._tmp.name)
        self.home = self.root / "home"
        self.home.mkdir()
        self.shim = _exe(self.home / ".local/share/mise/shims/gcloud", SHIM)
        self.real = _exe(self.root / "real/bin/gcloud", REAL)
        self.mark = self.root / "shim.mark"
        self.real_log = self.root / "real.log"

    def tearDown(self):
        self._tmp.cleanup()

    def _env(self, path_dirs):
        return dict(os.environ, HOME=str(self.home), SHIM_MARK=str(self.mark),
                    REAL_LOG=str(self.real_log), GCLOUD_SDK_FALLBACKS="",
                    PATH=":".join([*map(str, path_dirs), "/usr/bin", "/bin"]))

    def _resolve(self, path_dirs):
        return subprocess.run(
            ["bash", "-c", f'source "{LIB}" && resolve_gcloud'],
            env=self._env(path_dirs), capture_output=True, text=True, timeout=30)

    # 1
    def test_prefers_real_gcloud_over_mise_shim_even_when_shim_is_first(self):
        r = self._resolve([self.shim.parent, self.real.parent])
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(r.stdout.strip(), str(self.real))

    # 2
    def test_returns_path_gcloud_when_no_shim(self):
        r = self._resolve([self.real.parent])
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(r.stdout.strip(), str(self.real))

    # 3
    def test_shim_only_resolves_through_mise_which(self):
        fake_bin = self.root / "fakebin"
        _exe(fake_bin / "mise", f'#!/bin/sh\n[ "$1 $2" = "which gcloud" ] && echo "{self.real}"\n')
        r = self._resolve([self.shim.parent, fake_bin])
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(r.stdout.strip(), str(self.real))

    # 4
    def test_shim_only_without_real_fails_instead_of_using_the_shim(self):
        r = self._resolve([self.shim.parent])
        self.assertNotEqual(r.returncode, 0)
        self.assertNotIn(str(self.shim), r.stdout)
        self.assertFalse(self.mark.exists(), "シムを呼んでしまった")

    # 5
    def test_re_auth_never_invokes_the_shim(self):
        cfg = self.home / ".config/gcloud"
        cfg.mkdir(parents=True)
        (cfg / "application_default_credentials.json").write_text(
            '{"type":"authorized_user","refresh_token":"x","client_id":"x","client_secret":"y"}')
        code = self.root / "code"
        code.mkdir()
        env = self._env([self.shim.parent, self.real.parent])
        env.update(CODE_DIR=str(code), CLOUDSDK_CONFIG=str(cfg))
        r = subprocess.run(["bash", str(RE_AUTH), "--gcp"], env=env,
                           capture_output=True, text=True, timeout=60)
        self.assertFalse(self.mark.exists(), "re-auth.sh がシムを呼んだ:\n" + r.stdout + r.stderr)
        self.assertTrue(self.real_log.exists(), "実体の gcloud が一度も呼ばれていない:\n" + r.stdout + r.stderr)


if __name__ == "__main__":
    unittest.main()

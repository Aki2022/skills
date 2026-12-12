"""re-auth.sh のログインの要否と、どの gcloud 設定にログインするかを固定する。

2026-12-12 に分かった不具合: re-auth.sh は使い捨ての gcloud 設定（一時 CLOUDSDK_CONFIG）に
ログインして ADC だけを取り出し、設定ごと消していた。ふだんの gcloud コマンドが使うログインは
古いまま残り、`Reauthentication failed` が直らない。また、ログインがまだ使えるときも毎回
ブラウザを開いていた。次を固定する:
  1. CLI と ADC のどちらもまだ使えるときは、ログインせずに per-repo ADC だけ作り直す
  2. どちらかが切れていれば、ふだんの gcloud 設定に `auth login --update-adc` を 1 回行う
  3. `--force` はまだ使えるときもログインする
  4. ふだんの設定に SA のなりすましが永続設定されているときは、ふだんの設定へ `auth login`
     （CLI 用）と、一時設定へ `auth login --update-adc`（素のユーザーの ADC 用）を分けて行う
"""
import json
import os
import stat
import subprocess
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

SCRIPT = Path(__file__).resolve().parents[2] / "re-auth.sh"
SA = "test-sa-a"  # 形式は検査しないので、メールアドレスの形にしない（vibe-guard の local-info 検査に掛かる）

# 偽の gcloud。呼ばれた設定と引数を記録し、ログインの状態を目印ファイルで持つ。
FAKE_GCLOUD = r"""#!/bin/sh
cfg="${CLOUDSDK_CONFIG}"
echo "${cfg}|$*" >> "$FAKE_LOG"
case "$*" in
  "config get-value auth/impersonate_service_account")
    [ "$cfg" = "$REAL_CFG" ] && printf '%s\n' "$FAKE_IMP_PROP"; exit 0 ;;
  "auth print-access-token")
    [ -f "$cfg/cli_ok" ] && exit 0; exit 1 ;;
  "auth application-default print-access-token")
    [ -n "$GOOGLE_APPLICATION_CREDENTIALS" ] && exit 0
    [ -f "$cfg/adc_ok" ] && exit 0; exit 1 ;;
  "auth login"*)
    mkdir -p "$cfg"; touch "$cfg/cli_ok"
    case "$*" in *--update-adc*)
      touch "$cfg/adc_ok"
      if [ "$cfg" = "$REAL_CFG" ] && [ -n "$FAKE_IMP_PROP" ]; then
        printf '{"type":"impersonated_service_account","source_credentials":{"type":"authorized_user","refresh_token":"fresh","client_id":"x","client_secret":"y"}}' > "$cfg/application_default_credentials.json"
      else
        printf '{"type":"authorized_user","refresh_token":"fresh","client_id":"x","client_secret":"y"}' > "$cfg/application_default_credentials.json"
      fi ;;
    esac
    exit 0 ;;
esac
exit 0
"""


class ReAuthTest(unittest.TestCase):
    def setUp(self):
        self._tmp = TemporaryDirectory()
        self.root = Path(self._tmp.name)
        self.home = self.root / "home"
        self.code = self.root / "code"
        self.cfg = self.home / ".config" / "gcloud"
        self.bin = self.root / "bin"
        for d in (self.code, self.cfg, self.bin):
            d.mkdir(parents=True)
        fake = self.bin / "gcloud"
        fake.write_text(FAKE_GCLOUD)
        fake.chmod(fake.stat().st_mode | stat.S_IEXEC)
        self.log = self.root / "gcloud.log"
        (self.code / "r").mkdir()
        (self.code / "r" / ".mise.toml").write_text(
            f'[env]\nCLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT = "{SA}"\n'
            'GOOGLE_APPLICATION_CREDENTIALS = "{{env.HOME}}/.config/gcloud/r_adc.json"\n')
        # 前回のログインで作られたグローバル ADC
        (self.cfg / "application_default_credentials.json").write_text(json.dumps({
            "type": "authorized_user", "refresh_token": "old", "client_id": "x", "client_secret": "y"}))

    def tearDown(self):
        self._tmp.cleanup()

    def _run(self, *args, cli_ok=True, adc_ok=True, imp_prop=""):
        for name, ok in (("cli_ok", cli_ok), ("adc_ok", adc_ok)):
            if ok:
                (self.cfg / name).touch()
        env = dict(os.environ, HOME=str(self.home), CODE_DIR=str(self.code),
                   CLOUDSDK_CONFIG=str(self.cfg), REAL_CFG=str(self.cfg),
                   FAKE_LOG=str(self.log), FAKE_IMP_PROP=imp_prop,
                   PATH=f"{self.bin}:/usr/bin:/bin")
        for k in ("GOOGLE_APPLICATION_CREDENTIALS", "CLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT",
                  "SOURCE_ADC_PATH"):
            env.pop(k, None)
        r = subprocess.run(["bash", str(SCRIPT), *args], env=env,
                           capture_output=True, text=True, timeout=60)
        self.calls = self.log.read_text().splitlines() if self.log.exists() else []
        return r

    def _logins(self):
        return [c.split("|", 1) for c in self.calls if c.split("|", 1)[1].startswith("auth login")]

    def _repo_refresh_token(self):
        adc = json.loads((self.cfg / "r_adc.json").read_text())
        self.assertEqual(adc["type"], "impersonated_service_account")
        return adc["source_credentials"]["refresh_token"]

    # 1
    def test_valid_login_skips_browser_and_refreshes_repo_adc(self):
        r = self._run()
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        self.assertEqual(self._logins(), [], r.stdout)
        self.assertEqual(self._repo_refresh_token(), "old")

    # 2
    def test_expired_cli_logs_into_real_config_once(self):
        r = self._run(cli_ok=False)
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        self.assertEqual(self._logins(), [[str(self.cfg), "auth login --update-adc"]], r.stdout)
        self.assertEqual(self._repo_refresh_token(), "fresh")

    def test_expired_adc_also_logs_in(self):
        r = self._run(adc_ok=False)
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        self.assertEqual(len(self._logins()), 1, r.stdout)
        self.assertEqual(self._repo_refresh_token(), "fresh")

    # 3
    def test_force_logs_in_even_when_valid(self):
        r = self._run("--force")
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        self.assertEqual(self._logins(), [[str(self.cfg), "auth login --update-adc"]], r.stdout)

    # 4
    def test_persistent_impersonation_splits_cli_and_adc_logins(self):
        r = self._run(cli_ok=False, imp_prop=SA)
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        logins = self._logins()
        self.assertIn([str(self.cfg), "auth login"], logins, r.stdout)
        adc_logins = [cfg for cfg, args in logins if args == "auth login --update-adc"]
        self.assertEqual(len(adc_logins), 1, r.stdout)
        self.assertNotEqual(adc_logins[0], str(self.cfg), "なりすましの混ざる設定で ADC を作った")
        self.assertEqual(self._repo_refresh_token(), "fresh")
        glob = json.loads((self.cfg / "application_default_credentials.json").read_text())
        self.assertEqual(glob["type"], "authorized_user")


if __name__ == "__main__":
    unittest.main()

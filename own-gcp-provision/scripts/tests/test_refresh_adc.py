"""refresh_adc.sh の走査対象と書き込みを固定する。

2026-11-09 に分かった不具合: 走査が `CODE_DIR/*/.mise.toml`（ドット付き）だけで、
`mise.toml`（ドットなし）の repo は対象に挙がらず、エラーも出ずに古い per-repo ADC が残った。
これは「成功に見えて誤る」型なので、次を固定する:
  1. `.mise.toml` と `mise.toml` の両方を走査する
  2. `--list` は対象を一覧するだけで、ADC も設定ファイルも書かない（gcloud も source ADC も要らない）
  3. 1 つの repo の 2 つのファイルが別々の SA を指すときは、何も書かずに止まる
  4. 書き込み経路: ドットなしのファイルにも GOOGLE_APPLICATION_CREDENTIALS が [env] に入り、
     値はホームを `{{env.HOME}}` で書く（repo に個人のパスを残さない）
  5. どちらかのファイルに GOOGLE_APPLICATION_CREDENTIALS があれば追記しない

2026-12-12 に分かった不具合: 宣言済みの GOOGLE_APPLICATION_CREDENTIALS を無視して
`<repo>_adc.json` に書き、そのファイルで疎通確認して ✅ を出していた。mise が使う ADC は
古いまま残る（seedion の `seedion_stage_adc.json` / `seedion_prod_adc.json`）。また
`.mise.prod.toml` のような環境別ファイルを走査しなかった。次を固定する:
  6. 宣言済みのパスに書き、疎通確認も同じパスで行う（`<repo>_adc.json` は作らない）
  7. 環境別ファイル（`.mise.<env>.toml` / `mise.<env>.toml`）の SA と ADC の組も作る
  8. 同じ ADC のパスに別々の SA が当たるときは、何も書かずに止まる
  9. 展開できないパスの宣言は、何も書かずに止まる

2026-12-17 に分かった不具合: 疎通確認の失敗表示が「IAM 反映待ち or TokenCreator 未付与」の 1 種類だけで、
ユーザー認証の失効（invalid_rapt / invalid_grant）と区別せず、失効のままでも「完了」で終わった
（成功に見えて誤る）。次を固定する:
  10. 失効（RAPT・invalid_grant）は、失効と判定し、やり直しの手順を出して exit 1（「完了」と言わない）
  11. 権限の問題（getAccessToken の拒否）は、これまでどおり警告で終わり、失効とは言わない
  12. 判別できない失敗は、警告で終わり、gcloud のエラーの先頭行を出す
"""
import json
import os
import stat
import subprocess
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

SCRIPT = Path(__file__).resolve().parents[2] / "refresh_adc.sh"

SA_A = "a-sa@proj-a.iam.gserviceaccount.com"
SA_B = "b-sa@proj-b.iam.gserviceaccount.com"


def _write(path: Path, text: str) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text)
    return path


class RefreshAdcTest(unittest.TestCase):
    def setUp(self):
        self._tmp = TemporaryDirectory()
        self.root = Path(self._tmp.name)
        self.home = self.root / "home"
        self.code = self.root / "code"
        self.gcloud_dir = self.home / ".config" / "gcloud"  # 実運用と同じくホーム配下
        self.bin = self.root / "bin"
        for d in (self.home, self.code, self.gcloud_dir, self.bin):
            d.mkdir(parents=True)
        # 偽の gcloud: print-access-token は成功し、それ以外は何もしない
        fake = _write(self.bin / "gcloud", "#!/bin/sh\nexit 0\n")
        fake.chmod(fake.stat().st_mode | stat.S_IEXEC)

    def tearDown(self):
        self._tmp.cleanup()

    def _fake_gcloud_failing(self, mode):
        """疎通確認の print-access-token だけを、指定の失敗にする偽の gcloud。"""
        messages = {
            "rapt": "Reauthentication failed. cannot prompt during non-interactive execution.",
            "grant": 'unable to impersonate: {"error":"invalid_grant","error_subtype":"invalid_rapt"}',
            "perm": "PERMISSION_DENIED: Permission 'iam.serviceAccounts.getAccessToken' denied",
            "other": "something unexpected happened here",
        }
        fake = _write(self.bin / "gcloud",
                      f'#!/bin/sh\necho "ERROR: {messages[mode]}" >&2\nexit 1\n')
        fake.chmod(fake.stat().st_mode | stat.S_IEXEC)

    def _run(self, *args, source_adc=True):
        if source_adc:
            _write(self.gcloud_dir / "application_default_credentials.json", json.dumps({
                "type": "authorized_user", "client_id": "x", "client_secret": "y",
                "refresh_token": "z",
            }))
        env = dict(os.environ, HOME=str(self.home), CODE_DIR=str(self.code),
                   CLOUDSDK_CONFIG=str(self.gcloud_dir),
                   PATH=f"{self.bin}:/usr/bin:/bin")
        env.pop("SOURCE_ADC_PATH", None)
        return subprocess.run(["bash", str(SCRIPT), *args], env=env,
                              capture_output=True, text=True, timeout=60)

    def _snapshot(self):
        return {str(p): p.read_bytes() for p in self.root.rglob("*") if p.is_file()}

    # 1 + 2
    def test_list_includes_dotless_and_dotted_and_writes_nothing(self):
        _write(self.code / "dotted" / ".mise.toml",
               f'[env]\nCLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT = "{SA_A}"\n')
        _write(self.code / "dotless" / "mise.toml",
               f'[tools]\npython = "3.12"\n\n[env]\nCLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT = "{SA_B}"\n')
        _write(self.code / "no_gcp" / "mise.toml", '[env]\nFOO = "1"\n')
        before = self._snapshot()

        r = self._run("--list", source_adc=False)

        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        rows = [ln.split("\t") for ln in r.stdout.splitlines() if "\t" in ln]
        by_repo = {row[0]: row for row in rows}
        self.assertEqual(set(by_repo), {"dotted", "dotless"}, r.stdout)
        self.assertEqual(by_repo["dotted"][1], SA_A)
        self.assertEqual(by_repo["dotless"][1], SA_B)
        self.assertTrue(by_repo["dotless"][2].endswith("/dotless/mise.toml"))
        self.assertEqual(self._snapshot(), before, "--list が何かを書いた")

    # 3
    def test_conflicting_sa_in_both_files_stops_without_writing(self):
        _write(self.code / "both" / ".mise.toml",
               f'[env]\nCLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT = "{SA_A}"\n')
        _write(self.code / "both" / "mise.toml",
               f'[env]\nCLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT = "{SA_B}"\n')
        _write(self.code / "ok" / "mise.toml",
               f'[env]\nCLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT = "{SA_A}"\n')
        self._run("--list", source_adc=True)  # source ADC を置くためだけ
        before = self._snapshot()

        for args in (("--list",), ()):
            r = self._run(*args)
            self.assertNotEqual(r.returncode, 0, f"{args}: {r.stdout}")
            self.assertIn("both", r.stdout + r.stderr)
            self.assertEqual(self._snapshot(), before, f"{args}: 衝突なのに書いた")

    # 4
    def test_full_run_writes_adc_and_inserts_into_dotless_env(self):
        mise = _write(self.code / "dotless" / "mise.toml",
                      '[tools]\npython = "3.12"\n\n[env]\n'
                      f'CLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT = "{SA_B}"\n\n'
                      '[tasks.x]\nrun = "true"\n')

        r = self._run()

        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        adc = json.loads((self.gcloud_dir / "dotless_adc.json").read_text())
        self.assertEqual(adc["type"], "impersonated_service_account")
        self.assertIn(SA_B, adc["service_account_impersonation_url"])
        text = mise.read_text()
        env_block = text.split("[env]", 1)[1].split("[tasks.x]", 1)[0]
        self.assertIn("GOOGLE_APPLICATION_CREDENTIALS", env_block, text)
        self.assertNotIn(str(self.home), text, "個人のホームパスが設定ファイルに入った")
        self.assertIn('"{{env.HOME}}/', text)

    # 5
    def test_existing_gac_in_either_file_is_not_duplicated(self):
        dotted = _write(self.code / "split" / ".mise.toml",
                        f'[env]\nCLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT = "{SA_A}"\n')
        dotless = _write(self.code / "split" / "mise.toml",
                         '[env]\nGOOGLE_APPLICATION_CREDENTIALS = "{{env.HOME}}/x_adc.json"\n')
        before = (dotted.read_text(), dotless.read_text())

        r = self._run()

        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        self.assertEqual((dotted.read_text(), dotless.read_text()), before)
        # 宣言済みのパスに書く（6）。以前は宣言を無視して split_adc.json に書いていた
        self.assertTrue((self.home / "x_adc.json").exists())
        self.assertFalse((self.gcloud_dir / "split_adc.json").exists())


    # 4 の補足: [env] が無いファイルでも、末尾の別の表（[tasks.*]）へ入れない
    def test_insert_without_env_table_does_not_land_in_last_table(self):
        mise = _write(self.root / "mise.toml", '[tasks.x]\nrun = "true"\n')
        env = dict(os.environ, HOME=str(self.home))
        r = subprocess.run(["python3", str(SCRIPT.parent / "scripts" / "mise_insert_adc.py"),
                            str(mise), str(self.gcloud_dir / "r_adc.json")],
                           env=env, capture_output=True, text=True, timeout=30)
        self.assertEqual(r.returncode, 0, r.stderr)
        text = mise.read_text()
        tail = text.split("[tasks.x]", 1)[1]
        self.assertIn("[env]", tail, text)
        self.assertIn("GOOGLE_APPLICATION_CREDENTIALS", tail.split("[env]", 1)[1], text)
        self.assertNotIn("GOOGLE_APPLICATION_CREDENTIALS", tail.split("[env]", 1)[0], text)

    # 6
    def test_declared_adc_path_is_written_and_checked(self):
        _write(self.code / "decl" / ".mise.toml",
               f'[env]\nCLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT = "{SA_A}"\n'
               'GOOGLE_APPLICATION_CREDENTIALS = "{{env.HOME}}/.config/gcloud/decl_stage_adc.json"\n')

        r = self._run()

        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        declared = self.gcloud_dir / "decl_stage_adc.json"
        self.assertIn(SA_A, json.loads(declared.read_text())["service_account_impersonation_url"])
        self.assertFalse((self.gcloud_dir / "decl_adc.json").exists(), "宣言と違うファイルを作った")
        self.assertIn("decl_stage_adc.json", r.stdout)
        listed = self._run("--list", source_adc=False).stdout
        self.assertIn(str(declared), listed)

    # 7
    def test_env_variant_file_gets_its_own_pair(self):
        _write(self.code / "multi" / ".mise.toml",
               f'[env]\nCLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT = "{SA_A}"\n'
               'GOOGLE_APPLICATION_CREDENTIALS = "{{env.HOME}}/.config/gcloud/multi_stage_adc.json"\n')
        _write(self.code / "multi" / ".mise.prod.toml",
               f'[env]\nCLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT = "{SA_B}"\n'
               'GOOGLE_APPLICATION_CREDENTIALS = "{{env.HOME}}/.config/gcloud/multi_prod_adc.json"\n')

        r = self._run()

        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        stage = json.loads((self.gcloud_dir / "multi_stage_adc.json").read_text())
        prod = json.loads((self.gcloud_dir / "multi_prod_adc.json").read_text())
        self.assertIn(SA_A, stage["service_account_impersonation_url"])
        self.assertIn(SA_B, prod["service_account_impersonation_url"])

    # 8
    def test_variant_sa_without_own_adc_path_stops_without_writing(self):
        _write(self.code / "clash" / ".mise.toml",
               f'[env]\nCLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT = "{SA_A}"\n'
               'GOOGLE_APPLICATION_CREDENTIALS = "{{env.HOME}}/.config/gcloud/clash_adc.json"\n')
        _write(self.code / "clash" / ".mise.prod.toml",
               f'[env]\nCLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT = "{SA_B}"\n')
        self._run("--list", source_adc=True)
        before = self._snapshot()

        for args in (("--list",), ()):
            r = self._run(*args)
            self.assertNotEqual(r.returncode, 0, f"{args}: {r.stdout}")
            self.assertIn("clash", r.stdout + r.stderr)
            self.assertEqual(self._snapshot(), before, f"{args}: 衝突なのに書いた")

    # 9
    def test_unresolvable_adc_path_stops_without_writing(self):
        _write(self.code / "tmpl" / ".mise.toml",
               f'[env]\nCLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT = "{SA_A}"\n'
               'GOOGLE_APPLICATION_CREDENTIALS = "{{env.XDG_STATE}}/tmpl_adc.json"\n')
        self._run("--list", source_adc=True)
        before = self._snapshot()

        r = self._run()

        self.assertNotEqual(r.returncode, 0, r.stdout)
        self.assertIn("tmpl", r.stdout + r.stderr)
        self.assertEqual(self._snapshot(), before)

    def _one_repo(self):
        _write(self.code / "chk" / ".mise.toml",
               f'[env]\nCLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT = "{SA_A}"\n'
               'GOOGLE_APPLICATION_CREDENTIALS = "{{env.HOME}}/.config/gcloud/chk_adc.json"\n')

    # 10
    def test_expired_login_is_reported_as_expired_and_exits_nonzero(self):
        for mode in ("rapt", "grant"):
            with self.subTest(mode=mode):
                self._one_repo()
                self._fake_gcloud_failing(mode)

                r = self._run()
                out = r.stdout + r.stderr

                self.assertEqual(r.returncode, 1, out)
                self.assertIn("失効", out)
                self.assertIn("re-auth.sh --force", out)
                self.assertNotIn("完了。", out, "失効したまま「完了」と言った")
                self.assertNotIn("IAM 反映待ち", out, "失効を IAM の問題として見せた")

    # 11
    def test_permission_problem_stays_a_warning_and_is_not_called_expired(self):
        self._one_repo()
        self._fake_gcloud_failing("perm")

        r = self._run()
        out = r.stdout + r.stderr

        self.assertEqual(r.returncode, 0, out)
        self.assertIn("TokenCreator", out)
        self.assertNotIn("失効", out)

    # 12
    def test_unrecognised_failure_warns_and_shows_the_gcloud_error(self):
        self._one_repo()
        self._fake_gcloud_failing("other")

        r = self._run()
        out = r.stdout + r.stderr

        self.assertEqual(r.returncode, 0, out)
        self.assertIn("判別できない", out)
        self.assertIn("something unexpected happened here", out)
        self.assertNotIn("失効", out)


if __name__ == "__main__":
    unittest.main()

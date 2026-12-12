#!/usr/bin/env python3
"""refresh_adc.sh から呼ぶ。各 repo の mise 設定から「SA と ADC のパスの組」を集める。
**heredoc へ戻さないこと**——bash 5.x は heredoc を pipe へ書き、本文がパイプ容量を超えると
誰も読まないパイプへの blocking write になって無言で永久に固まる（2026-09-21 実測）。

使い方: scan_mise_adc.py <CODE_DIR> <GCLOUD_DIR>
出力（1 行 1 組、タブ区切り）: repo, SA, SA を書いているファイル, 追記が要るか(0/1), ADC のパス

規則:
  - 基本のファイルは `.mise.toml` と `mise.toml`。2 つが別々の SA を指すと止まる。
  - ADC のパスは宣言（GOOGLE_APPLICATION_CREDENTIALS）に従う。宣言が無いときだけ
    `<GCLOUD_DIR>/<repo>_adc.json` を使い、SA を書いているファイルへ追記する（追記 = 1）。
  - 環境別のファイル（`.mise.<env>.toml` / `mise.<env>.toml`）は、基本の値を上書きする層として読む。
    SA か ADC のパスのどちらかを宣言していれば、その環境の組を 1 つ作る。
  - 同じ ADC のパスに別々の SA が当たる組、展開できないパス、読めない TOML は、
    何も書かせずに止める（exit 1）。成功に見えて別のファイルを作り直すのを防ぐ。
"""
import os
import re
import sys
from pathlib import Path

SA_KEY = "CLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT"
GAC_KEY = "GOOGLE_APPLICATION_CREDENTIALS"
BASE_NAMES = (".mise.toml", "mise.toml")
HOME_TMPL = re.compile(r"\{\{\s*env\.HOME\s*\}\}")


ENV_LINE = re.compile(r"""^\s*([A-Za-z_][A-Za-z0-9_]*)\s*=\s*(?:"([^"]*)"|'([^']*)')\s*(?:#.*)?$""")
TABLE_LINE = re.compile(r"^\s*\[\[?\s*([^\]]+?)\s*\]\]?\s*(?:#.*)?$")


def read_env(path: Path, errors: list) -> dict:
    """`[env]` 表の SA と ADC の行だけを読む。

    tomllib を使わない: 3.11 未満の python3（macOS の /usr/bin/python3 は 3.9）でも同じ結果にするため。
    mise が読むのは `[env]` 表だけなので、他の表（`[tasks.x.env]` など）の同名キーは拾わない。
    """
    try:
        lines = path.read_text().splitlines()
    except OSError as e:
        errors.append(f"{path}: 読めない（{e}）")
        return {}
    env, table = {}, None
    for line in lines:
        m = TABLE_LINE.match(line)
        if m:
            table = m.group(1)
            continue
        if table != "env":
            continue
        m = ENV_LINE.match(line)
        if m and m.group(1) in (SA_KEY, GAC_KEY):
            env.setdefault(m.group(1), m.group(2) if m.group(2) is not None else m.group(3))
    return env


def resolve(raw: str, home: str):
    p = HOME_TMPL.sub(home, raw)
    if p.startswith("~/"):
        p = home + p[1:]
    p = p.replace("${HOME}", home).replace("$HOME", home)
    if "{{" in p or "$" in p or not p.startswith("/"):
        return None
    return p


def variant_files(repo: Path):
    out = []
    for pattern in (".mise.*.toml", "mise.*.toml"):
        out += [p for p in repo.glob(pattern) if p.name not in BASE_NAMES and p.is_file()]
    return sorted(set(out))


def scan_repo(repo: Path, gcloud_dir: str, home: str, errors: list) -> list:
    name = repo.name
    base_sa = base_sa_file = base_gac = None
    for fname in BASE_NAMES:
        f = repo / fname
        if not f.is_file():
            continue
        env = read_env(f, errors)
        sa = env.get(SA_KEY)
        if sa:
            if base_sa and sa != base_sa:
                errors.append(f"{name}: {BASE_NAMES[0]} と {BASE_NAMES[1]} が別々の SA を指している"
                              f"（{base_sa} / {sa}）")
                return []
            base_sa, base_sa_file = base_sa or sa, base_sa_file or f
        if env.get(GAC_KEY) and not base_gac:
            base_gac = env[GAC_KEY]

    pairs = []
    if base_sa:
        if base_gac:
            path = resolve(base_gac, home)
            if path is None:
                errors.append(f"{name}: {GAC_KEY} のパスを展開できない（{base_gac}）")
                return []
            pairs.append((base_sa, str(base_sa_file), 0, path))
        else:
            path = f"{gcloud_dir}/{name}_adc.json"
            pairs.append((base_sa, str(base_sa_file), 1, path))
        base_path = pairs[0][3]
    else:
        base_path = None

    for f in variant_files(repo):
        env = read_env(f, errors)
        if not env:
            continue
        sa = env.get(SA_KEY) or base_sa
        if not sa:
            continue
        if GAC_KEY in env:
            path = resolve(env[GAC_KEY], home)
            if path is None:
                errors.append(f"{name}: {f.name} の {GAC_KEY} のパスを展開できない（{env[GAC_KEY]}）")
                return []
        elif base_path:
            path = base_path
        else:
            errors.append(f"{name}: {f.name} に SA があるが {GAC_KEY} がどこにも無い")
            return []
        sa_file = f if SA_KEY in env else base_sa_file
        pairs.append((sa, str(sa_file), 0, path))

    by_path = {}
    for sa, _, _, path in pairs:
        by_path.setdefault(path, set()).add(sa)
    for path, sas in by_path.items():
        if len(sas) > 1:
            errors.append(f"{name}: 同じ ADC（{path}）に別々の SA が当たる（{' / '.join(sorted(sas))}）。"
                          f"環境別ファイルにも {GAC_KEY} を宣言する")
            return []
    seen, out = set(), []
    for sa, sa_file, insert, path in pairs:
        if (sa, path) in seen:
            continue
        seen.add((sa, path))
        out.append((name, sa, sa_file, insert, path))
    return out


def main():
    code_dir, gcloud_dir = sys.argv[1], sys.argv[2].rstrip("/")
    home = os.path.expanduser("~").rstrip("/")
    errors, rows = [], []
    for repo in sorted(Path(code_dir).glob("*/")):
        rows += scan_repo(repo, gcloud_dir, home, errors)
    if errors:
        print("❌ mise 設定から SA と ADC の組を決められない。直してから再実行する:", file=sys.stderr)
        for e in errors:
            print(f"  ❌ {e}", file=sys.stderr)
        sys.exit(1)
    for r in rows:
        print("\t".join(str(x) for x in r))


if __name__ == "__main__":
    main()

#!/usr/bin/env bash
#
# refresh_adc.sh — 複数リポジトリの per-repo ADC を一括再生成する横断ツール
#
# 背景:
#   gcloud/bq CLI は mise 設定の CLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT を読むが、
#   Node/Python の Google SDK は読まない。SDK は ADC
#   (~/.config/gcloud/application_default_credentials.json) を見る。
#   グローバル ADC は単一ファイルなので複数リポジトリで衝突する。
#   そこでリポジトリごとに ADC ファイルを分離し、mise 設定の
#   GOOGLE_APPLICATION_CREDENTIALS で cd 時に切り替える。
#
# 走査対象: ${CODE_DIR}/*/ の .mise.toml・mise.toml と、環境別の .mise.<env>.toml・mise.<env>.toml。
#   ADC は mise が宣言している GOOGLE_APPLICATION_CREDENTIALS のパスに書き、疎通確認も同じパスで行う。
#   宣言が無いときだけ <repo>_adc.json に書き、SA を書いている方のファイルへ追記する。
#   別々の SA が同じ ADC に当たる・パスを展開できないときは何も書かずに exit 1 で止まる。
#   規則の本体は scripts/scan_mise_adc.py。
#
# 仕組み (ブラウザ再ログイン不要・テンプレート生成方式):
#   グローバル ADC に埋め込まれた source_credentials (authorized_user + refresh_token) を
#   共有し、各リポジトリの SA を impersonate する per-repo ADC を生成する。
#
# 使い方:
#   通常は各 repo から `mise run reauth`
#   共通フローを直接呼ぶ場合のみ:
#   bash ~/.agents/skills/own-gcp-provision/refresh_adc.sh
#   対象を一覧するだけ（ADC も設定ファイルも書かない。gcloud も source ADC も要らない）:
#   bash ~/.agents/skills/own-gcp-provision/refresh_adc.sh --list
#   出力は 1 行 1 組、タブ区切りで「repo名<TAB>SA<TAB>SA を書いている設定ファイル<TAB>ADC のパス」
#
# 再認証が必要になったとき (refresh_token が失効した場合のみ):
#   各 repo から `mise run reauth`
#   もしくは `bash ~/.agents/skills/own-gcp-provision/re-auth.sh`
#
# active gcloud config に auth/impersonate_service_account が永続設定されている場合、
# 上の素ログインでも impersonated_service_account ADC が作られることがある。
# その場合は re-auth.sh を使うか、一時 CLOUDSDK_CONFIG を分離して authorized_user ADC を作る。
#
set -euo pipefail

LIST_ONLY=0
for arg in "$@"; do
  case "$arg" in
    --list) LIST_ONLY=1 ;;
    *) echo "使い方: refresh_adc.sh [--list]" >&2; exit 2 ;;
  esac
done

GCLOUD_DIR="${CLOUDSDK_CONFIG:-$HOME/.config/gcloud}"
GLOBAL_ADC="${GCLOUD_DIR}/application_default_credentials.json"
SOURCE_ADC="${SOURCE_ADC_PATH:-$GLOBAL_ADC}"
CODE_DIR="${CODE_DIR:-$HOME/code}"
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PYTHON="$(command -v python3 || true)"
[ -z "$PYTHON" ] && { echo "❌ python3 が見つからない"; exit 1; }

# 走査: repo ごとに「SA と ADC のパスの組」を集める（書き込みはまだしない）。
# 規則は scripts/scan_mise_adc.py の docstring。衝突・展開できないパスはここで止まる。
echo "=== impersonation リポジトリを走査 (${CODE_DIR}/*/{.mise,mise}{,.<env>}.toml) ===" >&2
# -B: --list は何も書かない約束なので、python のバイトコードのキャッシュも書かせない
TARGETS="$("$PYTHON" -B "${SCRIPT_DIR}/scripts/scan_mise_adc.py" "$CODE_DIR" "$GCLOUD_DIR")" || exit 1
[ -n "$TARGETS" ] && TARGETS="${TARGETS}"$'\n'

if [ "$LIST_ONLY" = 1 ]; then
  printf '%s' "$TARGETS" | while IFS=$'\t' read -r REPO_NAME SA_EMAIL SA_FILE NEEDS_INSERT ADC_PATH; do
    [ -z "$REPO_NAME" ] && continue
    printf '%s\t%s\t%s\t%s\n' "$REPO_NAME" "$SA_EMAIL" "$SA_FILE" "$ADC_PATH"
  done
  [ -z "$TARGETS" ] && echo "  (impersonation リポジトリなし)" >&2
  exit 0
fi

# mise のシムではなく実体の gcloud を使う（理由は resolve_gcloud.sh の冒頭）
# shellcheck source=resolve_gcloud.sh
source "${SCRIPT_DIR}/resolve_gcloud.sh"
GCLOUD_BIN="$(resolve_gcloud || true)"

[ -n "$GCLOUD_BIN" ] || {
  echo "❌ gcloud が見つかりません"
  echo "   PATH を確認するか、Google Cloud SDK の bin ディレクトリを追加してください。"
  exit 1
}
export PATH="$(dirname "$GCLOUD_BIN"):$PATH"
[ -f "$SOURCE_ADC" ] || { echo "❌ source ADC が無い: $SOURCE_ADC"; echo "   先に: gcloud auth application-default login"; exit 1; }

echo "=== source_credentials を抽出中 ==="
# グローバル ADC から authorized_user の source を取り出す。
# 既に impersonated_service_account なら .source_credentials を、
# 素の authorized_user ならトップレベルを source として使う。
SOURCE_JSON="$("$PYTHON" "${SCRIPT_DIR}/scripts/adc_source.py" "$SOURCE_ADC")"
echo "  ✅ authorized_user source を取得"

echo ""
echo "=== per-repo ADC を生成 ==="
GENERATED=""   # 改行区切りの "repo|sa|adc" レコード
while IFS=$'\t' read -r REPO_NAME SA_EMAIL SA_FILE NEEDS_INSERT ADC_PATH; do
  [ -z "$REPO_NAME" ] && continue
  IMP_URL="https://iamcredentials.googleapis.com/v1/projects/-/serviceAccounts/${SA_EMAIL}:generateAccessToken"

  echo "  • ${REPO_NAME}  ->  ${SA_EMAIL}  ($(basename "$ADC_PATH"))"

  # per-repo ADC を、mise が宣言しているパスに生成する
  mkdir -p "$(dirname "$ADC_PATH")"
  SOURCE_JSON="$SOURCE_JSON" IMP_URL="$IMP_URL" "$PYTHON" "${SCRIPT_DIR}/scripts/write_repo_adc.py" "$ADC_PATH"
  chmod 600 "$ADC_PATH"

  # どの基本の設定ファイルにも GOOGLE_APPLICATION_CREDENTIALS が無ければ、SA を書いている方へ追記
  if [ "$NEEDS_INSERT" = 1 ]; then
    "$PYTHON" "${SCRIPT_DIR}/scripts/mise_insert_adc.py" "$SA_FILE" "$ADC_PATH"
    echo "    ↳ $(basename "$SA_FILE") に GOOGLE_APPLICATION_CREDENTIALS を追記"
  fi

  GENERATED="${GENERATED}${REPO_NAME}|${SA_EMAIL}|${ADC_PATH}"$'\n'
done < <(printf '%s' "$TARGETS")   # here-string は使わない（scripts/*.py の docstring を参照）

[ -z "$GENERATED" ] && echo "  (impersonation リポジトリなし)"

# グローバル ADC を素の authorized_user に戻す
echo ""
echo "=== グローバル ADC を素のユーザー認証へ戻す ==="
SOURCE_JSON="$SOURCE_JSON" "$PYTHON" "${SCRIPT_DIR}/scripts/restore_global_adc.py" "$GLOBAL_ADC"
chmod 600 "$GLOBAL_ADC"
echo "  ✅ グローバル ADC = authorized_user (impersonate なし)"

# 疎通確認
# 失敗は種類で表示を分ける。失効（RAPT・invalid_grant）を「IAM 反映待ち」と見せると、
# ログインが死んだまま「完了」で終わる（2026-12-17 の ISSUE-20260731-improve-adc-reauth-detection）。
#   失効   → exit 1（土台のログインからやり直す手順を出す）
#   権限   → 警告（付与の反映待ちは新しい SA で普通に起きる）
#   不明   → 警告（gcloud のエラーの先頭行を出す）
echo ""
echo "=== 疎通確認 (各 per-repo ADC で access token 取得) ==="
HEALTH_ERR="$(mktemp)"
trap 'rm -f "$HEALTH_ERR"' EXIT
EXPIRED=0
while IFS='|' read -r REPO_NAME SA_EMAIL ADC_PATH; do
  [ -z "$REPO_NAME" ] && continue
  if GOOGLE_APPLICATION_CREDENTIALS="$ADC_PATH" \
     "$GCLOUD_BIN" auth application-default print-access-token >/dev/null 2>"$HEALTH_ERR"; then
    echo "  ✅ ${REPO_NAME}: OK ($(basename "$ADC_PATH"))"
  elif grep -Eqi 'invalid_rapt|invalid_grant|Reauthentication failed|reauth related error' "$HEALTH_ERR"; then
    echo "  ❌ ${REPO_NAME}: ユーザー認証が失効している ($(basename "$ADC_PATH")。RAPT / invalid_grant)"
    EXPIRED=1
  elif grep -Eqi 'getAccessToken|PERMISSION_DENIED|iam\.serviceAccounts' "$HEALTH_ERR"; then
    echo "  ⚠️  ${REPO_NAME}: 権限の問題 ($(basename "$ADC_PATH")。IAM の反映待ち、または TokenCreator 未付与。ログインの問題ではない)"
  else
    echo "  ⚠️  ${REPO_NAME}: トークン取得失敗 ($(basename "$ADC_PATH")。原因を判別できない。gcloud のエラー: $(head -n 1 "$HEALTH_ERR" | cut -c1-200))"
  fi
done < <(printf '%s' "$GENERATED")   # パイプにしない: while の中で EXPIRED を立てて外で読むため

if [ "$EXPIRED" = 1 ]; then
  echo ""
  echo "❌ ユーザー認証が失効している。ADC は書き直したが、元のログインが死んでいるので使えない。"
  echo "   土台のログインからやり直す（ブラウザの承認が 1 回要る）: bash ${SCRIPT_DIR}/re-auth.sh --force"
  exit 1
fi

echo "完了。各リポジトリで 'cd' すると mise が ADC を自動切替する。"

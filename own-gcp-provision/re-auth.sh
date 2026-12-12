#!/usr/bin/env bash
#
# re-auth.sh — 統合再認証スクリプト
#
# GCP（全リポジトリ）と Google Ads OAuth を1回のコマンドで更新する。
# Workspace RAPT (24h) ポリシーによる失効後に実行すること。
#
# 使い方:
#   bash ~/.agents/skills/own-gcp-provision/re-auth.sh
#
# 何が起きるか:
#   1. ふだんの gcloud 設定のログイン（CLI）とグローバル ADC がまだ使えるかを調べる（browser なし）。
#      どちらかが切れていれば、ふだんの設定へ `gcloud auth login --update-adc`（browser 1 回）。
#      ふだんの設定に SA のなりすましが永続設定されているときは、ADC になりすましが混ざるので、
#      ふだんの設定へ `auth login`（CLI 用）と一時設定へ `auth login --update-adc`（ADC 用）に分ける（browser 2 回）。
#   2. 全リポジトリの per-repo ADC を一括再生成 (refresh_adc.sh)
#   3. Google Ads refresh_token 更新 (browser, --ads オプション時のみ)
#
#   以前は一時設定にだけログインして ADC を取り出し、設定ごと消していた。ふだんの gcloud の
#   ログインは古いまま残り、CLI の `Reauthentication failed` が直らなかった（2026-12-12）。
#
# オプション:
#   --ads     Google Ads の OAuth も更新する（通常は不要）
#   --gcp     GCP のみ更新する（デフォルト動作と同じ）
#   --force   ログインがまだ使えるときもログインし直す
#
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
UPDATE_ADS=false
FORCE_LOGIN=false
TMP_GCLOUD_CONFIG="$(mktemp -d)"
trap 'rm -rf "$TMP_GCLOUD_CONFIG"' EXIT

resolve_gcloud() {
  if command -v gcloud >/dev/null 2>&1; then
    command -v gcloud
    return 0
  fi
  for candidate in \
    /opt/homebrew/share/google-cloud-sdk/bin/gcloud \
    /usr/local/share/google-cloud-sdk/bin/gcloud \
    "$HOME/google-cloud-sdk/bin/gcloud"; do
    if [ -x "$candidate" ]; then
      printf '%s\n' "$candidate"
      return 0
    fi
  done
  return 1
}

GCLOUD_BIN="$(resolve_gcloud || true)"
[ -n "$GCLOUD_BIN" ] || {
  echo "❌ gcloud が見つかりません"
  echo "   PATH を確認するか、Google Cloud SDK の bin ディレクトリを追加してください。"
  exit 1
}
export PATH="$(dirname "$GCLOUD_BIN"):$PATH"

for arg in "$@"; do
  case "$arg" in
    --ads) UPDATE_ADS=true ;;
    --gcp) ;;  # デフォルト
    --force) FORCE_LOGIN=true ;;
    *) echo "不明なオプション: $arg" >&2; exit 1 ;;
  esac
done

echo "==================================================="
echo " 統合再認証スクリプト"
echo "==================================================="
echo ""

# --- Step 1: gcloud ユーザー認証 + ADC 更新（切れているときだけ） ---
REAL_GCLOUD_CONFIG="${CLOUDSDK_CONFIG:-$HOME/.config/gcloud}"
real_gcloud() {
  env -u GOOGLE_APPLICATION_CREDENTIALS -u CLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT \
    CLOUDSDK_CONFIG="$REAL_GCLOUD_CONFIG" "$GCLOUD_BIN" "$@"
}

echo "【Step 1/3】 gcloud ユーザー認証 + ADC..."
if [ "$FORCE_LOGIN" != true ] \
   && real_gcloud auth print-access-token >/dev/null 2>&1 \
   && real_gcloud auth application-default print-access-token >/dev/null 2>&1; then
  echo "  ✅ CLI のログインとグローバル ADC はまだ使える。ログインは省略（やり直すなら --force）"
  SOURCE_ADC_PATH="${REAL_GCLOUD_CONFIG}/application_default_credentials.json"
else
  IMP_PROP="$(real_gcloud config get-value auth/impersonate_service_account 2>/dev/null | tr -d '[:space:]' || true)"
  echo "  次にブラウザ承認待ちへ入ります。CLI はここで待機するので、そのまま承認を完了してください。"
  echo "  承認画面が見えない場合は、gcloud が表示する URL を確認してください。"
  if [ -z "$IMP_PROP" ]; then
    # ふだんの設定へ 1 回で CLI と ADC の両方を更新する
    real_gcloud auth login --update-adc
    SOURCE_ADC_PATH="${REAL_GCLOUD_CONFIG}/application_default_credentials.json"
  else
    echo "  ふだんの gcloud 設定に SA のなりすまし（${IMP_PROP}）が永続設定されているため、"
    echo "  CLI 用と ADC 用でブラウザ承認を 2 回行います。"
    real_gcloud auth login
    env -u GOOGLE_APPLICATION_CREDENTIALS -u CLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT \
      CLOUDSDK_CONFIG="$TMP_GCLOUD_CONFIG" \
      "$GCLOUD_BIN" auth login --update-adc
    SOURCE_ADC_PATH="${TMP_GCLOUD_CONFIG}/application_default_credentials.json"
  fi
fi

echo ""
echo "  ADC の内容を確認します..."
if [ ! -f "$SOURCE_ADC_PATH" ]; then
  echo "❌ ADC がありません: $SOURCE_ADC_PATH"
  echo "   --force を付けて再実行してください。"
  exit 1
fi

ADC_TYPE="$(python3 -B "${SCRIPT_DIR}/scripts/adc_type.py" "$SOURCE_ADC_PATH")"
if [ "$ADC_TYPE" != "authorized_user" ] && [ "$ADC_TYPE" != "impersonated_service_account" ]; then
  echo "❌ ADC の type が想定外でした: $ADC_TYPE"
  exit 1
fi
echo "  ✅ ADC = ${ADC_TYPE}（refresh_adc.sh が素のユーザー認証を取り出す）"

# --- Step 3: per-repo ADC を一括再生成 ---
echo ""
echo "【Step 2/3】 全リポジトリの per-repo ADC を再生成..."
SOURCE_ADC_PATH="$SOURCE_ADC_PATH" \
  bash "${SCRIPT_DIR}/refresh_adc.sh"

# --- Step 4 (optional): Google Ads OAuth ---
if [ "$UPDATE_ADS" = true ]; then
  echo ""
  echo "【Step 3/4】 Google Ads OAuth refresh_token を更新..."
  MOCKUP_DIR="${CODE_DIR:-$HOME/code}/mockup"
  if [ ! -d "$MOCKUP_DIR" ]; then
    echo "❌ mockup リポジトリが見つかりません: $MOCKUP_DIR"
    echo "   CODE_DIR 環境変数で場所を指定してください"
    exit 1
  fi
  # mise 経由で実行することで OAUTH_CLIENT_ID, OAUTH_CLIENT_SECRET がロードされる
  (cd "$MOCKUP_DIR" && mise exec -- node scripts/utils/refresh_google_ads_token.cjs)
fi

echo ""
echo "==================================================="
echo " 再認証完了"
echo "==================================================="
echo ""
echo "  GCP: 全リポジトリの ADC を更新済み"
echo "  通常の入口は各 repo の 'mise run reauth' です"
if [ "$UPDATE_ADS" = true ]; then
  echo "  Google Ads: ~/.config/gads/mockup_token.env を更新済み"
else
  echo "  Google Ads: スキップ (更新が必要な場合は --ads オプションを追加)"
fi
echo ""
echo "次回 RAPT 失効後の手順:"
echo "  bash ~/.agents/skills/own-gcp-provision/re-auth.sh"
echo "  (Google Ads も更新: bash ... re-auth.sh --ads)"

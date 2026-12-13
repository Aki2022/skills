#!/usr/bin/env bash
#
# resolve_gcloud.sh — 実体の gcloud のパスを返す関数 resolve_gcloud を定義する（source して使う）。
#
# なぜシムを避けるか:
#   PATH 先頭の gcloud が mise のシム（.../mise/shims/gcloud）のとき、シムは実行のたびに
#   カレントの .mise.toml の [env] を読み直す。スクリプトが `env -u GOOGLE_APPLICATION_CREDENTIALS`
#   で消した変数が、repo の中では復活する。すると `gcloud auth login --update-adc` が
#   「GOOGLE_APPLICATION_CREDENTIALS が設定されている。続けますか」と確認を出し、
#   `mise run` のタスク（TTY なし）では答えられず失敗する（2026-12-13、yorisoi_kaigo の reauth）。
#   mise の設定が誤りなのではなく、認証の操作をシム経由で行っていたのが原因。
#
# 返す順序:
#   1. PATH 上の gcloud のうち、シム（パスに /shims/ を含むもの）でないもの
#   2. `mise which gcloud` が指す実体（mise で gcloud を入れている場合）
#   3. よくある SDK の置き場
# どれも無ければ何も出力せず exit 1。シムを黙って返すことはしない。

_gcloud_is_shim() {
  case "$1" in
    */shims/*) return 0 ;;
    *) return 1 ;;
  esac
}

resolve_gcloud() {
  local dir cand
  local old_ifs="$IFS"
  IFS=:
  for dir in $PATH; do
    [ -n "$dir" ] || continue
    cand="$dir/gcloud"
    if [ -f "$cand" ] && [ -x "$cand" ] && ! _gcloud_is_shim "$cand"; then
      IFS="$old_ifs"
      printf '%s\n' "$cand"
      return 0
    fi
  done
  IFS="$old_ifs"

  if command -v mise >/dev/null 2>&1; then
    cand="$(mise which gcloud 2>/dev/null || true)"
    if [ -n "$cand" ] && [ -x "$cand" ] && ! _gcloud_is_shim "$cand"; then
      printf '%s\n' "$cand"
      return 0
    fi
  fi

  # GCLOUD_SDK_FALLBACKS（コロン区切り）で置き場を差し替えられる。空文字なら探さない（テスト用）。
  local fallbacks="${GCLOUD_SDK_FALLBACKS-/opt/homebrew/share/google-cloud-sdk/bin/gcloud:/usr/local/share/google-cloud-sdk/bin/gcloud:$HOME/google-cloud-sdk/bin/gcloud}"
  IFS=:
  for cand in $fallbacks; do
    if [ -n "$cand" ] && [ -x "$cand" ]; then
      IFS="$old_ifs"
      printf '%s\n' "$cand"
      return 0
    fi
  done
  IFS="$old_ifs"
  return 1
}

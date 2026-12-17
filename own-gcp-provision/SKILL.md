---
name: own-gcp-provision
description: |
  新しいリポジトリをGCP複数プロジェクト環境にimpersonation方式（鍵レス）で追加するセットアップスキル。
  サービスアカウント作成・最小権限付与・mise.toml生成・per-repo ADC分離・
  RAPT/ADC失効時の再認証復旧まで扱う。

  以下のようなリクエストで必ず使うこと:
  - 「新しいリポジトリをGCPに繋げたい」
  - 「effectuation_score を innovation-score プロジェクトでセットアップして」
  - 「GCPの認証を設定して」「mise.toml を作って」
  - 「impersonation でセットアップ」「鍵レスで設定」
  - 「別プロジェクトのリポジトリに認証を追加」
  - GCPプロジェクトIDとリポジトリ名が両方出てくるセットアップ文脈
  - 「invalid_rapt を直したい」「ADC の再認証を復旧したい」
  - 「mise run reauth が失敗する」「複数 repo の ADC が混線した」
---

# GCP Project Setup（impersonation方式・鍵レス）

## 概要

このスキルは、新しいリポジトリを GCP 複数プロジェクト環境に安全に追加するための
**impersonation（鍵レス）方式**セットアップを自動化する。

秘密鍵をディスクに保存せず、ユーザー認証を土台にサービスアカウント（SA）になりすます方式。
`cd` するだけでそのリポジトリ専用の GCP 認証が有効になる。

> **CLI と SDK は認証経路が違う**（重要）
>
> - gcloud / bq CLI は mise 設定（`.mise.toml` または `mise.toml`）の `CLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT` を読む。
> - Node / Python の Google SDK は**この変数を読まない**。ADC
>   (`~/.config/gcloud/application_default_credentials.json`) を見る。
> - ADC はグローバル単一ファイルなので複数リポジトリで衝突する。
>   そこで **per-repo ADC ファイルを分離**し、mise 設定の `GOOGLE_APPLICATION_CREDENTIALS`
>   で切り替える（Step 6.5）。SDK を使うリポジトリでは必須。
>
> **「鍵レス」の正確な意味**：SA キー（JSON 鍵）はディスクに置かない。ただし per-repo ADC には
> ユーザー本人の OAuth refresh_token が埋め込まれる（SA キーより低リスクだが長命資格情報ではある）。

## 前提確認

作業開始前に以下を確認すること:

```bash
# ユーザー認証が生きているか（token の値は画面にも変数にも出さない）
if gcloud auth print-access-token >/dev/null 2>&1; then echo "auth OK"; else echo "auth NG"; fi
# → auth OK なら進む。auth NG なら `gcloud auth login` を先に実行
```

認証が切れていたらユーザーに `gcloud auth login` の実行を依頼して止まること。

## 引数

| 引数              | 必須 | 例                                       | 説明                           |
| ----------------- | ---- | ---------------------------------------- | ------------------------------ |
| リポジトリ名      | ✅   | `effectuation_score`                     | `~/code/` 以下のディレクトリ名 |
| GCPプロジェクトID | ✅   | `innovation-score`                       | GCP コンソールのプロジェクトID |
| 権限セット        | ❌   | `bigquery+gcs`（デフォルト）/ `vertexai` | 付与する権限の種類             |

## 実行ステップ

### Step 1: 変数セット

```bash
REPO_NAME="<リポジトリ名>"
PROJECT_ID="<GCPプロジェクトID>"
USER_ACCOUNT="<あなたのGoogleアカウント>"
SA_NAME="${REPO_NAME//_/-}-local-dev"           # アンダースコアをハイフンに変換
SA_EMAIL="${SA_NAME}@${PROJECT_ID}.iam.gserviceaccount.com"
REPO_PATH="$HOME/code/${REPO_NAME}"
```

> SA 名はアンダースコアが使えないため `_` → `-` に変換する。

### Step 2: SA 作成

```bash
gcloud iam service-accounts create "${SA_NAME}" \
  --display-name="Local Dev (impersonation)" \
  --project="${PROJECT_ID}"
```

既存の場合は `already exists` エラーが出るが続行して問題ない。

### Step 3: 権限付与

**デフォルト（bigquery+gcs）**:

```bash
for ROLE in \
  "roles/bigquery.dataEditor" \
  "roles/bigquery.jobUser" \
  "roles/serviceusage.serviceUsageConsumer" \
  "roles/storage.objectAdmin"; do
  gcloud projects add-iam-policy-binding "${PROJECT_ID}" \
    --member="serviceAccount:${SA_EMAIL}" \
    --role="${ROLE}" \
    --condition=None \
    --format="value(etag)"
done
```

> `bigquery.dataEditor` だけではクエリ実行ができない。`bigquery.jobUser` が必ず必要。
> `serviceusage.serviceUsageConsumer` は SDK/quota project 経由で API を呼ぶ際に必須
> （無いと `Caller does not have required permission to use project ...` で失敗する）。

**vertexai オプション追加時**（上記に加えて）:

```bash
gcloud projects add-iam-policy-binding "${PROJECT_ID}" \
  --member="serviceAccount:${SA_EMAIL}" \
  --role="roles/aiplatform.user" \
  --condition=None
```

### Step 4: TokenCreator 権限（impersonation の核心）

```bash
# ⚠️ --project を必ず明示すること。省略すると active config のプロジェクトを見に行って失敗する
CLOUDSDK_CORE_PROJECT="${PROJECT_ID}" \
gcloud iam service-accounts add-iam-policy-binding "${SA_EMAIL}" \
  --member="user:${USER_ACCOUNT}" \
  --role="roles/iam.serviceAccountTokenCreator" \
  --project="${PROJECT_ID}"
```

### Step 5: IAM 反映待ち（最大 60 秒）

IAM 変更は即時反映されない。トークンが取れるまでリトライする:

```bash
echo "IAM 反映待ち..."
READY=""
for i in $(seq 1 6); do
  # token は捨てて、取れたかどうか（exit code）だけを見る
  if gcloud auth print-access-token \
    --impersonate-service-account="${SA_EMAIL}" >/dev/null 2>&1; then
    READY=1
    echo "✅ ${i}回目で反映完了"
    break
  fi
  echo "  ${i}/6 まだ反映中... (10秒待機)"
  sleep 10
done
[ -z "$READY" ] && echo "❌ 60秒経過しても反映されず。数分後に再試行を" && exit 1
```

### Step 6: .mise.toml 作成

```bash
cat > "${REPO_PATH}/.mise.toml" << EOF
# ${REPO_NAME} (${PROJECT_ID}) ローカル開発環境
# impersonation方式: 秘密鍵を持たずSAになりすます
[env]
# SDK（Python/R/クライアントライブラリ）が読む既定プロジェクト
GOOGLE_CLOUD_PROJECT = "${PROJECT_ID}"
# gcloud / bq CLI が読む既定プロジェクト（CLIはGOOGLE_CLOUD_PROJECTを見ない）
CLOUDSDK_CORE_PROJECT = "${PROJECT_ID}"
# quota/課金プロジェクトを固定（ADC使用時の誤プロジェクト参照を防止）
GOOGLE_CLOUD_QUOTA_PROJECT = "${PROJECT_ID}"
# SDK・gcloud がこのSAになりすます（鍵レス）※CLIのみ有効。SDKはStep 6.5のADCを使う
CLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT = "${SA_EMAIL}"
# SDK(Node/Python)用 ADC。CLIのIMPERSONATE変数はSDKに効かないため必須（Step 6.5で生成）
GOOGLE_APPLICATION_CREDENTIALS = "{{env.HOME}}/.config/gcloud/${REPO_NAME}_adc.json"
EOF
```

> ファイル名は `.mise.toml` でも `mise.toml`（ドットなし）でもよい。既に `mise.toml` がある repo は
> そちらに `[env]` を足す（`refresh_adc.sh` は両方を走査する）。ホームは `{{env.HOME}}` で書き、
> repo に個人のパスを残さない。

> `GOOGLE_CLOUD_PROJECT` と `CLOUDSDK_CORE_PROJECT` は別物。両方必要。
> SDK（Python/R）は前者、gcloud/bq CLI は後者を参照する。
> `GOOGLE_APPLICATION_CREDENTIALS` は SDK 用 ADC のパス。実体は Step 6.5 で生成する。

### Step 6.5: SDK 用 per-repo ADC を生成（SDK を使うリポジトリは必須）

`CLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT` は gcloud/bq CLI 専用で、Node/Python の
Google SDK には効かない。SDK は ADC を見るが、グローバル ADC は単一ファイルのため複数
リポジトリで衝突する。横断ヘルパーで per-repo ADC（`~/.config/gcloud/<repo>_adc.json`）を
生成する。ブラウザ再ログインは不要（グローバル ADC の refresh_token を共有して生成する）。
通常は repo-local の入口として `mise run reauth` を使い、その裏側でこの横断ヘルパーを呼ぶ。

```bash
# 通常の入口
mise run reauth

# 横断ヘルパーを直接呼ぶのは、共通フローを明示的に使いたいときだけ
bash ~/.agents/skills/own-gcp-provision/refresh_adc.sh
```

このヘルパーは `~/code/*/` の `.mise.toml`・`mise.toml`（ドットなし）と、環境別の
`.mise.<env>.toml`・`mise.<env>.toml`（例: `MISE_ENV=prod` で読まれる `.mise.prod.toml`）を走査し、
`CLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT` を持つ全リポジトリの per-repo ADC を生成・更新する。
ADC は **mise が宣言している `GOOGLE_APPLICATION_CREDENTIALS` のパス**に書き、疎通確認も同じパスで行う。
宣言がどちらの基本ファイルにも無いときだけ `<repo>_adc.json` に書き、SA を書いている方の `[env]` に
追記する（値はホームを `{{env.HOME}}` で書く）。環境別ファイルは基本の値を上書きする層として読み、
SA か ADC のパスを宣言していればその環境の組を作る（stage と prod で SA と ADC を分ける repo に対応）。
同じ ADC のパスに別々の SA が当たるとき（基本の 2 ファイルが別々の SA を指す場合を含む）・パスを展開できないときは、
何も書かずに exit 1 で止まる。疎通確認の失敗は種類で分け、ユーザー認証の失効（RAPT・`invalid_grant`）は失効と表示して exit 1、
権限の問題と判別できない失敗は警告で終える（後者は gcloud のエラーの先頭行を出す）。書く前に対象だけ確かめるときは `refresh_adc.sh --list`
（ADC も設定ファイルも書かない。gcloud も source ADC も要らない。出力は repo・SA・設定ファイル・ADC のパス）。

> 2026-12-12 まで、宣言を無視して `<repo>_adc.json` に書き、そのファイルで疎通確認して ✅ を出していた。
> 宣言名が違う repo（seedion の `seedion_stage_adc.json` / `seedion_prod_adc.json`）では、mise が使う ADC が
> 古いまま残っていた。最後にグローバル ADC を素のユーザー認証へ戻す
> （未設定リポジトリが誤った SA で動くのを防ぐ）。
> 利用者向けの通常導線は各 repo の `mise run reauth` で、repo-local に起動しても
> 裏側では全 repo の per-repo ADC 整合性をまとめて更新しうる。

> 前提：authorized_user の source ADC が必要。active gcloud config に
> `auth/impersonate_service_account` が永続設定されている環境では、
> ふつうに `gcloud auth application-default login` を打つと
> `impersonated_service_account` ADC ができてしまうことがある。
> その場合は `bash ~/.agents/skills/own-gcp-provision/re-auth.sh` を使う。永続設定を検出すると、
> ふだんの設定へ CLI 用のログイン、一時 `CLOUDSDK_CONFIG` へ ADC 用のログインを分けて行う。
> `gcloud` が PATH に無い constrained shell でも、`re-auth.sh` / `refresh_adc.sh` は
> `/opt/homebrew/share/google-cloud-sdk/bin/gcloud` などの代表的な設置先を自動検出する。

### Step 7: mise trust

```bash
cd "${REPO_PATH}" && /opt/homebrew/bin/mise trust   # .mise.toml / mise.toml のどちらでも
```

### Step 8: end-to-end 検証

```bash
cd "${REPO_PATH}"
eval "$(/opt/homebrew/bin/mise env -s bash)"

echo "=== プロジェクト確認 ==="
echo "GOOGLE_CLOUD_PROJECT: $GOOGLE_CLOUD_PROJECT"
echo "CLOUDSDK_CORE_PROJECT: $CLOUDSDK_CORE_PROJECT"
echo "IMPERSONATE: $CLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT"

echo "GAC(SDK用ADC): $GOOGLE_APPLICATION_CREDENTIALS"

echo ""
echo "=== CLI 実行確認（bq が誰として動くか）==="
bq query --use_legacy_sql=false --format=pretty \
  'SELECT SESSION_USER() AS running_as' 2>&1 | grep -vE "^$" | tail -6

echo ""
echo "=== SDK 実行確認（Node が誰として動くか）==="
node -e "const {BigQuery}=require('@google-cloud/bigquery'); new BigQuery({projectId:process.env.GOOGLE_CLOUD_PROJECT}).query('SELECT SESSION_USER() AS u').then(([r])=>console.log('SDK running_as:', r[0].u)).catch(e=>console.error('ERR:', e.message))"
```

期待する出力（CLI・SDK 両方）:

```
| running_as                                                   |
| <sa-name>@<project-id>.iam.gserviceaccount.com              |
SDK running_as: <sa-name>@<project-id>.iam.gserviceaccount.com
```

ユーザーアカウント（会社ドメインのメールアドレス）が表示されたら impersonation が効いていない。
CLI は SA だが SDK だけユーザーになる場合は Step 6.5 の per-repo ADC 未生成
（`refresh_adc.sh` を実行）。

## 完了後の報告

以下をユーザーに伝える:

1. **作成した SA**: `${SA_EMAIL}`
2. **付与した権限**: 付与したロール一覧
3. **作成ファイル**: `${REPO_PATH}/.mise.toml`、`~/.config/gcloud/${REPO_NAME}_adc.json`（SDK用ADC）
4. **毎日の使い方**: `cd ~/code/${REPO_NAME}` するだけで CLI も SDK も自動切替
5. **再認証が必要な場合**（RAPT/refresh_token 失効時のみ・24h ポリシーまたは数週間〜数ヶ月に1回）:
   ```bash
   bash ~/.agents/skills/own-gcp-provision/re-auth.sh
   ```
   これ1コマンドで、ふだんの gcloud 設定への `gcloud auth login --update-adc`（CLI とグローバル ADC の両方）と
   全リポジトリの per-repo ADC 再生成をまとめて実行する。CLI のログインとグローバル ADC がまだ使えるときは
   ブラウザを開かずに per-repo ADC だけ作り直す（やり直すなら `--force`）。
   Google Ads OAuth も更新が必要な場合は `--ads` オプションを追加:
   ```bash
   bash ~/.agents/skills/own-gcp-provision/re-auth.sh --ads
   ```
   > per-repo ADC は生成時の refresh_token を焼き込むため、再認証では自動更新されない。
   > `re-auth.sh` が内部で `refresh_adc.sh` を呼び出し、全リポジトリ分を一括再生成する。
   > active gcloud config に SA impersonation が永続設定されているときは、ADC になりすましが混ざらないよう
   > CLI 用（ふだんの設定）と ADC 用（一時 `CLOUDSDK_CONFIG`）でブラウザ承認を 2 回行う。
   > 2026-12-12 まで一時設定にだけログインしていたため、CLI の `Reauthentication failed` は直らなかった。
   > 通常の入口は `bash ... re-auth.sh` ではなく各 repo の `mise run reauth`。
   > `re-auth.sh` / `refresh_adc.sh` は `resolve_gcloud.sh` で **mise のシムではなく実体の gcloud** を選ぶ。
   > シムは実行のたびにカレントの `.mise.toml` の `[env]` を読み直すため、スクリプトが `env -u` で外した
   > `GOOGLE_APPLICATION_CREDENTIALS` などを repo 内で復活させる。すると ADC ログインが確認プロンプトを出し、
   > TTY の無い `mise run` では答えられず失敗した（2026-12-13、yorisoi_kaigo）。mise の設定が誤りなのではなく、
   > シムの仕様どおりの動きをスクリプトが想定していなかった。

## トラブルシューティング

| エラー                                                                                                | 原因                                                                         | 対処                                                                                                                                 |
| ----------------------------------------------------------------------------------------------------- | ---------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------ |
| `NOT_FOUND: Service account ... does not exist`                                                       | --project 省略で active config のプロジェクトを参照                          | Step 4 の `CLOUDSDK_CORE_PROJECT` 指定を確認                                                                                         |
| `PERMISSION_DENIED: Failed to impersonate`                                                            | IAM 未反映 or TokenCreator 未付与                                            | Step 5 のリトライを待つ。それでも失敗なら Step 4 を再実行                                                                            |
| `SESSION_USER()` がユーザーアカウントを返す                                                           | impersonation が効いていない                                                 | `CLOUDSDK_AUTH_IMPERSONATE_SERVICE_ACCOUNT` 環境変数を確認                                                                           |
| `bq: Reauthentication failed`                                                                         | 土台のユーザー認証が期限切れ（RAPT など）                                    | `bash ~/.agents/skills/own-gcp-provision/re-auth.sh` を実行                                                                          |
| SDK だけ `Caller does not have required permission to use project` / `serviceusage` エラー            | per-repo ADC 未生成。SDK がグローバル ADC（別 SA）を見ている                 | `refresh_adc.sh --list` に repo が挙がるか確かめ、`refresh_adc.sh` を実行。mise 設定に `GOOGLE_APPLICATION_CREDENTIALS` があるか確認 |
| CLI は SA だが SDK だけユーザー/別 SA で動く                                                          | `GOOGLE_APPLICATION_CREDENTIALS` 未設定 or 指す ADC が古い                   | mise 設定を確認し `refresh_adc.sh` を再実行                                                                                          |
| `application_default_credentials.json must be authorized_user ... got 'impersonated_service_account'` | active gcloud config の `auth/impersonate_service_account` が ADC 作成に混入 | `re-auth.sh --force` を使う（永続設定を検出し、ADC は一時 `CLOUDSDK_CONFIG` で作る）                                                 |
| `mise run reauth` が ADC ログインの確認プロンプトで止まる（`EOF` / 非対話で失敗）                     | gcloud がシム経由で、`.mise.toml` の `[env]` が再注入されている              | `resolve_gcloud.sh` が実体を選ぶ。`bash -c 'source resolve_gcloud.sh; resolve_gcloud'` が `/shims/` を含まないか確認                 |
| `refresh_adc.sh` の疎通確認が `❌ …ユーザー認証が失効している` で exit 1 | 土台のログインが失効（RAPT / `invalid_grant`）。ADC は書き直したが元が死んでいる | 表示どおり `re-auth.sh --force`（ブラウザで承認 1 回）。2026-12-17 までは「IAM 反映待ち」の警告のまま「完了」で終わっていた |
| `refresh_adc.sh` の疎通確認が `⚠️ …権限の問題` | IAM の反映待ち、または TokenCreator 未付与（ログインの問題ではない） | Step 5 のリトライを待つ。それでも出るなら Step 4 を再実行 |
| `gcloud: No such file or directory`                                                                   | constrained shell の PATH に Google Cloud SDK が無い                         | `re-auth.sh` / `refresh_adc.sh` の自動検出を使う。手動なら SDK の bin を PATH に追加                                                 |

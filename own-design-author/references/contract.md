# ux/design/ の契約

置き場所の規則は `references/layer-paths.json` が唯一の正典（positioning は `ux/positioning/`、infoarch は `ux/infoarch/`、design は `ux/design/`、承認台帳と判定台帳は `ux/` の直下、成果物ごとの build の記録（組み方の計画とカンプ）は `ux/build/`）。`ux/build/` は design の入力ではなく、L0 のマニフェストはハッシュしない。下のファイル名は、特に断りがなければ `ux/design/` の中のもの。

実装元: biz_ops `WS-20261021-design-system-standardization` ISSUE-01。

## Runtime

Python 3.10以上と、既存環境に導入済みの PyYAML / jsonschema（referencingを含む）を使う。無ければ停止する。自動インストールしない。interpreter は `scripts/dependency-python` が探す（`design-author`・`design-check`・`design-ship` と、`own-web-build` の `audit_screen.py`・`plan_check.py`、`own-positioning-author` の `positioning-author` が同じ規則を使う）。順は、1) `DESIGN_AUTHOR_PYTHON`（指定があればそのまま使う。誤っていれば使った所で失敗し、黙って別の interpreter に替えない）、2) データ dir（`$XDG_DATA_HOME`、無ければ `$HOME/.local/share`）の `own-design-author/venv/bin/python`、3) 同じ所の `own-design-author/design-author-python`（`uv run --offline` の wrapper）、4) PATH の `python3`（依存が入っているときだけ）。依存を import できない候補は飛ばす。どれも無ければ exit 2 で、供給の仕方を 1 つだけ（`DESIGN_AUTHOR_PYTHON` に、依存のある interpreter を指定する）示して止まる。止まった検査は「走らなかった」であって合格ではない（`own-deliverable-route` では未測定）。検査時はネットワークに接続せず、同梱の DTCG 2025.10 公式 draft-07 Schema を読む。

## ファイル

- `design.yaml`: JSON互換YAML。`schema_version: 1`、`skill_version: 1.0.0`、`catalog_version`、`preset`、`media`、`items`。`items` は不変idをキーにした差分だけ。`spec`は方針を持つrepo相対のdocs/specs Markdownパス、または重複しない非空のパス配列。相互参照はown-doc-updateのvalidatorが検査する。
- `design.yaml`の任意の`maintenance`は期限点検の設定。`within_days`と`review_due_dates`のみを持ち、詳細はmaintenance.md。維持検査の成功stampは`.resolved/`に置き、実台帳は変更しない。
- `design.yaml`の任意の`channels`は出荷チャネルの宣言。`ship: true`に正式のship_command・成果物・検査用serverを必須とする。ファイル契約と起動方法はship-gates.md。
- `brand-core.yaml`: 任意。ブランドの核の 1 枚（性格を表す語・色の役・書体・絵の調子・ロゴ。色と書体は token の id）。形は `references/brand-core.schema.json`、検査・承認・採用は `references/brand-core.md`。無い repo は失格にならず、警告と `counts.brand_core` が出る。置き場所は layer-paths の `brand_core`、未承認の案の置き場所は `brand_core_proposal`。
- `tokens/*.tokens.json`: 値を持つ正典。名前はlower-case kebab-case、参照パスはdot区切り、aliasは `{group.name}`。`$type` はグループから継承できる。CSS名は `--group-name`、衝突は失格。同じパスの多重定義も失格。
- `DESIGN.md`: 散文とトークン参照。doc証拠は `doc:DESIGN.md#dads-000001` のような実見出しを指す。空の節・コードブロック内の偽見出しは証拠にならない。
- `profiles/web.json`: `media: web` と `minimums`。skillの `minimums.json` より厳しい数値だけ上書き可。media不明・下限の緩和・未知キーは失格。任意の `comp`（例 `{"width": 1440}`）はカンプの段の設定の上書きで、既定は skill の `references/comp-sizes.json`（web は幅 `width` 1280、文字で描く文案の最大字数 `text_max_chars` 30、ページを分ける枚数 `parts` 1）。正の整数だけ、既定に無いキーは失格（DS_COMP_SIZE_INVALID）。L0 はマニフェストの `comp` に解決し、承認のハッシュには入れない（ブランドの値ではないため、変えても承認は外れない）。
- `design.yaml`の任意の`prohibitions`は、design が置かない部品・置かない組み方を機械で読める形にしたもの（SPEC-deliverable-production-layers Requirements 27）。行は `{id, statement, rule}` だけ。`id` は kebab-case、`statement` は禁止の文、`rule` は `checks/*.yaml` の画面規則（count・text・style）の id。例：暗い帯・表・引用・ナビを使わない、を `count` の `maximum: 0` や `style` の許可値で書く。DESIGN.md の段落は書き換えない（承認が外れない）。L2（measure_render）が全画面でこの規則を数え、当たれば `design-prohibition` で失格にする。測れなかった禁止は合格にしない。`rule` の無い禁止は未カバー（`coverage.uncovered` に `prohibition:<id>`）で、ship は止まる。オーナーは 1 行ずつ `ds:<media>:prohibition:<id>` で承認し、ハッシュは id・statement・rule の定義を束縛する（文や規則をゆるめると承認が外れる）。消した行の承認は警告に出す。
- `design.yaml`の任意の`thin_layer`（真偽値）は薄い層を選ぶスイッチ。無い・`false`は item 形式のまま（マニフェストもハッシュも変わらない）。`true`なら`items`・`retired_items`は空か無しで、`deviations`（`{id, check, scope, reason, rule?}`の配列。承認は`ds:web:deviation:<id>`）と`adopted_rules`（採る規則の id）を持てる。`true`でない時にこの 2 つを書くと失格（THIN_LAYER_OFF）。床・逸脱・承認・移行は`thin-layer.md`。マニフェストには`thin_layer`（床・逸脱・採った規則）と`item_checks.deviations`が付き、`items`は空、`item_checks.collect`は床の集める検査全部＋名指しされた規則。
- `design.yaml`の任意の`layout_patterns`は組み方の型の語彙の差分。既定の語彙は skill の `catalog/layout-patterns.json`（版付き、媒体に依らない名前。型ごとに説明・列・帯・絵の置き方・区切り・狭い画面の既定・向く内容の働き）。repo は `disabled`（使わない型の名前）と `added`（足す型。カタログと同じ項目、`state` は書かない）だけを持つ。カタログに無い名前を disabled にすると失格（DS_LAYOUT_PATTERN_UNKNOWN_DISABLED）、足した型の項目の欠け・未知の項目は失格（DS_LAYOUT_PATTERN_FIELDS）、カタログと同じ名前は失格（DS_LAYOUT_PATTERN_NAME_TAKEN）、狭い画面の既定が語彙に無ければ失格（DS_LAYOUT_PATTERN_NARROW_UNKNOWN）、他の鍵は失格（DS_LAYOUT_PATTERNS_INVALID）。足した型は項目と同じライフサイクルで、承認は台帳の `ds:web:pattern:<名前>`（名前と定義のハッシュ）。承認が無ければ警告、`--ship` で失格（DS_LAYOUT_PATTERN_PROPOSED）。L0 は解決した語彙をマニフェストの `layout_patterns` に入れ、組み方の計画（own-web-build）はそこだけを読む。
- `checks/*.yaml`: `rules` 配列。宣言だけで、任意コマンドやコードを実行しない。画面の検査（count / text / style / judgment）はL2が画面ごとに測る。書き方は `web-validation.md` の「repoが決定ごとに宣言する検査」。それ以外の規則（id / kind / targetsまたはpaths / allowlist / minimum / pattern）で、実際のL1/L2実行を持たない規則は未カバー。
- `assets/`: ファイルのsha256から `assets.json` を生成する。別の手書き台帳を正典にしない。
- `ux/approvals.yaml`（`ux/design/` の外、`ux/` の直下）: 人間確認を根拠にした行の配列。positioning・infoarch の承認も同じ台帳に入る。
- `ux/judgments.json`（同じく `ux/` の直下）: 任意。doc証拠とn-a理由への保存済み確率判定、pinされたpolicy、評価用ラベルの有無。schema2は完全なcandidateとscoreを持ち、人間ラベルが無い時は明示的に精度未測定とする。高scoreは補助指摘、未登録・古い入力・不正台帳は出荷停止。
- `ux/repo-checks.json`（同じく `ux/` の直下）: repo 自身の必須 check（CI が必須にしているもの）の宣言。argv の配列の `checks`、または理由つきの `none`。design の入力ではない（L0 のハッシュに入らない）。own-deliverable-route が、出荷の前に commit する木のクリーンな checkout で流し、受け取り証を要求する。形と流し方は own-deliverable-route の `references/outline-check.md`。置き場所は layer-paths の `repo_checks`。
- `NOTICE`: JSON互換YAML、`sources` 配列。各参照のid / url / commit / license / copyright / editedを必須とする。`edited`は真偽値。
- `tailwind.json`: 任意の生成設定。対象別content・宣言的plugin・tokenを参照するthemeを持つ。生成contentはビルド出力フォルダを否定globで除外し、行ごとの任意の `exclude`・`exclude_conventional` で調整する。詳細は `web-validation.md`。
- `asset-exports.json`: `schema_version: 1` と `exports` 配列。各行にassets/以下のsourceとrepo相対targetsを置き、syncで配置、L1で実バイトを照合する。
- `validation.json`: design-checkのL1/L2対象とviewport/scheme。詳細は `web-validation.md`。
- `.resolved/tailwind.config.cjs`: 解決済みの色から生成するCommonJS設定。contentとSHA256はwebマニフェストのartifactsにも保存。
- `.resolved/web.json` / `.resolved/web.css`: L0の生成物。入力ハッシュ・解決値・CSS・承認状態・媒体下限・項目・未カバー・アセットを持つ。これらを手で直しても正典は変わらない。

項目の例:

```json
{
  "dads-000001": {"state": "defined", "evidence": ["token:color.primary"]},
  "dads-000002": {"state": "n-a", "reason": "このプロジェクトには対象の操作がない"}
}
```

全項目の初期状態はプリセットから `deferred`。mustのdeferredは失格。`n-a` に空理由は不可、mustのn-aには理由のハッシュを持つ承認行も必要。`defined` は一つ以上の実体を指す。

トークンの出所例（値そのものは各プロジェクトで決める）:

```json
{"$extensions": {"org.own.design": {"origin": "proposal"}}}
```

### 変種（ブランド）ごとの palette

1つのリポジトリが複数のブランド（変種）を持つ時は、ブランド専用のトークンに変種名を付ける。付けないトークンは全変種で共有する。

```json
{"$extensions": {"org.own.design": {"origin": "proposal", "variant": "b"}}}
```

変種名は小文字のkebab-case。L0は変種が2つ以上あると、manifestの`variants`に変種ごとのpalette（共有トークン＋その変種のトークン）を書く。
`palette`（全トークンの和集合）は残るが、L2はこれで色を照合しない（下の `web-validation.md`）。変種が1つ以下なら`variants`は空で、従来どおり`palette`で照合する。
変種名の書式が違えばL0が失格にする。

色はDTCGのcolorSpace/componentsに加え6桁hexフォールバックを必須とする。現時点のweb変換はsrgb、componentsとhexが食い違えば失格。dimensionはpx/rem、durationはms/sの構造と単位を保ってCSSへ変換する。JSON pointerは同じトークンファイル内の値を参照する。aliasはファイルを跨いで解決する。

group `$extends`、カスタムdash配列のstrokeStyle、srgb以外のCSS変換は未対応として明示的に失格にする。対応しない構文を黙って落とさない。印刷拡張は保持し、現段階で印刷変換を保証しない。

移行で上流から消えた項目も、旧カタログの版と実効状態を `retired_items` に保持して検査する。未解決mustを削除で緑にすることはできない。同じidが戻った場合は以前の状態を復元する。

## ハッシュと承認

承認hashは媒体・実効profile・解決値/証拠の辞書をJCS（RFC 8785）で正規化したSHA256。
分類カタログの既存入力hashはこの移行では変更しない。承認schemeはhash-jcs-v1。

- tokenは解決後のtype/valueを束縛する。alias先の変更も失効する。
- defined itemは証拠参照と解決値の辞書を束縛する。
- n-a itemはstate/reasonを束縛する。mustのn-aは承認行が必須。

行はkey / value_hash / approver / ISO dateを持つ。
keyはds:web:item:<id>、ds:web:token:<path>、ds:web:page:<画面のパス>（対象外の承認）、ds:web:override:<行の id>（割り付けの例外の 1 行。`allocation-rules.md`）、ds:web:pattern:<名前>（repo が足した組み方の型）。ds:web:deviation:<id>（薄い層の逸脱 1 行。ハッシュは id・check・scope・reason・規則の定義を束縛する）、ds:web:brand-core:<ブランドの id>（ブランドの核。ハッシュは記録・指す token の解決後の値・ロゴのバイトを束縛し、ほかの承認のハッシュには入らない）。IAのキーは固定の信頼されたIA resolverが現在hashを返した場合だけ登録対象に含める。実装がないIA入力は失格。
旧token_path/item_id行や署名行を自動移行しない。現在のJCS hashを確認して新しい記録を作る。
署名・鍵・allowed_signersは要求しない。承認者の真正性は技術的に証明せず、人間の明示承認を運用上の根拠とする。
承認の判断はオーナー、記録はAI。AIはオーナー自身の承認の言葉（引用と日付）がある時だけ `approve --request --owner-words --approved-on` で記録する。自分の判断では記録しない。詳細はapproval-upgrade.md。
consumerはapproval_schemeと全入力hashを検査し、承認台帳の削除・変更後の古いmanifestも拒否する。

一致するdefined item行は直接参照するtokenの承認にもなる。散文内のtoken文字列だけでは伝播しない。
source-hash規則で全targetsがux/design/assets/以下なら実SHA256とallowlistをL0で検証し、
item証拠hashに規則と実測を含める。他の宣言規則を自己申告で対応済みにしない。

判定台帳・5区分報告とIA接続は `judgments-and-modules.md`。design.yamlのmodules.iaに実装版をpinする。

## 終了コードと境界

- 0: 自己整合に問題なし。
- 1: 提案値、未カバー規則、skill版の不一致などの警告。生成は可能だが警告を報告する。
- 2: 欠落・未知版/id・空のmust・証拠不在・台帳不一致・下限緩和・対象0件など。生成しない。

警告 `brand core not defined`（ブランドの核が無い repo）は出力の `warnings` に出るが、終了コードを 1 にしない（助言。ほかに警告が無ければ 0 のまま。`design_author.ADVISORY_WARNINGS`）。核が**ある**時の未承認・変更は通常の警告（1）。

`--ship` は提案状態のmustと未カバーmustも2にする。未カバーに対応済みという自己申告を書いて合格にする経路はない。L1/L2の実行方法と制約は `web-validation.md`、hook/miseは `ship-gates.md`。散文が意味的に適切かはL0の決定論では判定しない。

`presentation` presetはwebプレビューを選ぶ。pptxの媒体規約とconsumerは従属WSで実装する。

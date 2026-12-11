---
title: outline と組んだページの検査と控え（scripts/outline_check.mjs）
---

# outline と組んだページの検査と控え

outline とページを突き合わせて、機械の門を通し、控え（ledger）を書き出す。A/B と計測は、この控えの id を指す。

```
node scripts/outline_check.mjs <playwright の dir か auto> <outline.yaml> <page.html> [--repo <repo>] [--receipts receipts.json] [--ledger ledger.json]
node scripts/outline_check.mjs --diff <ledgerA.json> <ledgerB.json>
node scripts/required_runs.mjs record <receipts.json> <名前> [--page <html>] -- <command> [args...]
node scripts/required_runs.mjs audit-report <報告.md> --page <html>
```

- **Playwright の探し方は 1 つ**：第 1 引数に `auto`。`own-design-author` の `playwright_runtime.mjs`（ほかの skill と同じ）が、`OWN_PLAYWRIGHT_DIR` → project（`INFOARCH_PLAYWRIGHT_DIR`、無ければ実行 dir とその祖先の `node_modules`）→ 端末の共通置き場（`${OWN_PLAYWRIGHT_HOME:-~/.cache/own-playwright}/<版>`。版は `--repo` の design の `render-environment.json` が固定）の順に探す。**自動では入れない**：見つからなければ、入れるコマンドを添えたエラーで止まる（exit 2）。人が 1 度だけ入れる。dir を直接渡す書き方は、その dir だけを見る。
- Python が要る道具（`design-author`・`design-check`・`design-ship`・`own-web-build` の L0 と `audit_screen.py`・`plan_check.py`）は、PyYAML・jsonschema・referencing のある interpreter を、自分で探す（`own-design-author/scripts/dependency-python`。順は `DESIGN_AUTHOR_PYTHON` → 端末のデータ dir の `own-design-author/venv/bin/python` → 同じ所の `design-author-python` → PATH の `python3`。`own-design-author` の `references/contract.md`）。無ければ、供給の仕方を 1 つだけ（`DESIGN_AUTHOR_PYTHON`）名指しして止まる（自動で入れない・手作業に切り替えない）。止まった検査は「走っていない」＝下の「必須の検査と受け取り証」で未測定。
- `--repo <repo の root>`：ブランドの核の出どころと、ページの色の検査（下の `core-order`・`colour-source`）に要る。渡さなければそれらは検査せず、警告と、控えの `brand_core.source: unchecked` に残る（黙って緑にしない）。
- 控えは `--ledger` のファイルへ。無ければ標準出力へ。人が読む報告は標準エラーへ出る。
- `--types <dir>` は型の dir を差し替える（検査用。ふだんは `references/types/`）。

## outline の置き場所と、もう 1 つの検査

repo では `ux/infoarch/directions/<成果物の id>.yaml` に置く（手順は `playbooks/persuade.md` の 11）。そこに置いた outline は、`own-infoarch-author` の `infoarch-author check` が、ファイルと指すもの（必須の項目・型の名前・節の id・positioning の id・証拠のパス・変種のもと）を確かめる。型の名前と節の id は、この skill の `references/types/` を読む。ここでの検査はページとの突き合わせだけで、置き場所の検査は持たない。

## 終了コード

| 値 | 意味 |
| --- | --- |
| 0 | 合格 |
| 1 | 検査に落ちた（落ちた検査の名前を 1 つずつ出す）。`--diff` では、宣言していない違いがある |
| 2 | 入力エラー。ファイルが無い、型が無い、outline が読めない、`data-section` の印が 0 件、など。合格にはしない |
| 3 | 未測定。落ちた検査は無いが、必須の検査（下）が走っていない。合格にはしない・審査員を立てない |

## outline の読み方

- `assets/outline.template.yaml` が使う書き方だけを読む（`key: value`、入れ子、`- 項目`、`[a, b]`、`{k: v}`、引用符、行末の ` # コメント`）。値は文字列・空・true/false だけ。
- 読めない書き方（anchor・alias・複数行の文字列・タブの字下げ・複数行のリスト項目・重複キー・引用符の無い値の中の `: `）は、推測せず exit 2。
- `<…>` がテンプレートのまま残っている必須の項目も exit 2。`brand:` が無い古い outline は、警告を出して続ける（控えの `brand` は null）。
- 節の id と順は、型の表の `id` 列から取る（`references/types/<型>.md`。`flyer.md` の `poster` のように、見出しに `` `型の名前` `` を書いた表も引く）。outline の `sections` の omit・move・add を、書いた順に当てて、ページにあるべき並びを出す。存在しない id への操作は exit 2。型が「省けない」とした節を omit したら警告。
- 証拠（`message.proofs`）は、positioning の証拠の id・repo の中のパス・`https://` の URL のどれかで書き、ページの `data-proof` も同じ 3 つの書き方で書く。**1 つの `data-proof` は、空白で区切って複数の ref を並べてよい**（`proof-nonempty` と `proof-refs` は、空白で区切った 1 つずつを 1 つの ref として見る。ref の中に空白は書けない）。repo のパスは `パス#項目` と書いてもよい（審査の引き先の読み方は `judging-kit.md`）。ここでは値が空でないかだけを見て、URL は取りに行かない（置き場所の検査も URL の中身は確かめない）。`[ ]` の中の URL に `,` が入るときは引用符で囲む。
- 主の行動の最小の数は、型ファイルの `<!-- outline_check: min_actions=N -->` から取る（無ければ 3）。

## 検査（控えの `checks` の名前）

| 名前 | 見ること |
| --- | --- |
| `sections` | あるべき節がすべてあり、余計な節・重複が無く、`data-section` の順が合う |
| `action` | `data-action` が outline の `action.id` のボタンが、1280px と 375px のそれぞれで、ヘッダー（節の印の外）を除いて見える状態で N 以上。ボタンの文言（`value` か本文）が `action.label` と同じ |
| `overflow` | 1280px と 375px で、横のはみ出しが 0 |
| `images` | 画像がすべて読み込める（遅延読み込みの画像も含めて確かめる） |
| `network` | 宣言していない外のホストへのリクエストが 0（`file:` `data:` `blob:` `about:` 以外は止めて数える）。計測タグのホストは outline の `measurement` で宣言する（「計測の宣言と名前」）。宣言が不完全・宣言したホストが 1280px でも 375px でも呼ばれていない（古い宣言）・未宣言のホストへのリクエストが残る、のどれでも落ちる。宣言したホストへは空の応答を返し（ネットワークへ出さない）、ホストごとの回数を行と控えの `measurement.hosts` に残す |
| `proof-nonempty` | `data-proof` の値がすべて空でない（空白だけも空） |
| `colour-by-name` | 色の書き直しが、custom property の定義の外に無い（下） |
| `core-order` | `--repo` があるとき。使った核が、`ux/design/brand-core.yaml`（記録）→ `ux/design/proposals/brand-core.yaml`（提案）→ 作業フォルダの案、の順で決まっている。repo に核があるのに、作業フォルダに内容の違う `brand-core.yaml` か、提案値の token（記録があるとき）がある＝別の核・新しい色を起こしている、と落ちる |
| `colour-source` | `--repo` があるとき。ページが custom property に定義した色（16 進・`rgb()` など）が、すべて token（`.resolved/web.json`・`tokens/*.tokens.json`）か、決まった核の提案値の token の色にある。無い色（透明度つきを含む）があれば落ちる。**提案の色は 2 か所のどちらからでも取れる**：repo の token（提案の色が既にそこにあれば、`proposals/brand-core.tokens.json` は無い）と、提案の token のファイル。どちらから取ったかは台帳の `brand_core.colour_places`（`repo_tokens`・`core_tokens_file`・`unresolved` の色の数）と `proposal_tokens_file` に残る |
| `number-repeat` | 同じ数＋単位（「72 問」「30 日」「3,000 円」。2 桁以上・小数・% のもの）が **3 節以上**に出ていると落ちる（2 節までは通る。`page_checks.mjs` の `FAIL_AT_SECTIONS` ＝ 3。「この数の節に達したら落とす」の値） |
| `faq-duplicate` | `faq` の節がある型で、`faq` の文（15 字以上）の 3 割 4 分以上かつ 2 つ以上が、別の 1 節の文と 3 文字組の 7 割以上で重なる（ほぼ同じ文）。問いの順や中身の良し悪しは見ない（型の「実務の問いを先に」で、審査員が見る） |
| `line-break` | 見出し（`h1`〜`h3`）の実際の折り返しが、同じ幅で `word-break: auto-phrase` を当てた折り返しと違う（＝句の途中で折れている）。または、ラベルや表の見出しなど、短い文字が 1 文字ずつ折れている（行の 6 割以上が 1 文字）。1280px と 375px で見る。ブラウザが `auto-phrase` を持たなければ見出しは検査せず警告 |
| `decision-facts` | 型が `facts=` で決める事実（`lp` は費用・期間・やめ方・データ・他人の個人情報・運営者・行き先・限界・フォント）が、outline の `facts:` に全部ある。各値は根拠の場所・「提案：質問」・「対象外：理由」のどれかで、空やテンプレートのままは落ちる。**`--repo` があるとき、根拠の場所は実在しなければ落ちる**：positioning の id（`prf-0001`。実在は `infoarch-author check` が見る）・`repo:` を付けた repo のパス（付けない値もパスとして読む。散文は「パスとして実在しない」で落ちる。絶対パス・`..`・repo の外へ出る symlink も落ちる）・`https://` の URL（取りに行かない）。`--repo` が無ければ実在は見ない「提案：」は落とさず数える（控えの `facts`・`blockers.open_facts`）。型が `facts=` を持たなければ検査しない。型の `omit_needs=` がある節（lp の `data`）を省いたとき、その事実（`data`・`third-party-data`）が**どちらも「対象外：理由」**でなければ落ちる（他人の個人情報を扱うのに節が無いページを通さない）。`ask_first=` の事実は、聞く事実の並び（`facts.open_ids`）の先頭に置く |
| `proof-scope` | 型が `proof_scope=` を持つとき、`message.proofs` の各証拠に、outline の `proof_scope` の項目がそろっている。**証拠は `kind` で 2 種類**：`measurement`（既定。調べたこと：`who`・`n`・`when`・`how`）と `decision`（決めた・定義したこと。辞書の項・決定記録：`who`＝決めた人・`when`・`where`＝記録した場所。型の `proof_scope_decision=`）。`- {ref: …, who: …, n: …, when: …, how: …}`／`- {ref: …, kind: decision, who: …, when: …, where: …}`。欠けていれば・知らない `kind` なら落ちる。ページの文が元の範囲より広いかは機械では見えない（審査員が見る） |
| `proof-refs` | 型が `proof_scope=` を持つとき、ページの `data-proof` の ref（複数なら空白で区切った 1 つずつ）が、すべて outline の持つ ref（`message.proofs` と、`facts` の根拠の値）のどれかである。無い ref を指す印は落ちる（`message.proofs` に足して `proof_scope` を書くか、印を直す） |
| `fonts` | `--repo` があるとき。デザインの固定環境（`render-environment.json` の `fonts`・`remote_fonts.families`）が指す web フォントを、build folder に自前で置いている（`@font-face` の読めるファイルがある）。repo にファイルがあるのに置いていなければ落ち（写す元を出す）、repo にファイルが無いホスト指定のフォントは、outline の `facts.fonts` が「提案：…」のときだけ**逸脱として記録**して通る（ledger の `fonts.deviations`、聞く事実に数える）。「提案：」が無ければ落ちる（黙って別の書体にしない）。`file:` のフォントの読み込み失敗があれば落ちる（失敗した読み込みのある描画は無効） |
| `regulated` | 型が `regulated=required` を持つとき（lp・flyer・poster）か、outline に `regulated:` があるとき。`regulated: {field, why}` の `field` が `assets/regulated-fields.json` の id（複数なら `[a, b]`）か `none` で、`why` に理由が 1 行ある。無い・一覧に無い id・`none` と id を並べた・理由が無いと落ちる。決めるまでは規制ありとして扱い、`external-audit` を必須にする（迷ったら規制あり。`persuade-rules.md` の 1） |
| `required-runs` | `--repo` に `ux/design/` があるとき、または規制ありのとき。必須の検査（下）が、`--receipts` の受け取り証ですべて走っている。走っていない・走れなかった・古いページを測ったものは「未測定」（exit 3）、赤は不合格 |

`verdict` は、`draft`（型の `draft_when_open`・`draft_open_total` の線を超えて決まっていない事実がある。lp.md「決まっていない事実が多いとき」）が最優先で、次が `unmeasured`（必須の検査が走っていない）、次に `pass`／`fail`。`judging` は、不合格・未測定なら `blocked`（審査員を立てない。直す前の診断だけは `judging_kit.mjs render --diagnose` で、台帳を書き換えずに回せる。結果の行は `diagnosis-only (machine gate red: …)`）、draft なら `diagnosis-only`（結果の行は `diagnosis-only (draft)`）、それ以外は `allowed`。

警告（落ちない）：`brand:` が無い、`data-proof` が 1 件も無い、outline に無い行動の id、型が「省けない」節の omit、未知のキー、`--repo` が無い、核がどこにも無い、オーナーに聞く事実が残っている、**送り先を約束する文の隣の行動が、どこへもつながっていない**（下）、**ページに生のメールアドレスがあるのに、outline に `raw_contact: {allowed: <理由>}` が無い**（`raw-contact`。`persuade-rules.md` の 5。`reserved` の例示ドメインと、メールでない `@` は数えない。控えの `raw_contact`＝`emails`・`masked`〔伏せた形〕・`allowed`・`reason`）。

**機械で見えないこと**：事実を述べる文に印が付いているか（印の中身が空でないかだけ見る）、文言の良し悪し、見た目。審査員と 9 の段の読み戻しで見る。

## 必須の検査と受け取り証（`required-runs`・`machine_gate`）

`ux/design/` のある repo では、次の 4 つが必須：`pre-build`（`own-web-build` の `preflight.py`。終了コード 1 は警告つきで続行）・`static-audit`（`audit_html.py`）・`render-measure`（`measure_items.py`。`measure_render.mjs` で測り、push 前の ITEMS と同じ判定で項目の検査も見る。LP は profile `lp`）・`jev-text`（Jev の段 2。`claim_gate.mjs page`。描画したページの文を Jev に問い、言い過ぎ・印の無い見本・不利な条件の脱落・禁じた断定の言い方で止まる。終了コード 0 だけが通り、1 は open の所見、**2 は走らなかった（鍵が無い・サービスが落ちている・上限超え）で、合格にしない**）。走らせるときは `required_runs.mjs record` で包み、終了コードをそのまま受け取りつつ、受け取り証を残す。`--page` を付けると、ページの sha256 も残る（ページを直したあとの古い受け取り証は「未測定」）。

```
node scripts/required_runs.mjs record receipts.json pre-build -- python3 <own-web-build>/scripts/preflight.py --repo <repo>
node scripts/required_runs.mjs record receipts.json static-audit --page index.html -- python3 <own-web-build>/scripts/audit_html.py index.html --manifest <repo>/ux/design/.resolved/web.json
node scripts/required_runs.mjs record receipts.json render-measure --page <build folder>/index.html -- \
  python3 <own-web-build>/scripts/measure_items.py index.html --folder <build folder> --profile lp \
  --manifest <repo>/ux/design/.resolved/web.json --environment <repo>/ux/design/render-environment.json \
  --viewports 375,1280 --schemes dark,light
node scripts/required_runs.mjs record receipts.json jev-text --page index.html -- \
  node scripts/claim_gate.mjs page index.html --repo <repo> --execute
node scripts/outline_check.mjs auto outline.yaml index.html --repo <repo> --receipts receipts.json --ledger ledger.json
```

`jev-outline`（段 0。`claim_gate.mjs outline`）は、受け取り証があるときだけ見る条件つきの検査。流したのに赤・未測定なら、組む前の主張が止まっている。

`render-measure` の読み方（上の行は、`<…>` を埋めるだけで動く）：

- **`measure_items.py` で走らせる**：`measure_render.mjs` は項目の検査（`dom:h1-title`・`dom:ol`・`dom:table-align` など）を集めるだけで落とさない。`measure_items.py` は同じ測定のあと、push 前の ITEMS と同じ関数で判定する。`measure_render.mjs` だけの受け取り証は「未測定」（2026-12-08、ここを通った LP が push 前に項目 3 つで落ちた）。
- **ページは build folder の中の相対パス**（`index.html`）。`--folder <build folder>` で、測定が build folder を自分で配る（合成の origin `https://build.invalid`。サーバーは立てず、ポートも使わない。`judging.md` の「ローカルのサーバーも立てない」と両立する）。**`file://` の URL は固定環境で測れない**（フォントを URL で照らすので、自前で置いたフォントが必ず `font-fallback` で赤になる）。`--folder` は `--environment` と一緒に使う。
- **フォントは URL でなく中身の SHA-256 で照らす**：固定環境が固定したファイル（repo のフォント・固定した CDN のファイル）と同じ中身を build folder に自前で置いたページは緑。別の中身は、固定環境が名指す URL に置いても赤（`font-fallback`、`rejected_fonts` の理由は `self-hosted font is not a pinned file`）。`fonts` の検査と同じ基準。
- **`--environment`・`--viewports`・`--schemes` は省かない**：渡した `viewports` と `schemes` が、固定環境の集合と違えば exit 2。原因は 1 行ずつ分かれる（`viewports-mismatch`・`schemes-mismatch`・`fonts-missing`・`fonts-mismatch`・環境の場所・読めない・形の違い。期待と渡した値を並べて出す）。**順序は問わない**：同じ集合なら任意の順で受け取り、実行は固定環境の順で行う（profile `lp` の既定は `375,1280` と `dark,light`）。
- **計測タグのあるページ**は `--measurement-hosts <outline の measurement.hosts>` を足す（詳細は「計測の宣言と名前」）。
- **Playwright の探し方**は `--environment` が固定した版で決まる（`OWN_PLAYWRIGHT_DIR` → project → 端末の共通置き場 `${OWN_PLAYWRIGHT_HOME:-~/.cache/own-playwright}/<版>`。`auto` と同じ順）。自動では入れない。見つからなければ、入れるコマンドを添えて exit 2。

**規制ありのときの `external-audit`**：outline の `regulated` が規制あり（か、決定が無い・壊れている）なら、repo に関係なく `external-audit` も必須になる。外の基準の監査は agent の review（`own-website-audit`）なので、受け取り証は、報告がこのページのものかを確かめる `audit-report` を包んで残す。報告は `own-website-audit` の形（見出し `# Website Audit Report`）で、Target の行に測ったページの sha256 を `page_sha256: <hex>` と書く（`shasum -a 256 index.html`）。報告が無い・見出しが無い・このページの sha256 が無いと終了コード 2（走っていない）。**指摘の `page-text` の所見は、審査の巡の前に片付ける**（下の「監査の所見の記録」）。

```
node scripts/required_runs.mjs record receipts.json external-audit --page index.html -- \
  node scripts/required_runs.mjs audit-report audit.md --page index.html
```

**監査の所見の記録（`audit-dispositions.json`）**：報告の `## Findings` の各所見は `- Id:`（報告の中で一意）と `- Scope:`（`page-text`＝ページの文言で書き手が直せるもの／`other`）を持つ。`audit-report` が読むのはこの 2 行と見出しの `[P0〜P3]` だけ（監査役には、タグは `[P2]` のまま、「継続」「保留」などは題か Evidence に書かせる。括弧の中の注記 `[P3・継続]` は読めるが、読めない所見の見出し・見出しの下に無い `Id`／`Scope` の行があると、読み飛ばさず exit 2 で止める）。`page-text` の所見は、**最新の報告から消えている（直して監査し直した）か、記録に `accepted`・`deferred` と理由で載っている**ときだけ通る。残っていれば exit 1（`external-audit` が赤。`machine_gate.failed` に出て、審査員を立てない）で、開いたままの所見の Id・Scope・理由の有無を標準エラーに出す。`Id`・`Scope` が無い・知らない Scope・Id の重なりは exit 2（走っていない）。`other` は記録を要求しない（手順書の 8 のとおり、直すか保留に積む）。記録は報告の隣の `audit-dispositions.json`（`--dispositions <path>` で別の場所。台帳・受け取り証と同じ作業フォルダに置く）：

```
{"schema": 1, "dispositions": [{"id": "F-1", "title": "<報告の見出しの文>", "state": "accepted", "reason": "<オーナーの判断・保留の理由を 1 行>"}]}
```

`state` は `accepted`・`deferred` だけ（`fixed` は書かない。直した所見は監査し直した報告に載らない）。`title` は、監査し直して同じ Id が別の所見を指したとき、古い記録が新しい所見を隠さないための照合に使う（合わない記録は無かったものとして扱う）。理由が空でも無効。

受け取り証が無い・起動できなかった（終了コード 2）・古い検査は**未測定**：控えの `machine_gate.unmeasured` に名前を書き、`verdict: unmeasured`・`judging: blocked`、exit 3。「走らせなかった」を黙って合格にしない。赤（終了コード 1）は `machine_gate.failed`、exit 1。pre-build の終了コード 1（警告つきで続行）は走って緑なので `status` は `passed` のままだが、`passed` ではなく `machine_gate.passed_with_warnings` に書く（クリーンな合格と読み違えない）。`ux/design/` が無い repo は `not_required`、`--repo` が無ければ `unchecked`（警告）。

## 行動の実際の送り先と、約束した出来事（`dead_actions`・`ungrounded_promises`）

数える行動（`data-action` の `a`。ヘッダーの行動と `button` は数えない。`button` は JS の受け口を見られない）：

- `self-loop`：印（`#id`）の先が、その行動を含む節（か祖先）。自分の節に戻るだけ。
- `empty-target`：印の先に、フォームも入力欄も、外へ出るリンク（`#` でも `javascript:` でもない href）も無い（最後の行動の節が、同じ行動のボタンしか持たない、など）。
- `missing-target`：印の先の id がページに無い。
- `promise-unwired`：行動の本文か隣の文（同じ親の 240 字まで。節の直下に並ぶときは前後の要素）が行き先を約束する言い方（「申し込みフォームが開きます」「購入の画面に進みます」。`page_checks.mjs` の `PROMISE_RE`）で、`href` が空・無い・`#`・`javascript:`。

どれも落とさず、控えの `dead_actions`（`reason` つき）と `blockers.dead_action` に入れ、警告を出す。**送り先の規則は 1 つ**（`persuade-rules.md` の 2）：根拠のある実の行き先はつなぎ、根拠の無い行き先は開いた事実（つながず、約束の文も書かない）。つなぐか、約束の文を外し、リンクを実際の行き先にするまで、出荷の承認依頼を作らない。限界：外へ出るリンクが 1 本でもあれば（たとえば同じ節の規約へのリンク）、`empty-target` には数えない。

行動の隣の文が**約束する出来事**（「オンラインで 30 分ご説明します」「メールで確認します」「2 営業日以内にご連絡します」。`page_checks.mjs` の `EVENT_PROMISE_RE`）に、outline の `facts.action-destination` の根拠（根拠の場所の値）が無いと、控えの `ungrounded_promises` と `blockers.ungrounded_promise` に入れる（出荷の前に止まる）。根拠の場所を書いたときは、その場所に約束の中身があることを審査員と読み戻しで見る（機械は、根拠が書かれているかだけを見る）。

## 色は名前で参照する（`colour-by-name`）

色の値を書いてよいのは、custom property の定義（`--name: …`。`:root` でも `[data-theme]` でも `@media` の中でも）の中だけ。それ以外は名前で参照する。

- 使える：`var(--name)`、`currentColor`、`transparent`、`none`、`inherit`、`url(#id)`、`color-mix(in srgb, var(--a), var(--b))`。
- 違反：`#fff` などの 16 進、`rgb()` `hsl()` `hwb()` `lab()` `lch()` `oklab()` `oklch()` `color()`、色の名前（`red` `white` など。色を取る property だけ見る）、`var(--x, #fff)` の予備の値、inline の `style="--x:#fff"`（定義は 1 か所に置く）。
- 色の名前（custom property）は、token の CSS 名（`--group-name`）か、ブランドの核の役が指す token の名前から取る。核や token に無い色を、ページの側で名前を付けて足さない（足すなら、核の案と提案値の token として足す）。
- 見る場所：`<style>`、`<link rel="stylesheet">` の手元の CSS と `@import`、inline の `style`、SVG の `fill` `stroke` `stop-color` など、CSS の `url(data:image/svg+xml,…)` と `data:` の画像の中。
- 見ない場所：`<meta name="theme-color">`（`var()` を書けない）、JS が付ける色、`<img src="x.svg">` の別ファイルの中、`transparent` 以外の CSS の system color（`Canvas` など）。
- 違反は、先頭 5 件を `ファイル:行 property 値` で出す（全件は控えには入れない。数を出す）。

## 控え（ledger）

`id`・`type`・`brand`・`target`・`tone`・`variant`（`base` と `changes`）・`action`（outline の id と文言）・`message`（`id`・`value`・`proofs`・`compares`）・`expected_sections`・`sections`（`id` と `order`）・`actions`（`id`・`label`・`section`・見えるか）・`proofs`（`section`・本文の頭・`source`）・`proof_sources`・`facts`（決める事実の件数と、聞く id）・`brand_core`（`source`＝`record`・`proposal`・`derived`・`none`・`unchecked`、読んだ token）・`dead_actions`・`ungrounded_promises`・`raw_contact`・`measurement`（`state`＝`none`／`declared`／`invalid`、`hosts`＝宣言したホストごとの `wide`・`narrow` の回数、`reason`・`consent`・`undeclared`・`stale`・`problems`）・`repeated_facts`・`faq`・`proposals`・`samples`・`counts`・`blockers`・`checks`・`warnings`・`ok`、そして `build_status`（`final`／`draft`。**final は「決まっていない事実が線を超えない」だけで、出荷できる意味ではない**）・`ship`（出荷の状態。`state`＝`ready`／`blocked`、`line`＝`ship: blocked (unapproved core 1, proposals 2, samples 1, open facts 1)` の 1 行、`items`。出荷の前に止まるもの（下の `blockers`）と、`verdict` が `pass` でないことを数える。標準エラーの最後の行も同じ）・`draft_reasons`・`machine_gate`（`required`・`passed`・`passed_with_warnings`・`failed`・`unmeasured`・`status`）・`fonts`（`required`・`self_hosted`・`deviations`）・`regulated`（`required`・`state`＝`regulated`／`none`／`missing`／`invalid`・`fields`・`why`・`audit_required`）・`verdict`（`draft`・`unmeasured`・`pass`・`fail`）・`judging`（`allowed`・`diagnosis-only`・`blocked`）。

出荷の前に止まるものは `blockers`：`sample`・`proposal`（`data-sample`・`data-proposal` の数）、`core`（核が提案か作業フォルダの案＝未承認なら 1。記録の承認は `design-author check` が見る）、`dead_action`（つながっていない行動）、`ungrounded_promise`（根拠の無い約束）、`open_facts`（オーナーに聞く事実）。これは検査の合否には入らない。1 つでも残っていれば、出荷の承認依頼を作らない。

## 変種の比較（`--diff`）

A（もと）と B（変種）の控えを比べる。見る軸は 3 つ：`message`（主のメッセージ。`message` の中身と、ページの `data-proof` の引き先）、`sections.order`（共通の節の順）と `sections.presence`（節の有無）、`action.label`（outline とページの文言）。

- B の `variant.changes` に書いた軸の違いは宣言済み。`message` `sections` `action` の頭だけでも、`message.value`・`sections.order` のように細かくも書ける（`sections` は順と有無の両方）。
- 宣言していない軸の違い、または `type`・`brand`・`target`・`tone`・`action.id` の違いがあれば、「宣言していない違いあり」と出して exit 1。
- 宣言したのに違いが見えないとき、B の `variant.base` が A の id と違うときは、警告。
- 控えに入らない文言の違い（見出しや本文）は見えない。ページどうしの差分で記録する（`playbooks/persuade.md`）。

### 配信ビルドの出力を確かめる（`deploy_check.mjs`）

見るのは配信される形（配信ビルドの出力フォルダ）で、ソースの木ではない。ビルドが自前フォントのフォルダなどを落とすと、本番は測った版と違う書体で出るのに、ここまでの検査（ソースと測定の build folder を見る）には映らない。

```
node scripts/required_runs.mjs record receipts.json deploy-layout -- \
  node scripts/deploy_check.mjs <配信ビルドの出力> index.html --repo <repo>
```

`page`（ページが出力にある）・`references`（ページと、手元の CSS を再帰的に読んだ `link`・`script`・`img`/`srcset`・メディア・`url()`・`@import` が指す手元のファイルが、出力に全部ある。根からの `/x` は出力の根に解く。外のホスト・`data:`・`#`・`mailto:`・`<a>` の行き先はファイルとして数えない）・`fonts-bytes`（自前の `@font-face` のファイルが、固定環境が pin した SHA-256 と同じ中身。測った書体と同じバイト）。`--repo`（か `--environment <render-environment.json>`）が無ければ fonts-bytes は確かめられず、終了コード 3（未確認。合格にしない）。0 合格／1 落ちた／2 入力エラー。受け取り証を残すと、`outline_check` の控えはその結果に拘束される（赤なら `machine_gate.failed`。残さなければ要求しない）。

### 変種を作るとき（A/B）

もとの outline を写し、`variant.base` にもとの id、`variant.changes` に変える所を書く（`message.value`・`sections.order`・`sections.presence`・`action.label`）。変えてよいのは、主のメッセージ・節（順と有無）・行動の文言。それぞれ 8 の検査を通し、控えを比べる：

```
node scripts/outline_check.mjs --diff ledgerA.json ledgerB.json
```

宣言していない違いがあれば「宣言していない違いあり」と出て、exit 1。比較の報告にもそう書く。見出しや本文だけの違いは控えに入らないので、ページどうしの差分で記録する。

### 計測の宣言と名前

計測タグ（タグマネージャー・解析。外のホストのスクリプトと noscript の iframe など）を持つページは、outline に宣言する。宣言の無い外へのリクエストは `network` が落とす。

```yaml
measurement:
  hosts: [tags.example.com]   # ページが呼ぶホスト。小文字の裸のホスト名を 1 つずつ（スキーム・パス・ポート・ワイルドカード・IP は不可）
  reason: <なぜ計測するか・誰が決めたか 1 行>
  consent: <同意・告知を書いた場所：公開済みのポリシーの記事の URL・repo のパス。「提案：…」は不可>
```

- **ホストは完全一致**（サブドメインは別のホスト）。宣言が通す範囲を狭く保つため、ワイルドカードは使えない。タグが実際に呼ぶホストを 1 つずつ書く。
- **3 つとも要る**。`reason`・`consent` が無い、`consent` が場所でない、ホストが裸のホスト名でないと宣言は無効で、そのホストへのリクエストも未宣言として落ちる。`--repo` があれば `consent` の repo のパスは実在しなければ落ちる（根拠の読み方は `facts` と同じ 1 つ）。
- **使わないホストは宣言しない**：どの幅でも呼ばれない宣言は古い宣言として落ちる。この検査が見るのは読み込み時の通信だけで、同意の後に読み込むタグのホストは見えない（宣言しない。同意の仕組みは `reason` に書く）。
- **描画にも同じ宣言を渡す**：`measure_items.py`・`measure_render.mjs` に `--measurement-hosts <a,b>`（`--environment` と一緒に。outline の `hosts` と同じ値）。宣言したホストは空の応答を返してネットワークへ出さず（測定がタグに左右されない）、回数を報告の `measurement` に残す。宣言していない外のホストは止めて、失格 `undeclared-remote-request`。push 前の描画には、`validation.json` の `urls[]` の行（その URL を描く行。トップレベルではない）に `measurement_hosts: [<同じホスト>]` を書く（書かないと、push 前の描画はタグをネットワークへ出す）。outline と行の 2 つは、`infoarch-author check`（push 前の L0 でも走る）が同じ集合かを突き合わせ、片方だけのホストと書き方の不正を名指しで落とす（`IA_MEASUREMENT_HOSTS_DRIFT`・`IA_MEASUREMENT_HOSTS_MALFORMED`）。outline に `measurement` が無いなら宣言なしで、行にホストがあれば食い違い。`static-audit`（`audit_html.py`）はホストを見ないので、宣言したタグでは止まらない。

イベントの名前は id だけから作る。節が見られた：`<outline の id>.<節の id>.view`。主の行動が押された：`<outline の id>.<行動の id>.click`（どの節のボタンかは、property の `section` に入れる）。

**タグマネージャーにつなぐ**（ベンダーに依らない書き方。設定画面の操作はそのツールの文書に従う）：ページはイベントを dataLayer 風の配列に積む。例：`(window.dataLayer ||= []).push({event: '<outline の id>.<行動の id>.click', section: '<節の id>'})`。タグマネージャー側で、そのイベント名をトリガーに取り、送り先のタグを発火させる。名前は id だけから作るので、見出しや本文を直しても計測は壊れない。送り先のホストは `measurement.hosts` に書く。

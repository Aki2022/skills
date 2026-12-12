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
node scripts/repo_checks.mjs run --repo <repo> --receipts <receipts.json> [--contexts <json>]
node scripts/repo_checks.mjs discover --repo <repo> [--gh]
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
| `hero-fields` | 型が `hero=required` を持つとき（lp）。outline の `hero`（`authority`・`offer`・`cta_microcopy`・`ad_keywords`）と `ad_traffic` が、型の求めどおりにそろう。**値は根拠の id か「対象外：理由」**：書いていない・「対象外」に理由が無い（`none` だけも同じ）・`authority` が 2 つ以上・outline の `message.proofs` にも根拠のある `facts` にも無い id・「提案：」のままの事実を頼る `offer`／`cta_microcopy` は落ちる。`ad_traffic` が有料の種類（`listing` など）なら `ad_keywords` が 1 つ以上要る（広告を使わないと決めたなら「対象外：理由」）。チラシ・ポスターは型が求めないので走らない（`references/types/lp.md` の「最初の画面の項目」） |
| `hero-trust-strip` | 同上。`trust_strip.cue`（trust-strip にだけ置く手がかり）が `hero.authority` と同じ手がかりなら落ちる（`facts` の id と、その id が立つ根拠の ref は同じ手がかりと見る）。`trust_strip` を書いていなければ見られず、警告が出る |
| `hero-authority`・`hero-offer` | 同上。`authority`（`offer`）が根拠の id なら、`hero` 節の中に `data-hero-authority`（`data-hero-offer`）の印の付いた行があり、**1280px・375px の両方で見え**、**その要素自身の `data-proof`**（祖先のは数えない）が宣言した根拠を含む。同じ根拠を引く別の行・印の無い行（ボタンの文言など）では満たさない。失敗の文は、足す印・付ける `data-proof` の値・今の `data-proof` を言う。「対象外」なら何も求めない（印があれば古い宣言として警告）。限界：outline の ref に `#項目` を書けないので、多くの項を持つファイル全体を宣言したときは、印は「この行がそうだ」という宣言までしか証明しない（`references/types/lp.md` の「印が証明しないこと」） |
| `hero-microcopy` | 同上。`cta_microcopy` が事実の id を挙げているとき、`hero` 節の中に `data-cta-microcopy` の印のある見える 1 行が、1280px と 375px のそれぞれにある。**数字を含む行は `data-proof` を持ち、その ref は、宣言した id の根拠だけ**（言えない約束・別の根拠を借りた数を落とす）。ボタンの隣にあるか・最初の画面に収まるかは描画の検査（`fold-microcopy`・`microcopy-distance`） |
| `message-match` | 同上。`hero.ad_keywords` があるとき、**宣言したキーワードの全部**（各キーワードの全部の語）が、`hero` 節の見える文（`innerText`）に、1280px でも 375px でも出ている。1 つでも欠ければ落ち、失敗の文は欠けたキーワードと幅を 1 つずつ名指す。この LP の広告が約束していないキーワードは書かない（書くと、ここで永遠に落ちる）。正規化：NFKC・小文字・文字と数字以外（空白・改行・記号）を除く。語は空白で区切って、順は問わない。別の節にだけある語は数えない。キーワードが無ければ走らない（広告を使わないと宣言したページに、検査は要らない） |
| `required-runs` | `--repo` に `ux/design/` があるとき、または規制ありのとき。必須の検査（下）が、`--receipts` の受け取り証ですべて走っている。走っていない・走れなかった・古いページを測ったものは「未測定」（exit 3）、赤は不合格 |

`verdict` は、`draft`（型の `draft_when_open`・`draft_open_total` の線を超えて決まっていない事実がある。lp.md「決まっていない事実が多いとき」）が最優先で、次が `unmeasured`（必須の検査が走っていない）、次に `pass`／`fail`。`judging` は、不合格・未測定なら `blocked`（審査員を立てない。直す前の診断だけは `judging_kit.mjs render --diagnose` で、台帳を書き換えずに回せる。結果の行は `diagnosis-only (machine gate red: …)`）、draft なら `diagnosis-only`（結果の行は `diagnosis-only (draft)`）、それ以外は `allowed`。

警告（落ちない）：`brand:` が無い、trust-strip 節があるのに outline に `trust_strip` が無い（hero の権威との重複を見られない）、hero の知らないキー、`hero.cta_microcopy`・`hero.authority`・`hero.offer` が「対象外」なのにページの hero に `data-cta-microcopy`・`data-hero-authority`・`data-hero-offer` の印がある、`data-proof` が 1 件も無い、outline に無い行動の id、型が「省けない」節の omit、未知のキー、`--repo` が無い、核がどこにも無い、オーナーに聞く事実が残っている、**送り先を約束する文の隣の行動が、どこへもつながっていない**（下）、**ページに生のメールアドレスがあるのに、outline に `raw_contact: {allowed: <理由>}` が無い**（`raw-contact`。`persuade-rules.md` の 5。`reserved` の例示ドメインと、メールでない `@` は数えない。控えの `raw_contact`＝`emails`・`masked`〔伏せた形〕・`allowed`・`reason`）。

**機械で見えないこと**：事実を述べる文に印が付いているか（印の中身が空でないかだけ見る）、文言の良し悪し、見た目。審査員と 9 の段の読み戻しで見る。

## 必須の検査と受け取り証（`required-runs`・`machine_gate`）

`ux/design/` のある repo では、次の 4 つが必須：`pre-build`（`own-web-build` の `preflight.py`。終了コード 1 は警告つきで続行）・`static-audit`（`audit_html.py`）・`render-measure`（`measure_items.py`。`measure_render.mjs` で測り、push 前の ITEMS と同じ判定で項目の検査も見る。LP は profile `lp`）・`jev-text`（Jev の段 2。`claim_gate.mjs page`。描画したページの文を Jev に問う。**参考の検査**：Jev の所見は止めず（終了コード 0）、止めるのは機械の所見（数・引用・引き先）と昇格した種類だけで、それは終了コード 1。**2 は走らなかった（鍵が無い・サービスが落ちている・上限超え・途中まで）で、受け取り証は `advisory_not_run`：出荷は止めないが、`outline_check.mjs` の警告と ship の行に「Jev 未実行」と出す**）。走らせるときは `required_runs.mjs record` で包み、終了コードをそのまま受け取りつつ、受け取り証を残す。`--page` を付けると、ページの sha256 も残る（ページを直したあとの古い受け取り証は「未測定」）。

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

`jev-text` が `partial: N of M judged`（終了コード 2）で止まったら、長いページの途中。同じ行をもう一度流す（`--execute` で、台帳に無い分だけが問われる）。全部そろうまで受け取り証は未測定のまま。

`jev-outline`（段 0。`claim_gate.mjs outline`）は、受け取り証があるときだけ見る条件つきの検査で、同じく参考：走らなかったら「Jev 未実行」、赤（終了コード 1）なら、組む前の主張に機械の所見か、昇格した種類の所見が残っている。

昇格の決まり（`blocking_kinds`・人が付けたラベルの測定・precision 0.8 以上・正例 20 件以上）は `judging.md` の「段階の審査」。昇格していない種類の Jev の所見は、`jev-report.json` に残り、審査員に「見る場所」として渡るだけ。

`render-measure` の読み方（上の行は、`<…>` を埋めるだけで動く）：

- **lp の最初の画面の検査**（profile `lp`。`measure_render.mjs` が持つ。product-ui は当てない）：`fold-visual`（主の絵が最初の画面に半分以上見える。**印は `data-hero-visual`。無ければ `hero` 節の中でいちばん大きい絵。見つからないのは失格**）・`fold-microcopy`（`data-cta-microcopy` の 1 行が最初の画面に収まる。印があるときだけ）・`hero-image-weight`（警告。主の絵が重い・古い形式）・`microcopy-distance`（警告。1 行がボタンから遠い。**`fold-microcopy` が落ちたときは測らない**。印が無い・ボタンが見つからないときも）。要約には、失格・警告のほかに「最初の画面の行」として、通った行（`✓`。絵の見つけ方は `via mark`＝`data-hero-visual`／`via largest image in hero`）と、評価しなかった行（`-` と理由）が出る：何も出ない「失格なし」を、走ったことの証拠にする。閾値は `own-design-author` の `measurement-profiles.json`、理由は `measurement-thresholds.md`。マニフェストが古いとき（`stale manifest; rerun L0`）は、変わった入力の相対パスと、記録の hash → 今の hash（先頭 12 桁）を添える（IA の実装そのものが変わったときの `IA resolver changed` は、マニフェストが実装の hash を 1 つにまとめて持つので、どのファイルかは言えない）。

- **`measure_items.py` で走らせる**：`measure_render.mjs` は項目の検査（`dom:h1-title`・`dom:ol`・`dom:table-align` など）を集めるだけで落とさない。`measure_items.py` は同じ測定のあと、push 前の ITEMS と同じ関数で判定する。`measure_render.mjs` だけの受け取り証は「未測定」（2026-12-08、ここを通った LP が push 前に項目 3 つで落ちた）。
- **ページは build folder の中の相対パス**（`index.html`）。`--folder <build folder>` で、測定が build folder を自分で配る（合成の origin `https://build.invalid`。サーバーは立てず、ポートも使わない。`judging.md` の「ローカルのサーバーも立てない」と両立する）。**`file://` の URL は固定環境で測れない**（フォントを URL で照らすので、自前で置いたフォントが必ず `font-fallback` で赤になる）。`--folder` は `--environment` と一緒に使う。
- **フォントは URL でなく中身の SHA-256 で照らす**：固定環境が固定したファイル（repo のフォント・固定した CDN のファイル）と同じ中身を build folder に自前で置いたページは緑。別の中身は、固定環境が名指す URL に置いても赤（`font-fallback`、`rejected_fonts` の理由は `self-hosted font is not a pinned file`）。`fonts` の検査と同じ基準。
- **`--environment`・`--viewports`・`--schemes` は省かない**：渡した `viewports` と `schemes` が、固定環境の集合と違えば exit 2。原因は 1 行ずつ分かれる（`viewports-mismatch`・`schemes-mismatch`・`fonts-missing`・`fonts-mismatch`・環境の場所・読めない・形の違い。期待と渡した値を並べて出す）。**順序は問わない**：同じ集合なら任意の順で受け取り、実行は固定環境の順で行う（profile `lp` の既定は `375,1280` と `dark,light`）。
- **計測タグのあるページ**は `--measurement-hosts <outline の measurement.hosts>` を足す。CSP が計測ホストを広いワイルドカードで通しているときは、種類も渡す（`--measurement-host-kinds <outline の measurement.host_kinds>`。詳細は「計測の宣言と名前」）。
- **Playwright の探し方**は `--environment` が固定した版で決まる（`OWN_PLAYWRIGHT_DIR` → project → 端末の共通置き場 `${OWN_PLAYWRIGHT_HOME:-~/.cache/own-playwright}/<版>`。`auto` と同じ順）。自動では入れない。見つからなければ、入れるコマンドを添えて exit 2。

**規制ありのときの `external-audit`**：outline の `regulated` が規制あり（か、決定が無い・壊れている）なら、repo に関係なく `external-audit` も必須になる。外の基準の監査は agent の review（`own-website-audit` の **route モード**。外部の規則だけを見る。マーケ・分かりやすさ・CTA・視覚の崩れ・証拠に対する言い過ぎは、Jev の段と審査員が見る）なので、受け取り証は、報告がこのページのものかを確かめる `audit-report` を包んで残す。報告は `own-website-audit` の `references/report-format.md` の形（見出し `# Website Audit Report`、Summary に `page_sha256: <hex>`（`shasum -a 256 index.html`）・`Mode: route`・`Overall status`）。報告が無い・見出しが無い・このページの sha256 が無いと終了コード 2（走っていない）。**止める所見は、審査の巡の前に片付ける**（下）。

```
node scripts/required_runs.mjs record receipts.json external-audit --page index.html -- \
  node scripts/required_runs.mjs audit-report audit.md --page index.html [--json gate.json] [--owner-md owner.md]
```

**監査の所見と記録（`audit-dispositions.json`）**：報告の `## Findings` の各所見は、見出しの `[P0〜P3]` と、`- Id:`（報告の中で一意）・`- Blocks-ship: yes|no`（この成果物の出荷を止めるか）・`- Fix-in: page|site-config|product|legal`（直す場所）・`- Rule:`（法令・審査基準・規格）・`- Quote:`（問題の文言そのまま。無い要素なら、それが要る場所）・`- Category:`（Compliance／SEO／Accessibility／Technical Measurement のどれか）を持つ。`audit-report` の読み方：

- **止める（exit 1）のは、`Blocks-ship: yes` と P0・P1（直す場所を問わない）。** `Blocks-ship: no` は止めず、記録も要らない（直す場所ごとに「この成果物の外」へ回る。`references/ship-report.md`）。
- **走っていない（exit 2）**：欄が無い・知らない値／P0・P1 なのに `Blocks-ship: no`（矛盾。黙って通さず、黙って止めもしない）／`Mode: route` でない／範囲の外の Category（Marketing・Design UX）／`Not ready` なのに止める所見が無い／読めない見出し・見出しの下に無い欄の行（`[P3・継続]` のような括弧の中の注記は読める。タグは `[P2]` のまま、「継続」「保留」は題か Evidence に書かせる）。
- **止める所見が通るのは、最新の報告から消えている（直して監査し直した）か、記録に `accepted`・`deferred` と理由で載っているとき。** 開いたままなら exit 1（`external-audit` が赤。`machine_gate.failed` に出て、審査員を立てない）で、Id・Fix-in・理由を標準エラーに出す。
- **記録は内容の鍵で照らす**：鍵は `rule` と `quote` を、空白・記号・全角半角・大文字小文字を無視してそろえた組。Id と題は鍵に入れない。3 つの場合：① 所見の Id が振り直された・題が変わった（rule と quote は同じ）→ 記録が続き、黙って開き直さない。② 別の所見が、前に記録された所見の Id や題を使い回した（quote か rule が違う）→ 記録は効かず、その所見は開く。隠さない。③ 続く所見の `Rule` の書き方が変わった → 鍵が違うので開く（安全側。再監査の監査役に前回の報告を渡し、続く所見の `Rule`・`Quote` をそのまま写させる）。記録の `rule`・`quote` が無ければ exit 2（鍵が作れない記録は、どの所見も隠せない）。

```
{"schema": 1, "dispositions": [{"rule": "<所見の Rule>", "quote": "<所見の Quote>", "state": "accepted", "reason": "<オーナーの判断・保留の理由を 1 行>", "id": "F-1", "title": "<人が読むための控え>"}]}
```

`state` は `accepted`・`deferred` だけ（`fixed` は書かない。直した所見は監査し直した報告に載らない）。理由が空でも無効。記録は報告の隣の `audit-dispositions.json`（`--dispositions <path>` で別の場所。台帳・受け取り証と同じ作業フォルダ）。この報告のどの所見にも合わない記録は、標準エラーに名指しして数えない。

**再監査**：外部監査は、整えた本文に 1 回だけ流す。直したあとの再監査は、監査役に前回の報告と本文の差分を渡し、ゲートに `--prev-report <前回の報告> --prev-page <前回のページ>`（組で渡す）を足す。止めるのは、前回から続く開いた所見と、**変わった本文の新しい止める所見**と、**P0・P1**（いつ見つかっても）だけ。前回の報告に無く、**変わっていない本文**（引用が前のページにも今のページにもある。8 文字未満の引用は証拠にしない）に新しく見つかった止める所見は、P2・P3 なら止めずに「遅れて見つかった」と名指しして標準エラーに出し、`--json` の `late` と `--owner-md` に載せる（オーナーに見せる。黙って落とさない）。

**前回の報告が古い形式のとき**（`Rule`・`Quote`・`Blocks-ship`・`Fix-in` などの欄が無い）：内容の鍵が取れないので、引き継ぎは適用しない。`--prev-report` を外さず渡してよい。入力エラー（exit 2）にはしない。標準エラー・`--json` の `previous_report`（`status: legacy-no-carry-over`）・`--owner-md` の「注記」に「前回の報告は古い形式で、引き継ぎを適用していない」と出し、今回の止める所見は**すべて開いている**扱い（初回の監査と同じ。「遅れて見つかった」の扱いも無い）。今回の報告の欄の不備は exit 2 のまま。前回の報告が監査の報告でない（見出しが無い）・ファイルが無いときも exit 2。

**古い記録（`rule`・`quote` の無い `audit-dispositions.json`）の移行**：ゲートは緩めない（rule・quote の無い記録は形の不備で exit 2）。次で新しいファイルを作り、人が確かめてから `audit-dispositions.json` にする：

```
node scripts/required_runs.mjs audit-dispositions-migrate --report <今の報告.md> --dispositions <古い記録.json> --out <新しいファイル.json>
```

今の報告の所見のうち、記録の `id` が同じもの（記録に題があって今の題と違うなら、id の使い回しかもしれないので題で探す）か、題（内容の鍵と同じ正規化）が同じものが**1 つに決まるときだけ**、その `Rule`・`Quote` を足す（全角は半角に正規化した形。内容の鍵は同じ）。`state`・`reason` はそのまま。足した記録に `matched_by`（`id`・`title`・もとから持っていたものは `kept`）を付ける。結べなかった記録（0 件・複数・id の使い回しの疑い）は標準エラーに一覧し（exit 1）、新しいファイルの `migration.unmatched` に理由つきで残して、ゲートの `dispositions` には入れない（その所見は開いたまま＝安全側）。`--out` が既にあれば書かない（exit 2。上書きしない）。

**`--json` と `--owner-md`**：`--json` は分類（`open`・`recorded`・`late`・`non_blocking_by_fix_in`）、`--owner-md` はオーナーに見せる塊（`references/ship-report.md`）を書く。

### 配信ビルドの出力を確かめる（`deploy_check.mjs`）

見るのは配信される形（配信ビルドの出力フォルダ）で、ソースの木ではない。ビルドが自前フォントのフォルダなどを落とすと、本番は測った版と違う書体で出るのに、ここまでの検査（ソースと測定の build folder を見る）には映らない。

```
node scripts/required_runs.mjs record receipts.json deploy-layout -- \
  node scripts/deploy_check.mjs <配信ビルドの出力> index.html --repo <repo> --measurement-hosts <outline の measurement.hosts をカンマ区切り。宣言が無ければ none> [--measurement-host-kinds <outline の measurement.host_kinds を host=kind のカンマ区切りに>] [--project-root <配信設定のある folder>] [--site-origin <https://サイトの origin>]
```

静的な 1 ページ（配信ビルドの工程が無い）は、repo に置く build folder をそのまま出力として流す。**流す前に出力の中のファイルを `git add` する**（`tracked` は git の index を見る）。

`page`（ページが出力にある）・`references`（ページと、手元の CSS を再帰的に読んだ `link`・`script`・`img`/`srcset`・メディア・`url()`・`@import` が指す手元のファイルが、出力に全部ある。根からの `/x` は出力の根に解く。外のホスト・`data:`・`#`・`mailto:`・`<a>` の行き先はファイルとして数えない）・`fonts-bytes`（自前の `@font-face` のファイルが、固定環境が pin した SHA-256 と同じ中身。測った書体と同じバイト）。`--repo`（か `--environment <render-environment.json>`）が無ければ fonts-bytes は確かめられず、終了コード 3（未確認。合格にしない）。同じ歩きで、出荷の前に機械で見られる 4 つ（レビューが 1 件ずつ見つけていたもの）も見る：`links`（手元の `<a href>` の行き先が出力にある。ファイル・`dir/`（その中の index.html）・クリーン URL（`name` → `name.html`）のどれかで解ける。外のホスト・`mailto:`・`#` は数えない。**このサイト自身の origin の絶対 URL（`https://<site>/privacy.html`）は手元のリンクとして確かめる**：origin は canonical から取り、`--site-origin` で足せる（canonical が無い・絶対 URL でないページ用。両方あれば両方が自分の origin）。canonical も `--site-origin` も無いのに絶対 URL のリンクがあるときは、自分のページか外かを分けられないので未確認（exit 3）。origin が分かっていて手元のリンクが 0 件なのに外のリンクがあるときは、合格のまま**警告**を標準エラーと控えの `warnings` に出す（外のサイトへのリンクだけのページもありうるので、止めない。自分のページへのリンクの書き方が origin とずれていないか見る）。`references` の絶対 URL はまだ外として数える）・`head-meta`（canonical が 1 つで絶対 URL、`og:title`・`og:url`・`og:image` がある。canonical・`og:url`・`og:image`（あれば `twitter:image`）が同じ origin＝サイトの中を指し、共有画像のファイルが出力にある）・`csp-hosts`（CSP の宣言元は 3 つ：ページの `<meta http-equiv="Content-Security-Policy">`・出力の `_headers`（このページの道に当たる区画）・**project root の `firebase.json` の `hosting` の `headers`**（`hosting` は 1 つの object でも配列でもよい。配列は、`public` がこの出力を指す target だけを見て、どれも指さなければ全 target を掛ける。`source` の glob は `**`・`*`・`?`・`{a,b}`・`@(a|b)` を読み、`/index.html` などこのページが配信される道に当たるものだけを掛ける。読めない書き方は未確認）。宣言した計測ホストを塞いでいなければ合格。**種類（script・connect・img）を宣言していないホスト**は、`script-src`（`script-src-elem`・`default-src` の鎖）が通す（名指し・ワイルドカード・制限なしのどれでも）か、`connect-src`・`img-src` がそのホスト（か `*.親`）を**名指し**していれば通る。`script-src` が塞いでいて、`connect-src`・`img-src` の `*`・`https:` のようなワイルドカード**だけ**が通しているホストは、合格にせず未確認（exit 3。理由にホストとワイルドカードを書く）：ワイルドカードは他のどのホストも通すので、そのホストを通す意思の証拠にならず、どの種類に使うホストかも分からない。**種類を宣言すると確かめられる**（「計測の宣言と名前」の `host_kinds`、`--measurement-host-kinds <host=kind,…>`）：宣言した種類の鎖だけを見て（script→`script-src-elem`・`script-src`・`default-src`／connect→`connect-src`・`default-src`／img→`img-src`・`default-src`）、その鎖のワイルドカードも通す。鎖が塞いでいれば落ちる（他の種類の directive では救わない）。複数の種類は全部が通ること。**「CSP は宣言されていない」と言うのは、既知の宣言元をすべて見たあとだけ**（見た宣言元を detail に書く）。project root に `vercel.json`・`netlify.toml`・`staticwebapp.config.json`・`customHttp.yml`・`.htaccess` のどれかがあり、`Content-Security-Policy` の語を含むなら、この検査はその形式を読まないので未確認（exit 3。計測ホストが無ければ `none`）。語を含まなければ宣言していないと分かる。CSP があるのに `--measurement-hosts` が無ければ未確認）。project root は `--project-root` で指す。指さなければ出力フォルダから上へ、配信設定を持つ最初の folder（repo の root まで。repo の外なら出力の 1 つ上まで）を探す。複数のサイトを持つ repo で別のサイトの設定を拾うときだけ指す。repo の外の管理画面で付けるヘッダは見えない・`tracked`（ページと、参照するファイル・共有画像が git の index にある。ディスクにあるだけを通さない。git の作業ツリーの外なら未確認。出力フォルダそのものが `.gitignore` の対象＝ビルドの成果物なら、対象外と報告に書く）。**警告 `output-in-tree`**（合格のまま・控えの `warnings` と標準エラー）：出力フォルダが repo の作業ツリーの**中**（root そのものではない）にあり、git に載っていないファイル（追跡されていない・無視されている）を含むとき。`.gitignore` は「走査されない」ではない（生成器の content の glob などは読まない）ので、手元でビルドし直した結果が CI のクリーンな checkout と違って見える。警告にした理由：ツリーの中の出力は正当な場合がある（追跡された静的サイトが典型で、全部追跡済みなら CI の checkout にも同じ物があるので警告しない）。失敗にしないのは、真の守りが下の `repo_checks.mjs`（クリーンな checkout）だから。何も言わないのは、手元のツリーで流して誤解する人が出るから。出力はツリーの外にビルドするか、repo の必須 check をクリーンな checkout で流す。0 合格／1 落ちた／2 入力エラー（ホスト・`--site-origin` の書き方が悪い、`--project-root` が folder でない、など）／3 未確認。受け取り証を残すと、`outline_check` の控えはその結果に拘束される（赤なら `machine_gate.failed`。残さなければ要求しない）。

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
  host_kinds: {tags.example.com: script, collect.example.net: connect}   # 任意。ホストごとの種類。script（タグを読む）・connect（送り先）・img（画像ピクセル）。複数は [connect, img]
```

- **ホストは完全一致**（サブドメインは別のホスト）。宣言が通す範囲を狭く保つため、ワイルドカードは使えない。タグが実際に呼ぶホストを 1 つずつ書く。
- **3 つとも要る**。`reason`・`consent` が無い、`consent` が場所でない、ホストが裸のホスト名でないと宣言は無効で、そのホストへのリクエストも未宣言として落ちる。`--repo` があれば `consent` の repo のパスは実在しなければ落ちる（根拠の読み方は `facts` と同じ 1 つ）。
- **`host_kinds`（任意）は、CSP が計測ホストを広いワイルドカードで通しているときに書く**：タグマネージャーのホストを `script-src` が名指しし、送り先だけのホストを `connect-src https:` が通す、という書き方は正当だが、`hosts` だけではどの種類か分からず、`deploy_check` の `csp-hosts` は未確認（exit 3）になる。種類を書き、`--measurement-host-kinds <host=kind,…>`（複数の種類は `host=script+connect`）で渡すと、その種類の鎖だけを見て確かめる。キーは `hosts` の中のホストだけ・種類は `script`・`connect`・`img` のどれか（違うと宣言が無効）。`hosts` の集合は変わらないので、`validation.json` の `measurement_hosts` との突き合わせ（`IA_MEASUREMENT_HOSTS_DRIFT`）は影響を受けない。outline とフラグの 2 つは、`hosts` と `--measurement-hosts` と同じく、書く人が揃える。
- **使わないホストは宣言しない**：どの幅でも呼ばれない宣言は古い宣言として落ちる。この検査が見るのは読み込み時の通信だけで、同意の後に読み込むタグのホストは見えない（宣言しない。同意の仕組みは `reason` に書く）。
- **描画にも同じ宣言を渡す**：`measure_items.py`・`measure_render.mjs` に `--measurement-hosts <a,b>`（`--environment` と一緒に。outline の `hosts` と同じ値）。宣言したホストは空の応答を返してネットワークへ出さず（測定がタグに左右されない）、回数を報告の `measurement` に残す。宣言していない外のホストは止めて、失格 `undeclared-remote-request`。push 前の描画には、`validation.json` の `urls[]` の行（その URL を描く行。トップレベルではない）に `measurement_hosts: [<同じホスト>]` を書く（書かないと、push 前の描画はタグをネットワークへ出す）。outline と行の 2 つは、`infoarch-author check`（push 前の L0 でも走る）が同じ集合かを突き合わせ、片方だけのホストと書き方の不正を名指しで落とす（`IA_MEASUREMENT_HOSTS_DRIFT`・`IA_MEASUREMENT_HOSTS_MALFORMED`）。outline に `measurement` が無いなら宣言なしで、行にホストがあれば食い違い。`static-audit`（`audit_html.py`）はホストを見ないので、宣言したタグでは止まらない。

イベントの名前は id だけから作る。節が見られた：`<outline の id>.<節の id>.view`。主の行動が押された：`<outline の id>.<行動の id>.click`（どの節のボタンかは、property の `section` に入れる）。

**タグマネージャーにつなぐ**（ベンダーに依らない書き方。設定画面の操作はそのツールの文書に従う）：ページはイベントを dataLayer 風の配列に積む。例：`(window.dataLayer ||= []).push({event: '<outline の id>.<行動の id>.click', section: '<節の id>'})`。タグマネージャー側で、そのイベント名をトリガーに取り、送り先のタグを発火させる。名前は id だけから作るので、見出しや本文を直しても計測は壊れない。送り先のホストは `measurement.hosts` に書く。

## repo 自身の必須 check（`repo-checks`・`scripts/repo_checks.mjs`）

**起きたこと**（実際の LP の run。製品名・文面は載せない）：機械の門（pre-build・static-audit・render-measure・deploy-layout・outline_check）がすべて緑で「出荷できる」と言ったあと、repo 自身の必須 CI check が merge のあとで落ちた。repo は生成物（CSS など）を commit していて、CI は「commit した生成物が、新しくビルドした結果と同じ」を見る。新しいページの文や inline style の語を、生成器の content の glob が拾い、commit した生成物が古くなっていた。路は repo 自身の check を一度も走らせていなかった。手元の木で走らせても誤解を招いた：deploy_check のために手元でビルドした出力フォルダが生成器の glob の中にあり、手元の再ビルドは CI のクリーンな checkout と違う結果になる。

**決めたこと**：ship の行が ready になるには、**commit する木そのもの**で repo の必須 check が通った証拠が要る。木は、**クリーンな checkout（追跡されていないファイルも、ビルド出力も無い）**に取り出して流す。証拠が無ければ ready と言わない。コマンドは repo が宣言する（道具名・パス・パッケージマネージャーをここに書かない）。

### 宣言（repo の `ux/repo-checks.json`。パスは `own-design-author` の `layer-paths.json` の `repo_checks`）

repo が自分の CI の必須 check を写して書き、commit する。**必須**：無ければ止まって「宣言する」と言う（黙って通さない）。必須 check を持たない repo は、`none` に理由を書いて明示する。

```
{
  "schema": 1,
  "checks": [
    {"id": "<kebab-case>", "ci": "<写している CI の check 名>", "setup": [["<argv>"]], "run": ["<argv>"], "timeout_seconds": 1800}
  ],
  "uncovered": [{"context": "<ローカルでは走らせられない必須 status check>", "reason": "<理由>"}]
}
```

- `run`・`setup` は **argv の配列**（shell の文字列にしない。shell が要るなら `["sh", "-c", "…"]`）。`setup` は `run` の前に同じ checkout で順に流す準備（依存の取得など）。**ネットワークは、宣言が `setup` に書いたものだけが行う**（路は何も入れない）。
- `{"schema": 1, "none": "<理由>"}` は、必須 check を持たない repo だけ。理由が空なら宣言として通さない。`checks` と同時には書けない。
- **宣言が無いとき**：路は止まる。次に、`discover` が出す CI の手がかりから、CI が実際に走らせるコマンドを写して宣言を**書く**（推測しない。写せない・workflow が無いときだけ、オーナーに聞く）。`none` は、オーナーの言葉か repo の記録に理由があるときだけ（路が勝手に書かない）。
- 見つからなければ、`discover` が手がかりを出す（`node scripts/repo_checks.mjs discover --repo <repo> [--gh]`）：`.github/workflows` の job と run の行、`--gh` で branch protection・ruleset の必須 status check（`gh api`）。**手がかりで、宣言ではない**。読めなければ `unreadable` と理由を出し、空の一覧を作らない。

### 流す（`repo_checks.mjs run`）

```
node scripts/repo_checks.mjs run --repo <repo の root> --receipts receipts.json [--contexts contexts.json] [--logs <dir>] [--heartbeat <秒>] [--keep]
```

- **木の選び方（`git commit` が記録する木＝HEAD に add 済みの変更を足したもの。index の木）**。commit は要らない（承認の前に流せる）。流すのは `git worktree add --detach` の一時 checkout に、その木を重ねたもの：追跡されていないファイル・無視されているファイル（手元のビルド出力）は入らず、CI の checkout と同じ形になる。commit 済みの木だけにしなかったのは、路が「出荷の承認の前」に走らせる必要があるため。作業ツリーのまま流さないのは、今回の事故の元だから。
- 一時 checkout は終わりに消す（`--keep` で残す）。repo の index・作業ツリーは変えない。宣言も、その木の中のものを読む（作業ツリーにだけある宣言は宣言ではない。`git add`）。
- コマンドは `CI=true` で、一時 checkout を cwd に流す。1 件が赤でも、残りは流す（全部の結果を 1 回で見せる）。`timeout_seconds`（既定 1800）を超えたら止めて赤。起動できないコマンドも赤（飛ばさない）。
- **進捗（標準エラーだけ）**：check が 15 分かかっても黙っていると、固まったように見えて止められてしまう。そこで標準エラーに、check ごとに「開始」の行（その check の log のパスつき）と「終了」の行（終了コードと経過秒。時間切れなら「時間切れ」）を出す。走っている間は `--heartbeat <秒>`（既定 60。小数可。`0` で出さない）ごとに「実行中 <id>（run・5分0秒経過）」の行を出す。`run` か `setup` のどちらを流しているかも書く。
  - check 自身の出力は、今までどおり log に書くだけで、端末には流さない。長い check は、開始の行の log を `tail -f` で見られる（log は流れながら書かれる）。log に進捗の行は入らない。
  - 標準出力と受け取り証には何も足さない。受け取り証の形も、木のハッシュとの結びつきも、これまでと同じ。
- **受け取り証**（`--receipts` の `repo-checks`）：`tree`（木のハッシュ）・`head`・`declaration_sha256`・`mode`（`checks`／`none`）・各 check の `exit_code`・`stage`（`setup`／`run`）・`log`（log のパス。既定は receipts のフォルダの `repo-checks-logs/<木の先頭 12 桁>/<id>.log`）。`record` ではなくこのコマンドが書く（木に結ぶため）。走れなかったとき（exit 2）も書き、前の緑を置き換える。
- 終了コード：0 全部緑（か理由つきの none）／1 赤の check がある・必須 status check に対応する宣言が無い／2 走れなかった（宣言が無い・壊れている・git の作業ツリーでない・commit が無い）。

### 必須 status check との突き合わせ（`--contexts`）

宣言が、CI の必須 check から外れていても気づけるようにする。`discover --gh` が読む名前（文字列の配列／`{"contexts": […]}`／`{"checks": [{"context": …}]}`）を渡すと、全部が、どれかの check の `ci` か `uncovered` に入っていなければ赤（exit 1。`none` の repo に必須 check があっても赤）。渡さなければ受け取り証は `contexts: not-checked` で、ship の行に「突き合わせ未実施」と出る（止めないが、黙らない）。branch protection が無い・読めない repo は、読めなかったと報告に書く（`discover` の `unreadable`）。

### ship の行（`outline_check.mjs`・`required_runs.mjs` の `repoChecksGate`）

`outline_check.mjs … --repo <repo> --receipts receipts.json` が、今 commit する木のハッシュと受け取り証を突き合わせる。**`required-runs`（審査員の前の機械の門）には入れない**：審査は、ページを repo に置く前に走る。ship の止める項目で、ledger の `repo_checks`・`blockers.repo_checks`、ship の行の `repo checks <状態>` に出る。

| 状態 | 意味 | ship |
| --- | --- | --- |
| `passed` | この木の受け取り証があり、宣言した check がすべて 0（か理由つきの none） | 止めない |
| `missing` | 受け取り証が無い（`repo_checks.mjs` が書いたものでなければ数えない） | blocked |
| `stale` | 別の木の受け取り証（ページ・outline・生成物を直したあと）／測ったあとに、追跡ファイルが add されないまま編集された（`commit -a` は入れるが、測ったのは add 済みの木） | blocked |
| `failed` | 赤の check・必須 status check に対応する宣言が無い | blocked |
| `unmeasured` | 走れなかった（宣言が無い・壊れている、など）／受け取り証が自分と矛盾している | blocked |
| `unchecked` | `--repo` が無い・git の作業ツリーでない | blocked |

出荷の承認依頼の前に流し、**commit する前の最後の add のあとで流し直す**（木が変わると古くなる）。限界：路が確かめるのは**この木**で、base ブランチと merge した結果ではない（merge のあとの CI は別の木を見る）。宣言した check が CI の check と同じ範囲かは、`--contexts` の突き合わせが名前の一致までしか見ない。

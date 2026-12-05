---
title: outline と組んだページの検査と控え（scripts/outline_check.mjs）
---

# outline と組んだページの検査と控え

outline とページを突き合わせて、機械の門を通し、控え（ledger）を書き出す。A/B と計測は、この控えの id を指す。

```
node scripts/outline_check.mjs <playwright の dir か auto> <outline.yaml> <page.html> [--design <repo>/ux/design] [--ledger ledger.json]
node scripts/outline_check.mjs --diff <ledgerA.json> <ledgerB.json>
```

- **Playwright の探し方は 1 つ**：第 1 引数に `auto`。`own-design-author` の `playwright_runtime.mjs`（ほかの skill と同じ）が、`OWN_PLAYWRIGHT_DIR` → project（`INFOARCH_PLAYWRIGHT_DIR`、無ければ実行 dir とその祖先の `node_modules`）→ 端末の共通置き場（`${OWN_PLAYWRIGHT_HOME:-~/.cache/own-playwright}/<版>`。版は `--design` の `render-environment.json` が固定）の順に探す。**自動では入れない**：見つからなければ、入れるコマンドを添えたエラーで止まる（exit 2）。人が 1 度だけ入れる。dir を直接渡す書き方は、その dir だけを見る。
- Python が要る道具（`infoarch-author`・`design-author`・`own-web-build` の L0）は、PyYAML と jsonschema のある interpreter を `DESIGN_AUTHOR_PYTHON` で選ぶ。無ければ止まる（自動で入れない・手作業に切り替えない）。
- `--design <repo の ux/design>`：ブランドの核の出どころと、ページの色の検査（下の `core-order`・`colour-source`）に要る。渡さなければそれらは検査せず、警告と、控えの `brand_core.source: unchecked` に残る（黙って緑にしない）。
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

## outline の読み方

- `assets/outline.template.yaml` が使う書き方だけを読む（`key: value`、入れ子、`- 項目`、`[a, b]`、`{k: v}`、引用符、行末の ` # コメント`）。値は文字列・空・true/false だけ。
- 読めない書き方（anchor・alias・複数行の文字列・タブの字下げ・複数行のリスト項目・重複キー・引用符の無い値の中の `: `）は、推測せず exit 2。
- `<…>` がテンプレートのまま残っている必須の項目も exit 2。`brand:` が無い古い outline は、警告を出して続ける（控えの `brand` は null）。
- 節の id と順は、型の表の `id` 列から取る（`references/types/<型>.md`。`flyer.md` の `poster` のように、見出しに `` `型の名前` `` を書いた表も引く）。outline の `sections` の omit・move・add を、書いた順に当てて、ページにあるべき並びを出す。存在しない id への操作は exit 2。型が「省けない」とした節を omit したら警告。
- 証拠（`message.proofs`）は、positioning の証拠の id・repo の中のパス・`https://` の URL のどれかで書き、ページの `data-proof` も同じ 3 つの書き方で書く。ここでは値が空でないかだけを見て、URL は取りに行かない（置き場所の検査も URL の中身は確かめない）。`[ ]` の中の URL に `,` が入るときは引用符で囲む。
- 主の行動の最小の数は、型ファイルの `<!-- outline_check: min_actions=N -->` から取る（無ければ 3）。

## 検査（控えの `checks` の名前）

| 名前 | 見ること |
| --- | --- |
| `sections` | あるべき節がすべてあり、余計な節・重複が無く、`data-section` の順が合う |
| `action` | `data-action` が outline の `action.id` のボタンが、1280px と 375px のそれぞれで、ヘッダー（節の印の外）を除いて見える状態で N 以上。ボタンの文言（`value` か本文）が `action.label` と同じ |
| `overflow` | 1280px と 375px で、横のはみ出しが 0 |
| `images` | 画像がすべて読み込める（遅延読み込みの画像も含めて確かめる） |
| `network` | 外のネットワークへのリクエストが 0（`file:` `data:` `blob:` 以外は止めて数える） |
| `proof-nonempty` | `data-proof` の値がすべて空でない |
| `colour-by-name` | 色の書き直しが、custom property の定義の外に無い（下） |
| `core-order` | `--design` があるとき。使った核が、`ux/design/brand-core.yaml`（記録）→ `ux/design/proposals/brand-core.yaml`（提案）→ 作業フォルダの案、の順で決まっている。repo に核があるのに、作業フォルダに内容の違う `brand-core.yaml` か、提案値の token（記録があるとき）がある＝別の核・新しい色を起こしている、と落ちる |
| `colour-source` | `--design` があるとき。ページが custom property に定義した色（16 進・`rgb()` など）が、すべて token（`.resolved/web.json`・`tokens/*.tokens.json`）か、決まった核の提案値の token の色にある。無い色（透明度つきを含む）があれば落ちる |
| `number-repeat` | 同じ数＋単位（「72 問」「30 日」「3,000 円」。2 桁以上・小数・% のもの）が 3 節以上に出ていない（`page_checks.mjs` の `MAX_SECTIONS_PER_FACT`） |
| `faq-duplicate` | `faq` の節がある型で、`faq` の文（15 字以上）の 3 割 4 分以上かつ 2 つ以上が、別の 1 節の文と 3 文字組の 7 割以上で重なる（ほぼ同じ文）。問いの順や中身の良し悪しは見ない（型の「実務の問いを先に」で、審査員が見る） |
| `line-break` | 見出し（`h1`〜`h3`）の実際の折り返しが、同じ幅で `word-break: auto-phrase` を当てた折り返しと違う（＝句の途中で折れている）。または、ラベルや表の見出しなど、短い文字が 1 文字ずつ折れている（行の 6 割以上が 1 文字）。1280px と 375px で見る。ブラウザが `auto-phrase` を持たなければ見出しは検査せず警告 |
| `decision-facts` | 型が `facts=` で決める事実（`lp` は費用・期間・やめ方・データ・運営者・行き先・限界）が、outline の `facts:` に全部ある。各値は根拠の場所・「提案：質問」・「対象外：理由」のどれかで、空やテンプレートのままは落ちる。「提案：」は落とさず数える（控えの `facts`・`blockers.open_facts`）。型が `facts=` を持たなければ検査しない |

警告（落ちない）：`brand:` が無い、`data-proof` が 1 件も無い、outline に無い行動の id、型が「省けない」節の omit、未知のキー、`--design` が無い、核がどこにも無い、オーナーに聞く事実が残っている、**送り先を約束する文の隣の行動が、どこへもつながっていない**（下）。

**機械で見えないこと**：事実を述べる文に印が付いているか（印の中身が空でないかだけ見る）、文言の良し悪し、見た目。審査員と 9 の段の読み戻しで見る。

## 送り先の約束と、行動の実際の送り先（`dead_actions`）

`data-action` の行動（`a`）の本文か隣の文（同じ親の 240 字まで。節の直下に並ぶときは前後の要素）が、行き先を約束する言い方（「申し込みフォームが開きます」「購入の画面に進みます」「〜のページへ移ります」など。`page_checks.mjs` の `PROMISE_RE`）で、その行動の `href` が空・無い・`#`・`javascript:`・同じページの印（その先に入力欄が無い）のときに数える。落とさず、控えの `dead_actions` と `blockers.dead_action` に入れ、警告を出す（作業フォルダの間は送り先をつながない決まりと両立させるため）。`button` は JS の受け口を見られないので判定しない。つなぐか、約束の文を外すまで、出荷の承認依頼を作らない。

## 色は名前で参照する（`colour-by-name`）

色の値を書いてよいのは、custom property の定義（`--name: …`。`:root` でも `[data-theme]` でも `@media` の中でも）の中だけ。それ以外は名前で参照する。

- 使える：`var(--name)`、`currentColor`、`transparent`、`none`、`inherit`、`url(#id)`、`color-mix(in srgb, var(--a), var(--b))`。
- 違反：`#fff` などの 16 進、`rgb()` `hsl()` `hwb()` `lab()` `lch()` `oklab()` `oklch()` `color()`、色の名前（`red` `white` など。色を取る property だけ見る）、`var(--x, #fff)` の予備の値、inline の `style="--x:#fff"`（定義は 1 か所に置く）。
- 色の名前（custom property）は、token の CSS 名（`--group-name`）か、ブランドの核の役が指す token の名前から取る。核や token に無い色を、ページの側で名前を付けて足さない（足すなら、核の案と提案値の token として足す）。
- 見る場所：`<style>`、`<link rel="stylesheet">` の手元の CSS と `@import`、inline の `style`、SVG の `fill` `stroke` `stop-color` など、CSS の `url(data:image/svg+xml,…)` と `data:` の画像の中。
- 見ない場所：`<meta name="theme-color">`（`var()` を書けない）、JS が付ける色、`<img src="x.svg">` の別ファイルの中、`transparent` 以外の CSS の system color（`Canvas` など）。
- 違反は、先頭 5 件を `ファイル:行 property 値` で出す（全件は控えには入れない。数を出す）。

## 控え（ledger）

`id`・`type`・`brand`・`target`・`tone`・`variant`（`base` と `changes`）・`action`（outline の id と文言）・`message`（`id`・`value`・`proofs`・`compares`）・`expected_sections`・`sections`（`id` と `order`）・`actions`（`id`・`label`・`section`・見えるか）・`proofs`（`section`・本文の頭・`source`）・`proof_sources`・`facts`（決める事実の件数と、聞く id）・`brand_core`（`source`＝`record`・`proposal`・`derived`・`none`・`unchecked`、読んだ token）・`dead_actions`・`repeated_facts`・`faq`・`proposals`・`samples`・`counts`・`blockers`・`checks`・`warnings`・`ok`。

出荷の前に止まるものは `blockers`：`sample`・`proposal`（`data-sample`・`data-proposal` の数）、`core`（核が提案か作業フォルダの案＝未承認なら 1。記録の承認は `design-author check` が見る）、`dead_action`（つながっていない行動）、`open_facts`（オーナーに聞く事実）。これは検査の合否には入らない。1 つでも残っていれば、出荷の承認依頼を作らない。

## 変種の比較（`--diff`）

A（もと）と B（変種）の控えを比べる。見る軸は 3 つ：`message`（主のメッセージ。`message` の中身と、ページの `data-proof` の引き先）、`sections.order`（共通の節の順）と `sections.presence`（節の有無）、`action.label`（outline とページの文言）。

- B の `variant.changes` に書いた軸の違いは宣言済み。`message` `sections` `action` の頭だけでも、`message.value`・`sections.order` のように細かくも書ける（`sections` は順と有無の両方）。
- 宣言していない軸の違い、または `type`・`brand`・`target`・`tone`・`action.id` の違いがあれば、「宣言していない違いあり」と出して exit 1。
- 宣言したのに違いが見えないとき、B の `variant.base` が A の id と違うときは、警告。
- 控えに入らない文言の違い（見出しや本文）は見えない。ページどうしの差分で記録する（`playbooks/persuade.md`）。

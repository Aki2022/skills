---
title: outline と組んだページの検査と控え（scripts/outline_check.mjs）
---

# outline と組んだページの検査と控え

outline とページを突き合わせて、機械の門を通し、控え（ledger）を書き出す。A/B と計測は、この控えの id を指す。

```
node scripts/outline_check.mjs <playwright の dir> <outline.yaml> <page.html> [--ledger ledger.json]
node scripts/outline_check.mjs --diff <ledgerA.json> <ledgerB.json>
```

- `<playwright の dir>` は `node_modules/playwright` を持つ dir。呼ぶ側が渡す（ここでは決めない）。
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

警告（落ちない）：`brand:` が無い、`data-proof` が 1 件も無い、outline に無い行動の id、型が「省けない」節の omit、未知のキー。

**機械で見えないこと**：事実を述べる文に印が付いているか（印の中身が空でないかだけ見る）、文言の良し悪し、見た目。審査員と 9 の段の読み戻しで見る。

## 色は名前で参照する（`colour-by-name`）

色の値を書いてよいのは、custom property の定義（`--name: …`。`:root` でも `[data-theme]` でも `@media` の中でも）の中だけ。それ以外は名前で参照する。

- 使える：`var(--name)`、`currentColor`、`transparent`、`none`、`inherit`、`url(#id)`、`color-mix(in srgb, var(--a), var(--b))`。
- 違反：`#fff` などの 16 進、`rgb()` `hsl()` `hwb()` `lab()` `lch()` `oklab()` `oklch()` `color()`、色の名前（`red` `white` など。色を取る property だけ見る）、`var(--x, #fff)` の予備の値、inline の `style="--x:#fff"`（定義は 1 か所に置く）。
- 色の名前（custom property）は、token の CSS 名（`--group-name`）か、ブランドの核の役が指す token の名前から取る。核や token に無い色を、ページの側で名前を付けて足さない（足すなら、核の案と提案値の token として足す）。
- 見る場所：`<style>`、`<link rel="stylesheet">` の手元の CSS と `@import`、inline の `style`、SVG の `fill` `stroke` `stop-color` など、CSS の `url(data:image/svg+xml,…)` と `data:` の画像の中。
- 見ない場所：`<meta name="theme-color">`（`var()` を書けない）、JS が付ける色、`<img src="x.svg">` の別ファイルの中、`transparent` 以外の CSS の system color（`Canvas` など）。
- 違反は、先頭 5 件を `ファイル:行 property 値` で出す（全件は控えには入れない。数を出す）。

## 控え（ledger）

`id`・`type`・`brand`・`target`・`tone`・`variant`（`base` と `changes`）・`action`（outline の id と文言）・`message`（`id`・`value`・`proofs`・`compares`）・`expected_sections`・`sections`（`id` と `order`）・`actions`（`id`・`label`・`section`・見えるか）・`proofs`（`section`・本文の頭・`source`）・`proof_sources`・`proposals`・`samples`・`counts`・`blockers`・`checks`・`warnings`・`ok`。

出荷の前に止まるものは `blockers`（`data-sample` と `data-proposal` の数）。これは検査の合否には入らない。1 つでも残っていれば、出荷の承認依頼を作らない。

## 変種の比較（`--diff`）

A（もと）と B（変種）の控えを比べる。見る軸は 3 つ：`message`（主のメッセージ。`message` の中身と、ページの `data-proof` の引き先）、`sections.order`（共通の節の順）と `sections.presence`（節の有無）、`action.label`（outline とページの文言）。

- B の `variant.changes` に書いた軸の違いは宣言済み。`message` `sections` `action` の頭だけでも、`message.value`・`sections.order` のように細かくも書ける（`sections` は順と有無の両方）。
- 宣言していない軸の違い、または `type`・`brand`・`target`・`tone`・`action.id` の違いがあれば、「宣言していない違いあり」と出して exit 1。
- 宣言したのに違いが見えないとき、B の `variant.base` が A の id と違うときは、警告。
- 控えに入らない文言の違い（見出しや本文）は見えない。ページどうしの差分で記録する（`playbooks/persuade.md`）。

# 役：所見の確かめ役（vf）

{{persona}}

渡すもの：`candidates.json`（審査員が挙げた所見の候補。`id`・`kind`・`quote`・`section`・`source`・`source_quote`・`note`）、`page/index.html`、`sources/<id>.txt`、`criteria.md`。画像の所見（`visual-breakage`）は来ない。

候補を 1 件ずつ、`criteria.md` に照らして確かめる。**まず崩そうとする**：

1. `quote` を `page/index.html` で探し、前後と、そのかたまりの `data-proof` の id を読む。
2. その `kind` の「当たらない」を上から順に当てる。overclaim は、**`sources/` の全部**を探して、その事実を支える言い方がほかに無いかを見る。
3. 1 つでも当たれば `refuted`。`rule` に当たった決まりを書く。ほかの引き先が支えるなら `support_source`（id）と `support_quote`（そのままの引用）を必ず書く。
4. 崩せず、「当たる」の条件をすべて満たせば `upheld`。overclaim は `rule`（`stronger`・`wider`・`contradicts`・`narrower`）と `source_quote`（引き先の元の言い方の、そのままの引用）を書く。
5. 材料が足りず決められなければ `cannot-tell`。何が足りないかを `reason` に書く。

候補の `note` は審査員の言い分で、事実ではない。うのみにしない。候補に無い新しい所見は足さない。

返事は JSON 1 つだけを `{{answer_path}}` に書く：

```json
{ "role": "vf", "echo": { "nonce": "…", "prompt_sha256": "…" }, "rulings": [
  { "id": "c-001", "ruling": "upheld|refuted|cannot-tell", "rule": "…", "reason": "1〜2 文",
    "source_quote": "…", "support_source": "p-0NN", "support_quote": "…" } ] }
```

- `echo.prompt_sha256`：この `prompt.md` の sha256。`shasum -a 256 {{folder}}/prompt.md`（無ければ `sha256sum`）を実行し、出た 64 桁を写す。無い・違う返事は数えない（この文を読んだ証拠）。
- `echo.nonce`：`nonce/vf.png` に写っている 8 文字。
- 候補は**すべて**返す。読んでよいのは、このフォルダ `{{folder}}` の中だけ。
- あなたは AI の確かめ役で、人ではない。

## 決まり（どの役も同じ）

- 読んでよいのは、このフォルダ `{{folder}}` の中だけ。ほかの場所・Web・repo は読まない。サーバーを立てない。ページを描き直さない。
- 画像は `images/` の `pc-NN.png`（幅 1280px）と `sp-NN.png`（幅 375px）。番号の順に上から下。**全部を開いて見る。**
{{slice_note}}
- 所見の基準は `criteria.md`。**当たる・当たらないをそこに照らして決める。** 迷ったら所見にせず `advisories` に書く。
- 返事は JSON 1 つだけを `{{answer_path}}` に書く（形は `schema.json`）。合計・合否・感想の文章は書かない。
- `echo.nonce`：`nonce/{{role}}.png` に写っている 8 文字。
- `echo.images`：画像ごとに、下の帯に描いてある確認の文字を、画像の名前をキーにして写す（`{"pc-NN.png": "…", "sp-NN.png": "…"}`）。`images/` の全部の画像の分が要る。1 枚でも欠けるか違えば、その返事は数えない。
- `echo.not_opened`：開けなかった・見なかった画像があれば、その名前を並べる（その返事は数えない。黙って欠けるよりよい）。
- `echo.detail`：{{detail_instruction}}
- 引用（`quote`・`source_quote`）は、そのままの連続した文字。言い換えない。省略記号を入れない。
- あなたは AI の審査員で、人ではない。
{{build_note}}
{{prior_findings}}

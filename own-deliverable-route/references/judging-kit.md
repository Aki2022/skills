---
title: 審査の道具（judging_kit.mjs）
---

# 審査の道具

`scripts/judging_kit.mjs`（コマンド）と `scripts/judging_lib.mjs`（判定の部分）。方針・役・判定の決め方は `references/judging.md`。値（役・所見の種類・線・禁止の置き場・基準ページの置き場）は `assets/judging-policy.json`。終了コード：**0** 続けてよい（render 成功・echo 一致・`ready`・`calibrated` か基準なし）／**1** 無効・`ready` でない・照合に失敗／**2** 入力エラー・描画が無効・審査を始められない。

## 置き場の並び

```
judge-pack/                  render の出力
  images/pc-NN.png sp-NN.png   ← 審査員に渡す（ad にはこれと nonce/ad.png だけ）
  nonce/ad.png mk.png tg.png r1.png   ← 役ごとに 1 枚。その役にだけ渡す
  identity.json echo-key.json page-text.txt   ← 調整役のもの。渡さない
  proof-map.json handout.json                  ← handout が足す（調整役のもの）
handout/                     handout の出力
  page/index.html              ← mk・tg・r1 に渡す
  sources/p-001.txt …          ← mk にだけ渡す
judging/<役>-<n>.json        審査員の返事（1 ファイル＝別の agent の 1 回の採点）
calibration/<基準の id>/pack/ と judging/   基準ページごとの、上と同じ並び
```

## render

`render <playwright の dir か auto> <page.html> <out-dir> [--ledger ledger.json] [--diagnose] [--repo <repo>] [--slice <px>]`

- file: の URL で、1280px と 375px を縦に切って `images/` に置く。外へのリクエスト・読めない画像・読めないフォント（**宣言されただけで使われない書体も、読み込みを試して**）があれば `VOID.json` を書いて exit 2。
- `identity.json`：題名・最初の見出し・ページの sha256・節の id（`sections`）・画像の名前（`images`）・`mode`・`state_label`。
- `echo-key.json`：役ごとの確認コード（`nonce`）と、「N 番目の見出し」（`detail_index`・`detail`）。見出しは役ごとに別（見出しが 4 つ以上あるとき）。確認コードの画像が `nonce/<役>.png`。
- 台帳が `blocked` なら始めない（exit 2）。`--diagnose` を付けると、台帳を書き換えず、`mode: diagnosis-only`・`state_label` に状態を書いて描く。`state_label` は台帳から：`diagnosis-only (machine gate red: <失敗した検査・未測定・落ちた check>)`／`diagnosis-only (draft)`／両方なら `diagnosis-only (draft; machine gate red: …)`。

## handout・verify-handout・lookup

- `handout <page.html> <pack-dir> <out-dir> [--repo <repo>]`：ページが `identity.json` のページと同じ sha256 でなければ拒む。`data-proof` の値（repo のパス・positioning の id・URL）を、**引き先ごとに** `p-001`… に置き換え、HTML コメントを除く。対応表は `pack/proof-map.json`（調整役のもの）、作った HTML の sha256 は `pack/handout.json`。`--repo` を付けると、`sources/<id>.txt` に引き先の中身（上限 `source_cap_bytes`）を置く（URL は名前だけ。取りに行かない）。
- `verify-handout <pack-dir> <handout.html>`：作ったときの sha256 と一致するか、`identity.json` のページから作ったものか、repo のパス・id の引き先が HTML に残っていないか。全部を報告し、1 つでも悪ければ exit 1。
- `lookup <pack-dir> <proof-id> --repo <repo>`：引き先の中身を出す。拒む：絶対パス・`~`・`..`・repo の外を指す symlink・`off_limits`（`ux/build/`・`ux/infoarch/directions/`。置き場は `layer-paths.json` から取る）。positioning の id は、その項目だけを出す。

## 審査員の返事と decide

返事の形は `assets/judge-output.schema.json`。`decide <judging-dir> --pack <pack-dir> [--repo] [--calibration] [--prev] [--out]` は、次の順で数える。

1. **echo**：返事の `echo` が、その役の確認コード（大文字小文字・空白・`-` は無視。1 文字違えば無効）と見出し（Dice 係数 0.8 以上。画像から読んだ小さな読み違いは許す）に合うか。合わなければ `void_scorings`。その返事の所見は数えない。
2. **形と点の説明**（ad・mk・tg）：項目がそろい、0〜4 の整数、3 に `missing_for_4`、2 以下に `evidence`、0 に所見。**r1** は、ページの節（`identity.sections`）をすべて覆い、知らない節を含まない。足りなければ `invalid_scorings`（点は数えない。所見は証拠があれば数える）。審査員が書いた `verdict`・合計・`round` などは `ignored_fields` に出して無視する。
3. **所見の検査**：種類がその役に許されているか、場所（`quote`・`section`・`image`）があるか、`quote` がページ（`page-text.txt`）にそのままあるか、節・画像・引き先の id が実在するか。`overclaim` は `quote`・`source`・`source_quote` が要る。通らなければ `rejected_findings`（理由つき）。
4. **まとめる**：所見は（kind・引用か節）で重複をまとめる（引用は一方が他方を含めば同じ。8 文字以上）。`basis`：`two-scorings`（2 回以上の採点が報告）／`mechanical`（引用がページにある。`overclaim` は、`--repo` の引き先の中に `source_quote` がある）。どちらかあれば `confirmed_findings`、無ければ `unconfirmed_findings`。画像の所見に `mechanical` は無い。`r1` の `lost` の節は `unclear-section` の所見になり、節がページにあるので `mechanical`。`--repo` が無ければ `overclaim` は機械で確かめられない（`notes` に書く）。
5. **参考値**（`roles.<役>.profile`）：項目ごとに有効な採点の**中央値**、`total` はその和、`min_item` は中央値の最小、`spread` は採点どうしの合計の幅。参考の線を割ると `below_advisory` に理由が出る。`reader.sections.<節>` は読みごとの `readings` と `split`（読みが割れたか）。
6. **判定**：`not-ready`（確定した所見あり）→ `incomplete`（有効な採点が 2 回に満たない役がある）→ `ready`。`--pack` の `mode` が `diagnosis-only` なら `verdict: diagnosis-only`（`would_be` に上の判定）。較正が `failed` なら `verdict: void`。`--prev` を渡すと、`vs_previous`（解消・新規・残った所見の件数、役ごとの参考値の差、`stalled`）が付く。

結果の行（`label`）：`ready — calibrated (…)`／`not ready: 確定した所見 N 件 — uncalibrated: …`／`void: uncalibrated: …`／`diagnosis-only (…): would be …`。exit 0 は `ready` だけ。`ready — uncalibrated: no owner reference` も exit 0 だが、行にそう書く。

## calibrate・reference add

- `calibrate <reference-set.json> <calibration-dir> [--repo <repo>] [--out calibration.json]`（`--repo` だけなら一覧は `<repo>/ux/judging/reference-set.json`）。基準ページごとに `<calibration-dir>/<id>/pack` と `judging` を、`decide` と同じ関数で判定する。一覧が無い・空なら `state: no-reference`（exit 0。行は `uncalibrated: no owner reference`）。審査されていない基準があれば `failed`（`not judged`）。`--repo` があれば、審査したページが記録したページと同じかも見る。結果に `rubric_sha` を残し、`decide` は物差しが変わっていたら `uncalibrated: rubric changed since calibration`（`stale`）と書く。
- `reference add <reference-set.json> --id <id> --page <repo の中のパス> --judgement acceptable|not-acceptable --owner-words <オーナーの言葉> --judged-on YYYY-MM-DD [--repo <repo>]`：言葉・日付・判断のどれかが欠ければ記録しない（exit 2）。同じ id は拒む。`Owner-reference: <id> <judgement> <日付>` の 1 行を出す（commit メッセージか PR 本文に書く）。

## 確かめていないこと（この道具が見ないもの）

- 所見が本当に言い過ぎか（`quote` がページにあることと、`source_quote` が引き先にあることは見る。言い過ぎかどうかは審査員の判断）。
- 審査員が別の agent か（返事の `echo` は、渡した材料を見たことを示すが、役ごとに別の agent かは示さない）。
- 基準ページの HTML が、審査のあとに変わっていないか（`--repo` を渡したときだけ）。

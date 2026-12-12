---
title: 審査の道具（judging_kit.mjs）
---

# 審査の道具

`scripts/judging_kit.mjs`（コマンド）と `scripts/judging_lib.mjs`（判定の部分）。方針・役・判定の決め方は `references/judging.md`。値（役・所見の種類・線・禁止の置き場・基準ページの置き場）は `assets/judging-policy.json`。終了コード：**0** 続けてよい（render 成功・echo 一致・`ready`・`calibrated` か基準なし）／**1** 無効・`ready` でない（`unverified` を含む）・照合に失敗／**2** 入力エラー・描画が無効・審査を始められない。

## 置き場の並び

```
judge-pack/                  render の出力
  images/pc-NN.png sp-NN.png   ← 審査員に渡す（ad にはこれと nonce/ad.png だけ）。下の帯に画像の名前・確認の文字・続く先
  nonce/ad.png mk.png tg.png r1.png vf.png   ← 役ごとに 1 枚。その役にだけ渡す（vf は確かめ役）
  identity.json echo-key.json page-text.txt   ← 調整役のもの。渡さない
  proof-map.json handout.json                  ← handout が足す（調整役のもの）
handout/                     handout の出力
  page/index.html              ← mk・tg・r1 に渡す
  sources/p-001.txt p-001.2.txt …   ← mk にだけ渡す（長い引き先は分けてある）
briefing/                    brief の出力
  jobs.json                    ← 立てる仕事の一覧（id・role・model・folder・prompt・answer）
  <役>-<n>/                    ← 審査員 1 人の作業フォルダ（渡すものと prompt.md。下の「brief」）
  answers/<役>-<n>.json        審査員の返事（1 ファイル＝別の agent の 1 回の採点。decide に渡すフォルダ）
verifier/                    candidates の出力
  vf-1/                        ← 確かめ役の作業フォルダ（candidates.json・page/・sources/・criteria.md・nonce/vf.png・prompt.md）
  candidates-key.json jobs.json   ← 調整役のもの（確かめ役に渡さない）
  answers/vf-1.json            確かめ役の返事
calibration/<基準の id>/pack/ と judging/   基準ページごとの、上と同じ並び
```

## render

`render <playwright の dir か auto> <page.html> <out-dir> [--ledger ledger.json] [--diagnose] [--repo <repo>] [--slice <px>]`

- file: の URL で、1280px と 375px を縦に切って `images/` に置く。切り方は policy の `slice`：高さ `height_px`（`--slice` で変えられる）、隣どうしの重なり `overlap_px`、下の帯 `code_band_px`。最後の画像が足す新しい中身が `min_tail_px` に満たなければ、前の画像に足す（その画像は `height_px` より高くなる。重なりは変わらない）。帯（ページの外）に、画像の名前・画像ごとの確認の文字（`echo.image_code_length` 文字）・続く先（`↓ pc-03 に続く`／`ページの終わり`）を描く。左にも帯（幅 `mark_gutter_px`。ページの外）を足し、見出し（h1〜h3）の頭の高さに番号の印 `#1`・`#2`…（番号は 1280px の見出しの並び。`detail_index` と同じ）を描く。横に並んだ見出し（頭の高さの差が `mark_px` 未満）には描かない。写す見出しは印のある見出しから選ぶ（1 つも無ければ止まる）。画像の幅は 1280＋`mark_gutter_px`（375px も同じ）。外へのリクエスト・読めない画像・読めないフォント（**宣言されただけで使われない書体も、読み込みを試して**）があれば `VOID.json` を書いて exit 2。
- `identity.json`：題名・最初の見出し・ページの sha256・節の id（`sections`）・画像の名前（`images`）・切り方（`slice`）・ページの高さ（`page_height`）・見出しの印（`heading_marks`：`gutter_px` と、画像ごとの `n`・`y`）・`mode`・`state_label`。`slice` か `heading_marks` が無い pack は `brief` が拒む（この版の render で描き直す）。
- `echo-key.json`：役ごとの確認コード（`nonce`）と、写す見出し（`detail_index`＝左の帯の印 `#N` の番号・`detail`）。見出しは役ごとに別（見出しが足りるとき）。どの役も、数え違えない先頭の数個（policy の `echo.detail_index_max`。`ad` は 3、ほかは 6）から選ぶ。確かめ役 `vf` は確認コードだけ（見出しは無い）。確認コードの画像が `nonce/<役>.png`（`vf.png` を含む）。`images`：画像の名前ごとの確認の文字（帯にだけ描く。文字でプロンプトに書かない）。
- 台帳が `blocked` なら始めない（exit 2）。`--diagnose` を付けると、台帳を書き換えず、`mode: diagnosis-only`・`state_label` に状態を書いて描く。`state_label` は台帳から：`diagnosis-only (machine gate red: <失敗した検査・未測定・落ちた check>)`／`diagnosis-only (draft)`／両方なら `diagnosis-only (draft; machine gate red: …)`。

## handout・verify-handout・lookup

- `handout <page.html> <pack-dir> <out-dir> [--repo <repo>]`：ページが `identity.json` のページと同じ sha256 でなければ拒む。`data-proof` の値（repo のパス・positioning の id・URL）を、**引き先ごとに** `p-001`… に置き換え、HTML コメントを除く。**1 つの印は、空白で区切って複数の引き先を持てる**（`docs/a.md docs/b.md#sec`）。引き先ごとに id を振り（同じ引き先は同じ id）、空白で区切って並べる（`p-001 p-002`）。**引き先は `パス#項目` でもよい**（下の「`パス#項目` の引き先」）。対応表は `pack/proof-map.json`（調整役のもの）、作った HTML の sha256 は `pack/handout.json`。`--repo` を付けると、`sources/<id>.txt` に引き先の中身を置く（URL は名前だけ。取りに行かない）。**切らない**：`source_cap_bytes` を超えたら、行の切れ目で `<id>.txt`・`<id>.2.txt`・`<id>.3.txt`… に分け、各部の頭と尾に「前は」「続きは …（全部を読む）」を書く。全文が `verify_source_cap_bytes` を超える引き先は、何も書かずに止まる（exit 2。印の id と引き先を名指しし、`パス#項目` で事実のある項目だけを指すよう言う）。
- `verify-handout <pack-dir> <handout.html>`：作ったときの sha256 と一致するか、`identity.json` のページから作ったものか、repo のパス・id の引き先が HTML に残っていないか。全部を報告し、1 つでも悪ければ exit 1。
- `lookup <pack-dir> <proof-id> --repo <repo> [--find <text>]`：引き先の中身（上限 `source_cap_bytes` で切る）を出す。切ったときは、末尾に「バイトで切った・元は N バイト・切れた先に無いと決めつけない」と書く（`handout` の `sources/` は切らずに分ける）。**`--find` は、上限で切らない全文から** `<text>` を、空白・記号・大文字小文字を無視して探し、当たった所を前後 300 字ほどで出す（無ければ `無い（全文 N バイトを探した）`）。審査員が「引き先に無い」と言う前に使う。拒む：絶対パス・`~`・`..`・repo の外を指す symlink・`off_limits`（`ux/build/`・`ux/infoarch/directions/`。置き場は `layer-paths.json` から取る）。positioning の id は、その項目だけを出す。

### `パス#項目` の引き先

`path#fragment` は、最初の `#` でパスと項目に分ける。パスには、上の拒む決まり（絶対パス・`..`・symlink・`off_limits`）をそのまま当てる。項目は拡張子で決める：`.json`＝`id` がその値のオブジェクト（入れ子も探す。整形して出す）／`.yaml`・`.yml`＝`id:` がその値のリストの項目か mapping のブロック、または項目の id をキーにしたブロック（`<id>:` の行と、それより深い行）／`.md`＝見出しの文字か slug が合う節（同じか上の階層の次の見出しまで。コードの囲みの中は見出しとみなさない）／`.html`＝`id="…"` のタグから、同じ名前のタグの開閉を数えて閉じるところまで（限界：コメントや script の中のタグ、閉じない要素は数えない。閉じが見つからなければ 4000 字で切る）。**ほかの拡張子は読めない。項目が見つからなければ `この引き先は読めない: <file> に <項目> が無い` で止まり、ファイル全体に黙って戻らない。**

## 審査員の返事と decide

返事の形は `assets/judge-output.schema.json`。`decide <judging-dir> --pack <pack-dir> [--repo] [--calibration] [--prev] [--verify <vf-dir>] [--jobs <jobs.json>] [--out]` は、次の順で数える。

0. **名簿（`roster.json`）**：`brief` が、そろうはずの返事を `{id, role, slot, file, prompt_sha256}` の一覧にして `briefing/roster.json` に書く（役 × 回数。pack を作った時点で固定）。`decide` は名簿のファイルだけを数え（`--roster <path>` で別の場所。既定は `answers/` の隣の `roster.json`）、**無い返事を役と回で名指しする**：`roster.missing`（`id`・`role`・`slot`・`file`・`reason`＝`absent`・`unreadable`・`wrong-role`）。**返事として読むのは、名簿の枠、名前が返事の名前（`<役>-<n>.json`）、返事のフィールド（`role`・`echo`・`scores`・`findings` など）を持つ JSON のどれか。**`jobs.json`・`roster.json`・`candidates-key.json` のような kit 自身のファイルは返事ではなく、役の警告を出さずに読み飛ばす（`roster.not_replies` に名前を残す）。返事の形で役が不正なもの・読めない JSON は、名前が何でも報告する。有効な採点が必要な回数に足りない役は `incomplete`（結果の行に「返事が足りない N 件（id）」）。名簿に無い返事は `roster.unexpected`（数えない）。**置き場所を間違えた返事**は、`--workdir <巡の作業フォルダ>`（既定は `answers/` の親）の下の、返事の形（`role` と `echo` か `scores`）の JSON を探して `roster.misplaced`（`file`・`role`・`may_fill`）に報告するだけで、**使わない**（直すのは調整役が正しい場所へ置き直すこと）。名簿が無い pack は `roster.recorded: false` で `incomplete` にし、数えた分だけで黙って進めない。審査員に頼む文（`prompt.md`）と各フォルダの `answer-path.txt` は、書く場所を 1 か所の絶対パスで言う。`verify` も同じ名簿で、OK・VOID・MISSING・UNEXPECTED を行ごとに出す。
1. **echo**：返事の `echo` が、その役の確認コード（大文字小文字・空白・`-` は無視。1 文字違えば無効）と見出し（Dice 係数 0.8 以上。画像から読んだ小さな読み違いは許す）に合うか。`echo.images` が、`identity.images` の全部の画像の確認の文字に合うか（同じく大文字小文字・空白は無視）。欠けた・違う画像、`echo.not_opened` に書いた画像があれば、その名前を理由に書いて無効。`echo-key.json` に `images` が無い pack では、どの返事も無効（開いたかを確かめられないので、黙って通さない）。合わなければ `void_scorings`。その返事の所見は数えない。
2. **形と点の説明**（ad・mk・tg）：項目がそろい、0〜4 の整数、3 に `missing_for_4`、2 以下に `evidence`、0 に所見。**r1** は、ページの節（`identity.sections`）をすべて覆い、知らない節を含まない。足りなければ `invalid_scorings`（点は数えない。所見は証拠があれば数える）。審査員が書いた `verdict`・合計・`round` などは `ignored_fields` に出して無視する。
3. **所見の検査**：種類がその役に許されているか、場所（`quote`・`section`・`image`）があるか、`quote` がページ（`page-text.txt`）にそのままあるか、節・画像・引き先の id が実在するか。`overclaim` は `quote`・`source`・`source_quote` が要る。通らなければ `rejected_findings`（理由つき）。
4. **まとめる**：所見は（kind・引用か節）で重複をまとめる（引用は一方が他方を含めば同じ。8 文字以上）。`r1` の `lost` の節は `unclear-section` の所見になる。まとめた所見は 2 つに分かれる。
   - 画像の所見（`visual-breakage`。`policy.confirmation` の `verify_kinds` に無い種類）：2 回以上の採点が報告したら `confirmed_findings`（`basis: two-scorings`）、1 回なら `unconfirmed_findings`。
   - それ以外（`overclaim`・`unclear-section`・`dead-action`・`fabricated-sample`）は**候補**（`c-001`…）。引用がページにあることは受け取る条件であって、確定の根拠ではない。`--verify` が無ければ、すべて確かめ待ち（`awaiting_verification_findings`。`counts.awaiting_verification`）。
   - **`--verify <vf-dir>`**（`candidates` の出力。`<vf-dir>/answers/vf-*.json` を読み、`candidates-key.json` で候補に結ぶ）：確かめ役の返事は、`role` が `vf` で `echo.nonce`（`nonce/vf.png` の 8 文字）が合うものだけ有効。合わない・読めない返事は `notes` に書いて数えず、その候補は未解決。裁定ごと：
     - `upheld`：`confirmed_findings`（`basis: verified`）。`overclaim` は、返した `source_quote` が、その文の引き先（ページの該当のかたまりの印の全部と、候補の `source`）の全文に見つかること（`--repo` があれば上限なしで読む。無ければ確かめ役に渡した写し）。無い・確かめられない → 未解決（理由を書く）。
     - `refuted`：`rule` が要る。`support_source` と `support_quote` は両方か、どちらも無しか。両方あれば、`support_quote` が `support_source` の全文に見つかること。**見つからない・片方だけ・`rule` が無い棄却は受け取らず、未解決**（作った根拠で所見を消さない）。受け取れた棄却は `refuted_findings`（rule つき。数えない）。
     - `cannot-tell`・裁定が無い・知らない裁定・返事が割れた → `unresolved_findings`（人が確かめる所）。
5. **水準に届かない項目**：採点のある役（`ad`・`mk`・`tg`）のpolicy の `below_standard.items` にある項目（A1 は 2 点、M8 は 1 点）ごとに、有効な採点のうち線以下を付けた回数を数える。ほかの項目は数えない。`need_scorings`（2 回）以上なら `confirmed_findings` に `kind: below-standard`（`role`・`item`・`scores`・`evidence`・`reported_by`・`basis: two-scorings`）、1 回なら `unconfirmed_findings`。無効（echo 違い・形の不備）の採点は数えない。
6. **参考値**（`roles.<役>.profile`）：項目ごとに有効な採点の**中央値**、`total` はその和、`min_item` は中央値の最小、`spread` は採点どうしの合計の幅。参考の線を割ると `below_advisory` に理由が出る。`reader.sections.<節>` は読みごとの `readings` と `split`（読みが割れたか）。
7. **覚え書き**：返事の `advisories`（`proof-gap`・`unread-source`・`other`。`quote` か `source` か `note` を持つ）を、kind と引用（引用が無ければ source か note）で重複をまとめて `advisories` に並べる。数えない・判定に影響しない。確認コードが合わない返事の覚え書きは拾わない。`advisory_summary`（`total`・`by_kind`・`groups`＝kind と場所〔`section`、無ければ `source`〕ごとの件数の多い順）を足し、`decide` は標準エラーに「覚え書き N 件（…）…次の巡の前に読む」と 1 行出す。審査員は `advisories` の各項目に任意で `section` を書ける（`judge-output.schema.json`）。調整役は次の巡の前に読み、本物のミスを直す一覧に入れる（`judging.md`）。
8. **判定**：`not-ready`（確定した所見あり）→ `unverified`（候補が確かめ待ちか、未解決が 1 件でもある。`ready` と書かない。exit 1）→ `incomplete`（有効な採点が 2 回に満たない役がある）→ `ready`（確定 0・未解決 0）。`--pack` の `mode` が `diagnosis-only` なら `verdict: diagnosis-only`（`would_be` に上の判定）。較正が `failed` なら `verdict: void`。`--prev` を渡すと、`vs_previous`（解消・新規・残った所見の件数、役ごとの参考値の差、`stalled`）が付く。

結果の行（`label`）：`ready — calibrated (…)`／`not ready: 確定した所見 N 件 — uncalibrated: …`／`unverified: 確かめ待ち N 件`・`unverified: 未解決 N 件（人が確かめる所）`／`void: uncalibrated: …`／`diagnosis-only (…): would be …`。exit 0 は `ready` だけ。`ready — uncalibrated: no owner reference` も exit 0 だが、行にそう書く。

### decide の出力に増えたもの

`roster`（上の 0）／`advisory_summary`（上の 7）／`refuted_findings`（確かめ役に棄却された所見と、その `rule`）／`unresolved_findings`（人が確かめる所と、その理由）／`awaiting_verification_findings`／`advisories`／`counts.candidates`・`refuted`・`unresolved`・`awaiting_verification`／`judges`・`judges_unlisted`・`judges_recorded`（下）。`diagnosis-only`・`void` のときの `would_be` にも `unverified` が入る。`--prev` の比べ方（`confirmed_findings` の増減）は変わらない。

**`--jobs <jobs.json>`**（何度書いても、`a.json,b.json` と並べてもよい。`brief` と `candidates` が書いた jobs.json）：返事のファイルごとに、設定が立てるはずだったモデルを `judges`（`file`・`job`・`role`・`model`）に並べる。対応する仕事が無い返事、またはモデルが `allowed_models` の外の仕事は `judges_unlisted` に入れ、`notes` に書く。`--jobs` が無ければ `judges_recorded: false`（どのモデルかを記録していない）。

## 段階の審査の道具の口（`--prev` と `--dispositions`）

- `render` は pack に `section-hashes.json` を書く（調整役のファイル。審査員に渡さない）。
- `render` は、`jev-report.json`（`claim_gate.mjs` の報告。既定の置き場は repo の `ux/build/jev-reports/` で、ページの隣ではない。`--repo` を付けて探すか、`--jev-report <file>` で渡す。昔のページの隣の報告も読むだけは読む）が**このページの版**（`page_sha256` が一致）のときだけ pack に写す（調整役のファイル。置き場の古いものは消す）。`brief` はそれを読み、開いている Jev の所見を上限つきで「Jev の参考（未検証）」として `{{build_note}}` の後ろに足す。報告が無い・読めない・古い・走っていないときは、0 件とせず「Jev 未実行」と標準エラーに書く。`judging.md` の「段階の審査」。
- `candidates` と `decide` は `--prev <前の decision.json>` で、変わった節と棄却の記録を引く。`--dispositions <finding-dispositions.json>`（既定は `--prev` と同じ場所の `finding-dispositions.json`）で、理由つきで記録された確定済みの所見は止めず、`dispositioned_findings` に残す。記録の `section_sha256` を書くと、その節が変わった時点で記録が外れる。
- `decide` の出力：`round`・`section_hashes`・`changed_sections`・`suppressed_findings`・`dispositioned_findings`・`refuted_records`。上限の巡で ready でなければ `escalate: "owner"`。
- `brief --prev`：上限を終えていれば止まる（exit 2）。前の巡で確定した所見が、直されても記録されてもいなければ止まる（バッチの決まり）。止まらなければ、変わった節を頼む文に入れる。

## brief・candidates

- `brief <pack-dir> <out-dir> [--handout <handout-dir>] [--target <target.txt>] [--types <dir>] [--note <text>] [--prev <decision.json>] [--judges <judges.json>]`：`assets/judges.json` の `ad`・`mk`・`tg`・`r1` を、`runs` の数だけ `<out-dir>/<役>-<n>/` に作る。入るものは、その役の `gets`（`images/`＝pack の画像の写し、`page/index.html` と `sources/`＝handout から、`types/`＝`--types`（既定は `references/types/`）の写し、`target.txt`、`rubric.md`＝**その役の節と「点の付け方」だけ**、`criteria.md`＝`references/finding-criteria.md` の写し）と、`nonce/<役>.png`・`schema.json`・`prompt.md`。**調整役のファイル（`identity.json`・`echo-key.json`・`page-text.txt`・`proof-map.json`・`handout.json`）は、どの folder にも写さない**。`ad` には HTML も引き先も入らない。`jobs.json`（`id`・`role`・`model`・`folder`・`prompt`・`answer`・`prompt_sha256`・`launch`）と `answers/` も作る。`prompt_sha256` は書いた `prompt.md` の sha256、`launch` は審査員を立てる 1 行（`assets/judging-policy.json` の `launch.template`。`prompt.md` を指して従わせ、その sha256 を `echo.prompt_sha256` に写させる）。**審査員は `launch` だけで立て、`prompt.md` を貼らない。**`decide`・`verify`（と確かめ役の読み込み）は、返事の `echo.prompt_sha256` が記録の値と違う・無いとき、その返事を無効にする（値を持たない古い名簿・jobs.json は確かめない）。手順は `judging.md` の「審査員の立て方」。
- `prompt.md` は、役の頼む文の雛形（`assets/judge-prompts/`）の `{{persona}}`・`{{folder}}`（その folder の絶対パス）・`{{answer_path}}`（`<out-dir>/answers/<役>-<n>.json`）・`{{role}}`・`{{common}}`（`_common.md` を埋めたもの）・`{{detail_instruction}}`（「左の帯に `#N` の印がある見出し（`pc-02.png` にある）」。N は `echo-key.json`、画像は `heading_marks` から。数えさせない。**見出しの文字も確認コードも書かない**）・`{{build_note}}`（`--note`。無ければ空）・`{{prior_findings}}`（`--prev` の確定した所見の kind と引用か節だけ。その役が挙げられる種類だけ。`r1` には渡さない。見出しと重なる引用は略す）を埋めたもの。埋められない `{{…}}` が 1 つでもあれば何も書かずに止まる。
- 止まる（exit 2）：`VOID.json` がある・`identity.json` が無い・`--target` が要るのに無い・`--handout` が要るのに無い・handout が `verify-handout` に通らない・モデルが `allowed_models` の外・`<out-dir>/answers/` に前の返事が残っている。`--judges` は別の設定ファイルを使う（頼む文の雛形は、その隣の `judge-prompts/`）。
- `candidates <judging-dir> --pack <pack-dir> --out <vf-dir> [--handout <handout-dir>] [--repo <repo>] [--judges <judges.json>]`：`decide` と同じ読み込み・まとめ（echo・形・証拠・重複）で、残った**画像以外の所見のまとまり**を候補 `c-001`… にして `<vf-dir>/vf-1/` に置く。`candidates.json`（`id`・`kind`・`quote`・`section`・`source`・`source_quote`・`note`・`reported_by`＝件数。**どの審査員が言ったかは書かない**）・`page/`・`sources/`・`criteria.md`・`nonce/vf.png`・`prompt.md`（返事の置き場は `<vf-dir>/answers/vf-1.json`）。調整役の `<vf-dir>/candidates-key.json`（候補の id → 所見の鍵）と `<vf-dir>/jobs.json` は確かめ役に渡さない。**候補が 0 件なら、空の `candidates.json` と空の jobs.json を書き、「確かめ役は要らない」と言って exit 0**。

## calibrate・reference add

- `calibrate <reference-set.json> <calibration-dir> [--repo <repo>] [--out calibration.json]`（`--repo` だけなら一覧は `<repo>/ux/judging/reference-set.json`）。基準ページごとに `<calibration-dir>/<id>/pack` と `judging`（あれば `verify`＝`candidates` の出力と確かめ役の返事）を、`decide` と同じ関数で判定する。オーナーが不可とした基準ページが `unverified`（所見が確かめられていない）になったら、示せていないので照合は失敗。一覧が無い・空なら `state: no-reference`（exit 0。行は `uncalibrated: no owner reference`）。審査されていない基準があれば `failed`（`not judged`）。`--repo` があれば、審査したページが記録したページと同じかも見る。結果に `rubric_sha`（`rubric.md`・policy・`finding-criteria.md`・`judges.json`・`judge-prompts/` の全部から作る）を残し、`decide` は物差しが変わっていたら `uncalibrated: rubric changed since calibration`（`stale`）と書く。
- `reference add <reference-set.json> --id <id> --page <repo の中のパス> --judgement acceptable|not-acceptable --owner-words <オーナーの言葉> --judged-on YYYY-MM-DD [--repo <repo>]`：言葉・日付・判断のどれかが欠ければ記録しない（exit 2）。同じ id は拒む。`Owner-reference: <id> <judgement> <日付>` の 1 行を出す（commit メッセージか PR 本文に書く）。

## 実物のページで見つけて足した決まり

- **確かめ役に渡す引き先は、候補の文の印の分だけ切らない**（`candidates --repo`。上限は policy の `verify_source_cap_bytes`。分けた写しは 1 つに置き換える）。`--repo` が無いときは、分けた写しをつないで確かめる。
- **画像を全部開いたかを返事で示させる**（`echo.images`）。画像を 3 枚開かなかったと書いた返事が、役の確認コードだけ合って数えられた。
- **画像は隣と重ねて切る**（`slice.overlap_px`）。下端で切れた表を崩れと読み、崩れを切れ目と読んだ審査員がいた。頼む文と `criteria.md` に、下端は切れ目で次の画像の上に続くと書く。
- **画像の所見（`visual-breakage`）の場所は画像の名前だけ**。`ad` が `section` や `quote` を添えても場所には使わない（節の id を知らない役が見出しの文字を書き、棄却された）。同じ画像の所見は 1 件にまとまる。
- 印の無い事実の文は、`mk` が `advisories`（`other`）に書く。所見にはならない（引き先を示せないため）。数えないので、報告で読む。

## 確かめていないこと（この道具が見ないもの）

- 所見が本当に言い過ぎか（`quote` がページにあること、確かめ役の `source_quote`・`support_quote` が引き先にあることは見る。言い過ぎかどうかは確かめ役（AI）の判断で、機械は裏づけの引用が実在するかしか見ない）。
- **どのモデルで実際に動いたかは確かめられない。** `judges` が記録するのは、調整役が立てるよう渡された設定（`jobs.json`）で、実際に動いたモデルの証拠ではない。
- 審査員が別の agent か（返事の `echo` は、渡した材料を見たことを示すが、役ごとに別の agent かは示さない）。
- 基準ページの HTML が、審査のあとに変わっていないか（`--repo` を渡したときだけ）。

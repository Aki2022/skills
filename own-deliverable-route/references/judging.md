---
title: 審査（説得する成果物）
---

# 審査

作ったページを、作った本人ではない審査員（AI の agent）に見せ、**示せる証拠のある所見が無くなるまで**直す。ここが持つのは、役・渡すもの・読んでよい所・所見の種類・判定の決め方・基準ページ。項目と点のアンカーは `references/rubric.md`、何が所見になるか（当たる・当たらない）は `references/finding-criteria.md`、審査員の設定は `assets/judges.json`、道具の使い方は `references/judging-kit.md`。

審査の合格は、オーナーの確定の代わりにならない。見た目は最後にオーナーの目で決める。

## 判定は所見で決める。点では決めない

**判定は、確定した所見が 0 件かどうか。** 所見は次の 5 種類で、どれも審査員が証拠を示せるもの（好み・不安は所見にしない）。

| kind | 何か | 示す証拠 | 挙げられる役 |
| --- | --- | --- | --- |
| `overclaim` | ページの文が、印の引き先より強い・広い・狭い | ページの文の引用、引き先の id、引き先の元の言い方 | `mk` |
| `unclear-section` | 初見の読み手が分からない節 | 節の id（`r1` の `lost`、`tg`） | `r1`・`tg` |
| `dead-action` | 押せない・押すと誤解する行動 | ボタンの文の引用 | `mk`・`tg` |
| `fabricated-sample` | 作り物、または見本の印が無い見本 | 引用 | `mk`・`tg` |
| `visual-breakage` | 画像に見える崩れ | 画像の名前 | `ad` |

- **所見は候補で、確かめ役が崩そうとして崩せなかったときだけ確定する。** 画像の所見（`visual-breakage`）は、2 回以上の採点が同じ所見を挙げたとき（確かめ役は画像を見ない）。それ以外の 4 種類は、確かめ役（`vf`）が `upheld` と返したとき（`overclaim` は、返した `source_quote` がその文の引き先に機械で見つかること）。**引用がページにあるだけでは確定しない。1 回の採点が言っただけでも確定しない**（値は `assets/judging-policy.json` の `confirmation`）。同じ所見は（kind・引用か節）でまとめ、数えるのは 1 件。`r1` の `lost` の節も候補になる。
- **確かめ役の裁定**：`refuted`（`finding-criteria.md` の「当たらない」に当たる。`rule` が要る。`support_source`・`support_quote` を書いたら、引き先にそのまま見つかること。**作った根拠では所見を消さない**＝見つからなければ棄却を受け取らず未解決）→ 数えず、`refuted_findings` に rule つきで報告。`cannot-tell`・裁定が無い・返事が無効（確認コードが違う）・機械で確かめられない裁定 → `unresolved_findings`（人が確かめる所）。
- **ready は、確定した所見が 0 件で、候補がすべて確かめられ（棄却か、確定でない）、未解決が 0 件のとき。** 確定が 1 つでもあれば `not-ready`。候補が確かめ待ち（`--verify` なし）か未解決が残れば `unverified`（exit 1。ready と書かない）。証拠が示せない所見（引用がページに無い・引き先が無い・その役が挙げられない種類）は棄却し、報告に残す。数えない・隠さない。覚え書き（`advisories`：`proof-gap`・`unread-source`・`other`）は数えず、判定に影響しない。ただし**読まれないままにしない**：`decide` が `advisory_summary`（kind・節ごとの件数）を出し、調整役は次の巡の前に読む（下の「回数と、指摘の分け方」）。
- **点は参考値。** 各項目は採点の中央値、役の合計はその和。参考の線（70%・平均 75%・項目 2 点。`assets/judging-policy.json`）に届かない所は報告に出し、巡ごとに比べる（`decide --prev`）。**合計と中央値は合否に使わない。**
- **水準に届かない項目（`below-standard`）だけは、点から所見になる。** 見逃しを塞ぐ項目（A1 は 2 点以下、M8 は 1 点以下。項目と線は policy の `below_standard.items`）に、有効な採点の 2 回以上が線以下を付けたら、道具が確定した所見として数える（`basis: two-scorings`）。線は、`rubric.md` のその点の条件が「公開できる形でない」と言っている最も高い点（A1 の 2 点＝ひな形か下書きに見える、M8 の 1 点＝型の節が 1 つ無い）。**ほかの項目の低い点は、これまでどおり参考値**（オーナーが受け入れたページにも 2 点の項目があった）。1 回だけなら `unconfirmed_findings`。審査員は書かない（`decide` が点から作る）。**どの項目が数えられるかは、審査員に渡す `rubric.md` に書かない**（知ると点を寄せる）。場所は、その採点の `evidence`。なぜ足したか：オーナーが出さないと言ったページ（罫線の箱だけで絵が無い版）に、見た目の審査員 2 人が A1 に 2 点を付けたのに、所見が 0 件で「not ready」と示せなかった（5 種類の所見に「崩れてはいないが公開の水準に届かない」が無かった）。**限界：オーナーが出してよいと言った基準ページがまだ無いので、この線が良いページを落とさないかは確かめていない**（下の「なぜ点で決めないか」の 2 つ目は、合計の線で起きた同じ失敗）。

なぜ点で決めないか（3 回の審査・7 ページの観察）：
- 1 つの役が、別の 5 ページに同じ合計（36 点中 25 点＝69.4%。7 項目が 3 点、2 項目が 2 点）を付けた。アンカーが 0・2・4 だけで 1 と 3 が決まっておらず、「悪くないが完璧でもない」が必ず 3 点になり、合計が線の直下に張り付いた。ページの差を表していない。
- オーナーが「言い過ぎた 4 文を直せば出せる」と見たページを、審査員の合計は 62.5・69.4・64.6％（平均 65.5％）にした。どの線でも落ちた。線が、オーナーの受け入れるページを落としていた。
- 審査員が実際に役立ったのは、元の根拠より強く言い切っている文を見つけたこと。

## 基準ページ：オーナーの目に合わせる

- **基準ページ**＝オーナーが「出してよい（`acceptable`）」「出せない（`not-acceptable`）」と言ったページ。オーナーの言葉と日付とともに、repo の `ux/judging/reference-set.json` に置く（ページの HTML は `ux/judging/references/`）。
- **AI はオーナーの判断を書かない。** 会話か PR にオーナー自身の言葉があるときだけ、`judging_kit.mjs reference add` で記録する。`--owner-words`（言葉）と `--judged-on`（日付）が無ければ記録しない（承認の記録と同じ扱い）。言葉と日付は、commit メッセージか PR 本文にも書く。同じ id は上書きせず、考えが変わったら新しい id。
- **照合（`calibrate`）**：新しいページの審査が数えられる前に、同じ役・同じ物差し（`rubric.md`）で基準ページを審査する。オーナーが可としたページが、**所見のある not ready 以外の理由**（採点が足りない・無効）で通らない、またはオーナーが不可としたページが ready になったら、**その審査は uncalibrated で、判定は `void`**（報告に書く。隠さない）。可とされたページに確定した所見があるのは、照合を落とさない（オーナーが直した上で可とすることがある）。結果には所見の件数を残す。
- **結果の行は、較正の状態を必ず書く**：`calibrated (…)`／`uncalibrated: no owner reference`（基準が無い）／`uncalibrated: calibration not run`／`uncalibrated: rubric changed since calibration`。基準が可だけ・不可だけのときは `accepted-only`・`rejected-only` と書く。基準が無いのに通ったふりをしない。

## 審査員の 4 つの役と確かめ役（別々の subagent。毎巡新しく立てる）

**判定に使えるのは、役ごとに別の agent が、それぞれ別に出した採点だけ。** 1 つの agent が役を順に演じた採点は参考値として報告し、判定に使わない（「判定は確かめていない」と書く）。**役ごとに別の agent で 2 回採点する**（2 回に満たない役があれば `incomplete`）。審査員は AI で、人ではない。報告にも、ページや報告の文にも、「人が評価した」と書かない。

| id | 立ち位置 | 渡すもの | repo を読んでよい所 | 引き先 | 挙げてよい所見 |
| --- | --- | --- | --- | --- | --- |
| `ad` | 企業の Web サイトを 15 年作ってきたアートディレクター。文は読まず、見た目だけ | `images/` と `nonce/ad.png` **だけ**。項目 A | 無し | 無し | `visual-breakage` |
| `mk` | BtoB の LP の改善を仕事にしているマーケター。構成・説得・文が根拠を超えていないか | `images/`・`nonce/mk.png`・handout の `page/` と `sources/`・項目 M・`references/types/` の型 | 直接は読まない。引き先は `sources/` か `lookup` | あり | `overclaim`・`dead-action`・`fabricated-sample` |
| `tg` | 対象の読み手そのもの（outline の `target` を、職種と状況の 2〜3 行に言い直して渡す）。広告や紹介から来て忙しい | `images/`・`nonce/tg.png`・`page/`・項目 T | 無し | 無し | `unclear-section`・`dead-action`・`fabricated-sample` |
| `r1` | 初見の読者。採点しない。節ごとに分かる・引っかかる・分からない（`clear`・`snag`・`lost`）と素朴な疑問だけ | `images/`・`nonce/r1.png`・`page/` だけ | 無し | 無し | `unclear-section`（`lost` の節） |

| `vf` | 所見の確かめ役。候補を 1 件ずつ、まず崩そうとする。採点しない | `candidates.json`・`page/`・`sources/`・`criteria.md`・`nonce/vf.png` | 直接は読まない。引き先は `sources/` | あり | 所見は挙げない（裁定 `upheld`・`refuted`・`cannot-tell` だけ） |

- **渡さないもの**：outline、棚卸し、カンプ、作った経緯、前の版、この skill の手順書、ほかの役の返事と確認コード。repo の `ux/build/`（outline・棚卸し・カンプがある）と `ux/infoarch/directions/`（outline）は、**どの役にも見せない**（`lookup` も拒む。場所は `assets/judging-policy.json` の `off_limits`）。2 巡目以降は、前の巡の確定した所見（kind と引用だけ）を `ad`・`mk`・`tg` に足してよい（直ったかを見させる。`r1` には渡さない）。
- **返事の形**は `assets/judge-output.schema.json`。合計・合否・巡の番号は審査員が書かない（`decide` が数える）。`r1` は節ごと（`data-section` の id）に返す。**初見の読者の 2 回の読みは、節ごとに並べる**。1 回でも `lost` なら所見（片方だけが分かった節も落とさない）。`snag` は参考で、報告に節を挙げる。
- **審査員に描かせない・ローカルのサーバーも立てない**（別のサイトを採点した例がある）。描くのは調整役の `render` の 1 度だけ。

## 審査員の設定

誰を・どのモデルで・何回・何を渡して・どの文で頼むかは、`assets/judges.json`（役ごとの `model`・`runs`・`persona`・`gets`・`prompt`）と `assets/judge-prompts/` が持つ。**調整役は頼む文を自分で書かない。** `judging_kit.mjs brief` が、役ごと・回ごとのフォルダ（渡すものと `prompt.md`）と `jobs.json`（立てる仕事の一覧：`id`・`role`・`model`・`folder`・`prompt`・`answer`・`prompt_sha256`・`launch`）を作る。調整役は `jobs.json` の各行を、そのモデルで、**その行の `launch`（下の 1 行）だけで**立てる。`prompt.md` の中身を貼らない（7〜9 KB を手で貼ると写し間違える。貼った文は、読ませた文と同じと言えない）。モデルは `sonnet` と `haiku` だけ（`allowed_models`。外れていれば `brief` が止まる）。設定や基準（`finding-criteria.md`）を変えると、基準ページの照合は `uncalibrated: rubric changed since calibration` になる。何が所見になるかは `references/finding-criteria.md`（審査員も確かめ役も同じ文書を読む）。

### 審査員の立て方：1 行で `prompt.md` を指す。読んだ証拠は返事の `echo.prompt_sha256`

立てる文は、`jobs.json` の `launch`（`assets/judging-policy.json` の `launch.template` に、その審査員のフォルダを入れた 1 行）。**この 1 行が正で、`prompt.md` を貼る形は使わない。**

```
<folder>/prompt.md を読み、その指示にそのまま従う。最初に `shasum -a 256 <folder>/prompt.md`（無ければ `sha256sum`）を実行し、出た 64 桁を返事の echo.prompt_sha256 に写す。
```

- **証拠**：`brief` は、書いた `prompt.md` ごとに sha256 を `jobs.json` と `roster.json` の行（`prompt_sha256`）に残す。審査員は、自分のフォルダの `prompt.md` に上のコマンドを当て、出た値を `echo.prompt_sha256` に写す。`decide` と `verify` は、名簿の値と照らし、**無い・違う返事は無効**（`void_scorings`。所見も数えない）にする。確かめ役（`candidates` が書く `<vf-dir>/jobs.json`）の返事も同じ。
- **何を示すか**：その審査員が、`brief` が書いたファイルのバイト列を読んだこと（貼り間違い・書き換え・読まずに答えたことは、値が合わず分かる）。画像を開いたかは、これまでどおり `echo.nonce`・`echo.images` が示す。
- **限り**：シェルを使えない審査員は値を出せず、その返事は無効になる（頼み直す。値を調整役が教えない）。`prompt_sha256` を持たない古い `roster.json`・`jobs.json` には、比べる値が無いので確かめない。

## 費用の目安（1 回の実測。法則ではない）

1 ページの LP を、この kit の審査員 8 人（sonnet の役 2 つ・haiku の役 2 つ、各役 2 回）で 1 巡回したとき、合計で **約 956k token（約 1M）**だった。1 人あたり 94k〜121k、マーケの審査員 1 人は 144k〜169k。使い分の大半は、画像と引き先（`sources/`）を読む分。したがって、1 巡の見積りは「**約 1M token ÷ 8 人 × 審査員の数**」を出発点にし、画像の枚数・引き先の量・ページの長さが増えれば増える（確かめ役と Jev は別に数える）。1 回の測りであり、ページ・画像・引き先が違えば当たらない。測り直したら、この数を置き換える。巡を重ねる前に、この目安で費用を見積もる。

## 同じ材料・同じ描画（調整役が 1 度だけ）

```
node scripts/judging_kit.mjs render auto index.html judge-pack --ledger ledger.json --repo <repo>
node scripts/judging_kit.mjs handout index.html judge-pack handout --repo <repo>      # mk・tg・r1 に HTML を渡す役がいるとき
node scripts/judging_kit.mjs verify-handout judge-pack handout/page/index.html
node scripts/judging_kit.mjs brief judge-pack briefing --handout handout --target target.txt [--note <組んでいる間の決まり>] [--prev decision.json]
# briefing/jobs.json の各行を、そのモデルで、その行の launch（prompt.md を指す 1 行。貼らない）で立てる。審査員の返事は briefing/answers/ に書かれる（返事の置き場は 1 か所：briefing/answers/<役>-<n>.json。briefing/roster.json が、そろうはずの返事の一覧）
node scripts/judging_kit.mjs verify judge-pack briefing/answers
node scripts/judging_kit.mjs candidates briefing/answers --pack judge-pack --out verifier --handout handout --repo <repo>
# verifier/jobs.json の確かめ役を立てる（候補が 0 件なら要らない）。返事は verifier/answers/vf-1.json
node scripts/judging_kit.mjs decide briefing/answers --pack judge-pack --repo <repo> --verify verifier --jobs briefing/jobs.json,verifier/jobs.json --calibration calibration.json
```

- **確認（identity の写しではない）**：役ごとに、その役だけに渡す画像 `nonce/<役>.png` の 8 文字と、`#N` の印が付いた見出しの文字（N は役ごとに違い、`echo-key.json` の `detail_index`）を、返事の `echo` に写させる。答えは渡した材料の中でだけ見える。**確認コードや見出しの文字を、プロンプトに文字で書かない**（画像のファイルを渡す。頼む文に書くのは印の番号と、印がある画像の名前だけ）。合わない返事は無効で、その返事の所見も数えない。
- **見出しは数えさせない**：`render` が、画像の左の帯（ページの外。幅は policy の `slice.mark_gutter_px`）に、見出し（h1〜h3）の頭の高さで `#1`・`#2`… を描く（位置は `identity.json` の `heading_marks`）。横に並んだ見出しには印を付けず、写す見出しにも選ばない（番号が重なって読めない）。なぜ足したか：「上から 3 番目の見出し」を頼んだ審査員が、リストの上の小さなラベルを見出しと数え、確認が合わずに役が `incomplete` になった（先頭の 3 個に絞っても起きた）。
- **画像を全部開いたか**：`render` は画像ごとに短い確認の文字を作り、その画像の下の帯にだけ描く（答えは調整役の `echo-key.json` の `images`）。審査員は全部の画像の文字を `echo.images` に写す。1 枚でも欠けるか違う返事、`echo.not_opened` に画像を書いた返事は無効（欠けた画像の名前を `void_scorings` に書く）。なぜ足したか：画像を 3 枚開かなかったと書いた審査員の返事が、役の確認コードだけ合って数えられた。
- **画像の切れ目**：隣どうしの画像は policy の `slice.overlap_px`（200px）重ねて切る。最後の画像が足す新しい中身が `slice.min_tail_px`（400px）に満たなければ、前の画像に足す（重なりだけの細い帯を 1 枚にしない。ほとんど空の帯を、3 人の審査員が何か分からないと書いた）。頼む文に「下の端は切れ目で、同じ中身が次の画像の上に続く。崩れかは重なりで確かめる」と書く（`brief` が identity の値で埋める）。表が下端で切れたのを崩れと読み、崩れを切れ目と読んだ審査員がいた。
- **画像・フォントの読み込みが 1 つでも失敗した描画は無効**（`VOID.json`。画像は渡さない）。宣言されただけで使われない書体のファイルが無いのも失敗にする。
- **`ad` のフォルダは画像・確認コード（`nonce/ad.png`）・点の項目と所見の基準だけ**（HTML も引き先も無い）。写す見出しは、先頭の数個から選ぶ（`echo.detail_index_max`。`ad` は 3、ほかは 6。24 番目を頼んだ審査員が 2 回数え違えて無効になった）。調整役のファイル（`identity.json`・`echo-key.json`・`page-text.txt`・`proof-map.json`）は審査員に渡さない。
- **HTML を渡す役（`mk`・`tg`・`r1`）には、`handout` が作った HTML だけ**を渡す（証拠の印の引き先とコメントを伏せ、`p-001` のような id に置き換える。1 つの印が空白区切りで複数の引き先を持てば、引き先ごとの id を空白で並べる。引き先は `パス#項目` でもよい。`verify-handout` が、identity のページから作ったもので、引き先が残っていないことを確かめる）。`mk` には引き先の中身（`sources/`）も渡し、`lookup` で読ませてよい。引き先は切らない：上限（`source_cap_bytes`）を超えたら `<id>.txt`・`<id>.2.txt`… に分けて全部を渡す。分けても渡せない大きさ（`verify_source_cap_bytes` 超え）なら `handout` が印と引き先を名指しして止まる（印を `パス#項目` にする）。切った写しで、事実を 4〜6 件確かめられなかった巡があった。

## 先に通す門（機械）と、診断

審査員に見せる前に、`scripts/outline_check.mjs` を通す（使い方・検査の名前・終了コードは `references/outline-check.md`）。落ちたページを採点させると、全員が同じ崩れを報告して終わる。機械では見えないもの（事実を述べる文に印が付いているか）は、審査員（`mk`）と手順書 9 の読み戻しで見る。

- **必須の 4 つ（pre-build・static-audit・`own-web-build` の `measure_items.py`。`measure_render.mjs` で測り、push 前の ITEMS と同じ判定もする。LP は profile `lp`。と、Jev の段 2＝`jev-text`）は、`ux/design/` がある repo では必須**。走らせた証は受け取り証（`required_runs.mjs record`）で、台帳の `machine_gate` に出る。**走っていなければ「未測定」で、審査員を立てない**（台帳の `judging` が `blocked`。`render` も始めない）。pre-build の終了コード 1（警告つきで続行）は台帳の `passed_with_warnings` に出る。
- **外の基準の監査の「止める所見」は、審査の巡の前に片付ける**：止めるのは `Blocks-ship: yes` と P0・P1（直す場所＝scope は問わない）。直す（直したら前回の報告と差分を渡して再監査）か、`audit-dispositions.json` に `accepted`・`deferred` と理由で記録する。残っていれば `external-audit` が赤で、上の門が落ちて審査員を立てない（巡ごとに、監査がすでに挙げた所見を見つけ直さない）。`Blocks-ship: no` は止めず、記録も要らない。形と終了コードは `outline-check.md`。外の基準の監査が見るのは外部の規則だけで、証拠に対する言い過ぎは Jev の段が先に見る。
- **直す前の診断**：台帳が `blocked`（赤・未測定）・`fail`・`draft` のときも、診断のためだけに審査を回してよい。**台帳を書き換えず**、`render ... --ledger ledger.json --diagnose` で描く。結果の行は、どの状態かをそのまま書く：`diagnosis-only (machine gate red: render-measure)`／`diagnosis-only (draft)`。合格・不合格にしない（事実が無いページの点を、skill の質のせいにして読まない）。`decide` は、診断のときも ready でないときも**終了コード 1**、理由は先頭の `reasons`、確定した所見は `diagnosis` にも出る。

## 点（参考値）

- 項目は `references/rubric.md` だけ（`own-website-audit` のルーブリックは引かない。あちらは別の決まり）。**全項目に 0・1・2・3・4 の見て確かめられる条件**がある。3 は `missing_for_4`、2 以下は `evidence`、0 は所見を添える。足りない採点は無効（その役の有効な採点が 2 回に満たなければ `incomplete`）。
- LLM の審査員は、答えの多さ・証拠・限界の正直さに高い点を付け、資料に見えるページを「見た目 3 点」で通した実績がある。A1・M8 はその見逃しを塞ぐ項目で、最後は基準ページとオーナーの目が決める。

## 回数と、指摘の分け方

- **覚え書きは次の巡の前に読む**：`decide` の `advisory_summary`（`total`・`by_kind`・`groups`＝kind と節ごとの件数と引用）を、調整役が次の巡の前に読む。本物のミス（印の無い事実の文、読めなかった引き先など）は、その巡の直す一覧に入れる。審査員は覚え書きを所見にできないので、読まなければ誰にも拾われない。
- 回数の上限は 3 巡（`assets/judging-policy.json` の `max_rounds`）。確定した所見が前の巡から**1 件も解消しなければ**（`decide --prev` の `stalled`。件数でなく所見の同一性で比べる。直して別の所見が出た巡は stalled でない）、上限の前でも終える。上限の巡で ready でなければ、`decide` が `escalate: "owner"` を出し、`brief` は 4 巡目を作らない。確定した所見の一覧を添えてオーナーに渡す。落ちたまま終えたら、仕上がりの門でそう報告する。
- **バッチの決まり**：次の巡の前に、前の巡で確定した所見をすべて、直すか、理由つきで記録する（`finding-dispositions.json` の `{schema: 1, dispositions: [{key, state: accepted|deferred, reason}]}`。`key` は `decide` の `confirmed_findings` の各所見が持つ `key` をそのまま写す）。1 件ずつ直して巡を回さない。どちらでもない所見があると `brief` は止まる（exit 2）。節が変わった所見は直したものとして扱う。

## 段階の審査（Jev が先、LLM は絞る）

順は、機械の検査 → Jev（`claim_gate.mjs`。文と根拠の突き合わせ）→ LLM の審査。

**Jev の段は、精度が証明されるまで「参考」：止めない。** 初めての実ページで測った Jev の所見は、当たりが 3 割前後だった（`contradicted` 0.36・`unsupported` 0.25・`overclaim` 0.25）。外れの所見で出荷を止めると、人が外れを直す作業に追われる。そこで、いまは次のとおり。

- **止めるのは機械の所見だけ**（数が根拠に無い・引用が根拠に無い・引き先が解決できない）。機械の所見は、根拠の文字との一致で決まり、外れを出さない。Jev の所見は `claim_gate.mjs` が終了コード 0（`status: advisory`）で返し、止めない。
- **Jev が走らなかったとき**（鍵が無い・サービスが落ちている・上限超え・途中までしか問えなかった）は、`jev-text`・`jev-outline` の受け取り証が `advisory_not_run` になる。**出荷は止めないが、報告に「Jev 未実行」と書く**（`outline_check.mjs` の警告と ship の行に出る）。黙って「Jev は問題なし」とは読ませない。
- **判定台帳（`ux/judgments.json`）に本文を残さない。** 台帳はコミットするので、ページの文・原文・節の本文（連絡先を含みうる）を持つ行があると、コミットできない。`claim_gate.mjs` は `--execute` で走るたびに、本文を持つ行が残っていれば、未記録の判定が 0 件でも、先に台帳を書き直して本文を落とす（判定と score は変えない。前後で同じことを証明してから書く）。この書き直しは `judgment_ledger.py redact --repo <repo> --write` と同じもので、単独でも流せる。`--execute` が無い走りは台帳に触らず、本文を持つ行の数を `ledger has N rows with stored text` と標準エラー・`jev-report.json`・受け取り証（`record` が付ける `notes`）に残す。受け取り証の注意は `outline_check.mjs` の警告にも出る。**止めるのは台帳を読む ship の門**（design の `check --ship`、infoarch の ship の `judge` の段）で、本文を持つ行が 1 件でも残っていれば出荷できない。既存の repo は、一度 `redact` を流す。
- **Jev の所見は、審査員への「見る場所」として渡す。** `claim_gate.mjs` は所見を `jev-report.json` に書く（repo の build の置き場の下の `ux/build/jev-reports/`。**ページの隣には書かない**：配信するフォルダの中のページの隣に置くと、報告が配信・commit される。報告は文の抜粋を持つ。この置き場は自分で `.gitignore` を持つ。`--report <file>` で場所を変えられるが、入力のフォルダの中は断る）。`render` は `--repo` を付けるとその置き場を探し、`--jev-report <file>` で 1 つ渡してもよい（昔の、ページの隣にある報告も読むだけは読む）。`render` が、このページの版（sha256 が合うもの）だけを pack に写し、`brief` が、開いている Jev の所見を、スコアの高い順に上限（`execution-policy.json` の `claim_gate.advisory.handoff_max_pointers`）まで、頼む文の末尾に「Jev の参考（未検証）」として添える。文は短く切り（`handoff_text_chars`）、スコアは書かない。省いた件数は頼む文にも標準エラーにも書く。報告が無い・読めない・古い・走っていないときは、0 件とせず「Jev 未実行」と伝える。審査員は、これを**所見として扱わない**（自分で読んで決める）。`brief --note` は、これと別に、今まで通り使える。
- **審査員の役割は変わらない。** 審査員は、Jev の参考を目印に、自分で読んで当たるかを決める。`mk`・`tg` の頼む文とこの `finding-criteria.md` もそう書いてある。Jev が通した文でも、読んで根拠と食い違えば挙げる。
- **種類ごとの昇格。** `execution-policy.json` の `claim_gate.blocking_kinds`（既定は空）に種類を載せると、その種類の Jev の所見は止める。載せられるのは、人が付けたラベルの答え合わせ表（`labeled_by: person`）で、その種類の precision が 0.8 以上・正例が 20 件以上と測った記録（`claim_precision.py` の出力を `jev-precision/<種類>.json` に保存したもの）があるときだけ。記録が無い・足りない・AI が付けたラベル（`provisional`）・モデルや θ や問いの版が今と違うときは、設定の誤り（終了コード 2）で、黙って止めることも黙って通すこともしない。
- **問いの組み直し（`question_design` 2）。** 主張 1 つにつき、根拠の全部を引き先の名前を付けて 1 つに並べ（`span_cap_chars` の中）、「言い過ぎ・根拠に無い」を 1 回問う（`claim-unsupported-overclaim`。分けられない 2 つを 1 つにした）。矛盾（`claim-contradicted`）は別に問う。コードの根拠（拡張子の一覧は policy）は Jev に送らず、報告に理由を書く。「条件の脱落」「言い切り」は、提案か断定をする文（policy の語・数字）にだけ問い、ボタン・リンクの文言は問わない。共に引いたコードの根拠が解決できるときは、URL の「解決できない」所見を外す。**判定の hash が変わるので、最初の実行はすべて問い直す**（台帳の古い行は、新しい種類が増えた扱いで引き継がれる）。

2 巡目からは、変わった節だけが新しい所見を出せる。

- `render` が pack に `section-hashes.json`（節ごとの内容の hash と、節の外＝head・style の hash）を書き、`decide` がそれを `section_hashes` として判定に残す。次の巡の `--prev` と比べて、変わった節を決める（空白だけの違いは変わりでない）。節の外が変われば、全節を変わったものとして見る。
- 変わっていない節に出た新しい所見は、確定に数えず `suppressed_findings`（`why: new-in-unchanged-section`）に残す。前の巡で確定して直っていない所見の再掲だけが通る。
- 前の巡で確かめ役に棄却された所見は `refuted_records` に残り、その節が変わらない限り、同じ所見が再び挙がっても数えない（`why: previously-refuted`）。節が変わると記録は外れる。
- `brief` は、変わった節の一覧を頼む文に入れる。「新しい所見も探す」とは書かない。
- 前の判定に `section_hashes` が無い（この版より前の判定）か、pack に `section-hashes.json` が無いときは、絞らず、`notes` にそう書く。
- 成果物のミス・表記：巡の中で直す。
- 型・手順書・プラクティスの変更に及ぶ指摘：ページを直して逃げない。保留の一覧に積み、仕上がりの門で見せる。
- オーナーにしか埋められないもの（実績、料金、ブランドの色の承認、本物の画面）：オーナーへの質問に積む。作って埋めない。
- 作業フォルダで作っている間は、入力欄の送り先がつながっていないことを `dead-action` にしない（審査員にそう伝え、出荷の前に止まるものに積む）。

回し方の規律（別の agent・毎巡新しく立てる・上限 3 巡）は `own-output-eval` と同じ。ただし返事の形と判定の決め方がこの審査と違うので、`run_round.sh`・`output-schema.json` はここでは使わない（`decide` が判定する）。

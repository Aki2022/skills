# 薄い層（thin layer）

`ux/design/design.yaml` に `thin_layer: true` と書いた repo だけが使う、選んで入れるモード。書かない repo・`false` の repo は、これまでと同じマニフェスト・同じハッシュ・同じ終了コードのまま（`thin_layer: false` は書かないのと同じ）。

## 何が変わるか

design が repo に持つのは次の 3 つ。

- ブランドの核（`brand-core.yaml`、1 枚）
- 値（トークン）
- 媒体ごとの大きさ（`profiles/*.json`）

加えて、床から外れる所を書く **逸脱** だけを持つ。項目ごとの状態（`items`）は持たない。コンポーネントごとの規則も持たない（プロダクト UI の正典は実装されたコンポーネント。LP やチラシはブランドの核とトークンから組む）。

どの項目にも当てはまる汎用の検査は、skill が持つ **床** が全部走らせる。repo が「この項目を採る」と宣言した時だけ検査が走る、という形をやめる。

## 床

床は、skill が知っている画面の検査すべて。`references/thin-floor.json` に固定してある（53 件）。

- 描画が失格にする検査（`item_checks.L2_GATED`、9 件）。thin でなくても、どの repo の描画でも走る。
- 描画で数えて、床が全ページで 0 であることを要求する検査（`item_checks.COLLECTED`、44 件）。item 形式では、採った項目の分だけ要求していた。

床は repo によらず同じ。`item_checks.thin_floor()` がコードから導き、固定ファイルと突き合わせる。**床が減ったら、増やす判断なしに増えたら、L0 も出荷契約も止める**（片方を迂回しても、もう片方が残る）。

- L0: マニフェストの床・集める検査が固定ファイルと違えば `THIN_LAYER_FLOOR` で失格（マニフェストを書かない）。
- 出荷契約（`ship_contract.validate_thin_layer`）: 床が空・減った・ページごとの記録が欠けた・測れていない・0 でない、のどれでも出荷の証拠にしない。項目の数ではなく床の数で「測った」を確かめる。

床の検査は、トークンの型と比べるものがある。比べる型が無ければ（例: 寸法トークンが 0 件）、その検査は全ての使用を報告する（黙って通さない）。L0 が `thin layer: floor checks with no tokens to compare against will report every use` と名前を出す。

## 逸脱（`deviations`）

```json
"deviations": [
  {"id": "footer-source-links", "check": "dom:new-tab-indicator",
   "scope": {"selectors": ["footer"]}, "reason": "フッターの外部リンクは出典の表記で、新しいタブの注記が要らない"}
]
```

- `check`: 床の検査 id。**集める検査（44 件）だけ**。描画が失格にする検査（コントラスト・タップ目標・見出し順など）は逸脱にできない（未知の id も失格）。
- `scope`: `targets`（描画の対象の名前。URL の環境変数名、状態つきなら `<env>#<state>`、`"*"` は全部）と `selectors`（CSS。その要素と中身）の片方か両方。空は失格。範囲を書かない逸脱は無い。
- `reason`: 空は失格。
- `rule`（任意）: 逸脱の代わりに repo が測る規則（`checks/*.yaml` の count/text/style）。規則の定義は承認ハッシュに入る。
- 逸脱は 1 行ずつオーナーが承認する（`ds:web:deviation:<id>`）。未承認は警告、`--ship` は止まる。範囲・理由・検査・規則を変えると承認が外れる。消した行の承認は警告（`retire-approvals` で外す）。

測る時に何が起きたかは、描画ごとに記録する（`ux/design/.resolved/items.json` の `thin_layer.deviations`: 範囲に当たった数 `matched`、黙らせた数 `suppressed`）。範囲が何にも当たらない逸脱、当たったのに何も黙らせていない逸脱は、警告として出る（黙って居座らせない）。CSS が不正な `selectors` は失格で、何も黙らせない。

`targets` で絞った逸脱は、`measure_render.mjs` を単体で動かす時に `--target-label` が無いと効かない（ゲート経由では渡す）。単体のビルド中は `selectors` だけの逸脱が効く。

## repo の規則（`checks/*.yaml`）

thin では、`checks/*.yaml` の規則は、次のどれかで名指しされた時だけ測る。

- 逸脱の `rule`
- `prohibitions` の `rule`
- `adopted_rules`（design.yaml に規則の id を並べる。判定文 `judgment` は採れない）

名指しされない規則は測らない。数を警告で出す（`repository rules not measured ... : N`）。規則は検査を足すだけなので、`adopted_rules` に承認は要らない。

## 承認

出荷までに揃えるもの:

- ブランドの核（thin では無いと `--ship` が止まる）
- トークンは全部（`ds:web:token:<path>`）。未承認が 1 つでもあれば `--ship` は止まる（item 形式では警告のまま）。
- 逸脱を 1 行ずつ、`prohibitions` を 1 行ずつ
- 媒体ごとの大きさ・profile は、トークンのハッシュに入る（変えるとトークンの承認が外れる）

トークンは、1 つずつ聞かずに **グループ**（パスの最初の区切り。`color`・`space` など）で出す。`design-author check` の警告と `counts.thin_layer.tokens.groups` に、グループごとの未承認の数が出る。

```sh
design-author approve --prepare --repo . --must                  # 全トークン
design-author approve --prepare --repo . --token-group color     # グループごと（繰り返せる）
design-author approve --request request.json --approver owner --owner-words '…' --approved-on <日付> --repo .
```

オーナーの言葉と日付が要る点は、他の承認と同じ（AI が自分の判断で記録しない）。

## 台帳の整理（`retire-approvals`）

item 形式から移った repo の台帳には、もう無い項目の承認行が残る。thin のまま L0 を回すと `THIN_LAYER_STALE_ITEM_APPROVALS` で止まる（黙って無視しない）。

```sh
design-author retire-approvals --repo .                      # 既定は dry run。外す行と plan_sha256 を出す
design-author retire-approvals --repo . --apply --plan-sha256 <hash> --owner-words '…' --approved-on <日付>
```

オーナーの言葉と日付が無ければ断る。見せた計画（`plan_sha256`）と違う行は外さない。外すのは、項目の行と、消えた逸脱・prohibition・ブランドの核の行、消えた画面の行（除外をやめた・画面一覧ごと消した画面の `ds:web:page:`、blueprint の画面がもう持たないプロダクトの項目の `ia:item:`）。消えた画面の行は L0 では警告で、`approval target absent` では止めない。画面一覧（`pages.excluded`）や blueprint が読めない間は、生きている承認を消えたと取り違えないよう、その行を外す候補に出さない。`check` や `approve` が黙って呼ぶことはない。

## 移行（`migrate-thin`）

```sh
design-author migrate-thin --repo .                  # 既定は dry run
design-author migrate-thin --repo . --apply          # design.yaml だけを書く（全部か、何もしないか）
design-author migrate-thin --repo . --apply --adopt-rules   # items が引いていた規則を adopted_rules に写す
```

dry run が出すもの: 薄い design.yaml・外す台帳の行・逸脱の候補・名指しされなくなる規則・オーナーが承認するもの（核・トークンのグループ別の数）。承認は何も作らない。

逸脱の候補は、理由つきの `n-a` が機械で見られる項目に付いていた所から導く。`参考情報` の下位項目は、親に従うので候補にしない。多くは「部品が無いから n-a」で、床を測っても何も出ない。**測って床が見つけたものだけ**、オーナーが選んで書く（候補は design.yaml に書かない）。

## 使われなくなるもの

- 項目ごとの状態（`items`・`retired_items`・`maintenance.review_due_dates`）、`n-a` の理由、DESIGN.md の doc 証拠。
- 判定台帳（`ux/judgments.json`）の読み取り: 判定する文が無いので走らない。ファイルは入力として残る。
- AFM で見る項目（skill の地図で `judgment` の 52 項目）。thin では作られない。
- 決定の項目（地図で `decision` の 361 項目。repo ごとに決める所）の宣言。必要な規則は `adopted_rules` か `prohibitions` で名指しする。

## 検査されないもの

- 描画が失格にする検査は、逸脱で緩められない（この版では。要るなら別の決定）。
- `checks/*.yaml` の名指しされない規則と、item 形式で AFM が見ていた項目。
- 床の検査は単体で見る検査。部品の使い方が正しいか・文が適切かは見ない（人が見る）。
- 固定環境の描画（ゲート）は、採用 repo ごとに走らせる。skill のテストは合成した証拠と、実ブラウザの合成ページで確かめる。実 repo の全ページ合格は別に確かめる。

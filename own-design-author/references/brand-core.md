# ブランドの核（brand core）

design が持つのは 3 つ：**ブランドの核**・値（`tokens/`）・媒体ごとの大きさ（`profiles/`）。核は 1 枚の記録で、**どのブランドか、どんな性格か、どの色をどの役で使うか（広い面に敷いてよい色を含む）、書体、絵の調子、ロゴ**を言う。LP など広い面を持つ成果物の見た目は、この 1 枚から決める。決めて承認するのはオーナー。AI は承認を書かない（`approval-upgrade.md`）。

## 置き場所と形

- 置き場所：`ux/design/brand-core.yaml`（`references/layer-paths.json` の `brand_core`）。1 repo に 1 枚。
- 形：JSON 互換の YAML（`design.yaml` と同じ読み手。コメントが書け、機械が読める）。形の定義は `references/brand-core.schema.json`、雛形は `templates/brand-core.yaml`。
- 未承認の案は `ux/design/proposals/brand-core.yaml`（`brand_core_proposal`）に**同じ形で**置く。採るときは**ファイルを移すだけ**（書き直さない）。新しい色は、案と一緒に提案値の token（`origin: proposal`）として足す。**案の token は `ux/design/proposals/brand-core.tokens.json`（案の隣。`proposals/` の `*.tokens.json` を成果物の検査が読む）に置き、書くのは案を作った側**（この提案の形を使う）。repo にある案を使って成果物を組む側（`own-deliverable-route` の手順 2 の②）は、token を作り足さない。案が新しい色を持つのに token のファイルが無ければ、成果物の `colour-source` はその色を落とし、そう言う。成果物の側で token を作って通さず、design への提案とオーナーの質問に積む。採るときは、案の token を `tokens/` へ移す。

## 書くもの（これだけ）

| 項目 | 内容 |
| --- | --- |
| `brand` | ブランドの id（小文字の kebab-case） |
| `personality` | 性格を表す語を 3〜5 語 |
| `colors` | 色の役の一覧。各行は `role`（役の名前）・`kind`・`use`（何に使うか）・`wide_surface`（広い面に敷いてよいか）・`token`（色の token の id）。`action` は `text_token`（ボタンの文字の色）が要る。広い面は `text_token`（上に置く文字）を足せる |
| `typeface` | `body`（必須）と `heading` の token の id（fontFamily） |
| `imagery` | `style`（写真かイラストか・調子を短く 1〜4 行。目指す調子を書き、組み方の値（角丸・影など）は書かない。それは token が持つ）・`palette`（絵に使ってよい色の役）・`never`（絵に描かせないもの：数字・画面の中身など） |
| `logo` | `asset: assets/…`（assets.json に載るパス）か、`status: none-yet` |

`kind`：`surface`（地・帯）／`text`（本文の文字。ちょうど 1 つ）／`action`（主の行動。ちょうど 1 つ）／`accent`（絵と印）。`wide_surface: true` にできるのは `surface` と `accent` だけ。

色と書体は **token の id で指す**。値（`#…`・`rgb(…)`）を書かない。YAML では `on`・`off`・`yes`・`no` を鍵に使うと真偽値に読まれるので、鍵の名前に使わない（だから `text_token`）。

## 検査（`design-author check` の一部）

| 見ること | code | 水準 |
| --- | --- | --- |
| 読めない・形が違う・知らない鍵・役の名前の重複・テンプレートの `<…>` が残る | `DS_BRAND_CORE_SCHEMA` | 失格 |
| `personality` が 3〜5 語でない | `DS_BRAND_CORE_PERSONALITY_COUNT` | 失格 |
| 広い面に使える色（`wide_surface: true`）が、白（`#ffffff`）のほかに 1 つも無い | `DS_BRAND_CORE_NO_WIDE_SURFACE` | 失格 |
| `kind: action` がちょうど 1 つでない | `DS_BRAND_CORE_ACTION_COUNT` | 失格 |
| `kind: text` がちょうど 1 つでない | `DS_BRAND_CORE_TEXT_COUNT` | 失格 |
| 色・書体の token が `tokens/` に無い | `DS_BRAND_CORE_TOKEN_UNRESOLVED` | 失格 |
| 色の役が色でない token を指す、書体が fontFamily でない token を指す | `DS_BRAND_CORE_TOKEN_TYPE` | 失格 |
| 記録の中に色の値（`#…`・`rgb(` など）がある | `DS_BRAND_CORE_RAW_COLOR` | 失格 |
| 透明度を持つ色の token（コントラストを確かめられない） | `DS_BRAND_CORE_COLOR_ALPHA` | 失格 |
| 主の行動の色と、その上の文字の色の比が最低値に届かない | `DS_BRAND_CORE_CONTRAST_ACTION` | 失格 |
| 広い面の色と、その上の文字（`text_token`、無ければ本文の文字）の比が最低値に届かない | `DS_BRAND_CORE_CONTRAST_SURFACE` | 失格 |
| `logo.asset` が `assets/` の中に無い | `DS_BRAND_CORE_LOGO_MISSING` | 失格 |
| `imagery.palette` が `colors` に無い役を指す | `DS_BRAND_CORE_PALETTE_ROLE` | 失格 |
| 記録が無い | `brand core not defined` | **警告だけ**（失格にしない。**終了コードも変えない**：ほかに警告が無ければ 0 のまま）・`counts.brand_core.defined` が 0 |
| 記録はあるが未承認、承認のあとで値が変わった | `brand core awaiting owner approval` / `brand core changed after owner approval` | 警告。`--ship` は `ship gate: unapproved brand core` で失格 |
| 記録が消えたのに承認の行が残っている | `approvals for a brand core no longer in the file` | 警告 |

コントラストの比は `scripts/contrast_kit.mjs`（式を書く唯一の場所）が計算する。最低値は `references/minimums.json` の `text_contrast`（4.5）。repo の `profiles/web.json` がより厳しくしていればそれを使う。ここで新しい閾値は作らない。

記録が無い repo は、今までの結果が変わらない（警告 1 件と `counts.brand_core` が足されるだけで、終了コードは今までのまま。CI・hook・工場が 0 を緑と読んでいても変わらない。マニフェストに `brand_core` の鍵は付かず、token・項目の承認ハッシュにも触らない）。記録があると、マニフェストの `brand_core` に、役ごとの解決済みの色・CSS 変数・書体・絵の調子・ロゴ・コントラストの実測・承認の状態（`approved` / `proposed`）が入る。

## 承認

鍵は `ds:web:brand-core:<brand の id>`。ハッシュは、記録の中身・指している token の解決後の値・ロゴのバイトを束縛する。記録、token の値、ロゴのどれを変えても承認は外れる。ほかの承認（項目・token・画面・規則）のハッシュには入らない。

```sh
design-author approve --prepare --target ds:web:brand-core:<brand> --repo . > request.json
design-author approve --request request.json --approver owner --owner-words '<オーナーの言葉>' --approved-on <日付> --repo .
```

オーナーの言葉と日付がなければ記録しない（これまでと同じ）。`proposals/` から移した直後は未承認のまま。

## 採用するとき

1. 案（`proposals/brand-core.yaml`）を `ux/design/brand-core.yaml` に移す。
2. 案が指す新しい色・書体の token を `tokens/*.tokens.json` に足す（`origin: proposal`。値の承認は別）。
3. `design-author check` を通す（上の失格が出なくなるまで）。
4. オーナーが核を承認したら、上の `approve` で記録する。

## 見ないこと

出来上がったページが役を意図どおりに使っているか（広い面に使ってよい色以外を敷いていないか、行動の色を別の所に使っていないか）、絵の調子が記録どおりか、ロゴの出来、性格を表す語が適切か。人が見て判断する。コントラストも、記録が約束する組み合わせだけで、描画した画面の実測（`own-web-build` の `measure_render.mjs`）の代わりにならない。

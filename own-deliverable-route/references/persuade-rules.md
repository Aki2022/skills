---
title: 説得する成果物の手順書が引く決まり（規制のある分野・行動の送り先・同じ id の outline・提案の核の色）
---

# 決まり（`playbooks/persuade.md` が引く）

手順書の本文に置くと長くなる決まりを、1 か所に 1 回だけ書く。手順書と型（`types/lp.md`）は、ここを指す。

## 1. 規制のある分野（手順 1 で決める）

次の**どれかに当たれば規制あり**。一覧は閉じていて、`assets/regulated-fields.json` だけが持つ（id・題材・例。8 つ。ここに無い題材は、下の「迷うとき」に従う）。`outline_check` も同じファイルを読む。

決めたら outline に書く：`regulated: {field: <一覧の id（複数なら [a, b]）か none>, why: <理由 1 行>}`。lp・flyer・poster の型は、これが無い・一覧に無い id・理由が無いと `regulated` の検査で落ちる（`outline-check.md`）。

- 当たるかどうかは、**ページが示す使い道**で決める。「決定には使わない」と言うだけでは外れない（読み手が決定に使えると読めるなら `people-assessment` に当たる）。
- 当たったら：8 で `own-website-audit` の外部基準を必須にし、`facts.limits` に限界とリスクを入れる。機械の門は、監査の受け取り証（`external-audit`）が無い間、未測定にする（`outline-check.md`）。
- **迷うとき**（8 つのどれかに当たるか言い切れない・当たるかもしれない）は、**規制ありとして扱い、理由を控えに 1 行書く**。「規制なし」と決めてよいのは、どれにも当たらない理由を言えるときだけ。黙って規制なしにしない。

## 2. 行動の送り先（つなぐ・つながない）

規則は 1 つ：**根拠のある実の行き先はつなぎ、根拠の無い行き先は開いた事実にする。** 作業フォルダの間も同じ。

- **つなぐ**：`facts.action-destination` に実在する根拠（repo のパス・https の URL・positioning の id。`decision-facts` が実在を確かめる）があり、行き先が実際に使えるなら、ボタンやフォームの先をその値にする。つながないまま、行き先を約束する文（「申し込みフォームが開きます」）を書いたら、`dead_actions`（`promise-unwired`）に数えて出荷を止める。
- **つながない**：根拠が無い（「提案：…」・未記入・実在しない）行き先は、オーナーへの質問（`facts.open`）に積む。`href` は空か `#` のままにして、押しても壊れない形にする。行き先や出来事を約束する文（「押すと〜に進みます」「オンラインで 30 分ご説明します」）は書かない（書くと `ungrounded_promises`）。
- 個人の識別子を含む行き先（URL に人名・個人のメール・個人のアカウント名・個人を指す ID が入るもの）は、根拠があっても**自動では使わない**。つながず、オーナーへの質問にする。成果物の側へ個人名を持ち込まない決まりと合わせる。

## 3. 同じ id の outline（手順 3 と 11）

- 作業フォルダ `ux/build/<id>/outline.yaml` は、**そのビルドのために毎回新しく書く**。repo の同じ id の outline を写して続きを書かない。
- repo の `ux/infoarch/directions/<id>.yaml` に同じ id があれば、それは **repo の素材**。読む（主のメッセージ・節・行動の文言・facts の違いを控えに書く）。書き換えない。
- 作業フォルダの outline と repo の outline に違いがあれば、11 の報告に載せる。同じ成果物の改訂なら repo の同じファイルを更新し、比べたいなら新しい id の変種にし、決められなければ止まって聞く（11）。

## 4. 提案の核の色の出どころ（手順 2）

repo の提案（`ux/design/proposals/brand-core.yaml`）の色の token は、**repo の token（`ux/design/tokens/`）に既にあればそこ**、無ければ提案の token のファイル `proposals/brand-core.tokens.json` にある。後者のファイルは、色がまだ repo の token に無いときだけ在る（無いのが普通のこともある）。`colour-source` は両方を読み、台帳の `brand_core.colour_places`（`repo_tokens`・`core_tokens_file`・`unresolved` の色の数）と `proposal_tokens_file` がどちらから取ったかを書く。ファイルを書くのは提案を作る側（`own-design-author` の提案の形）で、ページ側で作らない。

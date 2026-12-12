# 段 6 見直して渡す

目的：工場に渡す前に、台本が依頼と target に合っているかを確かめ、保存する。

## やること

1. `infoarch-author check` を走らせ、終了コード 0 にする（参照切れ・固定値の直書き・一番のメッセージの数・CTA・まとまりと文案の対応・引き先・期限切れを直す）。IA_SCRIPT_PROPOSAL（提案の印）の警告は、オーナーに台本の門で見せる。出荷までに証拠を positioning に足すか、文を消す。IA_LEAD_UNSUPPORTED が出たら、一番のメッセージの提供価値に証拠が無い。証拠を positioning に足す提案をオーナーに出すか、一番を替える。
2. **最初の一目で一番が伝わるか**：最初の主張のまとまり（LP なら最初の画面、ポスターなら見出し、資料なら最初の結論のスライド）に、一番のメッセージを伝える文案が入っているかを確かめる。
3. 段 1 の行動が、CTA のメッセージ（`achieves`）として置かれているか確かめる。置かないなら `no_cta: true` で、報告に「CTA なし（意図）」が出る。
4. 台本の `tone` に合わない表現（煽り・大げさな約束など）が無いか、文案を読み直す。
5. `scripts/<成果物 id>.yaml` に保存し、`infoarch-author set` で set の id を控えてから、工場（own-web-build など）に渡す。

## 主張と根拠の突き合わせ（Jev の段。段階の審査の 1 つ目）

文と根拠の突き合わせは、人にも LLM にも先に任せず、Jev に 1 文ずつ問う。順は、機械の検査 → Jev → LLM の審査。**ただし Jev の所見は、精度が証明されるまで参考**：止めず、審査員に「見る場所」として渡す（`own-deliverable-route` の `references/judging.md`）。止めるのは機械の所見と、昇格した種類（下）だけ。

- **段 0（outline）**：主張ごとに、引き先が解決できるか・主張の数字が引き先にあるかを機械が見て、Jev が主張ごとに、引き先の全部を並べて「矛盾する」「根拠が無い・言い過ぎ」を 1 回ずつ問う（根拠の全部を見て決めさせる。コードの根拠は送らず、報告に理由を書く）。`own-deliverable-route` の `claim_gate.mjs outline` が主張を集め、`scripts/claim_judge.py` が判定する。
- **段 2（描画したページの文）**：文ごと・`data-proof` の印ごとに、言い過ぎ・印の無い見本や作り話の声・読み手に不利な条件（費用・義務・データの使い方・やめ方）の脱落・禁じた断定の言い方を問う（`claim_gate.mjs page`）。
- 機械の数の検査：文の数は、引き先のどれか 1 つにあれば通る（引き先ごとには見ない）。どれにも無いときは、文ごとに 1 件で、確かめた引き先を全部挙げる。丸めは、ページの数の桁で四捨五入（half-up）して引き先の数に合えば通る（0.81 は 0.807160 に合う）。整数は値の一致、ページの桁が引き先より多い数・丸めの外の違いは通らない（規則は `claim_judge.number_supported`）。引き先の原文は、主張に関わる部分（数と語が合う所）だけを Jev に送る（`span_cap_chars`）。
- **昇格**：`execution-policy.json` の `claim_gate.blocking_kinds`（既定は空）に載せた種類だけ止める。載せるには、`claim_precision.py` の出力（人がラベルを付けた key。`labeled_by: person`。key にもペアにも書ける。AI が付けたものは provisional で昇格に使えない）を `jev-precision/<種類>.json` に保存し、precision 0.8 以上・正例 20 件以上であること。記録が無い・足りない・今のモデルや問いの版と違うときは設定の誤り（終了コード 2）。
- 止まった所見（機械の所見と昇格した種類）は、直すか、理由つきの記録（`jev-dispositions.json`。形は `claim_gate.mjs --help` に例つき（不備は全部まとめて返る）。文を直すと記録は外れる）を置くまで先へ進まない。判定は文の内容の hash で台帳（`ux/judgments.json`）に残り、変えていない文は二度問わない。
- 鍵が無い・サービスが落ちている・台帳に無い判定を `--execute` なしで問う、のときは「走らなかった」（終了コード 2）。「Jev 未実行」と報告に書く（出荷は止めないが、Jev が見たことにはしない）。
- 長いページ：1 回の上限（`own-design-author` の `execution-policy.json` の `claim_gate`）までを問って台帳に残し、`partial: N of M judged` で止まる（終了コード 2。合格ではない）。`--execute` で走らせ直すと、台帳に無い分だけを問う。全部の判定がそろって初めて、Jev の結果として扱う。上限は超えない（1 件で上限を超えるときだけ、分けられず止まる）。
- **当たり具合の測り方**：製品の側で、主張 × 根拠の文に人がラベル（`supports`・`contradicts`・`says_nothing`・`overclaim`）を付けた答えの key を持ち、`python3 scripts/claim_precision.py --key <key.json> [--execute]` で、θ での precision / recall を kind ごとに出す。key の形は `references/schema/claim-answer-key.v1.schema.json`。ここには実例を置かない（合成の例だけ）。ラベルが偏って測れない kind は数字でなく「測れない」と出る（終了コード 1）。出力は、`labels`（person / ai / unspecified の件数）と `provisional` を持ち、人のラベルだけのときに限り昇格の証拠になる。

## よくある失敗

- 検査が緑なことを、伝わることの証拠にする。検査は参照と形しか見ない。伝わるかは、描画した後の確認（最初の画面の判定）と人の判断で見る。
- 一番を最初の画面の外（スクロールの下）に置く。

## 出典

- 最初の一目で主題が伝わるかの確認：5 秒テストで分かるのは全体の印象で、文章は読めない（Nielsen Norman Group、https://www.nngroup.com/articles/testing-visual-design/）。秒数は出典なし・目安。

# 判定台帳・5区分報告・IA接続

## 判定対象と入力

L0は、カタログ項目に対するdoc証拠の散文とn-a理由だけを決定論で抽出する。
判定の対象はdoc-relevance（項目を扱っていない可能性）とna-rationale（適用外理由が不十分な可能性）。
中央policyはIAと共有し、IAの判定（ia-value-fit の1種類だけ。v5までの ia-name-variant・ia-emphasis・ia-unregistered-claim・ia-audience-fit・ia-strategy-fit は作らず、台帳に残る行は読まずに無視する。種類の名前は台帳の検証が今も受け付ける）も同じpolicy・台帳・使用量台帳を使う。IAの候補と読み取りはown-infoarch-authorのjudgeが持つ。判定の鍵は種類ごとに分かれる（schema3）。ある種類のプロンプトを変えても、ほかの種類の判定は外れない。種類を足しても同じ。θ・モデル・prompt_versionは共有の値で、変えると両方の判定がmigrate対象になる。
JevをL0/L1/L2から呼ばない。カタログのmust分類は既存classify.pyが所有し、この台帳と混ぜない。

```sh
design-author check --repo . --include-candidates
```

通常のcheckは候補の本文・文脈を出力しない。include-candidatesを明示した時だけinputを含む。
inputはkind・catalog_id・空白を正規化した本文・元カタログ項目とpreset等の文脈。
公開できないプロジェクト内容をチャットやログへ転記しない。機密の分類や外部送信の認可はこの出力では変わらない。

キーはspan_hash＋context_hash＋model_digest＋prompt_version＋prompt_digest＋thetaの辞書のSHA256。prompt_digestはその種類のプロンプトだけのdigest（schema3）。schema1・2はすべてのプロンプトをまとめたdigestだった。
同じ文章でもカタログ項目・証拠参照・presetが違えば再利用しない。
model_digestはproviderと版付きmodel idの識別情報のdigestであり、提供元の重みファイルを検証したものではない。
現在は既存分類で観測済みのjev-1.13.0をpinし、thetaは中央のjudgment-policy.jsonに置く。

## 保存形式と読み取り

ux/judgments.jsonのschema3は、記録した時点のpolicy、rows、holdoutを持つ。共有の値（schema_version・model・theta・prompt_version）は今のpolicyと一致しなければならない。各行は記録した時点のpolicyで再計算して照合し、合わなければ改ざんとして拒否する。その種類のプロンプトが今のpolicyと違う行は、失効した行として何も覆わない（拒否はしない）。schema2は今のpolicy全体と一致する時だけ読む。
rowsは`{"candidate": <候補>, "score": <実回答>}`の配列。ledgerはリポジトリにコミットするので、**書き込む行は文面を持たない**（ページ・原文・文書の本文、節の本文、文脈の中身は保存しない）。
保存する候補は`id`・`judgment_hash`・`span_hash`（本文のhash）・`context_hash`（文脈のhash）・`model_digest`・`prompt_version`・`prompt_digest`・`theta`と、`input: {kind, catalog_id, input_hash}`だけ。`input_hash`は入力全体（kind・id・本文・文脈）のhashで、migrate/refreshが「同じ入力を判定した」ことを確かめるのに使う。
読む側は、文面なしの行を「今の入力から作った候補のjudgment_hash」で引く（本文は今のページ・原文から作り直す）ので、再利用・carry-over・precisionの測定・報告に本文は要らない。人が読む抜粋が要る時は、ページか原文から、そのhashに合う箇所を取り直す（台帳からは出せない）。ページの隣に書く報告（`jev-report.json`）はコミットしない前提なので、文の先頭を載せてよい。
文面つきの行（以前の版が書いたもの）もそのまま読める。ただし**そのままではコミットできない**（ページの連絡先などが、そのまま残っている）。文面を落とす経路は2つ。
- recorder（record・refresh・migrate）が書く時に、全行と、migration/refreshの証拠が持つ`previous_rows`から文面を落とす。**書く時だけ**で、判定がすべて記録済み（未記録が0件）のページは書く経路に入らないので、これだけでは落ちない。
- `judgment_ledger.py redact`。既存の台帳を、行・score・holdout・証拠はそのままに、文面だけ落として書き直す。書く経路に入らない台帳も、これで落とせる。`claim_gate.mjs`／`claim_judge.py`は`--execute`で走るたびに、文面が残っていればこのコマンドを先に流す（未記録が0件でも）。
判定（score）は、どちらでも落とさない。
文面なしの行も、記録した時点のpolicyで再計算できる全部（hash・model・prompt・theta・id）を照合し、合わなければ改ざんとして拒否する。文面を持つフィールドが戻った行は受け付けない。
文面ありの行は、候補の入力・文脈・全hashを再計算し、policyとの一致を確認する。scoreはNoulのYes確率で、説明不足を確定する値ではない。
ラベルが無い場合は`"holdout": {"source": "unmeasured"}`を明示し、recall・誤検出率を作らない。
実際の人間ラベルがある場合はsource: ownerとcases（id・positive・実score）を持ち、recall等を再計算する。
旧schema1のhash/score行と正規のowner holdoutも読める。旧形式をラベルなしへ黙って変更しない。

上記は形式の説明で実データではない。scoreをAIが発案してJevの結果として登録しない。
本物の回答はjudgment_run.pyで取得し、既存classify.pyの認証・固定endpoint・リダイレクト拒否・原子的保存を再利用する。
Noulのyes確率を「問題がある確率」として保存する。版付きモデル、完全な回答集合、確率、使用量を検証する。
公式契約: [Noul](https://docs.typesafe.ai/primitives/noul)、[HTTP API](https://docs.typesafe.ai/api/system-one)、[料金](https://docs.typesafe.ai/models)。

```sh
design-author check --repo . --include-candidates > candidates.json
python3 <skill>/scripts/judgment_run.py --candidates candidates.json --answers ux/design/judgment-answers.json --limit 50
python3 <skill>/scripts/judgment_run.py --candidates candidates.json --answers ux/design/judgment-answers.json --limit 50 --execute
```

checkが未承認mustでexit 2でも候補は取得できる。候補以外のcheck結果を合格扱いにしない。
既定はdry-runで認証読取・通信・書込みなし。executeは別途許可された外部送信と従量予算内だけで使う。
新しいSDK・認証設定を作らず、classify.pyと同じ使用量台帳をlockして、暦月ごとの上限を守る。上限は `execution-policy.json` の `jev_usage.max_judgments_per_month` が唯一の出所で、コードに数を持たない。
台帳は skills の外の、この machine 専用の置き場にある（`${XDG_STATE_HOME:-$HOME/.local/state}/own-design-author/jev-usage.json`。環境変数 `JEV_USAGE_LEDGER` で変える。無ければ作る）。skills のtreeの中を指す値は拒否する。旧 `catalog/classification-usage.json` はもう書かない・読まない（履歴の記録として残るだけ）。
月は UTC の暦月。各batchは予約時の時刻（`at`）を持ち、当月の合計は当月の `at` を持つbatchの件数。`at` を持たない旧い台帳の件数（`undated_attempted_judgments`）は報告するが、どの月にも数えない（累計 `attempted_judgments` は参考値）。形の壊れた `at` は拒否する。
通信前の確認は「当月の件数＋この回の選択件数」が上限以内か。越えるなら 1 件も送らず `budget-exceeded`（未実行・exit 2。合格ではない）。CLIから上限を上げられない（`--max-judgments` は下げるだけ）。台帳を明示する時（`--usage-ledger`）、judgment_run は既存ファイルだけを受ける（打ち間違いで空の台帳＝上限のやり直しにならないように）。
10問/16,000文字以内に分割し、通信前に問数を予約する。失敗や未検証回答も予約数を消費し、自動再試行しない。
小規模試行後の実使用量に基づいて残りを見積もる。usage_derived_usdは使用量と設定単価からの計算で、請求額・金額上限ではない。
成功バッチごとに保存し、同じcandidate/policyの回答は再取得しない。入力・policy変更、破損した回答、symlink、対象0件は拒否する。

出力名はjudgment-answers.jsonに限定する。全candidate・Noulのraw回答・scoreをstatus: model-answers-unlabeledとして保存し、
公開可能な入力かを送信前に確認する。使用量台帳には本文・認証情報を残さず、request hashと件数・token数・時間を残す。
この出力はjudgments.jsonとは別で、holdout・人間ラベル・承認を生成しない。L0は直接読まない。
現在のcandidateに対応する実回答のcandidate/scoreだけをschema3へ写し、評価用ラベルが無ければunmeasuredとして下記recordへ渡す。実ラベルが無いことは失格ではない。

台帳なし・現在のjudgment_hashなしは未カバー。全current candidateの未カバーはship失格。入力・版不一致や壊れた台帳も停止する。
保存済み判定は全件screened。scoreがtheta以上ならflagged_advisoryとして対象id・hash・scoreを報告し、原文照合用の警告にする。scoreだけで出荷を止めない。
意味の十分さは自動保証しない。実ラベルがあればholdout指標を併記し、なければevaluation.statusはunmeasured。通常の出力に原文は出さず、明示した候補出力で照合する。
空のholdout、陽性だけ/陰性だけ、重複id、非有限確率、重複keyは拒否する。
source: ownerを使う時だけ人間の正解ラベルの確認が必要。専門ラベルを所有者へ再度求めず、AIのラベル案をsource: ownerとして自動登録しない。
小さな人工例のrecallを実運用全体のrecallへ一般化しない。

```sh
python3 <skill>/scripts/judgment_ledger.py record --repo . --replacement answers.json
python3 <skill>/scripts/judgment_ledger.py record --repo . --replacement answers.json --write
```

初回recordは台帳が既にあれば拒否する。通常はpreviewだけで、writeが明示された時にatomic replaceする。
判定台帳を記録してもapprovals.yamlは変えない。

## 同じ判定条件で文章を更新する

変更した入力だけの新しい実回答を取得し、現在の候補集合のschema3 replacementを用意する。

```sh
python3 <skill>/scripts/judgment_ledger.py refresh --repo . --replacement current-answers.json
python3 <skill>/scripts/judgment_ledger.py refresh --repo . --replacement current-answers.json --write
```

refreshは同一policyで同じschema（2か3）の台帳だけで、旧行と追加・削除・保持したhashを証拠として保存する。
保持した入力のscoreと既存holdoutは変更できない。追加/削除と証拠の改ざんも照合する。
同一policyのmigrateでもscoreやholdoutを変更できず、通る回答を選ぶ抜け道にしない。
旧schema1の元の移行記録は、その当時のholdout比較の保証範囲で読み込み、改ざんを拒否する。

## 版・モデル・thetaの変更

中央policyを変えたら古い台帳とmanifestは失効する。判定の種類が中央policyに加わる前の台帳（種類が既知の種類の一部だけのもの）も、壊れた台帳ではなく失効した台帳として読み、L0はmigrateを案内する。同じ入力集合への新しい実回答を用意し、新旧scoreと閾値判定差分を記録する。実ラベルがあれば同じid・同じ正解ラベルも維持する。旧schema1は同一policyで完全candidateを持つschema2へ更新してからpolicyを変える。schema2からschema3へは、次のrekeyで一度だけ移す。モデルを呼ばず、各行の入力を今のpolicyの種類ごとの鍵で付け替え、scoreとholdoutを保つ。共有の値か、記録した種類のプロンプトが変わっていれば拒否する（その判定は鍵の付け替えではなく、取り直しが要る）。移行の証拠はmigrateと同じ形で台帳に残る。

```sh
python3 <skill>/scripts/judgment_ledger.py rekey --repo .
python3 <skill>/scripts/judgment_ledger.py rekey --repo . --write
```

### 文面を落とす（redact）

```sh
python3 <skill>/scripts/judgment_ledger.py redact --repo .            # 見るだけ（書かない）
python3 <skill>/scripts/judgment_ledger.py redact --repo . --write    # 書き直す
```

- 文面なしの行も、文面つきの行も、記録した時点のpolicyで検証してから動く。今のpolicyと合わない台帳（共有の値が変わった・不正）は、理由を書いて拒否する（recordのように1行の定型文にしない。先にmigrateする）。台帳が無いときも拒否する。
- **書く前に、スコアが動いていないことを証明する。** 全行（台帳の行と、migration/refreshの証拠の`previous_rows`）を（id・入力の同一性）で引き、前後でjudgment_hashとscoreが同じこと、行が消えも増えもしていないことを確かめる。1つでも違えば書かずに止まる。出力に`N rows redacted, scores unchanged (M/M)`を出す（Nは文面を落とした行、Mは照合した行）。ファイルはその場で書き換わり、あとから前後を見比べられないので、この1行が記録になる。
- べき等。文面を持つ行が0件なら何もせず（ファイルも書かない）、`status: unchanged`を返す。出力には`stored_text_rows_before`・`stored_text_rows_after`（文面を持つ行の数）が入る。
- **既存のrepoは、一度これを流す必要がある。** 文面が残った台帳は、design check の`--ship`、infoarch の ship の判定の段（`judge`）が止める（メッセージに`ledger has N rows with stored text`と、このコマンドが出る）。ship 以外の検査は警告（infoarch の`judge`は info）で知らせるだけ。文面を持つ行の数は、`stored_text_rows()`（judgment_ledger.py）が数える。

```sh
python3 <skill>/scripts/judgment_ledger.py migrate --repo . --replacement new-answers.json
python3 <skill>/scripts/judgment_ledger.py migrate --repo . --replacement new-answers.json --write
```

同一入力の新旧hash・score・指摘差分と評価用ラベル有無を記録する。実ラベルがある場合はrecall・偽陰性数等も比較し、ラベル集合を都合よく変えた比較やラベルの削除は拒否する。
保存するmigrationの証拠は旧台帳と新台帳から再計算して照合する。モデル/閾値を変えたまま古いkeyを使わない。
書込みはlockを取り、policyが記録中に変われば拒否する。

## 報告

L0とdesign-checkはreportにexecuted / skipped / missing / uncovered / screenedの5配列を持つ。
L0単独ならL1/L2は理由付きskipped。design-checkは実行した段階をexecutedへ移す。
実装がないIAはmissing、記録がない判定はuncovered、保存済みDS意味判定は高scoreもscreened（補助指摘を明示）。
L0と後段consumerは中央policyのバイトdigestを照合し、policy変更後に古い生成物を使わない。

## IA resolverの接続口

本体の実装は兄弟WSが所有する。ここでは接続契約だけを実装する。
design.yamlのmodulesにiaの版を宣言する。コードのパスや任意コマンドは宣言できない。

```json
{"modules": {"ia": "<module-version>"}}
```

固定の隣接skill own-infoarch-author/scripts/ia_module.pyだけを読み、VERSIONと宣言版を照合する。
resolverはresolve(root=..., approvals=..., profiles=...)を1回だけ呼ばれる。
戻り値はmedia（媒体別解決結果）、approval_hashes（ia:キーと現在hash）、must_approval_keys、
errors、warnings、5区分report。正常なのに承認対象0件なら拒否する。
runnerは共用台帳を全targetへ照合し、approveのprepareにもDS/IA両方の対象hashを渡す。

解決結果はux/design/.resolved/<media>.jsonのmodules.iaへ入り、後段は再解決しない。
resolver実装のdigestが変わればconsumerも拒否する。解決中の実装変更も失格。
IA入力があるのに版がない、宣言したのに実装がない、版や契約が違う場合は失格で古いmanifestを削除する。
IAそのものの原子・抽出・検査はこの接続口だけでは実装済みにならない。

## IA v5との接続

上記の承認対象を持つ旧resolver契約と、IA v4の承認状態を持たないSSOTは区別する。
modules.ia: 0.4.0は、固定のia_module.pyから既存IAのcheckを同じPythonで呼ぶ。ia-git-history-v4契約（governance.schema_version 4）では、IAの提供価値ごとの経路（ia:path:<提供価値 id>）がapproval_hashesとして返り、出荷される outline が指す経路がmust_approval_keysになる。承認のハッシュは経路の原子と矢印すべての中身を束縛する（写しの出どころは入らない。媒体の解決は経ない。ADR-20261118-ia-approval-per-value-path、biz_ops）。原子と矢印ごとの旧い行（ia:positioning:）は対象に無いので、台帳に残っていれば検査は approval target absent で止まる。IA の migrate-approvals で一度だけ移す。記録はオーナーがapprove --prepare/--requestで行い、DS承認の必要条件は変えない。v3契約（0.3.0）以前は読まない。
入力hash（ux/infoarch/ の各ファイルと、docs/dictionary/*.json の各ファイル。辞書の固定値・正式名称はIAの検査が突き合わせる入力）と実際のチャネル・アウトライン・セクション件数を持ち、対象0件・壊れた参照・期限違反は失格。IA入力や実装のsymlink/逸脱は拒否する。
辞書の語を変える・辞書のファイルを足す・消すと入力hashが変わり、Python/JS両consumerは「古いmanifest、L0を再実行」で拒否する（辞書を持たないrepoには何も増えない）。出荷ゲート（infoarch-author ship）はコミットの木でcheckを走らせるので、この変更で結果は変わらない。
マニフェストのIA実装digestは橋渡しファイルだけでなく、固定のscripts/references/schema全体を束縛し、Python/JS両consumerが古い結果を拒否する。
このL0接続はIAのDOM検査や未実装の意味判定を実行済みにはしない。後段のDOMは別に実行し、意味判定の欠落も報告する。

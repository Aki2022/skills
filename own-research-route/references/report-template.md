# 調査報告書（`<work>/report.draft.md` → vault の `<topic>.md`）の形

話題ごとに 1 枚。持続するのは vault の `<topic>.md` だけ（正）。初回は作業フォルダの `report.draft.md` にこの形で書き、`publish.py` が `<topic>.md` として出すとドラフトは消える。
2 回目以降は `publish.py <topic> --checkout` で vault の報告書をドラフトへ写してから直す（ドラフトの 1 行目の `<!-- own-research-route:draft base=... -->` は消さない。マーカーの無いドラフトは初回の公開だけ受け付ける。マーカーは出すときに除かれる）。書くのは調査を止めたあと。
検査は `scripts/report_check.py`。`<...>` を埋める。参照と資料パスの表は `scripts/refs_table.py` の出力を貼る（手で写さない）。

````markdown
---
title: <話題の題>
kind: research-report
question: <問い 1〜2 行>
date: <yyyy-mm-dd>
methods: [<実際に使った手段>]
status: <complete | interrupted>
repos: []
---

# <話題の題>

## 使い方の注意

AI がこの報告書を使うときの注意。生成レポート（`gemini-report-` で始まる資料）を根拠にしない。
答えは原文（`sources/` の `.md`）で確かめ、引用するときは原文の番号（`<topic>#<n>`）かファイル名を添える。

## 実行の記録

| 実行 | 開始 | 終了 | 使った調査手段 | モデル・エフォート | 状態 | 会話の URL |
|---|---|---|---|---|---|---|
| 1 | <yyyy-mm-dd> | <yyyy-mm-dd> | <実際に使った手段> | <runs/<run-id>.json の model・effort> | 完了 | <Gemini を使った実行だけ。それ以外は —> |

## まとめ

<3〜6 行。根拠の無いことは書かない>

## 論点ごとの結果

### <論点 1>

<結果>（根拠: <topic>#<n>）

## 主張の表

| 主張 | 状態 | 根拠 | 引用 |
|---|---|---|---|
| <1 行 1 主張> | 確認済み | <topic>#<n> | <原文にそのまま在る範囲> |
| <確かめていない主張> | 未確認 | — |  |

## 未解決の点

- <取り出せなかった参照先・読めなかった資料・確かめていない主張>
- <vault に出していない資料: ファイル名と理由（scanner / frontmatter-start / frontmatter-project / ask-first / not-allowlisted）>

## 参照と資料パス

<refs_table.py の出力>
````

- 状態は `complete` か `interrupted`。中断した実行の行は終了の代わりに中断した日付を書き、未解決の点に再開の手がかりを書く。
- 同じ話題に続きを足したら、実行の記録に行を足す（実行の番号は増やす）。
- 確認済みにできるのは、根拠が生成レポートでも「vault に出していない」資料でもなく、引用が原文にそのまま（前後の空白だけ除いて）在る行。表のセルの `|` は `\|` と書く。
- 引用は主張を確かめるのに要る短い範囲にする（写しにも載る）。
- 原文へのリンクは `[表示](sources/<file>)` か `[[sources/<file>]]`。写しでは原文の番号と元の URL に置き換わる。リンクにしない `sources/...` の文字は置き換わらない。
- Gemini の会話の URL は実行の記録の列に書いてよい（vault の中だけ）。写しでは自動で消える。
- front matter に `project` の欄を書かない（vault 全体の夜間の検査に当たり、`publish.py` が止まる）。`repos` は `sync_copy.py --add-repo` が足す（ドラフトの `repos` を直す。ドラフトが無ければ先に checkout する）。足したら `publish.py <topic>` で再公開する。

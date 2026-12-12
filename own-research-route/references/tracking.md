# git の追跡と .gitignore の手順

決まりは `python3 scripts/tracking_policy.py <repo>`（gh で公開・非公開と共同作業者を引く）が出す。判定は純粋関数 `decide()` にあり、
公開・非公開・判定できない・追跡済みの 4 つの状態をテストで固定している。

| 対象 | 非公開で共同作業者なし | 公開・判定できない・共同作業者あり／不明 |
| --- | --- | --- |
| `summary.md`・`map.md`・`log.md`・`fetch-log.jsonl` | 追跡 | 追跡 |
| `sources/` のテキスト | 追跡 | 除外 |
| `sources/` の PDF・生成 HTML（`*.html`） | 除外 | 除外 |
| 実行の状態記録（`.run-state.json`・`*.lock`） | 除外 | 除外 |
| Gemini の会話の URL | `summary.md` に書く | `summary.md` に書かず、状態記録だけ |

注意: `research/<話題>/...` の形で読めない追跡済みパスは「判定できなかったパス」として出して非 0 にする（黙って通さない）。git が失敗したときも判定不能で非 0。`research/` 直下の `*.html`（`dashboard.py` の index.html）は除外、`shelf.json` などその他は決まり無し。

注意: 判定できない・共同作業者が分からないは公開扱いに倒す。`frontier.json`・`extracts.json` などの上記以外の imozuru の生成物は、spec に決まりがなく、この skill は追跡も除外も決めない。

## .gitignore を足す手順

1. `python3 scripts/tracking_policy.py <repo>` を実行し、「.gitignore に足す行」を読む。
2. repo ルートの `.gitignore` に、その行が無いものだけを足す（既にある行は重ねない）。
3. もう一度 `tracking_policy.py` を実行する。ERROR（除外すべきファイルが追跡済み）が出たら、`git rm --cached <path>` で追跡から外す。
   `.gitignore` に書いただけでは追跡済みのファイルは外れない。再実行して exit 0 になるまで終わりにしない。
4. コミット時の検査に原文のテキストが当たったら迂回せず、その repo では `sources/` を除外する。

## 片付けの注意

PDF 本体・生成 HTML・状態記録は git に入らないので手元にしか残らない。worktree で調査した場合、除外したファイルがあっても
git は worktree を消せるので、片付けで消える（別 issue で扱う）。

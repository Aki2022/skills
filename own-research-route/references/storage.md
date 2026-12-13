# 保存先（3 つの置き場）

どれも話題ごとに `yyyymmdd_<話題>` の名前（`<話題>` は英小文字・数字・ハイフン。全体 120 字以内）。パスは `scripts/locations.py` が解決する（`OBSIDIAN_DATA_ROOT`。skill にも docs にも書かない）。

| 置き場 | 場所 | 置くもの | 性質 |
| --- | --- | --- | --- |
| 作業フォルダ | データの根の `attachments/research/<話題>/`（vault の外） | imozuru の一式すべて（`sources/`・`fetch-log.jsonl`・`map.md`・PDF・html・状態記録）と `report.md`・`publish-map.json`・`runs/` | 道具はここで動かす。git に入らない（クラウド同期だけ） |
| 話題フォルダ | データの根の `vault/research/<話題>/` | `.md` だけ。`<話題>.md`（調査報告書）と `sources/`（原文・PDF の本文・生成レポート） | 調査の記録の正。vector 検索と vault の自動バックアップの対象 |
| repo の写し | `<repo>/research/<話題>.md` | 調査報告書の写しだけ（原文は置かない） | 正ではない。repo 側で直さない |

## 話題フォルダへ出すもの・出さないもの

- 出す: 報告書（`report.md` → `<話題>.md`）、`sources/*.md` の原文（中身は同一）、兄弟の `.pdf` を持つ `sources/*.txt`（1 バイトも変えず `<stem>.pdf-text.md`）、`sources/gemini-report-*.md`（生成レポート。種別はこの接頭辞で見分け、原文の中に印を書き足さない）。
- 出さない: `map.md`・`log.md`・`article.md`・`insight.md`・html・json・jsonl・pdf・鍵・状態記録・兄弟の `.pdf` が無い `.txt`。
- 出す前に、原文ごとに `fetch-log.jsonl` の OK の行（sha256 が中身と合う）があること。1 件でも合わなければ何も出さない。
- 出す前の検査に当たったファイルは出さない（WITHHELD。作業フォルダにだけ残る）。理由は `publish-map.json` の `reason`:
  `scanner`（vibe-guard `scan-text`。検査器が無ければ止まる）／`frontmatter-start`・`frontmatter-project`（先頭が `---`。vault 全体の夜間の検査）／
  `ask-first`（`via=user-browser` の原文と `--hold` で名指しした資料。依頼者に聞いて `--release`。生成レポートは対象外）／`not-allowlisted`。
  `---` の行が 2 つ以上ある原文は出すが、vector の索引が 2 つ目より前を捨てるので警告 `index-may-drop-leading-text` を map に残す。
- 出した対応表は `publish-map.json`（ファイル・vault の中のパス・sha256・種別・元の URL・原文の番号・状態）。原文の番号 `<話題>#<n>` は再実行で変わらず、消えた資料の番号も再利用しない。
- 一式は作業フォルダの `.publish-staging/`（vault の外）でそろえて照合してから置く。失敗したら置いたものを戻す。戻せなければ作業フォルダに `.publish-incomplete` を残して非 0。
- 同じ話題に書く実行は 1 つだけ（作業フォルダの `.topic.lock`）。古い鍵は奪わず、報告して止まる。人が確かめて消す。

## 写しの状態

`sync_copy.py` の終了コード: 0 最新（作った・書き直したときも）／3 先に聞く／10 古い（`--check` のみ）／11 repo で直接直されている／12 無い（`--check` のみ）／13 印の無い同名のファイル／14 `--add-repo` 後で再公開が要る。
写しの冒頭に、写しであること・正の場所・`source_sha256`（vault の報告書のファイル全体）・`copy_body_sha256`（冒頭を除いた本文）を書く。
11・13 は上書きせず止まる。Gemini の会話の URL は写しに載せない。

## データ repo

vault の自動バックアップ（夜間のジョブ）が話題フォルダをコミットする。この skill はデータ repo で git を動かさず、コミットもしない。

## 実行の状態記録 `<work>/.run-state.json`

```json
{"run": 1, "started_at": "2026-12-12T12:00:00+00:00", "status": "running", "methods": ["gemini-deep-research"], "gemini_conversation_url": "", "saved_files": []}
```

`status` は running・complete・interrupted。出さない（作業フォルダにだけ置く）。実行ごとの取得の一覧は `runs/<run-id>.json`（`run_check.py` が作る）。

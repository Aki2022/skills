# 手順書：プロダクト UI（ログインした後の画面・ダッシュボード）

操作が主目的の画面を作る。道は今のまま。`references/practice.md` の 3・4 は LP で確かめたもので、プロダクト UI には当てない。

## 段

1. **blueprint を確かめる。** `own-infoarch-author` の blueprint（プロダクトに 1 つの項目と、画面ごとの項目）。無ければ `own-infoarch-author` で作る。プロダクトに 1 つの項目はオーナーが 1 件ずつ承認する。どのストーリーにも応えない画面は、優先度を書けないと報告し、一般的な配置で作らない。
2. **design を確かめる。** `own-design-author` の L0。`ux/design/` が無ければ `own-design-author` へ渡す。
3. **画面を作る。** `own-web-build` の、blueprint を使う場合の手順。
4. **確かめる。** `own-deliverable-check`（構造・骨格・状態・描画後の実測）。
5. **repo 自身の必須 check。** 出荷する木で `repo_checks.mjs run`（`playbooks/persuade.md` の 10 と同じ。クリーンな checkout・受け取り証は木に結ばれる。宣言が無ければ止まって「宣言する」と言う）。受け取り証が無い・古い・赤のまま「出荷できる」と言わない。
6. **報告する。** 通した検査、欠落、未カバー、repo の必須 check の結果（`references/ship-report.md`）。

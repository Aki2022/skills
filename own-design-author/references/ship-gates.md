# 出荷ゲートの接続

`design-ship`は、cleanなcommitに対するL0 `--ship`、ソースのL1、固定環境のL2を実行する。
L0だけの成功を出荷合格としない。各段階の対象0・欠落・終了コード不一致・古い描画結果は停止する。
niceの提案値だけなら警告を保持するが、mustの未承認・未カバーは失格。

## 薄い層（`thin_layer: true`）の出荷

項目が無いので、出荷の証拠は床で数える。`--ship` は、未承認のトークン（1 つでも）・未承認の逸脱・ブランドの核が無い／未承認、で L0 が止める。出荷契約（`validate_web_result`）は、マニフェストの床が固定ファイル（`references/thin-floor.json`）と同じこと、全ての描画の対象で床の検査が全部測れて 0 であること、宣言した逸脱ごとに範囲に当たった数と黙らせた数の記録があることを確かめる。床が空・減った・欠けた・測れていないものは出荷の証拠にしない。台帳に項目の行が残っていれば L0 が止める（`retire-approvals`）。詳細は `thin-layer.md`。

## チャネルの宣言

design.yamlの任意の`channels`は、名前をキーにした辞書。`ship: true`のチャネルだけが出荷対象。
各チャネルに次を宣言する。現在実装する媒体はweb。

- `ship`: 真偽値。`false`のチャネルは出荷しない。
- `media`: `web`。
- `ship_command`: 既存のdeploy/export入口を指す、空でないargv配列。shell文字列ではない。
- `artifacts`: 出荷するファイルまたはディレクトリのrepo相対パス配列。ディレクトリは全ファイルへ展開する。空・symlink・repo外は失格。
- `merge_base`: 予測マージの基準ref。例は`origin/main`。欠落・競合を成功扱いにしない。
- `build_command`: 必要な場合だけ、対象checkoutで成果物を構築するargv配列。
- `render_servers`: validation.jsonの全URL環境変数をキーにした辞書。各値は`command`（argv配列）と`path`（同一origin内のパス）、または`same_as`（`command`を持つ別の行の環境変数）と`path`。`same_as`の行はサーバーを起動せず、その行のサーバーの別のパスを描く。commandは割り当てた`{port}`を使う。起動場所は検査対象のcheckout。

既存のbuild/deploy経路を調べ、実際に出荷するファイル集合を指定する。検査中に変わるcacheを出荷物へ混ぜない。
必要な成果物を省いて検査を通すこともしない。コマンドを自動生成したり、新しい依存・認証・CIを導入したりしない。

## 実行の違い

```sh
design-ship --repo .
design-ship --repo . --doctor
design-ship --repo . --channel web
```

ブランドの核（`brand-core.yaml`）が repo にあって未承認なら、L0 の `--ship` が `ship gate: unapproved brand core` で止める（他の未承認の design 値と同じ）。核が無い repo は止めない（警告 `brand core not defined` だけ）。

引数なしは全出荷チャネルの検査だけ。`--channel`を明示した場合だけ、合格後にその`ship_command`を実行する。
deploy/export自体の認可を別途守る。実装テストから本番コマンドは実行しない。
`--doctor`はチャネル宣言・有効化marker・scannerを保持するhookと現在の拡張を検査する。

ゲートが未使用のloopback portを選び、各serverを対象checkoutで起動する。既存のURL環境変数を
別checkoutの画面の証拠として流用しない。全serverを終了し、各段階の対象数・固定環境・2回分の測定と画像hashの一致を確認する。
commit/tree・design入力・出荷ファイル集合のhashが検査中に変われば停止する。
出荷コマンドにはDESIGN_SHIP_COMMIT / DESIGN_SHIP_TREE / DESIGN_SHIP_ARTIFACTS_JSONを渡し、その同じ成果物を扱わせる。
結果は`ux/design/.resolved/ship-<channel>.json`。この生成記録を過去の成功からコピーして代用しない。

## hookとmiseへの導入

本番repoへの導入は記録済みの承認範囲で行い、既存hook・scanner・他の拡張を保持する。
core.hooksPathを変更せず、対応しないdispatcherを自動で書き換えない。

- PATHへskillのscriptsを供給し、既存依存を持つPythonをDESIGN_AUTHOR_PYTHONで選ぶ。端末固有のパスをrepoへ保存しない。
- templates/mise.design.tomlのtaskを既存設定へ統合する。design:shipは検査だけを呼ぶ。
- hooks/pre-push.d/60-design-shipを既存vibe-guardの拡張ディレクトリへ置く。端末に1つだけ置き、skillの正典を指すsymlinkにする。repoごとの複製は作らない。
- 拡張は`ux/design/design.yaml`を持つ全repoで動く。repoごとの有効化は要らない。skillを呼ばずに画面を直した変更も、push時に同じ検査を通す。設計に触れないpushだけは、下の「pre-pushで検査する変更」のとおり検査を省く。
- 旧来の.vibe-guard/design-ship.enabledは残してよいが、文字列1以外（壊れた・symlink）は停止する。markerで検査を無効にする経路はない。欠落コマンドも停止する。

vibe-guardがscanner後に保持したpush refsファイルを拡張へ渡す。拡張は
`design-ship --pre-push --refs-file <file>`を呼び、pushするcommitとチャネルの基準refを
`git merge-tree --write-tree`で統合した木を、隔離checkoutで同じ検査（L0/L1/L2と、必要ならAFM段）に通す。
元checkoutや別branchの承認・起動済み画面は代用しない。削除refだけのpushは出荷なしとして報告する。
DESIGN_SHIP_COMMAND / DESIGN_AUTHOR_COMMAND / DESIGN_CHECK_COMMANDは、既存runtimeの単一実行ファイルを指定するための環境変数。
任意のshell文字列を評価しない。

## pre-pushで検査する変更

`design-ship --pre-push`が検査（L0/L1/L2/ITEMS/AFM）を走らせるのは、pushが基準refへ加える変更に設計の経路が含まれる時だけ。
含まれなければ検査を省いてexit 0で終わり、省いたことと理由を標準エラーと出力JSONの`skipped`に残す
（`design gate skipped for <チャネル> (...): the push touches no design path ...`）。削除refだけのpushは、従来どおり出荷なしとして報告する。

設計の経路は次の和。repoのパスはコードに書かず、どちらもゲート自身の読み取り元から得る。

- layer paths: `references/layer-paths.json`の全entry（`scripts/layer_paths.py`が読む）。移行前の配置を示す`foreign_roots`も含める。
- ゲートが描いて検査する画面のソース: repoの宣言から読む。`validation.json`の`html`（L1の対象）、`pages`の`sources`（git pathspecのglob）と`covered`・`excluded`・`routes`のパス、出荷チャネルの`artifacts`、`tailwind.json`の配置先、`asset-exports.json`の配布先。

判定は、予測マージの木が基準refの木に加える差分（削除を含む）に、上の経路が1つでも入るか。
pushした枝の上にある設計変更は、基準へ入るまで検査し続ける（安全側）。

画面のソースを機械的に決められないrepoは、従来どおり全検査を走らせ、その理由を出力JSONの`notes`と標準エラーに残す。決められないのは次の時。

- `validation.json`に`pages`（画面の棚卸し）が無い。
- 棚卸しが不正（`page_inventory.check_pages`が誤りか警告を返す。どのURL環境変数も画面に対応づけられていない場合を含む）。
- `validation.json`か設計configが読めない。

描画サーバーの`command`は起動の方法を示すだけで、どのファイルがその画面を作るかは示さない。だからURLの画面は、棚卸しがその画面に対応づけた時だけ数える。
置き場所の移行が済んでいないrepo（`LAYER_LAYOUT_FOREIGN_ROOT`）は、検査を省かず止まる。

限界: 画面のソースに宣言していない共有部品やCSSだけの変更は、設計の経路に入らず検査を省く。検査したい範囲は`pages.sources`に宣言する。

## AFMが使えない時

AFM（端末のモデル）の違反は警告にとどまり、出荷を止める条件にしない。使えないことも同じ扱いで、止めない。
検査が走るpushでAFMが使えない（`fm models`が`modelNotReady`を返すなど）時は、AFM段を`unavailable: true`・`judged: 0`・exit 1で記録し、
理由つきの警告（`AFM judgment was not run (<理由>); ...`）を結果の`warnings`と領収に残す。`afm.json`にも`unavailable`の理由を残す。
未判定の対は`verdicts`に入らず、合格や違反0件とは読まない（`skipped`に`AFM:unjudged`として残る）。
L0・L1・L2・ITEMSの失格は、これまでどおり止める。

## pre-pushが固定描画の不一致で止まった時

設計と関係のないpushでも、設計の経路を含むpushや画面ソースを判定できないpushは描画まで走る。環境が固定と違うと、`design-ship --pre-push`はexit 2で止まり、標準エラーの`design-ship: …`行と結果JSONの`errors`に原因を出す。
`design-ship: L2 <env> wrote no report: fixed runtime mismatch: node_version expected v22.12.0 actual v26.1.0; to use Node v22.12.0 set DESIGN_AUDIT_NODE to that Node binary`
違うキーは全て並ぶ。node_versionなら、行末が必要な版と`DESIGN_AUDIT_NODE`を言う。その版のNodeの実行ファイルを`DESIGN_AUDIT_NODE`に指して、pushをやり直す（フックはpushしたシェルの環境で動く）。
行の形と直し方の全体は`web-validation.md`の「runtimeが固定と違う時」。`errors`の1行目（`predicted merge ship gate failed`、次いで`L0/L1/L2 validation failed`）は総称で、原因はその後ろの行にある。

## 実経路の検証

自己テストは実Chromiumと既存fontを使い、正常系と、L1違反・字体fallbackの拒否を検証する。
一時Git設定へ元設定をincludeし、実scannerと既存拡張を保持したhookコピーからbare remoteへpushする。
未承認mustの拒否と、人工fixtureの承認後の到達、同じmise入口を確認する。
ユーザーの設定・global hook・実プロジェクトの承認台帳は、このテストで変更しない。
実ブラウザ・hook用環境変数を指定しない時のskipは、実経路の合格に数えない。
これは人工repoでのゲート検証。実パイロットの全画面合格や本番デプロイ完了とは区別する。

## 本番接続を後続に残すローカル統合検査

本番CIへの接続を後続WSに明記しているrepoは、PRのpush前検査に限って任意の
`integration_gate`を明示できる。これは`channels`の出荷宣言ではなく、本番の配布入口・成果物を保護した証拠にもならない。
ローカル統合検査を設定しても、通常の`design-ship`および`--channel`は実際の出荷チャネルがなければ停止する。
既存のmarker・hook・scannerは保持する。`--pre-push`は宣言された出荷チャネルとローカル統合検査を両方実行し、一方を代用しない。

```json
{
  "integration_gate": {
    "media": "web",
    "merge_base": "origin/main",
    "prepare_command": ["npm", "ci"],
    "render_servers": {
      "DESIGN_WEB_URL": {
        "command": ["npm", "run", "dev", "--", "--port", "{port}"],
        "path": "/"
      }
    }
  }
}
```

許可するフィールドは上記4つだけで、`prepare_command`だけが省略可能。
コマンドは実repoの既存経路に合わせる。依存導入には別途そのrepoでの承認が必要で、設定が認可を代行することはない。
`ship_command`・`artifacts`・`ship`は受理しない。各URLの書式・網羅性は出荷チャネルと同じ規約を使う。

`design-ship --integration --repo .`は現在のclean commitを検査する。
`--pre-push`は同じ予測マージ木の隔離checkoutで、まずL0 `--ship`を実行する。L0はcommitされたux/design/だけを読むので、
L0で止まる時は時間のかかる準備コマンドを実行しない。L0を通ったら準備コマンドを実行し、commit/treeが変わらず、
trackedまたは未追跡のソース変更がないことを確認する。依存・build cacheは既存ignoreの範囲に置く。
その後、L1、固定描画L2を対象0・欠落・不一致を拒否して実行する。
serverはそのcheckoutで起動し、外から渡されたURLは利用しない。変更された承認・不正なソース・描画差異は停止する。

結果の`scope`は`local-integration`、`production_protected`は`false`、`deployment`は`not-applicable`。
commit/tree・元push commit・予測マージの有無・design入力・実描画の証拠を記録し、出荷物のhashや配布完了は記録しない。
現在checkoutでの結果は`ux/design/.resolved/integration.json`へ出力する。
予測マージの結果はhookのJSON出力に含め、隔離checkoutは検査の成否にかかわらず除去する。
予測マージの基準は、今の基準refと、同じpushでその基準のbranchが更新される先の両方。doctorはdispatcherを写しで実行し、失敗した拡張の終了コードを伝えるかを確かめる（文字列の確認だけにしない）。git・refsの読み取り・基準・予測マージ・dispatcherの確かめは`scripts/ship_base.py`でIAの出荷の関門と共有する（ADR-20261115-design-ia-two-skills-shared-base、biz_ops）。

通常PATHへの導入では、既存の利用者binに3つのdesign-author/design-check/design-shipを正典scriptsへのsymlinkとして置ける。入口は相対・多段symlinkを解決して正典と同じPython実装を起動し、別コピーの実装を持たない。既存の実体や異なるlinkを無断で置き換えない。

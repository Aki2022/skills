# 手順書：説得する成果物（LP・チラシ・ポスター）

読んだ人に行動を取ってもらう成果物を作る。考え方は `references/practice.md`、節の型は `references/types/`、審査は `references/judging.md`。

縛りは 1 つだけ：**事実を作らない**。layer（positioning・design）に無いものは、成果物の側で足してよい。足した所に印を付ける。

出すものは、作業フォルダ `ux/build/<成果物の id>/`（layer-paths の `build`。repo が別の置き場を決めていればそちら。repo の外には作らない）に置く。repo の成果物そのものへ書き込むのは、仕上がりの門を通ってから。

道具（Playwright・PyYAML と jsonschema のある Python）は自動では入れない。探し方は道具が持つ（`outline_check.mjs` の第 1 引数は `auto`。Python は `dependency-python`。`references/outline-check.md`）。自作の回避策で進めない。**必須の検査（8 の 3 つ）が走れなかったら、その成果物は「完成」でなく「未測定」**：台帳（`machine_gate.unmeasured`）に検査の名前を書き、引き渡しの 1 行目に「未測定：…」と書き、審査員を立てない（聞ける実行なら、止まって人に入れてもらう）。

## 段

1. **依頼を固める。** 誰に・取ってほしい行動 1 つ・器・目的を 1 行ずつ書く（入口の手順 1 の言い直しをそのまま使う）。あわせて、題材が**規制のある分野**かを、`references/persuade-rules.md` の 1（閉じた一覧は `assets/regulated-fields.json`。迷ったら規制ありとして理由を 1 行）で決めて控えに書き、3 で outline の `regulated:` に写す。該当すれば、8 で `own-website-audit` の外部基準を必須にし、3 の `facts` の `limits` に限界とリスクを入れる。
2. **layer を読む。** repo の positioning（セグメント・提供価値・証拠・代替）と design（ブランドの核・値・媒体ごとの大きさ）を読む。無い項目・足りない項目を控えに書く。足りなくても止まらない。
   - positioning に無い読み手・価値・代替は、「提案」と書いて先へ進む。証拠（数字・実績・条件）だけは、repo の中（実装・spec・検証の記録・既存の資料）から根拠を探し、無ければ使わない。
   - 根拠は原文を開いて確かめる。前に作られた棚卸しや控えは索引として使い、原文と違えば原文を採って、違いを控えに書く。実装は、部品があることではなく、画面から実際に呼ばれていることを確かめる。今ある成果物（古い LP など）の文言は証拠にしない。
   - **ブランドの核は、カンプより先に、この順で決める**（形と検査は `own-design-author` の `references/brand-core.md`）：① 記録 `ux/design/brand-core.yaml`／② 無ければ repo の提案 `ux/design/proposals/brand-core.yaml`（使う。台帳に「未承認の核」の印が付き、承認まで出荷は止まる。色の token は repo の token か `proposals/brand-core.tokens.json`。どちらから取ったかは台帳の `brand_core.colour_places`。ページ側で作らない。`persuade-rules.md` の 4）／③ どちらも無いときだけ、5 でカンプから案を起こす。核があれば、カンプは核に合わせて描かせ（4）、新しい核も新しい色も起こさない。有無と承認は `design-author check` の警告と `counts.brand_core` で控えに書く。未承認の核で作ったページは、承認まで出荷できない。
   - どのブランドで作るかを決め、3 で outline の `brand:` に書く。既定は `default`（この repo の唯一のブランド）。核があれば、その `brand` の id でもよい（それ以外の名前は `infoarch-author check` が失格にする。規則は `own-infoarch-author` の `references/contract.md`）。依頼が別のブランドを名指ししたとき、repo にブランドが複数あるとき（ブランドごとの directory があるなど）は、推測せず止まって聞く。`own-brand-resolve` は、ブランドが名指しされたときに値と出所を調べる参照で、どれを使うかは決めない。
3. **outline を書く。** `assets/outline.template.yaml` を写し、器に合う型（`references/types/lp.md`・`flyer.md`）を引く。15 行くらい。文案は書かない。`brand:` に、2 で決めたブランドを書く。`regulated:` に、1 で決めた分野の id（無ければ `none`）と理由を書く（無いと 8 の門で落ちる）。作業フォルダの outline は**毎回新しく書く**（repo に同じ id があっても、それは repo の素材。写さず、違いは 11 で報告。`persuade-rules.md` の 3）。
   - 型が決める事実（`lp.md` の「決める事実」）を、outline の `facts:` に 1 行ずつ、根拠の場所／「提案：オーナーへの質問」／「対象外：理由」で書く。
   - **最初の画面の項目**（lp。`lp.md` の「最初の画面の項目」）を outline に書く：`hero.authority`（権威は **1 つだけ**。ほかの手がかりは trust-strip に置き、`trust_strip.cue` に書く）・`hero.offer`（特典があるときだけ。無ければ「対象外：理由」）・`hero.cta_microcopy`（ボタンの隣の 1 行が頼る事実の id）・`ad_traffic`（広告で呼ぶか）・`hero.ad_keywords`（広告のキーワード。広告を使うなら必須）。値は根拠の id か「対象外：理由」。根拠が無い権威・特典を作らない（`outline_check` の `hero-fields`）。
   - **段 0（組む前の Jev）：** outline の主張（`claims.json`）ごとに、引き先が解決できるか・主張の数字が引き先にあるかを機械が見て、Jev が主張 × 引き先の組に問う（`claim_gate.mjs outline`。`outline_check.mjs` に `--receipts` を渡すと、この受け取り証の有無も見る）。機械の所見（引き先が解決できない・数が無い）は、直すか理由つきで記録（`jev-dispositions.json`）するまで組まない。Jev の所見は参考で止めない（精度が証明された種類だけ昇格して止める。`judging.md`）。鍵が無い・サービスが落ちているときは「Jev 未実行」と報告に書く（出荷は止めない）。形は `own-infoarch-author` の `references/steps/06-review.md`。
   - **門（組む前）：** `facts` に「提案：」が残っていれば、一覧をオーナーに見せて止まって聞く。無人で進めるよう言われたときは進めるが、一覧を最終の報告と `direction.md` の先頭に置き、件数は台帳（`facts.open`）に残る。ページに「確認中」を並べない。
   - 型の節ごとに、置く材料を 1〜2 行で割り当てた表を控えに作る（節・言うこと・出どころ）。読み手の問い（`references/practice.md` の 1）を起こし、どの節が答えるかを同じ表に書く。答える節の無い重い問いを残さない。
   - 材料の無い節は、型の「実績が無いとき」などの代わりを選ぶ。それも無ければ、オーナーへの質問に書いて節を省く。
4. **カンプを描く。** `assets/comp-fields.template.json` を写して `Content` を埋め、`own-image-gen` の窓口に渡す（1 枚）。`Content` に書くのは、サービス・読み手・取ってほしい行動・運営者・文言の言語だけ（3〜4 文）。サービスの説明は、2〜3 の段で確かめた事実だけで書く。outline・事実・「写真を使わない」のような縛りは書かない。色・書体・組み方は指定しない（ただし核があるときは、`Color palette` に核の色の役を token の値で、`Style` に性格を表す語と絵の調子を書く）。`Style` に書くのは、何を目指すかという調子だけ。核の `imagery.never` と、組み方の値（角丸・影・線の太さなど）は書かない。これらはカンプを貧しくするだけで、6 でページの絵を選ぶときに使う。参照の画像は、文章で調子を説明するより効く。repo の `ux/design/` にある人が承認した実物の画像か、参照元（2 の段で決めたブランドや、オーナーが名指ししたサイト）の画像を `own-brand-resolve` が渡す出所と権利の範囲で、`own-image-gen` の `--anchor` に渡す（`Style references` は窓口が埋めるので、`fields.json` では空のまま）。権利が分からない画像と、生成した画像は渡さない。渡せる画像が無ければ、無いことを記録に書く。ページの節が多く、1 枚では最初の画面が小さくなるときは、最初の画面だけをもう 1 枚描いてよい（画像の上限に数える）。画像の上限と見積もりは `own-image-gen` と作業の記録に従い、上限を超えるなら描かずに止まって聞く。省くときは理由を記録に書く。
5. **カンプを読む。** 取るのは見た目の形と調子（最初の画面の組み方、強弱、絵の種類と置き場所、色の役、余白）。節の数と順は outline に従い、カンプに無い節はカンプの調子で足す。カンプの文言・数字・実績は使わない。
   - カンプにある写真・イラスト・図を一覧にし、ページでどの絵で埋めるかを決める。outline の節のうち、絵が要る節（`hero`・`problem`・`how`・`showcase` など）も一覧に足す。
   - 2 の③（repo に核が無い）のときだけ、カンプの色調と design の今の値から**ブランドの核の案**を作業フォルダに書く（repo の核が広い面に使える色を白しか持たなくても、別の核を起こさず、足りない点を「design への提案」に載せる）。形は核の記録そのもの（`own-design-author` の `templates/brand-core.yaml`。性格を表す語 3〜5 個・色とその役（4〜6 個）・書体・絵の調子・ロゴ）で、名前は `brand-core.yaml`。色と書体は token の id で指す。カンプから起こした新しい色は、同じ作業フォルダに提案値の token（`origin: proposal`）の DTCG ファイル `brand-core.tokens.json` として足す（採るときはファイルを移すだけ）。主の行動の色と書体は design の値を守り、色は主の行動の色と並べて調和するものを選ぶ。図を塗り分ける色が要るなら `accent` の役として 2〜3 色足してよい。案で組み、「design への提案」に載せる。design が絵の追加を禁じていても、絵は置き、同じく提案に載せる。
6. **ページを組む。** 1 つの HTML。組み方は自由。
   - 節は outline の順に置き、節ごとに印を付ける（`data-section="<節の id>"`）。主の行動のボタンには `data-action="<行動の id>"`。
   - 最初の画面の主の絵に `data-hero-visual`、ボタンの隣の 1 行に `data-cta-microcopy` を付ける（描画の検査が見る。広告のキーワードがあれば、最初の画面の見える文に入れる）。事実（数字・実績・条件・製品の動き）を述べる所には、`data-proof="<証拠の id か、repo の中の根拠の場所（ファイルの道）か、https の URL>"` を付ける（値は outline の ref から選ぶ。`proof-refs`）。付ける単位は、文か、1 つのことを言うかたまり（箇条書きの 1 項目・図 1 つ）。**1 つの `data-proof` は、文が複数の根拠に頼るとき、引き先（ref）を空白で区切って並べてよい**（`data-proof="prf-1 docs/a.md#item-3"`。引き先は `パス#項目` でもよい。どの ref も outline の ref であること。`proof-refs`）。1 文に事実が 2 つあれば、それぞれを支える ref を並べる（片方だけ印にすると、もう片方が言い過ぎに見える）。根拠の無い事実は書かない。オーナーに確かめたい所には `data-proposal="true"` を付け、控えに理由を書く（根拠はあるが、出してよいかを聞きたい事実は両方付ける）。見本には `data-sample="true"` を付ける。
   - 型の決まりを守る：`hero` から `proof` までの見出しは読み手の得か困りごとで言う／主の行動は 1 種類で 3 か所以上、最後の節のボタンも同じ文言／欲しいと思わせる節が先、信用・限界・条件は後／限界は該当の節の中に 1〜2 文で置き、限界だけの節を作らない／1 節 1 役、1 節 1 主役／入口と出口をそろえる／初めて出る語に一言。
   - 文は短く。節の本文は 1 かたまり 2〜3 行まで。長くなる説明は、図・表・箇条書き・絵に置き換える。文字だけの節を 2 つ続けない。
   - 絵を置く。5 の一覧の役を、`own-image-gen` で作るか、repo にある絵・HTML と CSS や SVG で描いた図で埋める。絵が 1 つも無いページにしない。`hero` と `showcase` の絵は、`own-image-gen` で作った絵か、製品の実物の画面（無ければ 6 の見本）で埋め、色の四角や線のアイコンを並べただけの、図形だけの SVG で埋めない（HTML と CSS や SVG で描く図は、`how` のような仕組みを説明する図に使う）。上限のため作れないなら、止まって聞く。絵に事実（数字・実績・画面の中身）を描かせない。画像の上限は 4 の段と同じ扱い。
   - 実物（製品の本物の画面や出力）は `showcase` に置く。無ければ、「架空の例」「見本データ」と明記した見本を実物の形で置き、控えに「出荷の前に止まる」と書く。見本は、項目と並びを実装に合わせ、実物と同じ密度で中身を入れる。何であるかと読み方を添え、製品がまだ出していない種類の結果は見せない（`lp.md` の `showcase`）。見本と明記した枠の中では、架空の数字や名前を入れてよい（空欄や伏せ字にすると、何が手に入るかが伝わらない）。実在の人や組織の名前は使わない。見本に、実物に無い要素（写真など）を混ぜるなら、見本の注記で断る。
   - 行動の送り先は `persuade-rules.md` の 2 の 1 つの決まりに従う：根拠のある実の行き先はつなぎ、根拠の無い行き先は開いた事実（つながず、約束の文も書かない）。`dead_actions`・`ungrounded_promises` は出荷を止める。
   - 色と書体は design の値と、核（案を含む）を使う。広い面（ページの地・帯）に敷くのは、核の `wide_surface: true` の色だけ。主の行動の色は行動の役の所だけ。写真と絵は、核の `imagery`（調子・使ってよい色の役・描かせないもの）に合わせる。`ux/design/` が無ければ `own-design-author` へ渡す。
   - 色は、最初に名前をつけた custom property（`:root` の `--…`）として 1 回だけ書く。名前と値は token（解決済みマニフェストの `css_variables`）か、核の役が指す token（案・repo の提案は、それぞれの `brand-core.tokens.json`）から取り、**token にも核にも無い色を作らない**（`colour-source`）。ほかの所は `var(--…)`・`currentColor`・`none`・`transparent` で参照し、色を書き直さない（`outline-check.md`）。
   - **書体**：デザインが指す web フォントは、build folder に自前で置く（repo の assets から写す。外のネットワークは使わない）。ファイルが repo に無いホスト指定の書体は、黙って替えず、`facts.fonts` を「提案：…」にしてオーナー・design への質問にし、台帳の `fonts.deviations` に残す（`fonts` が見る）。
   - **描画の実測の限界を先に守って組む**（落ちてから直すと 1〜4 巡かかる）。数は書き写さず、組む前に `own-design-author/references/measurement-profiles.json` の `thresholds` と `ux/design/.resolved/web.json` の `minimums` を読み、その中で書く：寸法・行の高さ・角丸は種類を絞って使い回す／透明度のある色は使わない／タップ領域と本文の下限を守る／余白は基準の倍数／見出しの段を飛ばさない／見出しに `word-break: auto-phrase` と `text-wrap: balance`、細い列の文字に `white-space: nowrap`（`practice.md` の 7）。
   - 狭い画面（375px）と広い画面（1280px）の両方で読めること。狭い画面では、表をそのまま縮めず、主役の列だけを残すか、1 件 1 枚の札に組み替える（横に送らないと主役が見えない形にしない）。同じ形の札を縦に長く積まない。外のネットワークに依存しない。
7. **自分で見る。** 画面の画像を撮り、カンプと並べて見る。見るのは 4 つ：LP に見えるか（社内の資料に見えないか）／節ごとに主役が 1 つあるか（とくに後半）／カンプの絵の役が埋まっているか／狭い画面で主役が見えているか。足りなければ 6 に戻る。次に、読み手になって上から読み、日本語として不自然な文、長すぎる文、意味の取りにくい語を直す。
8. **審査に通す。** `references/judging.md` のとおり、次の順：
   - **機械の門**：必須の 3 つ（pre-build＝`preflight.py`・static-audit＝`audit_html.py`・render-measure＝`measure_items.py`（`measure_render.mjs` と項目の検査）、LP は profile `lp`。`.resolved/web.json` が無ければ L0 で作る）を `required_runs.mjs record` で包んで流し、`outline_check.mjs auto outline.yaml index.html --repo <repo> --receipts receipts.json --ledger ledger.json` を通す（コマンドは `outline-check.md`）。落ちた検査は直してから進む。**走っていない必須の検査は未測定（exit 3）**で、合格にしない。`ux/design/` が無い repo だけ必須の対象外で、「確かめていない」と報告する。落ちた `design-palette` の色がすべて核（提案）の token の色なら、核が採られるまでの既知の赤として控えに書く。
   - **Jev の段 2（機械の門のあと、LLM の審査員の前）**：描画したページの文を 1 文ずつ（`data-proof` の印は引き先と突き合わせて）、言い過ぎ・印の無い見本や作り話の声・読み手に不利な条件（費用・義務・データの使い方・やめ方）の脱落・禁じた断定の言い方を Jev に問う。`required_runs.mjs record jev-text -- node claim_gate.mjs page index.html --repo <repo>` で包んで流す（必須の 4 つ目だが、**参考の検査**：走っていなければ「Jev 未実行」と報告に書く。出荷は止めない）。止めるのは機械の所見と、昇格した種類の所見だけで、それは審査員を立てる前に、直すか `jev-dispositions.json` に理由つきで記録する。それ以外の Jev の所見は、`jev-report.json` に残り、`render` が pack に写し、`brief` が審査員に「見る場所」として渡す（所見としては扱わせない。`judging.md`）。
   - **draft・赤・未測定**：審査は診断だけ。台帳は書き換えず `render --diagnose`。結果の行は `diagnosis-only (…)`（合否なし）。
   - **外の基準の監査**（`own-website-audit` の route モード。**1 で規制ありなら必須**で、機械の門に `external-audit` が加わる）：**審査員より先に、整えた本文に 1 回だけ**当てる。見るのは外部の規則（法令・審査基準・運営者・プライバシーと規約・a11y・SEO・計測と同意・技術）だけで、マーケ・分かりやすさ・CTA・視覚の崩れ・証拠に対する言い過ぎは Jev の段と審査員が見る。所見は `Blocks-ship`・`Fix-in`・`Rule`・`Quote` を持つ。**止める所見（`Blocks-ship: yes`・P0・P1）は、審査の巡の前に、直す（直したら前回の報告と差分を渡して再監査。前回の報告が古い形式なら、引き継ぎなしで全部が開いている扱いになり、注意が出る）か、`audit-dispositions.json` に accepted・deferred と理由で記録する（`rule`・`quote` の無い古い記録は `audit-dispositions-migrate` で新しいファイルに移し、人が確かめて使う。`outline-check.md`）**。残ると `external-audit` が赤で、審査員を立てない。止めない所見は誰にも聞かず、10 の報告の「この成果物の外」に回す（`references/ship-report.md`）。受け取り証・記録の鍵・再監査は `outline-check.md`。
   - **審査員**（`ad`・`mk`・`tg`・`r1`。役ごとに別の agent で 2 回。`judging.md`・`judging-kit.md`）：調整役が 1 度だけ描き、役ごとの材料だけを渡す。`judging` が `blocked` の間は立てない。**絞った審査**：言い過ぎ・作り物・不利な条件の脱落は Jev の段が先に見ている。審査員が見るのは、読み手に伝わるか・押せるか（`unclear-section`・`dead-action`）、見た目の崩れ、水準の床、Jev の所見への異議。2 巡目からは、変わった節だけが新しい所見を出せる（`judging.md` の「段階の審査」）。次の巡の前に、確定した所見を**すべて**直すか理由つきで記録する（1 件ずつ巡を回さない）。**頼む文は自分で書かない**：`brief` が役ごとのフォルダと `jobs.json`（モデルつき）を作るので、その行をそのまま立てる。審査員の返事のあと、`candidates` が作る候補を確かめ役（`vf`）が崩そうとし、`decide --verify` に渡す（確かめられていない所見は確定しない）。**判定は `decide` が、確定した所見で出す。点は参考値**。基準ページ（`ux/judging/`）があれば先に `calibrate`。所見が無くなるまで直す（上限 3 巡）。直しはページのミスと表記だけ。型や手順書に及ぶ指摘は保留に、オーナーにしか埋められないものは質問に積む。
   - 問いごとの「このページで答えられるか」の判定（Jev）は、道具が無い間は飛ばし、飛ばしたと報告する。
9. **控えをそろえる。** 8 の `ledger.json` が、節の一覧（outline と合っているか）、事実の文と引き先の一覧、提案・見本の一覧、行動の一覧を書き出している。`direction.md` の控えは、これを写す。outline と違う節があれば、outline を直すか、ページを直す。
10. **仕上がりの門。** 見た目はオーナーの目で決める（審査の合格は、オーナーの確定の代わりにならない）。**報告とオーナーへの質問に載せるのは、出荷を止めるものだけ**（どの質問も 1 行目に、止めるか・重大度）。止めない所見は直す場所ごとの「この成果物の外」の 1 塊にして、誰にも聞かない（`references/ship-report.md`。塊は `audit-report --owner-md` が書く）。オーナーに見せるもの：ページ、カンプ、outline、審査の結果（落ちたまま終えたならその項目）、保留の一覧、オーナーへの質問、design への提案、ブランドの核の案（`brand-core.yaml` と `brand-core.tokens.json`。オーナーが採るなら、2 つのファイルを repo の `ux/design/brand-core.yaml` と `tokens/` へ移す。承認はオーナーの言葉で `design-author approve` が記録する。AI は承認を書かない）、出荷の前に止まるもの（見本・提案の印）。見本か提案の印が 1 つでも残っていれば、出荷の承認依頼を作らない。**承認依頼の前に、配信される形そのもの（配信ビルドの出力。ソースの木ではない）を確かめる**：ビルドが自前フォントのフォルダなどを黙って落とすと、本番は測った版と違う書体で出る。`deploy_check.mjs <出力> <ページ> --repo <repo> --measurement-hosts <outline の measurement.hosts か none>` を `required_runs.mjs record … deploy-layout` で包んで流す（`outline-check.md`。静的な 1 ページは build folder を出力として、先に `git add` してから）。ページが参照するファイルの欠け・フォントの中身が pin と違うもの・出力に無い内部リンク・canonical と OGP の欠けやサイトの外・CSP（ページの meta・`_headers`・`firebase.json`）が計測ホストを塞ぐもの・git に載っていない参照ファイルが落ちる（レビューが 1 件ずつ見つけていたもの）。自分のサイトの絶対 URL のリンクも内部リンクとして確かめる。読まない配信設定（`vercel.json`・`netlify.toml` など）が CSP を宣言しうるとき・サイトの origin が分からないときは未確認（exit 3）で、合格にしない。`links` の警告（手元のリンクが 0 件で外のリンクがある）は報告の「確かめていない範囲」に書く。流さなければ「配信の形は見ていない」と報告する。
11. **outline を repo に置く。** 仕上がりの門を通ったら、2 の③で起こしたブランドの核の案だけを repo の `ux/design/proposals/brand-core.yaml`（提案値の token は `proposals/brand-core.tokens.json`）に置く（読まれない置き場。採るのはオーナーで、ファイルを移すだけ。①②のときは何も置かない）。outline を `ux/infoarch/directions/<成果物の id>.yaml` に置く（`id` は台本の id と同じ）。**同じ id の outline が既にあるとき**：先に読み、作業フォルダの outline との違いを報告し（3）、同じ成果物の改訂なら**同じファイルを更新する**（版は git の履歴。id は変えない）。主のメッセージ・節・行動の文言を変えて比べたいときだけ、新しい id の**変種**にする（下。もとは消さない）。決められなければ止まって聞く。置き場所は repo の側が決め、検査は `own-infoarch-author` の `infoarch-author check`（ファイルと、指す id・パスを確かめる。ページとの突き合わせは 8 の `outline_check.mjs`）。「提案：…」が残る outline は、同じ id の台本が出荷チャネルにあれば出荷が止まる。`outlines/` は廃止した別の形の置き場なので使わない。

## 変種（A/B）と計測の名前

`references/outline-check.md` の「変種の比較」「計測の宣言と名前」。もとの outline を写して `variant` を書き、それぞれ 8 を通して `--diff` で比べる。

## 出すもの

- `outline.yaml`（repo では `ux/infoarch/directions/<成果物の id>.yaml`。手順 11）
- `brand-core.yaml`・`brand-core.tokens.json`：5 でブランドの核の案を起こしたときだけ（核の記録の形そのまま）
- `direction.md`：1〜3 の控え（layer に足りなかったもの、節と材料の表、読み手の問い）、オーナーへの質問、design への提案、保留の一覧
- `comp.png` と、カンプに渡した入力
- `index.html` と絵、画面の画像
- `ledger.json`：8 の機械の門が書き出す控え（A/B と計測はこの id を指す）
- 審査の記録（`own-output-eval` の作業フォルダ）と最終の報告

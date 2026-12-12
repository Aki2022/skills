#!/usr/bin/env node
// deploy_check.mjs — 配信ビルドの出力に、ページと、ページが参照するファイルがそろっているか。ソースの木でなく、配信される形を見る。
//
//   node deploy_check.mjs <配信ビルドの出力フォルダ> <出力の中のページ（例: index.html）> [--repo <repo の root> | --environment <render-environment.json>] [--measurement-hosts <h1,h2 | none>] [--measurement-host-kinds <h1=script,h2=connect>] [--project-root <配信設定のある folder>] [--site-origin <https://サイトの origin>] [--json out.json]
//
// 見ること（控えの checks）：page＝ページが出力にある／references＝ページと手元の CSS が参照する手元のファイル（link・script・img・srcset・media・url()・@import）が出力に全部ある／
// fonts-bytes＝自前のフォント（@font-face の手元の url）が、固定環境が pin した SHA-256 と同じ中身（測った書体と同じバイト）。
// 固定環境（--repo か --environment）が無ければ fonts-bytes は確かめられない：そう言って終了コード 3（合格にしない）。
// 出荷の前に機械で見られるもの：links＝手元の <a href>（このサイト自身の origin の絶対 URL も手元）の行き先が出力にある／head-meta＝canonical と OGP がそろい、サイトの中を指し、og:image のファイルが出力にある／
// csp-hosts＝宣言した CSP（ページの meta・出力の _headers・project root の firebase.json）が宣言した計測ホストを塞いでいない。種類（script・connect・img）を宣言していないホストは、script-src が通すか、
// connect-src・img-src がそのホストを名指ししていること。connect-src・img-src のワイルドカード（* ・https:）だけで通るホストは、どの種類か分からず他のホストも通るので未確認（--measurement-host-kinds で種類を宣言すると、その種類の directive の鎖だけを見て確かめる）。
// CSP があるのに --measurement-hosts が無ければ未確認。宣言が無ければ none。読まない配信設定が CSP を宣言しうるなら未確認／
// tracked＝ページと参照するファイルが git の index にある（git の作業ツリーの外なら未確認。出力が .gitignore の対象なら対象外と書く）。
// 終了コード：0 合格／1 落ちた／2 入力エラー（出力フォルダが無い・環境が読めない・ホストや origin の書き方が悪い）／3 未確認（落ちた検査は無いが、確かめていない検査がある）。
// 警告（合格のまま、標準エラーと控えの warnings に出す）：links が 0 件なのにページに外のリンクがある、出力が repo の作業ツリーの中にあり git に載っていないファイルを含む（output-in-tree）、など。
// 控え（JSON）は --json があればそのファイルへ、無ければ標準出力へ。人が読む報告は標準エラーへ。ブラウザ・ネットワークは使わない。
// required_runs.mjs record <receipts.json> deploy-layout -- node deploy_check.mjs … で受け取り証を残すと、outline_check の控えがその結果に拘束される。
import { writeFileSync, existsSync } from 'node:fs';
import { resolve } from 'node:path';
import { layerPath } from '../../own-design-author/scripts/layer_paths.mjs';
import { checkDeployLayout, DeployInputError, normalizeSiteOrigin, parseHostKinds } from './deploy_lib.mjs';
import { hostProblem } from '../../own-design-author/scripts/measurement_hosts.mjs';
import { outputInTreeWarning } from './repo_checks_lib.mjs';

const say = (s = '') => process.stderr.write(s + '\n');

const HELP = `deploy_check.mjs — 配信ビルドの出力に、ページと、ページが参照するファイルがそろっているか。ソースの木でなく、配信される形を見る。

使い方:
  node deploy_check.mjs <配信ビルドの出力フォルダ> <出力の中のページ（例: index.html）> [オプション]
  node deploy_check.mjs --help | -h

オプション:
  --repo <dir>                   repo の root。固定環境（render-environment.json）をここから読む
  --environment <file>           固定環境のファイルを直接渡す（--repo の代わり）。どちらも無いと fonts-bytes は確かめられず、終了コード 3
  --measurement-hosts <h1,h2|none>  宣言した計測ホスト。CSP があるのに無いと csp-hosts は未確認。計測が無ければ none
  --measurement-host-kinds <h=kind,…>  計測ホストの種類（outline の measurement.host_kinds と同じ内容。--measurement-hosts の中のホストだけ）。kind は script（タグを読む）・connect（送り先）・img（画像ピクセル）で、
                                 複数は host=script+connect。宣言したホストは、その種類の directive の鎖（script→script-src-elem・script-src・default-src／connect→connect-src・default-src／
                                 img→img-src・default-src）だけを見て、そこのワイルドカードも許す（複数の種類は全部が通ること）。宣言しないホストは下の csp-hosts の規則。書き方が悪いと終了コード 2
  --project-root <dir>           配信設定（firebase.json・vercel.json・netlify.toml など）のある folder。無ければ出力フォルダから上へ、配信設定を持つ最初の folder を探す
                                 （repo の root まで。repo の外なら出力の 1 つ上まで）。複数のサイトを持つ repo で別の設定を拾うときだけ指す
  --site-origin <origin>         このサイト自身の origin（https://site.example の形）。canonical の origin に加えて、この origin の絶対 URL のリンクも手元として確かめる。
                                 canonical が無い・絶対 URL でないページで、絶対 URL のリンクがあると、これが無ければ links は未確認（終了コード 3）
  --json <file>                  控え（JSON）をこのファイルへ。無ければ標準出力へ。人が読む報告は標準エラーへ
  --help, -h                     この説明

見る検査:
  page          ページが出力にある
  references    ページと手元の CSS が参照する手元のファイル（link・script・img・srcset・media・url()・@import）が出力に全部ある
  fonts-bytes   自前のフォント（@font-face の手元の url）が、固定環境が pin した SHA-256 と同じ中身
  links         手元の <a href> の行き先が出力にある。このサイト自身の origin の絶対 URL（https://<site>/privacy.html）も手元として数える。
                手元が 0 件なのに外のリンクがあるときは、合格のまま警告を出す
  head-meta     canonical と OGP がそろい、サイトの中を指し、og:image のファイルが出力にある
  csp-hosts     宣言した CSP が、宣言した計測ホストを塞いでいない。宣言元は、ページの meta・出力の _headers・project root の firebase.json（hosting は
                1 つでも配列でもよい。headers の source の glob がページの道に当たるものだけ）。「宣言されていない」と言うのは、これらをすべて見たあとだけ。
                vercel.json・netlify.toml など読まない配信設定が project root にあり、CSP の語を含むときは未確認（計測ホストが無いなら --measurement-hosts none）。
                種類を宣言していないホストは、script-src が通す（名指し・ワイルドカード・制限なし）か、connect-src・img-src がそのホストか *.親 を名指ししていれば通る。
                script-src が塞いでいて、connect-src・img-src のワイルドカード（* ・https: ）だけが通しているホストは未確認（終了コード 3。ホストとワイルドカードを理由に書く）：
                ワイルドカードは他のホストも通すので、このホストを通す意思の証拠にならない。--measurement-host-kinds で種類を宣言すると、その種類の鎖だけを見て確かめる
  tracked       ページと参照するファイルが git の index にある（git の作業ツリーの外なら未確認）

終了コード:
  0  合格
  1  落ちた検査がある
  2  入力エラー（出力フォルダが無い・環境が読めない・ホストの書き方が悪い）
  3  未確認（落ちた検査は無いが、確かめていない検査がある）。合格ではない。fonts-bytes・csp-hosts・links・tracked に起こりうる

ブラウザ・ネットワークは使わない。required_runs.mjs record <receipts.json> deploy-layout -- node deploy_check.mjs … で受け取り証を残せる。
`;

function parseArgs(argv) {
  const pos = [], opt = {};
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (['--repo', '--environment', '--json', '--measurement-hosts', '--measurement-host-kinds', '--project-root', '--site-origin'].includes(a)) { if (i + 1 >= argv.length) throw new DeployInputError(`${a} に値が要る`); opt[a.slice(2)] = argv[++i]; }
    else if (a.startsWith('--')) throw new DeployInputError(`知らないオプション ${a}（--help で使い方）`);
    else pos.push(a);
  }
  return { pos, opt };
}

if (process.argv.slice(2).some((a) => a === '--help' || a === '-h')) process.stdout.write(HELP);
else try {
  const { pos, opt } = parseArgs(process.argv.slice(2));
  if (pos.length !== 2) throw new DeployInputError('（--help で全オプション）使い方: node deploy_check.mjs <配信ビルドの出力フォルダ> <出力の中のページ> [--repo <repo> | --environment <render-environment.json>] [--measurement-hosts <h1,h2 | none>] [--measurement-host-kinds <h1=script,h2=connect>] [--project-root <dir>] [--site-origin <origin>] [--json out.json]');
  let measurementHosts = null;
  if (opt['measurement-hosts'] !== undefined) {
    measurementHosts = opt['measurement-hosts'] === 'none' ? [] : opt['measurement-hosts'].split(',').map((h) => h.trim());
    for (const h of measurementHosts) { const why = hostProblem(h); if (why) throw new DeployInputError(`--measurement-hosts の「${h.slice(0, 60)}」: ${why}`); }
  }
  const hostKinds = opt['measurement-host-kinds'] !== undefined ? parseHostKinds(opt['measurement-host-kinds'], measurementHosts) : null;
  const environmentPath = opt.environment ? resolve(opt.environment) : opt.repo ? layerPath(resolve(opt.repo), 'render_environment') : null;
  if (environmentPath && !existsSync(environmentPath)) throw new DeployInputError(`固定環境のファイルが無い: ${opt.environment ?? 'repo の render-environment'}`);
  if (opt['project-root'] === '') throw new DeployInputError('--project-root に folder の道が要る（空）');
  const siteOrigin = opt['site-origin'] !== undefined ? normalizeSiteOrigin(opt['site-origin']) : null;
  const r = checkDeployLayout({ outDir: resolve(pos[0]), pagePath: pos[1], environmentPath, measurementHosts, hostKinds, projectRoot: opt['project-root'] !== undefined ? resolve(opt['project-root']) : null, siteOrigin });
  const inTree = outputInTreeWarning(resolve(pos[0]));
  if (inTree) r.warnings.push(inTree);
  say(`deploy_check: ${r.page}（出力 ${pos[0]}）`);
  for (const [k, c] of Object.entries(r.checks)) say(`${c.ok ? 'OK' : 'NG'} ${k}: ${c.detail}`);
  for (const w of r.warnings) say(`警告 ${w}`);
  for (const u of r.unchecked) say(`未確認 ${u}: ${r.unchecked_why[u]}`);
  const failedChecks = Object.values(r.checks).some((c) => !c.ok);
  const json = JSON.stringify(r, null, 2) + '\n';
  if (opt.json) writeFileSync(opt.json, json); else process.stdout.write(json);
  say(failedChecks ? '結果: 不合格' : r.unchecked.length ? '結果: 未確認（落ちた検査は無いが、確かめていない検査がある）' : '結果: 合格');
  process.exitCode = failedChecks ? 1 : r.unchecked.length ? 3 : 0;
} catch (e) {
  if (e instanceof DeployInputError) { say(`入力エラー: ${e.message}`); process.exitCode = 2; }
  else { say(`想定外のエラー: ${e.stack ?? e}`); process.exitCode = 2; }
}

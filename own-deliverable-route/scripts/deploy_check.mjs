#!/usr/bin/env node
// deploy_check.mjs — 配信ビルドの出力に、ページと、ページが参照するファイルがそろっているか。ソースの木でなく、配信される形を見る。
//
//   node deploy_check.mjs <配信ビルドの出力フォルダ> <出力の中のページ（例: index.html）> [--repo <repo の root> | --environment <render-environment.json>] [--json out.json]
//
// 見ること（控えの checks）：page＝ページが出力にある／references＝ページと手元の CSS が参照する手元のファイル（link・script・img・srcset・media・url()・@import）が出力に全部ある／
// fonts-bytes＝自前のフォント（@font-face の手元の url）が、固定環境が pin した SHA-256 と同じ中身（測った書体と同じバイト）。
// 固定環境（--repo か --environment）が無ければ fonts-bytes は確かめられない：そう言って終了コード 3（合格にしない）。
// 終了コード：0 合格／1 落ちた／2 入力エラー（出力フォルダが無い・環境が読めない）／3 未確認（落ちた検査は無いが、fonts-bytes を確かめていない）。
// 控え（JSON）は --json があればそのファイルへ、無ければ標準出力へ。人が読む報告は標準エラーへ。ブラウザ・ネットワークは使わない。
// required_runs.mjs record <receipts.json> deploy-layout -- node deploy_check.mjs … で受け取り証を残すと、outline_check の控えがその結果に拘束される。
import { writeFileSync, existsSync } from 'node:fs';
import { resolve } from 'node:path';
import { layerPath } from '../../own-design-author/scripts/layer_paths.mjs';
import { checkDeployLayout, DeployInputError } from './deploy_lib.mjs';

const say = (s = '') => process.stderr.write(s + '\n');

function parseArgs(argv) {
  const pos = [], opt = {};
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '--repo' || a === '--environment' || a === '--json') { if (i + 1 >= argv.length) throw new DeployInputError(`${a} に値が要る`); opt[a.slice(2)] = argv[++i]; }
    else if (a.startsWith('--')) throw new DeployInputError(`知らないオプション ${a}`);
    else pos.push(a);
  }
  return { pos, opt };
}

try {
  const { pos, opt } = parseArgs(process.argv.slice(2));
  if (pos.length !== 2) throw new DeployInputError('使い方: node deploy_check.mjs <配信ビルドの出力フォルダ> <出力の中のページ> [--repo <repo> | --environment <render-environment.json>] [--json out.json]');
  const environmentPath = opt.environment ? resolve(opt.environment) : opt.repo ? layerPath(resolve(opt.repo), 'render_environment') : null;
  if (environmentPath && !existsSync(environmentPath)) throw new DeployInputError(`固定環境のファイルが無い: ${opt.environment ?? 'repo の render-environment'}`);
  const r = checkDeployLayout({ outDir: resolve(pos[0]), pagePath: pos[1], environmentPath });
  say(`deploy_check: ${r.page}（出力 ${pos[0]}）`);
  for (const [k, c] of Object.entries(r.checks)) say(`${c.ok ? 'OK' : 'NG'} ${k}: ${c.detail}`);
  for (const u of r.unchecked) say(`未確認 ${u}: 固定環境（--repo か --environment）が無く、フォントの中身を pin と照らしていない。確かめていない（合格にしない）`);
  const failedChecks = Object.values(r.checks).some((c) => !c.ok);
  const json = JSON.stringify(r, null, 2) + '\n';
  if (opt.json) writeFileSync(opt.json, json); else process.stdout.write(json);
  say(failedChecks ? '結果: 不合格' : r.unchecked.length ? '結果: 未確認（落ちた検査は無いが、確かめていない検査がある）' : '結果: 合格');
  process.exitCode = failedChecks ? 1 : r.unchecked.length ? 3 : 0;
} catch (e) {
  if (e instanceof DeployInputError) { say(`入力エラー: ${e.message}`); process.exitCode = 2; }
  else { say(`想定外のエラー: ${e.stack ?? e}`); process.exitCode = 2; }
}

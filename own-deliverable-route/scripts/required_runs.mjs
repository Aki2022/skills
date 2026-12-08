#!/usr/bin/env node
// required_runs.mjs — 必須の検査が実際に走ったかを、受け取り証（receipts）で残す。走っていなければ「未測定」。
//
//   node required_runs.mjs record <receipts.json> <name> [--page <html>] -- <command> [args...]
//       <command> を走らせ、終了コードをそのまま返し、<name> の受け取り証を書く（同じ名前は最後の 1 回が残る）。
//       起動できない・シグナルで終わったときは、終了コード 2（走れなかった）として残す。
//       --page を付けると、そのページの sha256 も残す（ページを直したあとの古い受け取り証を、測ったことにしない）。
//   node required_runs.mjs audit-report <report.md> --page <html>
//       外部の基準の監査（own-website-audit。agent の review）の報告が、このページのものかを確かめる。external-audit の受け取り証は
//       これを record で包んで残す。0＝報告があり、見出し「Website Audit Report」と、このページの page_sha256 を書いている／2＝それ以外（走っていない）。
//
// outline_check.mjs は --receipts でこの受け取り証を読み、必須の検査の受け取り証が無い・走れなかった（終了コード 2）・
// 古いものは「未測定」として控え（ledger）の machine_gate に名前つきで書く。未測定のまま「合格」にしない。
import { readFileSync, writeFileSync, existsSync, realpathSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

// 必須の検査の名前と、終了コードの読み方。pass＝走って緑、fail＝走って赤。それ以外（2・起動できない・無い）は未測定。
export const REQUIRED_RUNS = {
  'pre-build': { pass: [0], warn: [1], fail: [], what: 'own-web-build の preflight.py（L0。終了コード 1 は警告つきで続行）' },
  'static-audit': { pass: [0], fail: [1], what: 'own-web-build の audit_html.py' },
  // render-measure は measure_items.py で走らせる（measure_render.mjs で測り、push 前の ITEMS と同じ判定で項目の検査も見る）。
  // measure_render.mjs だけの受け取り証は、項目の検査を見ていないので未測定（2026-12-08、ここを通った LP が push 前に落ちた）。
  'render-measure': { pass: [0], fail: [1], via: 'measure_items.py', what: 'own-web-build の measure_items.py（measure_render.mjs と項目の検査。LP は profile lp）' },
};

// 条件つきで必須になる検査。external-audit は、outline の regulated が規制ありのとき（決定が無い・壊れているときも。迷ったら規制あり）。
export const CONDITIONAL_RUNS = {
  'external-audit': { pass: [0], fail: [], what: 'own-website-audit の外部基準の監査（報告を audit-report で確かめる）' },
};

export const sha256File = (path) => createHash('sha256').update(readFileSync(path)).digest('hex');

export function readReceipts(path) {
  if (!path || !existsSync(path)) return {};
  try { const j = JSON.parse(readFileSync(path, 'utf8')); return j && typeof j.runs === 'object' && j.runs ? j.runs : {}; } catch { return {}; }
}

// required: 必須の名前の一覧。runs: { 名前: { exit_code, page_sha256? } }。pageSha: 今のページの sha256（古い受け取り証の判定に使う）。
export function gateOf(required, runs, pageSha) {
  const passed = [], passedWithWarnings = [], failed = [], unmeasured = [], detail = {};
  for (const name of required) {
    const spec = REQUIRED_RUNS[name] ?? CONDITIONAL_RUNS[name] ?? { pass: [0], fail: [1] };
    const r = runs?.[name];
    if (!r || typeof r.exit_code !== 'number') { unmeasured.push(name); detail[name] = '受け取り証が無い（走っていない）'; continue; }
    if (spec.via && typeof r.command === 'string' && !r.command.split(' ').includes(spec.via)) { unmeasured.push(name); detail[name] = `${spec.via} で走らせていない（${r.command}）。項目の検査を見ていない`; continue; }
    if (r.page_sha256 && pageSha && r.page_sha256 !== pageSha) { unmeasured.push(name); detail[name] = '古いページを測った受け取り証（ページを直したあとに走っていない）'; continue; }
    if (spec.pass.includes(r.exit_code)) { passed.push(name); detail[name] = `終了コード ${r.exit_code}`; }
    else if ((spec.warn ?? []).includes(r.exit_code)) { passedWithWarnings.push(name); detail[name] = `終了コード ${r.exit_code}（警告つきで走った。続行してよい）`; }
    else if (spec.fail.includes(r.exit_code)) { failed.push(name); detail[name] = `終了コード ${r.exit_code}（走って赤）`; }
    else { unmeasured.push(name); detail[name] = `終了コード ${r.exit_code}（走れなかった）`; }
  }
  const status = failed.length ? 'failed' : unmeasured.length ? 'unmeasured' : 'passed';
  return { required, passed, passed_with_warnings: passedWithWarnings, failed, unmeasured, status, detail };
}

function record(argv) {
  const dash = argv.indexOf('--');
  if (dash < 0 || dash + 1 >= argv.length) { console.error('使い方: node required_runs.mjs record <receipts.json> <name> [--page <html>] -- <command> [args...]'); return 2; }
  const head = argv.slice(0, dash), cmd = argv.slice(dash + 1);
  const [file, name] = head;
  if (!file || !name || !/^[a-z][a-z0-9-]*$/.test(name)) { console.error('受け取り証のファイルと、名前（小文字・数字・-）が要る'); return 2; }
  const pi = head.indexOf('--page');
  const page = pi >= 0 ? head[pi + 1] : null;
  if (pi >= 0 && (!page || !existsSync(page))) { console.error(`--page のファイルが無い: ${page}`); return 2; }
  const run = spawnSync(cmd[0], cmd.slice(1), { stdio: 'inherit' });
  const code = run.error || run.status === null ? 2 : run.status;
  let doc = { schema: 1, runs: {} };
  if (existsSync(file)) { try { const j = JSON.parse(readFileSync(file, 'utf8')); if (j && typeof j.runs === 'object') doc = { schema: 1, runs: j.runs }; } catch { /* 壊れた受け取り証は作り直す */ } }
  doc.runs[name] = { exit_code: code, command: cmd.map((c) => c.split('/').pop()).slice(0, 3).join(' '), at: new Date().toISOString(), ...(page ? { page_sha256: sha256File(page) } : {}) };
  writeFileSync(file, JSON.stringify(doc, null, 2) + '\n');
  if (run.error) console.error(`走らせられなかった: ${String(run.error.message).split('\n')[0]}`);
  return code;
}

function auditReport(argv) {
  const usage = '使い方: node required_runs.mjs audit-report <report.md> --page <html>';
  const pi = argv.indexOf('--page');
  const report = argv.find((a, i) => i !== pi && i !== pi + 1);
  const page = pi >= 0 ? argv[pi + 1] : null;
  if (!report || !page) { console.error(usage); return 2; }
  if (!existsSync(page)) { console.error(`ページが無い: ${page}`); return 2; }
  if (!existsSync(report)) { console.error(`監査の報告が無い: ${report.split('/').pop()}（外部の基準の監査は走っていない）`); return 2; }
  const text = readFileSync(report, 'utf8');
  if (!/^#\s+Website Audit Report\b/m.test(text)) { console.error('監査の報告ではない：見出し「# Website Audit Report」が無い（own-website-audit の報告の形）'); return 2; }
  const sha = sha256File(page);
  if (!new RegExp(`page_sha256:\\s*${sha}\\b`).test(text)) { console.error(`報告が、このページのものではない：page_sha256: ${sha} が無い（Target の行に書く。ページを直したら監査し直す）`); return 2; }
  return 0;
}

// Node gives import.meta.url as the real path but argv[1] as typed; through a skill link (an account's skills/ links to
// the canon) they differ, and comparing them raw ran nothing and exited 0. Compare real paths.
const startedDirectly = (() => { try { return !!process.argv[1] && realpathSync(process.argv[1]) === realpathSync(fileURLToPath(import.meta.url)); } catch { return false; } })();
if (startedDirectly) {
  const [sub, ...rest] = process.argv.slice(2);
  process.exitCode = sub === 'record' ? record(rest) : sub === 'audit-report' ? auditReport(rest)
    : (console.error('使い方: node required_runs.mjs record <receipts.json> <name> [--page <html>] -- <command> [args...]／audit-report <report.md> --page <html>'), 2);
}

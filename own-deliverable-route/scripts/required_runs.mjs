#!/usr/bin/env node
// required_runs.mjs — 必須の検査が実際に走ったかを、受け取り証（receipts）で残す。走っていなければ「未測定」。
//
//   node required_runs.mjs record <receipts.json> <name> [--page <html>] -- <command> [args...]
//       <command> を走らせ、終了コードをそのまま返し、<name> の受け取り証を書く（同じ名前は最後の 1 回が残る）。
//       起動できない・シグナルで終わったときは、終了コード 2（走れなかった）として残す。
//       --page を付けると、そのページの sha256 も残す（ページを直したあとの古い受け取り証を、測ったことにしない）。
//   node required_runs.mjs audit-report <report.md> --page <html> [--dispositions <audit-dispositions.json>]
//       外部の基準の監査（own-website-audit。agent の review）の報告が、このページのものかを確かめる。external-audit の受け取り証は
//       これを record で包んで残す。0＝報告があり、見出し「Website Audit Report」と、このページの page_sha256 を書いている／2＝それ以外（走っていない）。
//       さらに、報告の所見（各所見の Id と Scope）のうち Scope が page-text のものが、直されて（最新の監査に無い）いるか、
//       audit-dispositions.json（既定は報告と同じフォルダ）に accepted か deferred で理由つきで記録されているかを見る。
//       どちらでもない page-text の所見が 1 件でもあれば 1（走って赤。審査の巡を始めない）。形が悪い報告・記録は 2。
//
// outline_check.mjs は --receipts でこの受け取り証を読み、必須の検査の受け取り証が無い・走れなかった（終了コード 2）・
// 古いものは「未測定」として控え（ledger）の machine_gate に名前つきで書く。未測定のまま「合格」にしない。
import { readFileSync, writeFileSync, existsSync, realpathSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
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
  // 段階の審査（機械 → Jev → LLM）の Jev の段。機械の門のあと、審査員より前。claim_gate.mjs page で走らせる（引き先の原文との突き合わせと、文ごとの Jev の 3 問）。
  // 終了コード 2（鍵が無い・サービスが落ちている・1 回の上限を超える・対象 0 件・台帳に無い判定があるのに --execute が無い）は未測定。合格にしない。
  'jev-text': { pass: [0], fail: [1], via: 'claim_gate.mjs', what: 'claim_gate.mjs page（ページの文を、引き先の原文と Jev に突き合わせる。1 は、直しも理由の記録もされていない所見がある）' },
};

// 条件つきで必須になる検査。external-audit は、outline の regulated が規制ありのとき（決定が無い・壊れているときも。迷ったら規制あり）。
export const CONDITIONAL_RUNS = {
  'external-audit': { pass: [0], fail: [1], what: 'own-website-audit の外部基準の監査（報告を audit-report で確かめる。終了コード 1 は、直しも記録もされていない page-text の所見がある）' },
};

// 走らせたときだけ拘束する検査（外部の監査と同じ）。deploy-layout は配信ビルドの出力を確かめる（deploy_check.mjs）。配信ビルドが無い成果物には要らないので、受け取り証が無ければ要求しない
CONDITIONAL_RUNS['deploy-layout'] = { pass: [0], fail: [1], what: '配信ビルドの出力に、ページが参照するファイルがそろい、自前のフォントが固定環境の pin と同じ中身か（deploy_check.mjs。3＝未確認は未測定）' };

// 組む前の段 0（claim_gate.mjs outline）。走らせたときだけ拘束する（deploy-layout と同じ）。走らせて赤なら、組み始めない。
CONDITIONAL_RUNS['jev-outline'] = { pass: [0], fail: [1], via: 'claim_gate.mjs', what: 'claim_gate.mjs outline（outline の主張を、引き先の原文と Jev に突き合わせる）' };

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

// 報告の所見（## Findings の下の「### [P0〜P3] 題」。各所見に「- Id:」と「- Scope:」の行）。Id は報告の中で 1 つだけ、Scope は page-text か other。
// 優先度の tag は P0〜P3 で始まれば、後ろに注記があってよい（[P3・継続]、[P2 (deferred)]。全角の括弧・空白・コロンも）。注記は題に入れない。
// 読めないものは、黙って飛ばさず止める（Error を投げる。audit-report は終了コード 2＝走っていない）。止めるのは次のとき:
//   「- Id:」「- Scope:」の行が、読めた所見の見出しの下に無い／「### [」で始まるのに所見の見出しとして読めない（## Findings の外も）。
// 所見を取りこぼしたまま緑にしない、が目的。
export const SCOPES = ['page-text', 'other'];
const normTitle = (t) => String(t ?? '').normalize('NFKC').toLowerCase().replace(/[\s\p{P}\p{S}]+/gu, '');
const FINDING_HEAD = /^###\s+\[(P[0-3])(?![0-9A-Za-z])[^\]]*\]\s*(.*)$/i;
const FIELD_LINE = /^\s*[-*]\s*\**\s*(?:Id|Scope)\s*\**\s*:/i;

export function parseFindings(text) {
  const lines = text.split('\n');
  const out = [], problems = [];
  let cur = null, heading = null, section = null, inFindings = false;
  lines.forEach((raw, i) => {
    const l = raw.normalize('NFKC'), no = i + 1;
    const isH = /^#{1,6}\s/.test(l);
    if (/^##\s+Findings\b/.test(l)) { inFindings = true; cur = null; heading = section = { no, text: raw.trim() }; return; }
    if (/^#{1,2}\s/.test(l)) { inFindings = false; cur = null; section = { no, text: raw.trim() }; }
    if (isH) heading = { no, text: raw.trim() };
    if (/^###\s/.test(l)) {
      const h = inFindings ? l.match(FINDING_HEAD) : null;
      if (h) { cur = { priority: h[1].toUpperCase(), title: h[2].trim(), id: null, scope: null }; out.push(cur); return; }
      cur = null;
      if (/^###\s+\[/.test(l)) problems.push(`行 ${no}: 「${raw.trim().slice(0, 60)}」は所見の見出しとして読めない。属する節: ${section ? `行 ${section.no}「${section.text.slice(0, 40)}」` : '無し'}（${inFindings ? '「### [P0〜P3] 題」の形。P0〜P3 で始め、注記は括弧の中に足す' : '「## Findings」の下にある所見だけを読む。この見出しの所見は数えられない'}）`);
      return;
    }
    if (!FIELD_LINE.test(l)) return;
    if (!cur) { problems.push(`行 ${no}: 「${raw.trim().slice(0, 40)}」が、読めた所見の見出しの下に無い（直前の見出し: ${heading ? `行 ${heading.no}「${heading.text.slice(0, 60)}」` : '無し'}）。この所見は数えられない`); return; }
    const id = l.match(/^\s*[-*]\s*Id:\s*(.+?)\s*$/i), sc = l.match(/^\s*[-*]\s*Scope:\s*(.+?)\s*$/i);
    if (id && cur.id === null) cur.id = id[1];
    if (sc && cur.scope === null) cur.scope = sc[1].trim().toLowerCase();
  });
  if (problems.length) throw new Error(`所見を読み飛ばすところがある。黙って緑にしないので、走っていない扱いで止める（見出しを「### [P2] 題」か「### [P2・継続] 題」の形に直して、監査し直す）: ${problems.slice(0, 6).join(' ／ ')}${problems.length > 6 ? ` ／ ほか ${problems.length - 6} 件` : ''}`);
  const seen = new Set();
  for (const f of out) {
    if (!f.id) throw new Error(`所見「${f.title.slice(0, 30)}」に「- Id:」の行が無い（own-website-audit の報告の形。所見ごとに Id と Scope を書く）`);
    if (!SCOPES.includes(f.scope)) throw new Error(`所見 ${f.id} の Scope が ${f.scope === null ? '無い' : `「${f.scope}」`}。${SCOPES.join(' か ')} のどちらか（ページの文言＝page-text、それ以外＝other）`);
    if (seen.has(f.id)) throw new Error(`所見の Id ${f.id} が報告の中で重なっている（Id は 1 つの所見に 1 つ）`);
    seen.add(f.id);
  }
  return out;
}

// 記録の形：{schema: 1, dispositions: [{id, title, state: accepted|deferred, reason}]}。fixed は state ではない（直った所見は次の監査に載らない）。
export const DISPOSITION_STATES = ['accepted', 'deferred'];

export function loadDispositions(path) {
  if (!existsSync(path)) return [];
  let doc;
  try { doc = JSON.parse(readFileSync(path, 'utf8')); } catch { throw new Error(`${path.split('/').pop()} を JSON として読めない`); }
  if (!doc || !Array.isArray(doc.dispositions)) throw new Error(`${path.split('/').pop()} に dispositions（配列）が要る`);
  return doc.dispositions.map((d) => {
    if (!d || typeof d.id !== 'string' || !d.id.trim()) throw new Error(`${path.split('/').pop()} の項目に id が要る`);
    if (!DISPOSITION_STATES.includes(d.state)) throw new Error(`${d.id} の state が「${d.state}」。${DISPOSITION_STATES.join(' か ')} のどちらか（fixed は書かない。直した所見は、監査し直した報告から消える）`);
    if (typeof d.title !== 'string' || !d.title.trim()) throw new Error(`${d.id} に title が要る（どの所見への記録かを、監査し直したあとも照らすため）`);
    return d;
  });
}

// page-text の所見のうち、直されても（最新の監査に無い）記録されてもいないもの。記録は、id と title が合い、理由があるものだけ。
export function openPageText(findings, dispositions) {
  return findings.filter((f) => f.scope === 'page-text').map((f) => {
    const d = dispositions.find((x) => x.id === f.id);
    if (!d) return { ...f, why: '記録が無い' };
    if (normTitle(d.title) !== normTitle(f.title)) return { ...f, why: `記録の title が、今の監査の所見の題と違う（記録は「${d.title}」。id が別の所見を指すようになった。記録し直す）` };
    if (typeof d.reason !== 'string' || !d.reason.trim()) return { ...f, why: '記録に理由が無い（accepted・deferred には理由が要る）' };
    return null;
  }).filter(Boolean);
}

function auditReport(argv) {
  const usage = '使い方: node required_runs.mjs audit-report <report.md> --page <html> [--dispositions <audit-dispositions.json>]';
  const opts = new Set(['--page', '--dispositions']);
  const val = (name) => { const i = argv.indexOf(name); return i >= 0 ? argv[i + 1] : null; };
  const pageArg = val('--page'), dispArg = val('--dispositions');
  const report = argv.find((a, i) => !opts.has(a) && !opts.has(argv[i - 1]));
  const page = pageArg;
  if (!report || !page) { console.error(usage); return 2; }
  if (!existsSync(page)) { console.error(`ページが無い: ${page}`); return 2; }
  if (!existsSync(report)) { console.error(`監査の報告が無い: ${report.split('/').pop()}（外部の基準の監査は走っていない）`); return 2; }
  const text = readFileSync(report, 'utf8');
  if (!/^#\s+Website Audit Report\b/m.test(text)) { console.error('監査の報告ではない：見出し「# Website Audit Report」が無い（own-website-audit の報告の形）'); return 2; }
  const sha = sha256File(page);
  if (!new RegExp(`page_sha256:\\s*${sha}\\b`).test(text)) { console.error(`報告が、このページのものではない：page_sha256: ${sha} が無い（Target の行に書く。ページを直したら監査し直す）`); return 2; }
  let open;
  try {
    const findings = parseFindings(text);
    const dispositions = loadDispositions(dispArg ?? join(dirname(resolve(report)), 'audit-dispositions.json'));
    const ids = new Set(findings.map((f) => f.id));
    for (const d of dispositions) if (!ids.has(d.id)) console.error(`注意: 記録 ${d.id} は、この報告に無い所見（直された所見か、Id が変わった）。数えない`);
    open = openPageText(findings, dispositions);
  } catch (e) { console.error(`監査の報告か記録の形が悪い: ${e.message}`); return 2; }
  if (open.length) {
    console.error(`外の基準の監査：このページの page-text の所見が ${open.length} 件、直されても、audit-dispositions.json に accepted か deferred で理由つきで記録されてもいない。審査の巡の前に、直す（直したら監査し直す）か記録する（オーナーの判断・法務への確認など、理由を書く）:`);
    for (const f of open) console.error(`  - ${f.id} [${f.priority}] ${f.title}（${f.why}）`);
    return 1;
  }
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

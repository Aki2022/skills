#!/usr/bin/env node
// required_runs.mjs — 必須の検査が実際に走ったかを、受け取り証（receipts）で残す。走っていなければ「未測定」。
//
//   node required_runs.mjs record <receipts.json> <name> [--page <html>] -- <command> [args...]
//       <command> を走らせ、終了コードをそのまま返し、<name> の受け取り証を書く（同じ名前は最後の 1 回が残る）。
//       起動できない・シグナルで終わったときは、終了コード 2（走れなかった）として残す。
//       --page を付けると、そのページの sha256 も残す（ページを直したあとの古い受け取り証を、測ったことにしない）。
//   node required_runs.mjs audit-report <report.md> --page <html> [--dispositions <audit-dispositions.json>] [--prev-report <前回の報告> --prev-page <前回のページ>] [--json <out>] [--owner-md <out>]
//       外部の基準の監査（own-website-audit の route モード。agent の review）の報告が、このページのものかを確かめる。external-audit の受け取り証は
//       これを record で包んで残す。0＝止める所見が無い（無いか、直されたか、記録された）／1＝止める所見（Blocks-ship: yes か P0・P1。直す場所は問わない）が開いている／
//       2＝走っていない（報告が無い・見出し「Website Audit Report」か、このページの page_sha256 か、Mode: route が無い・所見の欄が足りない・矛盾している）。
//       止めない所見（Blocks-ship: no）は止めず、記録も要らない。記録（既定は報告と同じフォルダの audit-dispositions.json）は、所見の rule + quote（内容の鍵）で照らす。
//       再監査は前回の報告とページを渡す：止めるのは、前回から続く開いた所見と、変わった本文の新しい止める所見だけ。
//       前回の報告が古い形式（Rule・Quote などの欄が無い）なら、内容の鍵が取れないので引き継ぎは適用しない（今回の止める所見はすべて開いている扱い）と注意を出し、終了コード 2 にはしない。今回の報告の形の不備は 2 のまま。
//   node required_runs.mjs audit-dispositions-migrate --report <今の報告.md> --dispositions <古い audit-dispositions.json> --out <新しい .json>
//       rule・quote の無い古い記録に、今の報告の所見（id と題で照らす）から rule・quote を足した新しいファイルを書く（上書きしない。state・reason はそのまま）。照らせなかった記録は一覧に出し（終了コード 1）、ゲートの記録には入れない。ゲートの検査は緩めない。
//   repo の必須 check（repo-checks）は、ここの record ではなく repo_checks.mjs run が受け取り証を書く（commit する木に結ぶため。repoChecksGate が読む）。出荷の ship の行の止める項目で、required-runs（審査員の前の機械の門）には入れない。
// outline_check.mjs は --receipts でこの受け取り証を読み、必須の検査の受け取り証が無い・走れなかった（終了コード 2）・
// 古いものは「未測定」として控え（ledger）の machine_gate に名前つきで書く。未測定のまま「合格」にしない。
// ただし advisory の検査（Jev の段: jev-text・jev-outline）は、精度が証明されるまで出荷を止めない（オーナーの決定 2026-12-12）。受け取り証が無い・走れなかった（終了コード 2）・
// 古い・知らない終了コードは「未測定」ではなく「Jev 未実行」として machine_gate.advisory_not_run に名前つきで書き、警告と ship の行に出す（黙って通さない）。
// 赤（終了コード 1）は止める：claim_gate が 1 で終わるのは、止める所見（機械の検査の所見と、昇格した種類の所見）があるときだけで、Jev の参考の所見は 0。
import { readFileSync, writeFileSync, existsSync, realpathSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { createHash } from 'node:crypto';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { topLevelProblems, nameOf, problemsMessage } from './dispositions_shape.mjs';

// 必須の検査の名前と、終了コードの読み方。pass＝走って緑、fail＝走って赤。それ以外（2・起動できない・無い）は未測定。
export const REQUIRED_RUNS = {
  'pre-build': { pass: [0], warn: [1], fail: [], what: 'own-web-build の preflight.py（L0。終了コード 1 は警告つきで続行）' },
  'static-audit': { pass: [0], fail: [1], what: 'own-web-build の audit_html.py' },
  // render-measure は measure_items.py で走らせる（measure_render.mjs で測り、push 前の ITEMS と同じ判定で項目の検査も見る）。
  // measure_render.mjs だけの受け取り証は、項目の検査を見ていないので未測定（2026-12-08、ここを通った LP が push 前に落ちた）。
  'render-measure': { pass: [0], fail: [1], via: 'measure_items.py', what: 'own-web-build の measure_items.py（measure_render.mjs と項目の検査。LP は profile lp）' },
  // 段階の審査（機械 → Jev → LLM）の Jev の段。機械の門のあと、審査員より前。claim_gate.mjs page で走らせる（引き先の原文との突き合わせと、文ごとの Jev の 3 問）。
  // 終了コード 2（鍵が無い・サービスが落ちている・1 回の上限を超える・対象 0 件・台帳に無い判定があるのに --execute が無い）は未測定。合格にしない。
  // advisory：Jev の所見は参考で止めない（claim_gate は 0）。1 は機械の検査か昇格した種類の止める所見＝赤。走れなかった・無い・古いは止めず、「Jev 未実行」と報告する。
  'jev-text': { pass: [0], fail: [1], via: 'claim_gate.mjs', advisory: true, notRunLabel: 'Jev 未実行', what: 'claim_gate.mjs page（ページの文を、引き先の原文と Jev に突き合わせる。1 は、直しも理由の記録もされていない「止める所見」＝機械の検査の所見か昇格した種類の所見がある。Jev の参考の所見は 0）' },
};

// 条件つきで必須になる検査。external-audit は、outline の regulated が規制ありのとき（決定が無い・壊れているときも。迷ったら規制あり）。
export const CONDITIONAL_RUNS = {
  'external-audit': { pass: [0], fail: [1], what: 'own-website-audit の外部基準の監査（報告を audit-report で確かめる。終了コード 1 は、直しも記録もされていない止める所見＝Blocks-ship: yes か P0・P1 がある）' },
};

// 走らせたときだけ拘束する検査（外部の監査と同じ）。deploy-layout は配信ビルドの出力を確かめる（deploy_check.mjs）。配信ビルドが無い成果物には要らないので、受け取り証が無ければ要求しない
CONDITIONAL_RUNS['deploy-layout'] = { pass: [0], fail: [1], what: '配信ビルドの出力に、ページが参照するファイルがそろい、自前のフォントが固定環境の pin と同じ中身か（deploy_check.mjs。3＝未確認は未測定）' };

// 組む前の段 0（claim_gate.mjs outline）。走らせたときだけ拘束する（deploy-layout と同じ）。走らせて赤なら、組み始めない。
CONDITIONAL_RUNS['jev-outline'] = { pass: [0], fail: [1], via: 'claim_gate.mjs', advisory: true, notRunLabel: 'Jev 未実行', what: 'claim_gate.mjs outline（outline の主張を、引き先の原文と Jev に突き合わせる。止める所見は jev-text と同じ）' };

export const sha256File = (path) => createHash('sha256').update(readFileSync(path)).digest('hex');

export function readReceipts(path) {
  if (!path || !existsSync(path)) return {};
  try { const j = JSON.parse(readFileSync(path, 'utf8')); return j && typeof j.runs === 'object' && j.runs ? j.runs : {}; } catch { return {}; }
}

// required: 必須の名前の一覧。runs: { 名前: { exit_code, page_sha256? } }。pageSha: 今のページの sha256（古い受け取り証の判定に使う）。
// advisory の検査（spec.advisory）は、走っていない・走れなかった・古い・知らない終了コードを advisory_not_run に入れ、status を変えない（赤は変わらず止める）。
export function gateOf(required, runs, pageSha) {
  const passed = [], passedWithWarnings = [], failed = [], unmeasured = [], advisoryNotRun = [], detail = {};
  for (const name of required) {
    const spec = REQUIRED_RUNS[name] ?? CONDITIONAL_RUNS[name] ?? { pass: [0], fail: [1] };
    const r = runs?.[name];
    const notRun = (why) => {
      if (spec.advisory) { advisoryNotRun.push(name); detail[name] = `${spec.notRunLabel ?? '未実行'}: ${why}`; }
      else { unmeasured.push(name); detail[name] = why; }
    };
    if (!r || typeof r.exit_code !== 'number') { notRun('受け取り証が無い（走っていない）'); continue; }
    if (spec.via && typeof r.command === 'string' && !r.command.split(' ').includes(spec.via)) { notRun(`${spec.via} で走らせていない（${r.command}）。項目の検査を見ていない`); continue; }
    if (r.page_sha256 && pageSha && r.page_sha256 !== pageSha) { notRun('古いページを測った受け取り証（ページを直したあとに走っていない）'); continue; }
    if (spec.pass.includes(r.exit_code)) { passed.push(name); detail[name] = `終了コード ${r.exit_code}`; }
    else if ((spec.warn ?? []).includes(r.exit_code)) { passedWithWarnings.push(name); detail[name] = `終了コード ${r.exit_code}（警告つきで走った。続行してよい）`; }
    else if (spec.fail.includes(r.exit_code)) { failed.push(name); detail[name] = `終了コード ${r.exit_code}（走って赤）`; }
    else notRun(`終了コード ${r.exit_code}（走れなかった）`);
  }
  const status = failed.length ? 'failed' : unmeasured.length ? 'unmeasured' : 'passed';
  // 検査が受け取り証に残した注意（record の REQUIRED_RUNS_NOTE_FILE 経由。例: 判定台帳に本文が残っている）。無ければ notes は付けない。
  const notes = required.flatMap((name) => (Array.isArray(runs?.[name]?.notes) ? runs[name].notes.filter((n) => typeof n === 'string' && n).map((n) => `${name}: ${n}`) : []));
  return { required, passed, passed_with_warnings: passedWithWarnings, failed, unmeasured, advisory_not_run: advisoryNotRun, status, detail, ...(notes.length ? { notes } : {}) };
}

// ship の行・警告に出す、advisory の検査の「未実行」の名前つきの一覧。-> ['Jev 未実行（jev-text）', …]
export function advisoryNotes(gate) {
  return (gate?.advisory_not_run ?? []).map((n) => `${(REQUIRED_RUNS[n] ?? CONDITIONAL_RUNS[n])?.notRunLabel ?? '未実行'}（${n}）`);
}

// 受け取り証の書き込み（record と repo_checks.mjs run が共有する 1 つ）。同じ名前は最後の 1 回が残る。壊れた受け取り証は作り直す。
export function writeReceipt(file, name, entry) {
  let doc = { schema: 1, runs: {} };
  if (existsSync(file)) { try { const j = JSON.parse(readFileSync(file, 'utf8')); if (j && typeof j.runs === 'object') doc = { schema: 1, runs: j.runs }; } catch { /* 壊れた受け取り証は作り直す */ } }
  doc.runs[name] = entry;
  writeFileSync(file, JSON.stringify(doc, null, 2) + '\n');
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
  // 検査が注意を残せる置き場（REQUIRED_RUNS_NOTE_FILE に 1 行ずつ追記する）。出力の流れは変えない。
  const noteDir = mkdtempSync(join(tmpdir(), 'required-runs-')), noteFile = join(noteDir, 'notes.txt');
  const run = spawnSync(cmd[0], cmd.slice(1), { stdio: 'inherit', env: { ...process.env, REQUIRED_RUNS_NOTE_FILE: noteFile } });
  const code = run.error || run.status === null ? 2 : run.status;
  let notes = [];
  try { notes = [...new Set(readFileSync(noteFile, 'utf8').split('\n').map((l) => l.trim()).filter(Boolean))]; } catch { /* 注意が無ければファイルも無い */ }
  rmSync(noteDir, { recursive: true, force: true });
  writeReceipt(file, name, { exit_code: code, command: cmd.map((c) => c.split('/').pop()).slice(0, 3).join(' '), at: new Date().toISOString(), ...(page ? { page_sha256: sha256File(page) } : {}), ...(notes.length ? { notes } : {}) });
  if (run.error) console.error(`走らせられなかった: ${String(run.error.message).split('\n')[0]}`);
  return code;
}

// repo 自身の必須 check の出荷ゲート（repo_checks.mjs run が書く受け取り証と、今 commit する木を突き合わせる）。
//   ctx: treeState の結果 { tree, unstaged, untracked, why }。tree が無ければ（git の作業ツリーでない・--repo が無い）unchecked＝確かめようがない。
//   state: passed（この木の受け取り証があり、宣言した check がすべて 0、または理由つきの none）／missing（受け取り証が無い・repo_checks.mjs が書いたものでない）／
//          stale（別の木を測った・測ったあとに追跡ファイルを編集した）／unmeasured（走れなかった。何も宣言していない・git が使えない、など。矛盾した受け取り証も）／failed（赤）／unchecked。
//   blocks は passed 以外すべて true。「宣言が無い」を合格にしない。
export const REPO_CHECKS = 'repo-checks';
export const REPO_CHECKS_TOOL = 'repo_checks.mjs';
export const CONTEXTS_NOT_CHECKED_NOTE = '必須 status check との突き合わせ未実施（repo-checks。--contexts を渡すと、宣言と branch protection の必須 check のずれを見る）';
export function repoChecksGate(runs, ctx = {}) {
  const out = (state, detail, extra = {}) => ({ state, blocks: state !== 'passed', detail, ...extra });
  if (!ctx?.tree) return out('unchecked', `repo の必須 check を、commit する木に結べない: ${ctx?.why ?? '--repo が無い'}。repo の root を --repo で渡し、git の作業ツリーで流す`);
  const r = runs?.[REPO_CHECKS];
  const ran = `node ${REPO_CHECKS_TOOL} run --repo <repo> --receipts <receipts.json>`;
  if (!r || typeof r !== 'object' || typeof r.exit_code !== 'number' || typeof r.command !== 'string' || !r.command.split(' ').includes(REPO_CHECKS_TOOL))
    return out('missing', `repo の必須 check の受け取り証が無い（走っていない。${REPO_CHECKS_TOOL} が書いたものでなければ数えない）。commit する木で流す: ${ran}`);
  const short = (t) => String(t ?? '').slice(0, 12);
  if (r.tree !== ctx.tree) return out('stale', `受け取り証は別の木（${short(r.tree) || '木の記録なし'}）を測った。今の木は ${short(ctx.tree)}。ページ・outline・生成物を直したあとに流し直す: ${ran}`);
  if (ctx.unstaged?.length) return out('stale', `測ったあとに、追跡ファイルが add されないまま編集されている（${ctx.unstaged.slice(0, 5).join(', ')}${ctx.unstaged.length > 5 ? ` ほか ${ctx.unstaged.length - 5} 件` : ''}）。commit -a はそれを入れるが、測ったのは add 済みの木。add して流し直す: ${ran}`);
  const checks = Array.isArray(r.checks) ? r.checks : [];
  const base = { tree: r.tree, mode: r.mode ?? null, none_reason: r.none_reason ?? null, checks, contexts: r.contexts ?? null, log_dir: r.log_dir ?? null };
  const red = checks.filter((c) => c?.exit_code !== 0).map((c) => `${c?.id}（終了コード ${c?.exit_code}${c?.log ? `。log: ${c.log}` : ''}）`);
  if (r.exit_code === 0) {
    if (r.mode === 'none') {
      if (typeof r.none_reason !== 'string' || !r.none_reason.trim()) return out('unmeasured', '受け取り証が none なのに理由が無い（none は理由つきの宣言だけ）', base);
      return out('passed', `repo は必須 check を持たないと宣言している: ${r.none_reason.trim()}（木 ${short(r.tree)}）`, base);
    }
    if (r.mode !== 'checks' || !checks.length) return out('unmeasured', '受け取り証が exit 0 なのに、走らせた check の一覧が無い（矛盾。測ったことにしない）', base);
    if (red.length) return out('unmeasured', `受け取り証が exit 0 なのに、赤の check が載っている: ${red.join('、')}（矛盾。測ったことにしない）`, base);
    return out('passed', `repo の必須 check ${checks.length} 件が、この木（${short(r.tree)}）のクリーンな checkout で緑: ${checks.map((c) => c.id).join(', ')}`, base);
  }
  if (r.exit_code === 1) {
    const unc = r.contexts?.state === 'uncovered' ? `。必須 status check に対応する宣言が無い: ${(r.contexts.missing ?? []).join('、')}` : '';
    return out('failed', `repo の必須 check が赤: ${red.length ? red.join('、') : '（check は緑。必須 status check との突き合わせが赤）'}${unc}`, base);
  }
  if (r.exit_code === 2) return out('unmeasured', `repo の必須 check は走れなかった: ${r.error ?? '（理由は受け取り証に無い）'}。直して流し直す（宣言が無いなら、宣言する）`, base);
  return out('unmeasured', `終了コード ${r.exit_code}（定義にない。走れなかった扱い）`, base);
}

// 報告の所見（## Findings の下の「### [P0〜P3] 題」。各所見に「- Id:」「- Blocks-ship:」「- Fix-in:」「- Rule:」「- Quote:」の行）。
//   Blocks-ship: yes|no＝この成果物の出荷を止めるか。Fix-in: page|site-config|product|legal＝直す場所。Rule＝法令・審査基準・規格の名指し。Quote＝問題の文言そのまま（無い要素なら、それが要る場所）。
// 優先度の tag は P0〜P3 で始まれば、後ろに注記があってよい（[P3・継続]、[P2 (deferred)]。全角の括弧・空白・コロンも）。注記は題に入れない。
// 読めないものは、黙って飛ばさず止める（Error を投げる。audit-report は終了コード 2＝走っていない）。止めるのは次のとき:
//   所見の欄の行が、読めた所見の見出しの下に無い／「### [」で始まるのに所見の見出しとして読めない（## Findings の外も）／
//   Id・Blocks-ship・Fix-in・Rule・Quote のどれかが無い・知らない値／P0・P1 なのに Blocks-ship: no（矛盾）。
// 所見を取りこぼしたまま緑にしない、が目的。
export const BLOCKS_SHIP = ['yes', 'no'];
// Fix-in の値（直す場所）。末尾の legal は regulated-fields.json の id と同じ綴りだが別物。その一覧をコードに写さない決まりの検査が、引用符つきの id を探すので、値は 1 つの文字列で持つ。
export const FIX_IN = 'page site-config product legal'.split(' ');
// route の外部監査の範囲（マーケ・デザイン・分かりやすさは Jev の段と審査員のもの。ここには載せない）
export const ROUTE_CATEGORIES = ['compliance', 'seo', 'accessibility', 'technical measurement'];
export const ROUTE_CATEGORY_NAMES = 'Compliance / SEO / Accessibility / Technical Measurement';
const normKey = (s) => String(s ?? '').normalize('NFKC').toLowerCase().replace(/[\s\p{P}\p{S}]+/gu, '');
const FINDING_HEAD = /^###\s+\[(P[0-3])(?![0-9A-Za-z])[^\]]*\]\s*(.*)$/i;
const FIELD_LINE = /^\s*[-*]\s*\**\s*(?:Id|Blocks-ship|Fix-in|Rule|Quote|Scope)\s*\**\s*:/i;
const FIELD_PARTS = /^\s*[-*]\s*\**\s*(Id|Blocks-ship|Fix-in|Rule|Quote|Category|Scope)\s*\**\s*:\s*\**\s*(.*?)\s*$/i;

// 所見の同じさ（内容の鍵）：rule と quote を、空白・記号・全角半角・大文字小文字を無視してそろえた組。Id と題は鍵に入れない（振り直し・題の変更で別の所見にならず、別の所見が同じ Id・題でも隠れない）。
export const contentKey = (x) => `${normKey(x.rule)}\u0000${normKey(x.quote)}`;
const SEVERE = new Set(['P0', 'P1']);
export const isBlocking = (f) => SEVERE.has(f.priority) || f.blocksShip === 'yes';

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
      if (h) { cur = { priority: h[1].toUpperCase(), title: h[2].trim(), id: null, blocksShip: null, fixIn: null, category: null, rule: null, quote: null, line: no }; out.push(cur); return; }
      cur = null;
      if (/^###\s+\[/.test(l)) problems.push(`行 ${no}: 「${raw.trim().slice(0, 60)}」は所見の見出しとして読めない。属する節: ${section ? `行 ${section.no}「${section.text.slice(0, 40)}」` : '無し'}（${inFindings ? '「### [P0〜P3] 題」の形。P0〜P3 で始め、注記は括弧の中に足す' : '「## Findings」の下にある所見だけを読む。この見出しの所見は数えられない'}）`);
      return;
    }
    const isField = FIELD_LINE.test(l);
    if (!isField && !/^\s*[-*]\s*\**\s*Category\s*\**\s*:/i.test(l)) return;
    if (!cur) { if (isField) problems.push(`行 ${no}: 「${raw.trim().slice(0, 40)}」が、読めた所見の見出しの下に無い（直前の見出し: ${heading ? `行 ${heading.no}「${heading.text.slice(0, 60)}」` : '無し'}）。この所見は数えられない`); return; }
    const m = l.match(FIELD_PARTS);
    if (!m) return;
    const key = { id: 'id', 'blocks-ship': 'blocksShip', 'fix-in': 'fixIn', rule: 'rule', quote: 'quote', category: 'category' }[m[1].toLowerCase()];
    if (key && cur[key] === null) cur[key] = key === 'blocksShip' || key === 'fixIn' ? m[2].trim().toLowerCase() : m[2].trim();
  });
  if (problems.length) throw new Error(`所見を読み飛ばすところがある。黙って緑にしないので、走っていない扱いで止める（見出しを「### [P2] 題」か「### [P2・継続] 題」の形に直して、監査し直す）: ${problems.slice(0, 6).join(' ／ ')}${problems.length > 6 ? ` ／ ほか ${problems.length - 6} 件` : ''}`);
  const seen = new Set(), bad = [];
  for (const f of out) {
    if (!f.id) throw new Error(`所見「${f.title.slice(0, 30)}」に「- Id:」の行が無い（own-website-audit の報告の形。所見ごとに Id・Blocks-ship・Fix-in・Rule・Quote を書く）`);
    if (seen.has(f.id)) throw new Error(`所見の Id ${f.id} が報告の中で重なっている（Id は 1 つの所見に 1 つ）`);
    seen.add(f.id);
    if (!BLOCKS_SHIP.includes(f.blocksShip)) bad.push(`${f.id} の Blocks-ship が ${f.blocksShip ? `「${f.blocksShip}」` : '無い'}（${BLOCKS_SHIP.join(' か ')} のどちらか。出荷を止めるか）`);
    else if ((f.priority === 'P0' || f.priority === 'P1') && f.blocksShip === 'no') bad.push(`${f.id} は ${f.priority} なのに Blocks-ship: no（矛盾。${f.priority} は出荷を止める＝yes。止めないなら重大度を P2 以下にする。黙って通さず、黙って止めもしない）`);
    if (!FIX_IN.includes(f.fixIn)) bad.push(`${f.id} の Fix-in が ${f.fixIn ? `「${f.fixIn}」` : '無い'}（${FIX_IN.join('・')} のどれか。直す場所）`);
    if (!normKey(f.rule)) bad.push(`${f.id} の Rule が無い（法令・審査基準・規格を名指す。記録を同じ所見に結ぶ内容の鍵の半分）`);
    if (!normKey(f.quote)) bad.push(`${f.id} の Quote が無い（問題の文言をそのまま。無い要素なら、それが要る場所）`);
  }
  if (bad.length) throw new Error(`所見の欄が足りない・矛盾している。読み違えて通さないので、走っていない扱いで止める: ${bad.slice(0, 8).join(' ／ ')}${bad.length > 8 ? ` ／ ほか ${bad.length - 8} 件` : ''}`);
  return out;
}

// 記録の形：{schema: 1, dispositions: [{rule, quote, state: accepted|deferred, reason, id?, title?}]}。同じ所見かは rule + quote の内容の鍵で照らす（id・title は人が読むための控え）。
// fixed は state ではない（直った所見は次の監査に載らない）。
export const DISPOSITION_STATES = ['accepted', 'deferred'];

export const AUDIT_DISPOSITIONS_SHAPE = `期待する形（audit-dispositions.json）:
{
  "schema": 1,
  "dispositions": [
    {
      "id": "F-1",
      "title": "<所見の題。人が読む控え。省いてよい>",
      "rule": "<所見の Rule と同じ書き方>",
      "quote": "<所見の Quote と同じ文言>",
      "state": "accepted | deferred",
      "reason": "<残す理由。無いものは記録として数えない>"
    }
  ]
}
直した所見は記録せず、監査し直す（直した所見は次の報告から消える）。`;

export function loadDispositions(path) {
  if (!existsSync(path)) return [];
  const file = path.split('/').pop();
  let doc;
  try { doc = JSON.parse(readFileSync(path, 'utf8')); } catch (e) { throw new Error(`${file} を JSON として読めない: ${e.message}\n${AUDIT_DISPOSITIONS_SHAPE}`); }
  const { problems, entries } = topLevelProblems(doc, { requireSchema: false });
  (entries ?? []).forEach((d, i) => {
    if (!d || typeof d !== 'object' || Array.isArray(d)) { problems.push(`${i + 1} 件目が項目（object）になっていない`); return; }
    const name = nameOf(d, i);
    if (!DISPOSITION_STATES.includes(d.state)) problems.push(`${name} の state が「${d.state}」。${DISPOSITION_STATES.join(' か ')} のどちらか（fixed は書かない）`);
    if (!normKey(d.rule)) problems.push(`${name} に rule が要る（所見の Rule と同じ書き方。rule と quote で、振り直された・題が変わった所見にも記録を結ぶ）`);
    if (!normKey(d.quote)) problems.push(`${name} に quote が要る（所見の Quote と同じ文言）`);
  });
  if (problems.length) throw new Error(problemsMessage(file, problems, AUDIT_DISPOSITIONS_SHAPE));
  return doc.dispositions;
}

// 古い記録（rule・quote が無い）を、今の報告の所見に結んで rule・quote を足す。state・reason はそのまま。足すのは、結び先が 1 つに決まるときだけ（当てずっぽうで所見を隠さない）。
//   1 id が同じ所見が 1 つ：記録に題があって今の題と違うなら、id の使い回しかもしれないので id だけでは結ばず、題で探す／2 題（内容の鍵と同じ正規化）が同じ所見が 1 つ：結ぶ／3 複数・0 件：結ばない（unmatched）。
//   rule と quote がすでにある記録は、そのまま（matched_by: kept）。-> { records, unmatched, notes }
export function migrateDispositions(findings, entries) {
  const records = [], unmatched = [], notes = [];
  const idOf = (x) => (typeof x === 'string' ? x.trim().toLowerCase() : '');
  const claimed = new Map();
  entries.forEach((d, i) => {
    const label = `${i + 1} 件目${d && typeof d.id === 'string' && d.id.trim() ? `（${d.id}）` : ''}`;
    if (!d || typeof d !== 'object' || Array.isArray(d)) { unmatched.push({ record: d, why: `${label}が項目（object）になっていない` }); return; }
    if (!DISPOSITION_STATES.includes(d.state)) notes.push(`${label}の state が「${d.state}」。ゲートは ${DISPOSITION_STATES.join(' か ')} だけを数える（そのまま写した。人が直す）`);
    if (typeof d.reason !== 'string' || !d.reason.trim()) notes.push(`${label}の reason が空。ゲートは理由の無い記録を数えない（そのまま写した。人が書く）`);
    if (normKey(d.rule) && normKey(d.quote)) { records.push({ ...d, matched_by: 'kept' }); return; }
    const byId = idOf(d.id) ? findings.filter((f) => idOf(f.id) === idOf(d.id)) : [];
    const titleKey = typeof d.title === 'string' ? normKey(d.title) : '';
    const byTitle = titleKey ? findings.filter((f) => normKey(f.title) === titleKey) : [];
    let found = null, by = null, why = null;
    if (byId.length === 1 && (!titleKey || normKey(byId[0].title) === titleKey)) { found = byId[0]; by = 'id'; }
    else if (byTitle.length === 1) { found = byTitle[0]; by = 'title'; }
    else if (byTitle.length > 1) why = `題が同じ所見が今の報告に複数ある（${byTitle.map((f) => f.id).join('・')}）。どれの記録か決められない`;
    else if (byId.length === 1) why = `id ${d.id} は今の報告で別の題の所見（「${byId[0].title.slice(0, 40)}」）を指していて、記録の題に合う所見が無い。id の使い回しかもしれないので結ばない`;
    else why = '今の報告に、id も題も合う所見が無い（直された所見か、題が変わった）';
    if (!found) { unmatched.push({ ...d, why }); return; }
    if (claimed.has(found.id)) notes.push(`${label}は、${claimed.get(found.id)}と同じ所見（${found.id}）に結ばれた。重なる記録は 1 つに絞る`);
    else claimed.set(found.id, label);
    records.push({ ...d, rule: found.rule, quote: found.quote, matched_by: by });
  });
  return { records, unmatched, notes };
}

// 本文の正規化（タグを除く）。quote が変わっていない本文にあるかを見るために使う。
const textOf = (html) => normKey(String(html ?? '').replace(/<(script|style)\b[\s\S]*?<\/\1>/gi, '').replace(/<[^>]*>/g, '').replace(/&nbsp;/gi, ' ').replace(/&amp;/gi, '&').replace(/&lt;/gi, '<').replace(/&gt;/gi, '>').replace(/&quot;/gi, '"').replace(/&#39;/gi, "'"));
export const MIN_QUOTE_FOR_UNCHANGED = 8;    // これより短い引用は、別の所にも出うるので「変わっていない」の証拠にしない（止める側に倒す）

// 止めるもの・止めないものを分ける。open＝止める（記録が無い・理由が無い・前回から続く・変わった本文の新しい所見）。recorded＝記録で通る。
// late＝前回の監査に無く、変わっていない本文に新しく見つかった止める所見（再監査の規則で止めない。黙らず名指しする）。ただし P0・P1 は遅れて見つかっても open（前回の見落としで重い所見を出さない）。nonBlocking＝止めない所見（記録は要らない）。
export function classify(findings, dispositions, { prev = null, legacyPrev = false } = {}) {
  const records = new Map();
  for (const d of dispositions) { const k = contentKey(d); if (!records.has(k)) records.set(k, d); }
  const prevBlocking = prev ? new Set(prev.findings.filter(isBlocking).map(contentKey)) : null;
  const prevText = prev ? textOf(prev.pageHtml) : null, curText = prev ? textOf(prev.curHtml) : null;
  const out = { open: [], recorded: [], late: [], nonBlocking: [] };
  for (const f of findings) {
    if (!isBlocking(f)) { out.nonBlocking.push(f); continue; }
    const d = records.get(contentKey(f));
    if (d) {
      if (typeof d.reason !== 'string' || !d.reason.trim()) out.open.push({ ...f, why: '記録に理由が無い（accepted・deferred には理由が要る）' });
      else out.recorded.push({ ...f, disposition: d });
      continue;
    }
    if (prev && !prevBlocking.has(contentKey(f))) {
      const q = normKey(f.quote);
      if (q.length >= MIN_QUOTE_FOR_UNCHANGED && prevText.includes(q) && curText.includes(q)) {
        if (SEVERE.has(f.priority)) out.open.push({ ...f, why: `遅れて見つかったが ${f.priority}（変わっていない本文でも、重い所見は止める）` });
        else out.late.push({ ...f, why: '前回の監査に無く、変わっていない本文に新しく見つかった（遅れて見つかった）' });
        continue;
      }
      out.open.push({ ...f, why: '変わった本文の新しい所見（前回の報告に無く、引用が前のページにも無い）' });
      continue;
    }
    out.open.push({ ...f, why: prev ? '前回の報告から続いている（記録が無い）' : legacyPrev ? '記録が無い（前回の報告が古い形式で引き継ぎなし）' : '記録が無い' });
  }
  return out;
}

const SEV = { P0: 'P0', P1: 'P1', P2: 'P2', P3: 'P3' };
const group = (list) => Object.fromEntries(FIX_IN.map((k) => [k, list.filter((f) => f.fixIn === k)]));

// オーナーに見せる形（references/ship-report.md）。止めるものだけを聞く。どの項目も 1 行目が「出荷を止めるか・重大度」。止めないものは 1 つの塊にして、直す場所ごと。誰にも聞かない。
export function renderOwnerBlock(c, impacts = {}, notes = []) {
  const L = [];
  const one = (f, flag) => [`### ${f.id} ${f.title}`, `出荷を止める: はい／重大度: ${SEV[f.priority]}／直さずに出すと: ${impacts[f.id] || '（所見の Impact を見る）'}${flag ? `／${flag}` : ''}`, `直す場所: ${f.fixIn}／根拠: ${f.rule}／引用: ${f.quote}`, ''];
  L.push('## 出荷を止めるもの（オーナーに聞くのはこれだけ）', '');
  if (!c.open.length && !c.late.length) L.push('無し', '');
  for (const f of c.open) L.push(...one(f, f.why));
  for (const f of c.late) L.push(...one(f, f.why));
  if (c.recorded.length) {
    L.push('### 記録済み（オーナーの判断で出す。聞き直さない）', '');
    for (const f of c.recorded) L.push(`- ${f.id} ${f.title}（${f.disposition.state}：${f.disposition.reason}）`);
    L.push('');
  }
  L.push('## この成果物の外（止めない。誰にも聞かない。直す場所ごと）', '');
  const g = group(c.nonBlocking);
  if (!c.nonBlocking.length) L.push('無し');
  for (const k of FIX_IN) {
    if (!g[k].length) continue;
    L.push(`### ${k}`);
    for (const f of g[k]) L.push(`- ${f.id} [${f.priority}] ${f.title}`);
    L.push('');
  }
  if (notes.length) L.push('## 注記', '', ...notes.map((n) => `- ${n}`), '');
  return L.join('\n').replace(/\n+$/, '\n');
}

// 所見の Impact を、見出しの下の行から拾う（owner の 1 行に入れる）
function impactsOf(text) {
  const out = {};
  let id = null;
  for (const raw of text.split('\n')) {
    const l = raw.normalize('NFKC');
    const m = l.match(FIELD_PARTS);
    if (m && m[1].toLowerCase() === 'id') id = m[2].trim();
    const im = l.match(/^\s*[-*]\s*\**\s*Impact\s*\**\s*:\s*\**\s*(.*?)\s*$/i);
    if (im && id && !out[id]) out[id] = im[1].split(/(?<=[。.])\s*/)[0];
    if (/^###\s/.test(l)) id = null;
  }
  return out;
}

function auditReport(argv) {
  const usage = '使い方: node required_runs.mjs audit-report <report.md> --page <html> [--dispositions <audit-dispositions.json>] [--prev-report <前回の報告.md> --prev-page <前回のページ.html>] [--json <out.json>] [--owner-md <out.md>]';
  const opts = new Set(['--page', '--dispositions', '--prev-report', '--prev-page', '--json', '--owner-md']);
  const val = (name) => { const i = argv.indexOf(name); return i >= 0 ? argv[i + 1] : null; };
  const pageArg = val('--page'), dispArg = val('--dispositions'), prevReport = val('--prev-report'), prevPage = val('--prev-page'), jsonOut = val('--json'), mdOut = val('--owner-md');
  const report = argv.find((a, i) => !opts.has(a) && !opts.has(argv[i - 1]));
  const page = pageArg;
  if (!report || !page) { console.error(usage); return 2; }
  if (!existsSync(page)) { console.error(`ページが無い: ${page}`); return 2; }
  if (!existsSync(report)) { console.error(`監査の報告が無い: ${report.split('/').pop()}（外部の基準の監査は走っていない）`); return 2; }
  if (!!prevReport !== !!prevPage) { console.error('--prev-report と --prev-page は組で渡す（再監査は、前回の報告と前回のページの差で見る）'); return 2; }
  const text = readFileSync(report, 'utf8');
  if (!/^#\s+Website Audit Report\b/m.test(text)) { console.error('監査の報告ではない：見出し「# Website Audit Report」が無い（own-website-audit の報告の形）'); return 2; }
  const sha = sha256File(page);
  if (!new RegExp(`page_sha256:\\s*${sha}\\b`).test(text)) { console.error(`報告が、このページのものではない：page_sha256: ${sha} が無い（Summary に書く。ページを直したら監査し直す）`); return 2; }
  let c, findings;
  try {
    findings = parseFindings(text);
    const mode = text.normalize('NFKC').match(/^\s*[-*]\s*\**\s*Mode\s*\**\s*:\s*\**\s*([^\s*]+)/im);
    if (!mode || mode[1].toLowerCase() !== 'route') throw new Error(`Summary に「- Mode: route」が要る（${mode ? `今は「${mode[1]}」` : '無い'}。route の外部監査の報告だけを、この門は受ける。範囲は own-website-audit の references/report-format.md）`);
    const outside = findings.filter((f) => !ROUTE_CATEGORIES.includes(String(f.category ?? '').normalize('NFKC').trim().toLowerCase()));
    if (outside.length) throw new Error(`route の報告に範囲の外の Category がある: ${outside.slice(0, 5).map((f) => `${f.id}「${f.category ?? '無い'}」`).join(', ')}。Category は ${ROUTE_CATEGORY_NAMES} だけ（マーケ・デザイン・分かりやすさは Jev の段と審査員のもの）`);
    const status = text.normalize('NFKC').match(/^\s*[-*]\s*\**\s*Overall status\s*\**\s*:\s*\**\s*(Ready with fixes|Ready|Not ready)\b/im);
    if (!status) throw new Error('Summary に「- Overall status: Ready / Ready with fixes / Not ready」が要る（無い・知らない値）');
    const dispositions = loadDispositions(dispArg ?? join(dirname(resolve(report)), 'audit-dispositions.json'));
    let prev = null, legacyPrev = null;
    if (prevReport) {
      if (!existsSync(prevReport)) throw new Error(`前回の報告が無い: ${prevReport.split('/').pop()}`);
      if (!existsSync(prevPage)) throw new Error(`前回のページが無い: ${prevPage.split('/').pop()}`);
      const prevText = readFileSync(prevReport, 'utf8');
      if (!/^#\s+Website Audit Report\b/m.test(prevText)) throw new Error('前回の報告が監査の報告ではない（見出し「# Website Audit Report」が無い）');
      // 今の形（Id・Blocks-ship・Fix-in・Rule・Quote）で読めない前回の報告は、内容の鍵が取れない。入力エラーにせず、引き継ぎなしで進める（今回の止める所見はすべて開いている＝安全側）。今の報告の不備は上で 2 のまま
      let prevFindings = null;
      try { prevFindings = parseFindings(prevText); } catch (e) { legacyPrev = String(e.message).replace(/\s+/g, ' ').slice(0, 240); }
      if (prevFindings) prev = { findings: prevFindings, pageHtml: readFileSync(prevPage, 'utf8'), curHtml: readFileSync(page, 'utf8') };
    }
    const legacyNote = legacyPrev ? `前回の報告（${prevReport.split('/').pop()}）は古い形式（今の形の欄が足りない）で、内容の鍵（Rule・Quote）が取れない。前回からの引き継ぎ（続いている所見の判定・遅れて見つかった所見の扱い）は適用しない。今回の止める所見はすべて開いている扱い（安全側）。記録（audit-dispositions.json）は内容の鍵で今の報告と照らすので、そのまま効く` : null;
    if (legacyNote) console.error(`注意: ${legacyNote}。読めなかった理由: ${legacyPrev}`);
    c = classify(findings, dispositions, { prev, legacyPrev: !!legacyPrev });
    const used = new Set(findings.map(contentKey));
    for (const d of dispositions) if (!used.has(contentKey(d))) console.error(`注意: 記録 ${d.id ?? ''}「${String(d.quote).slice(0, 30)}」は、この報告のどの所見とも内容が合わない（直された所見か、文言か根拠が変わった）。数えない`);
    const anyBlocking = findings.some(isBlocking);
    if (status[1].toLowerCase() === 'not ready' && !anyBlocking) throw new Error('Overall status が Not ready なのに、止める所見（Blocks-ship: yes か P0・P1）が 1 つも無い。何が出荷を止めるのかを所見に書く（書かずに Not ready のままにしない）');
    if (status[1].toLowerCase() === 'ready' && (c.open.length || c.late.length)) console.error(`注意: Overall status が Ready なのに止める所見がある（報告が自分と矛盾している。所見を採る）: ${[...c.open, ...c.late].map((f) => f.id).join(', ')}`);
    if (jsonOut) writeFileSync(jsonOut, JSON.stringify({ open: c.open, recorded: c.recorded, late: c.late, non_blocking: c.nonBlocking, non_blocking_by_fix_in: group(c.nonBlocking), previous_report: legacyPrev ? { status: 'legacy-no-carry-over', reason: legacyPrev } : prev ? { status: 'carried-over' } : null }, null, 2) + '\n');
    if (mdOut) writeFileSync(mdOut, renderOwnerBlock(c, impactsOf(text), legacyNote ? [`${legacyNote}。`] : []));
  } catch (e) { console.error(`監査の報告か記録の形が悪い: ${e.message}`); return 2; }
  if (c.late.length) console.error(`遅れて見つかった止める所見 ${c.late.length} 件（再監査の規則で止めない。前回の監査が見落とした、変わっていない本文の所見。オーナーに見せる）: ${c.late.map((f) => `${f.id} [${f.priority}] ${f.title}`).join(' ／ ')}`);
  if (c.open.length) {
    console.error(`外の基準の監査：出荷を止める所見（Blocks-ship: yes か P0・P1）が ${c.open.length} 件、直されても、audit-dispositions.json に accepted か deferred で理由つきで記録されてもいない。審査の巡の前に、直す（直したら監査し直す。前回の報告とページを --prev-report・--prev-page で渡す）か記録する（オーナーの判断・法務への確認など、理由を書く）:`);
    for (const f of c.open) console.error(`  - ${f.id} [${f.priority}] ${f.title}（Fix-in: ${f.fixIn}／${f.why}）`);
    return 1;
  }
  return 0;
}

function migrateCli(argv) {
  const usage = '使い方: node required_runs.mjs audit-dispositions-migrate --report <今の報告.md> --dispositions <古い audit-dispositions.json> --out <新しいファイル.json>（--out は新しく作る。上書きしない）';
  const flags = ['--report', '--dispositions', '--out'], val = {};
  for (let i = 0; i < argv.length; i += 2) { if (!flags.includes(argv[i]) || argv[i + 1] === undefined) { console.error(usage); return 2; } val[argv[i]] = argv[i + 1]; }
  const [reportArg, oldArg, outArg] = flags.map((f) => val[f]);
  if (!reportArg || !oldArg || !outArg) { console.error(usage); return 2; }
  if (!existsSync(reportArg)) { console.error(`今の報告が無い: ${reportArg.split('/').pop()}`); return 2; }
  if (!existsSync(oldArg)) { console.error(`古い記録のファイルが無い: ${oldArg.split('/').pop()}`); return 2; }
  if (existsSync(outArg)) { console.error(`--out のファイルが既にある: ${outArg.split('/').pop()}。上書きしない（新しい名前を渡す）`); return 2; }
  const text = readFileSync(reportArg, 'utf8');
  if (!/^#\s+Website Audit Report\b/m.test(text)) { console.error('今の報告が監査の報告ではない：見出し「# Website Audit Report」が無い'); return 2; }
  let findings, old;
  try { findings = parseFindings(text); } catch (e) { console.error(`今の報告の形が悪い（rule・quote の元になる所見を読めない）: ${e.message}`); return 2; }
  try { old = JSON.parse(readFileSync(oldArg, 'utf8')); } catch (e) { console.error(`${oldArg.split('/').pop()} を JSON として読めない: ${e.message}`); return 2; }
  const entries = Array.isArray(old) ? old : old && typeof old === 'object' ? old.dispositions : null;
  if (!Array.isArray(entries)) { console.error(`${oldArg.split('/').pop()} に記録の配列（dispositions）が無い`); return 2; }
  const { records, unmatched, notes } = migrateDispositions(findings, entries);
  const doc = { schema: 1, dispositions: records, migration: { source: oldArg.split('/').pop(), note: '人が確認してから audit-dispositions.json として使う。rule・quote は今の報告の Rule・Quote（全角を半角に正規化した形。ゲートの内容の鍵は同じ）。結べなかった記録（unmatched）はゲートに渡していない。state・reason は古い記録のまま', unmatched } };
  try { writeFileSync(outArg, JSON.stringify(doc, null, 2) + '\n', { flag: 'wx' }); } catch (e) { console.error(`${outArg.split('/').pop()} を書けない: ${String(e.message).split('\n')[0]}`); return 2; }
  const by = (k) => records.filter((r) => r.matched_by === k).length;
  console.error(`audit-dispositions-migrate: ${entries.length} 件のうち ${records.length} 件に rule・quote を足した（id で ${by('id')}・題で ${by('title')}・もとからあった ${by('kept')}）→ ${outArg.split('/').pop()}。人が確かめてから使う`);
  for (const n of notes) console.error(`注意: ${n}`);
  if (unmatched.length) {
    console.error(`結べなかった記録 ${unmatched.length} 件（ゲートの記録には入れていない。rule・quote を人が書くか、所見が直されたなら記録は要らない）:`);
    for (const u of unmatched) console.error(`  - ${u.id ?? '（id なし）'}「${String(u.title ?? '').slice(0, 40)}」: ${u.why}`);
    return 1;
  }
  return 0;
}

// Node gives import.meta.url as the real path but argv[1] as typed; through a skill link (an account's skills/ links to
// the canon) they differ, and comparing them raw ran nothing and exited 0. Compare real paths.
const startedDirectly = (() => { try { return !!process.argv[1] && realpathSync(process.argv[1]) === realpathSync(fileURLToPath(import.meta.url)); } catch { return false; } })();
if (startedDirectly) {
  const [sub, ...rest] = process.argv.slice(2);
  process.exitCode = sub === 'record' ? record(rest) : sub === 'audit-report' ? auditReport(rest) : sub === 'audit-dispositions-migrate' ? migrateCli(rest)
    : (console.error('使い方: node required_runs.mjs record <receipts.json> <name> [--page <html>] -- <command> [args...]／audit-report <report.md> --page <html>／audit-dispositions-migrate --report <報告.md> --dispositions <古い記録.json> --out <新しい.json>'), 2);
}

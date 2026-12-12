// judging_brief.mjs — 審査員ごとの作業フォルダと、頼む文（prompt.md）を、設定（assets/judges.json）から作る。
//   briefRun        役ごと・回ごとに <out>/<役>-<n>/ を作り、<out>/jobs.json に「立てる仕事」を書く（調整役は頼む文を書かない）。
//   candidatesRun   審査員の返事から、確かめが要る所見の候補を <out>/vf-1/ に作る（確かめ役 vf に渡す）。
// 渡すのは、設定の `gets` が挙げたものと、確認コードの画像・schema・prompt.md だけ。調整役のファイル
// （identity.json・echo-key.json・page-text.txt・proof-map.json・handout.json）は、どこにも写さない。
import { readFileSync, writeFileSync, existsSync, mkdirSync, readdirSync, cpSync, rmSync, statSync, copyFileSync } from 'node:fs';
import { join, resolve, dirname, basename } from 'node:path';
import { fileURLToPath } from 'node:url';
import { InputError } from './outline_lib.mjs';
import { POLICY, sha256, JUDGES_PATH, CRITERIA_PATH, RUBRIC_PATH, readJson, norm, evaluateRun, findingKey, verifyHandout, elementProofIds, readSource, partName, stagedState, sectionOfFinding, loadFindingDispositions, isRecorded } from './judging_lib.mjs';

const HERE = dirname(fileURLToPath(import.meta.url));
const SKILL = join(HERE, '..');
const SCHEMA_PATH = join(SKILL, 'assets', 'judge-output.schema.json');
const DEFAULT_TYPES = join(SKILL, 'references', 'types');
const isStr = (v) => typeof v === 'string' && v.trim() !== '';
const EXEC_POLICY_PATH = join(SKILL, '..', 'own-design-author', 'references', 'execution-policy.json');

// ---- Jev の所見を、審査員への「見る場所」として渡す（精度が証明されるまで、所見ではなく目印）
// claim_gate が書く jev-report.json を、render が pack に写している。無い・読めない・古い・走っていない のどれも、「0 件」とは書かない（Jev 未実行と伝える）。
function advisoryPolicy() {
  const a = JSON.parse(readFileSync(EXEC_POLICY_PATH, 'utf8')).claim_gate?.advisory;
  const posInt = (v) => Number.isInteger(v) && v > 0;
  if (!a || !posInt(a.handoff_max_pointers) || !posInt(a.handoff_text_chars) || !a.kind_labels || typeof a.kind_labels !== 'object' || !isStr(a.fallback_label))
    throw new InputError('execution-policy.json の claim_gate.advisory に handoff_max_pointers・handoff_text_chars（正の整数）、kind_labels、fallback_label が要る');
  return a;
}

export function jevHandoff(pack, ident) {
  const path = join(pack, 'jev-report.json');
  if (!existsSync(path)) return { state: 'absent', block: '', count: 0, omitted: 0, reason: 'jev-report.json が pack に無い（claim_gate の報告を、ページの隣に置いて render し直す）' };
  let rep;
  try { rep = JSON.parse(readFileSync(path, 'utf8')); } catch { return { state: 'unreadable', block: '', count: 0, omitted: 0, reason: 'jev-report.json を JSON として読めない' }; }
  if (!rep || typeof rep !== 'object' || !Array.isArray(rep.findings)) return { state: 'unreadable', block: '', count: 0, omitted: 0, reason: 'jev-report.json に findings の配列が無い' };
  if (rep.page_sha256 !== ident.content_sha256) return { state: 'stale', block: '', count: 0, omitted: 0, reason: 'jev-report.json は、このページの版の報告でない（古い）' };
  if (rep.status === 'not-run' || rep.exit_code === 2) return { state: 'not-run', block: '', count: 0, omitted: 0, reason: isStr(rep.reason) ? rep.reason : 'Jev が走っていない' };
  const pol = advisoryPolicy();
  const open = rep.findings
    .filter((f) => f && f.kind === 'jev' && f.state === 'open' && isStr(f.text))
    .sort((a, b) => (Number(b.score) || 0) - (Number(a.score) || 0) || String(a.id).localeCompare(String(b.id)));
  if (!open.length) return { state: 'ok', block: '', count: 0, omitted: 0, reason: '' };
  const cap = pol.handoff_max_pointers, shown = open.slice(0, cap), omitted = open.length - shown.length;
  const cut = (t) => [...t.replace(/\s+/g, ' ').trim()].slice(0, pol.handoff_text_chars).join('');
  const lines = shown.map((f) => `- 「${cut(f.text)}」— ${pol.kind_labels[f.code] ?? pol.fallback_label}`);
  const block = [
    '## Jev の参考（未検証）',
    'これは、機械の読み手（Jev）が「見る場所」として挙げた文。Jev の精度はまだ証明されていないので、**所見として扱わない**。自分で画像とページを読んで、当たるかどうかを決める。挙がっていない所も、いつも通り見る。',
    ...lines,
    omitted ? `ほか ${omitted} 件は省いた（上限 ${cap} 件）。` : '',
  ].filter(Boolean).join('\n');
  return { state: 'ok', block, count: shown.length, omitted, reason: '' };
}

export function loadJudges(path = JUDGES_PATH) {
  const cfg = readJson(path, '審査員の設定（judges.json）');
  if (!cfg.judges || typeof cfg.judges !== 'object' || !Array.isArray(cfg.allowed_models)) throw new InputError('審査員の設定（judges.json）に judges と allowed_models が要る');
  return { cfg, dir: dirname(resolve(path)) };
}

function checkModels(cfg, roles) {
  for (const role of roles) {
    const j = cfg.judges[role];
    if (!j) throw new InputError(`審査員の設定に ${role} が無い`);
    if (!cfg.allowed_models.includes(j.model)) throw new InputError(`${role} のモデル「${j.model}」は許可された一覧（${cfg.allowed_models.join('・')}）に無い`);
    if (!Number.isInteger(j.runs) || j.runs < 1) throw new InputError(`${role} の runs が 1 以上の整数でない`);
  }
}

// One line of jobs.json: what to stand up, the exact one-line launch text (policy `launch`), and the sha256 of the prompt.md as written. The
// judge copies that hash into echo.prompt_sha256; decide / verify compare it (judging_lib.mjs promptProblem). Call it after prompt.md is written.
function jobOf({ id, role, model, folder, answer }) {
  if (typeof POLICY.launch?.template !== 'string' || !POLICY.launch.template.includes('{{folder}}')) throw new InputError('judging-policy.json の launch.template（{{folder}} を含む 1 行）が無い');
  const prompt = join(folder, 'prompt.md');
  return { id, role, model, folder, prompt, answer, prompt_sha256: sha256(readFileSync(prompt)), launch: POLICY.launch.template.replaceAll('{{folder}}', folder) };
}

// {{名前}} を 1 回の走査で埋める（埋めた文の中の {{ }} は見ない）。埋める値が無い名前があれば止まる。
export function fill(template, vars, what) {
  const missing = new Set();
  const text = template.replace(/\{\{\s*(\w+)\s*\}\}/g, (_, name) => { if (!Object.hasOwn(vars, name)) { missing.add(name); return ''; } return vars[name]; });
  if (missing.size) throw new InputError(`${what} に、埋められない {{${[...missing].join('}}・{{')}}} がある`);
  return text;
}

function checkPack(pack, { images = true } = {}) {
  if (existsSync(join(pack, 'VOID.json'))) throw new InputError('この描画は無効（VOID.json がある）。審査員に渡さない');
  const identPath = join(pack, 'identity.json');
  if (!existsSync(identPath)) throw new InputError('identity.json が無い（render が成功した pack ではない）');
  const ident = readJson(identPath, 'identity');
  if (ident.void) throw new InputError('identity が void（無効な描画）');
  const key = readJson(join(pack, 'echo-key.json'), 'echo の鍵（echo-key.json）');
  if (images && !existsSync(join(pack, 'images'))) throw new InputError('pack に images/ が無い');
  return { ident, key };
}

function checkHandout(pack, handout) {
  const page = join(handout, 'page', 'index.html');
  if (!existsSync(page)) throw new InputError(`handout に page/index.html が無い: ${handout}`);
  const problems = verifyHandout(pack, page);
  if (problems.length) throw new InputError(`handout が使えない: ${problems.join(' / ')}`);
}

function noStaleAnswers(out) {
  const a = join(out, 'answers');
  if (existsSync(a) && readdirSync(a).length) throw new InputError(`${a} に前の返事が残っている。新しい出力先を使う（前の返事を今の審査に混ぜない）`);
}

function copyNonce(pack, folder, role) {
  const src = join(pack, 'nonce', `${role}.png`);
  if (!existsSync(src)) throw new InputError(`確認コードの画像 nonce/${role}.png が pack に無い（render し直す）`);
  mkdirSync(join(folder, 'nonce'), { recursive: true });
  copyFileSync(src, join(folder, 'nonce', `${role}.png`));
}

// rubric.md から、その役の節と「点の付け方」だけを取り出す。
export function rubricFor(role) {
  const lines = readFileSync(RUBRIC_PATH, 'utf8').split('\n');
  const sections = [];
  let cur = null;
  for (const l of lines) { if (/^## /.test(l)) { cur = { head: l, body: [l] }; sections.push(cur); } else if (cur) cur.body.push(l); }
  const points = sections.find((s) => /^## 点の付け方/.test(s.head));
  const mine = sections.find((s) => s.head.includes(`\`${role}\``));
  if (!points || !mine) throw new InputError(`rubric.md に「点の付け方」か ${role} の節が無い`);
  return `# 採点の項目とアンカー（${role}）\n\n${points.body.join('\n').trimEnd()}\n\n${mine.body.join('\n').trimEnd()}\n`;
}

const priorBlock = (role, prev, detail) => {
  if (!prev || role === 'r1') return '';
  const kinds = POLICY.roles[role]?.kinds ?? [];
  const overlap = (t) => detail && t && (norm(t).includes(norm(detail)) || norm(detail).includes(norm(t)));
  const items = (prev.confirmed_findings ?? []).filter((f) => kinds.includes(f?.kind)).map((f) => {
    const where = f.quote ? (overlap(f.quote) ? '（見出しの文なので引用を略す）' : `「${f.quote}」`) : f.section ? `節 ${f.section}` : f.image ? `画像 ${f.image}` : '';
    return where ? `- ${f.kind}: ${where}` : null;
  }).filter(Boolean);
  if (!items.length) return '';
  return `前の巡で確定した所見（直ったかを見る）：\n${items.join('\n')}`;
};

// 段階の審査：2 巡目からは、新しい所見を挙げてよい節を限る（変わっていない節に「新しい所見も探す」と言わない）。どの役にも渡す。
const changedBlock = (st) => {
  if (!st.active) return '';
  const lines = st.shellChanged ? ['変わった節：すべて（ページ全体の元＝head・style・節の外が変わったので、どの節も変わったものとして見る）']
    : st.changed.size ? [`変わった節（新しい所見を挙げてよいのはここだけ）：${[...st.changed].join('、')}`] : ['変わった節：無い'];
  lines.push('変わっていない節では、上の「前の巡で確定した所見」が直っていないときだけ挙げる。それ以外は、気づいても挙げない（前の巡に挙げなかった所見は、変わっていない文には出さない）。');
  return lines.join('\n');
};

// バッチの決まり：次の巡の前に、前の巡で確定した所見がすべて、直されたか、理由つきで記録されている。1 件ずつ直して巡を回さない。
// 直った＝その引用がページに無い／その節が変わった（節が決められない所見は、ページのどこかが変わった）。
export function batchProblems(prior, st, pageText, dispositions) {
  const out = [];
  for (const f of prior.confirmed_findings ?? []) {
    if (isRecorded(f, dispositions, st.cur)) continue;
    if (f.quote && pageText != null && !norm(pageText).includes(norm(f.quote))) continue;
    if (st.active) {
      const sec = sectionOfFinding(f, st.cur);
      if (sec ? st.changed.has(sec) : (st.changed.size > 0 || st.shellChanged)) continue;
    }
    out.push(`${f.kind}${f.section ? `（節 ${f.section}）` : f.image ? `（画像 ${f.image}）` : f.item ? `（${f.item}）` : ''}${f.quote ? `「${String(f.quote).slice(0, 30)}」` : ''}`);
  }
  return out;
}

function copyDir(src, dest) {
  if (!existsSync(src) || !statSync(src).isDirectory()) throw new InputError(`フォルダが無い: ${src}`);
  cpSync(src, dest, { recursive: true });
}

// 画像の切れ目の伝え方。重なりの px は render が identity.json に書いた値（policy の slice）。
function sliceNote(ident) {
  const s = ident.slice;
  if (!s || !Number.isInteger(s.overlap_px)) throw new InputError('identity.json に slice（画像の切り方）が無い。この版の render で描き直す（審査員に切れ目を伝えられない）');
  if (!ident.heading_marks?.images || !Number.isInteger(ident.heading_marks.gutter_px)) throw new InputError('identity.json に heading_marks（見出しの番号の印）が無い。この版の render で描き直す（審査員に見出しを数えさせない）');
  return `- 画像は縦に切ってある。番号の隣どうしの画像は ${s.overlap_px}px 重なっている。1 枚の下の端は切れ目で、同じ中身が次の画像の上 ${s.overlap_px}px に続く。下の端で表・文・絵が切れているのは崩れではない。崩れかどうかは、次の画像の上の重なりで確かめる。画像の下の帯（ページの外）に、画像の名前・確認の文字・続く先が書いてある。\n- 画像の左の帯（幅 ${ident.heading_marks.gutter_px}px。ページの外）の \`#1\`・\`#2\`… は、見出し（h1〜h3）の頭の高さに付けた番号の印。ページの一部ではない。`;
}

// 写す見出しの頼み方。番号の印（render が画像の左の帯に描いた #N）と、その印がある画像の名前を言う。見出しの文字は書かない（答えは画像の中だけにある）。
function detailInstruction(ident, n, via) {
  const imgs = ident.heading_marks.images;
  const has = (name) => (imgs[name] ?? []).some((m) => m.n === n);
  const names = Object.keys(imgs).sort();
  const where = names.find((x) => x.startsWith('pc-') && has(x)) ?? names.find(has);
  return `画像の左の帯に \`#${n}\` の印がある見出しの文字を、${via}から読んで写す${where ? `（\`${where}\` にある）` : ''}。見出しを数えない（印の無い見出しやラベルは写す対象ではない）`;
}

export function briefRun({ pack, out, handout = null, target = null, types = null, note = '', prev = null, judges = null, dispositions = null }) {
  const { key, ident } = checkPack(pack);
  const slice_note = sliceNote(ident);
  const jev = jevHandoff(pack, ident);
  const { cfg, dir: cfgDir } = loadJudges(judges ?? JUDGES_PATH);
  const roles = Object.keys(cfg.judges).filter((r) => r !== 'vf');
  checkModels(cfg, roles);
  const gets = new Set(roles.flatMap((r) => cfg.judges[r].gets ?? []));
  const known = new Set(['images', 'nonce', 'page', 'sources', 'types', 'target', 'rubric', 'criteria']);      // nonce はどの役にも必ず渡す（下で別に置く）
  for (const g of gets) if (!known.has(g)) throw new InputError(`審査員の設定の gets に、知らない「${g}」がある`);
  if ((gets.has('page') || gets.has('sources')) && !handout) throw new InputError('--handout が要る（page や sources を渡す審査員がいる）');
  if (gets.has('target') && !target) throw new InputError('--target が要る（対象の読み手を渡す審査員がいる。outline の target を、職種と状況の 2〜3 行に言い直して target.txt に置く）');
  if (target && !existsSync(target)) throw new InputError(`target を読めない: ${target}`);
  if (handout) checkHandout(pack, handout);
  const typesDir = types ? resolve(types) : DEFAULT_TYPES;
  if (gets.has('types') && !existsSync(typesDir)) throw new InputError(`型のフォルダが無い: ${typesDir}`);
  const prior = prev ? readJson(prev, '前の巡の判定') : null;
  let st = { active: false, changed: new Set(), shellChanged: false, cur: null };
  if (prior) {
    // 上限の 3 巡を終えて ready でなければ、巡を足さない（オーナーの判断へ）
    if ((Number.isInteger(prior.round) ? prior.round : 1) >= POLICY.max_rounds && prior.verdict !== 'ready') throw new InputError(`上限の ${POLICY.max_rounds} 巡を終えて ready でない。巡を足さず、確定した所見の一覧とともにオーナーの判断へ渡す`);
    st = stagedState(pack, prior);
    const pagePath = join(pack, 'page-text.txt');
    const recs = loadFindingDispositions(dispositions ?? join(dirname(resolve(prev)), 'finding-dispositions.json'));
    const open = batchProblems(prior, st, existsSync(pagePath) ? readFileSync(pagePath, 'utf8') : null, recs);
    if (open.length) throw new InputError(`前の巡で確定した所見 ${open.length} 件が、直されても記録されてもいない（バッチの決まり: 次の巡の前に、確定した所見をすべて直すか、finding-dispositions.json に理由つきで記録する。1 件ずつ直して巡を回さない）: ${open.join(' ／ ')}`);
  }
  const commonTemplate = readFileSync(join(cfgDir, 'judge-prompts', '_common.md'), 'utf8');
  const outAbs = resolve(out);
  noStaleAnswers(outAbs);

  // 先に全部の頼む文を組む（埋められないものがあれば、何も書かずに止まる）
  const plan = [];
  for (const role of roles) {
    const j = cfg.judges[role];
    const template = readFileSync(join(cfgDir, j.prompt), 'utf8');
    const k = key.roles?.[role];
    if (!k) throw new InputError(`echo-key.json に ${role} の鍵が無い`);
    for (let n = 1; n <= j.runs; n++) {
      const id = `${role}-${n}`;
      const folder = join(outAbs, id), answer = join(outAbs, 'answers', `${id}.json`);
      const via = j.gets.includes('page') ? '画像かページ' : '画像';
      const vars = {
        persona: j.persona, folder, answer_path: answer, role,
        detail_instruction: detailInstruction(ident, k.detail_index, via),
        build_note: [isStr(note) ? note.trim() : '', jev.block].filter(Boolean).join('\n\n'), prior_findings: [priorBlock(role, prior, k.detail), changedBlock(st)].filter(Boolean).join('\n\n'), slice_note,
      };
      vars.common = fill(commonTemplate, vars, 'judge-prompts/_common.md');
      plan.push({ id, role, slot: n, j, folder, answer, prompt: fill(template, vars, j.prompt) });
    }
  }
  mkdirSync(join(outAbs, 'answers'), { recursive: true });
  const jobs = [];
  for (const p of plan) {
    rmSync(p.folder, { recursive: true, force: true });
    mkdirSync(p.folder, { recursive: true });
    for (const g of p.j.gets) {
      if (g === 'images') copyDir(join(pack, 'images'), join(p.folder, 'images'));
      else if (g === 'page') { mkdirSync(join(p.folder, 'page')); copyFileSync(join(handout, 'page', 'index.html'), join(p.folder, 'page', 'index.html')); }
      else if (g === 'sources') { mkdirSync(join(p.folder, 'sources')); if (existsSync(join(handout, 'sources'))) cpSync(join(handout, 'sources'), join(p.folder, 'sources'), { recursive: true }); }
      else if (g === 'types') copyDir(typesDir, join(p.folder, 'types'));
      else if (g === 'target') copyFileSync(target, join(p.folder, 'target.txt'));
      else if (g === 'rubric') writeFileSync(join(p.folder, 'rubric.md'), rubricFor(p.role));
      else if (g === 'criteria') copyFileSync(CRITERIA_PATH, join(p.folder, 'criteria.md'));
    }
    copyNonce(pack, p.folder, p.role);
    copyFileSync(SCHEMA_PATH, join(p.folder, 'schema.json'));
    writeFileSync(join(p.folder, 'prompt.md'), p.prompt);
    writeFileSync(join(p.folder, 'answer-path.txt'), `${p.answer}\n`);      // 返事を書く場所は、この 1 つだけ（prompt.md にも同じ絶対パスがある）
    jobs.push(jobOf({ id: p.id, role: p.role, model: p.j.model, folder: p.folder, answer: p.answer }));
  }
  writeFileSync(join(outAbs, 'jobs.json'), JSON.stringify(jobs, null, 2) + '\n');
  // 名簿：この巡で返事が要る役 × 回数。ここで決める。decide は名簿にある返事だけを数え、無い返事を役と回で報告する（黙って少ない採点で集計しない）。
  const expected = plan.map((p) => ({ id: p.id, role: p.role, slot: p.slot, file: basename(p.answer), prompt_sha256: jobs.find((j) => j.id === p.id).prompt_sha256 }));
  writeFileSync(join(outAbs, 'roster.json'), JSON.stringify({ schema: 1, expected }, null, 2) + '\n');
  return { jobs, out: outAbs, jev };
}

export function candidatesRun({ judging, pack, out, handout = null, repo = null, judges = null, prev = null, dispositions = [] }) {
  const { key } = checkPack(pack, { images: false });
  if (!key.roles?.vf?.nonce) throw new InputError('echo-key.json に vf の確認コードが無い（render し直す）');
  const { cfg, dir: cfgDir } = loadJudges(judges ?? JUDGES_PATH);
  checkModels(cfg, ['vf']);
  const e = evaluateRun({ dir: judging, pack, repo, prev, dispositions });
  const cands = e.candidates;
  const outAbs = resolve(out);
  noStaleAnswers(outAbs);
  mkdirSync(outAbs, { recursive: true });
  const folder = join(outAbs, 'vf-1');
  rmSync(folder, { recursive: true, force: true });
  mkdirSync(folder, { recursive: true });
  writeFileSync(join(outAbs, 'candidates-key.json'), JSON.stringify(Object.fromEntries(cands.map((c) => [c.id, findingKey(c.f)])), null, 2) + '\n');
  const list = cands.map((c) => ({ id: c.id, kind: c.f.kind, quote: c.f.quote, section: c.f.section, source: c.f.source, source_quote: c.f.source_quote, note: c.f.note, reported_by: c.reported_by.length }));
  writeFileSync(join(folder, 'candidates.json'), JSON.stringify({ candidates: list }, null, 2) + '\n');
  if (!cands.length) { writeFileSync(join(outAbs, 'jobs.json'), '[]\n'); return { count: 0, jobs: [], notes: e.notes }; }

  const j = cfg.judges.vf;
  const gets = j.gets ?? [];
  if ((gets.includes('page') || gets.includes('sources')) && !handout) throw new InputError('--handout が要る（確かめ役に page と sources を渡す）');
  if (handout) checkHandout(pack, handout);
  const answer = join(outAbs, 'answers', 'vf-1.json');
  const vars = { persona: j.persona, folder, answer_path: answer, role: 'vf', detail_instruction: '（確かめ役は見出しを写さない。確認コードだけ）', build_note: '', prior_findings: '', slice_note: '' };
  vars.common = fill(readFileSync(join(cfgDir, 'judge-prompts', '_common.md'), 'utf8'), vars, 'judge-prompts/_common.md');
  const prompt = fill(readFileSync(join(cfgDir, j.prompt), 'utf8'), vars, j.prompt);
  for (const g of gets) {
    if (g === 'page') { mkdirSync(join(folder, 'page')); copyFileSync(join(handout, 'page', 'index.html'), join(folder, 'page', 'index.html')); }
    else if (g === 'sources') { mkdirSync(join(folder, 'sources')); if (existsSync(join(handout, 'sources'))) cpSync(join(handout, 'sources'), join(folder, 'sources'), { recursive: true }); }
    else if (g === 'criteria') copyFileSync(CRITERIA_PATH, join(folder, 'criteria.md'));
    else if (g !== 'candidates' && g !== 'nonce') throw new InputError(`確かめ役の gets に、渡せない「${g}」がある`);
  }
  // 候補の文に付いた印の引き先は、審査員向けの上限で切らずに渡す（確かめ役はフォルダの外を読めず、切れた先を確かめられない）。
  if (repo && gets.includes('sources') && gets.includes('page')) {
    const html = readFileSync(join(handout, 'page', 'index.html'), 'utf8');
    const map = readJson(join(pack, 'proof-map.json'), '印の一覧（proof-map.json）').proofs ?? {};
    const ids = new Set(cands.flatMap((c) => [...(c.f.quote ? elementProofIds(html, c.f.quote) : []), c.f.source].filter(Boolean)));
    for (const id of ids) {
      if (!map[id]) continue;
      try {
        const text = readSource(map[id], repo, { cap: POLICY.verify_source_cap_bytes }).text;
        for (let k = 2; existsSync(join(folder, 'sources', partName(id, k))); k++) rmSync(join(folder, 'sources', partName(id, k)));      // 分けた写しは、切らない 1 つに置き換える
        writeFileSync(join(folder, 'sources', `${id}.txt`), text);
      } catch { /* 読めない引き先は、handout の写し（読めない旨の文）のまま */ }
    }
  }
  copyNonce(pack, folder, 'vf');
  writeFileSync(join(folder, 'prompt.md'), prompt);
  mkdirSync(join(outAbs, 'answers'), { recursive: true });
  const jobs = [jobOf({ id: 'vf-1', role: 'vf', model: j.model, folder, answer })];
  writeFileSync(join(outAbs, 'jobs.json'), JSON.stringify(jobs, null, 2) + '\n');
  return { count: cands.length, jobs, notes: e.notes };
}

// gate_lib.mjs — outline の事実から決まる判定（ブラウザを使わない）。
//   factState          事実の値の状態。--repo を渡すと、repo の場所を指す値は実在するパスでなければ 'unresolved'
//   draftState         開いている決める事実が型の線を超えたら draft（費用・運営者・行き先のどれか、または合計 N 件以上）
//   omitNeedsProblems  節を省いてよい条件（lp の data 節：data と third-party-data が、どちらも「対象外：理由」のときだけ）
//   proofScopeProblems 証拠ごとの範囲：測定（who・n・when・how）か決定（who・when・where）がそろっているか
//   shipState          出荷の状態（ship: ready／blocked (…)。止めないが確かめていないこと（Jev 未実行）は notes と行の末尾）。repo 自身の必須 check の受け取り証が passed でなければ blocked。build_status の final は出荷できる意味ではない
//   askFirst           オーナーへの質問の並び（third-party-data を先頭に）
//   regulatedDecision  規制のある分野の決定（outline の regulated）。閉じた一覧は assets/regulated-fields.json だけが持つ
//   measurementDecision 計測タグのホストの宣言（outline の measurement）。ホストの書き方の規則は own-design-author の measurement_hosts.mjs の 1 つ
// 線の値は型ファイルの `<!-- outline_check: … -->` が持つ（references/types/lp.md）。ここに値を書かない。
import { existsSync, realpathSync, readFileSync } from 'node:fs';
import { resolve, sep, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import { hostProblem } from '../../own-design-author/scripts/measurement_hosts.mjs';
const MARK_OPEN = /^提案[：:]\s*(.*)$/s;
const MARK_NA = /^対象外[：:]\s*(.*)$/s;
const PLACEHOLDER = /^<.*>$/;

// 'missing'（書いていない・空・<…> のまま）／'open'（提案：…）／'na'（対象外：理由。理由が空なら missing 扱い）／'grounded'／
// 'unresolved'（根拠として書いたが、指す先が無い。repoDir を渡したときだけ）
//
// 根拠の読み方は own-infoarch-author の direction.py `proof_kind` と同じ 1 つ：positioning の id／`repo:` を付けた repo のパス／
// URL（https だけ。取りに行かない）／それ以外は repo のパス（散文も「パスとして実在しない」で落ちる）。
const ID = /^[a-z]{2,4}-(?:(?!0000)[0-9]{4}|[1-9][0-9]{4,})$/;
const SCHEME = /^[A-Za-z][A-Za-z0-9+.-]+:/;
export const PROOF_ID_RE = ID; // judging_kit の引き先の種類の判定も、この 1 つの規則を使う
// 1 つの data-proof は、空白で区切って複数の引き先（ref）を持てる。ref の数え方はここの 1 つ（outline_check と judging_kit の handout が同じ）。
export const proofRefs = (value) => String(value ?? '').split(/\s+/).filter(Boolean);
const PATH_MARK = 'repo:';

function urlProblem(t) {
  if (/[\s\u0000-\u001f\u007f]/.test(t)) return '空白か制御文字が入っている';
  if (t.includes('\\')) return 'バックスラッシュが入っている';
  const scheme = SCHEME.exec(t);
  if (!scheme || scheme[0].slice(0, -1).toLowerCase() !== 'https') return `スキームが https でない（${t.slice(0, 20)}）`;
  if (!t.slice('https:'.length).startsWith('//')) return 'https:// で始まっていない';
  try { const u = new URL(t); if (!u.hostname) return 'ホストが無い'; if (u.username || u.password) return '資格情報が入っている'; } catch { return 'URL として読めない'; }
  return null;
}

// repo の中のパスか。無ければ理由、あれば null。
function repoPathProblem(repoDir, raw) {
  const rel = raw.trim();
  if (!rel) return 'パスが空';
  if (rel.startsWith('/') || rel.startsWith('~') || /^[A-Za-z]:[\\/]/.test(rel) || rel.includes('\\')) return `repo の外を指す書き方（絶対パス・~・\\）: ${rel}`;
  if (rel.split('/').includes('..')) return `repo の外へ出る .. を含む: ${rel}`;
  const root = resolve(repoDir), target = resolve(root, rel);
  if (!existsSync(target)) return `repo に無い: ${rel}`;
  const real = realpathSync(target), realRoot = realpathSync(root);
  if (real !== realRoot && !real.startsWith(realRoot + sep)) return `symlink が repo の外を指している: ${rel}`;
  return null;
}

// -> { state, why }。why は 'unresolved' のときの理由（報告に出す）。
export function factCheck(raw, opts = {}) {
  if (raw === undefined || raw === null) return { state: 'missing' };
  const v = String(raw).trim();
  if (v === '' || PLACEHOLDER.test(v)) return { state: 'missing' };
  if (MARK_OPEN.test(v)) return { state: 'open' };
  const na = MARK_NA.exec(v);
  if (na) return { state: na[1].trim() === '' ? 'missing' : 'na' };
  const repoDir = opts?.repoDir;
  if (!repoDir || ID.test(v)) return { state: 'grounded' };
  if (!v.startsWith(PATH_MARK) && (v.startsWith('//') || SCHEME.test(v))) {
    const why = urlProblem(v);
    return why ? { state: 'unresolved', why: `URL として使えない: ${why}（証拠に書ける URL は https:// だけ。repo のパスは repo: を付けて書く）` } : { state: 'grounded' };
  }
  const why = repoPathProblem(repoDir, v.startsWith(PATH_MARK) ? v.slice(PATH_MARK.length) : v);
  return why ? { state: 'unresolved', why } : { state: 'grounded' };
}

export const factState = (raw, opts) => factCheck(raw, opts).state;

export function draftState(spec, facts) {
  const core = spec?.draftOpen ?? [], total = spec?.draftTotal ?? null;
  const reasons = [];
  if (core.length === 0 && total === null) return { draft: false, reasons, open_ids: [] };
  // 誰も書いていない事実も、決まっていないものとして数える
  const ids = [...new Set([...Object.keys(facts ?? {}), ...core])];
  const undecided = ids.filter((id) => { const s = factState(facts?.[id]); return s === 'open' || s === 'missing'; });
  const coreOpen = core.filter((id) => undecided.includes(id));
  if (coreOpen.length) reasons.push(`決まっていない費用・運営者・行き先: ${coreOpen.join(', ')}`);
  if (total !== null && undecided.length >= total) reasons.push(`決まっていない事実が ${undecided.length} 件（${total} 件以上で draft）: ${undecided.join(', ')}`);
  return { draft: reasons.length > 0, reasons, open_ids: undecided };
}

// omitNeeds: { 節の id: [事実の id, …] }。節が（省かれて）ページに無いとき、その事実がすべて「対象外：理由」でなければ問題。
export function omitNeedsProblems(omitNeeds, expectedIds, facts) {
  const problems = [];
  for (const [section, needs] of Object.entries(omitNeeds ?? {})) {
    if (expectedIds.includes(section)) continue;
    const bad = needs.filter((id) => factState(facts?.[id]) !== 'na');
    if (bad.length) problems.push(`${section} 節を省けるのは、${needs.join(' と ')} がどちらも「対象外：理由」のときだけ（今は ${bad.map((id) => `${id}=${factState(facts?.[id])}`).join('・')}）。他人の個人情報を扱うなら節を置き、誰に何を知らせ、本人がどう同意するかを書く（決まっていなければ「提案：」の質問にして先頭に置く）`);
  }
  return problems;
}

// scopes: [{ref, kind?, who, …}]。証拠（message.proofs）ごとに、その種類（kind）が求める項目がすべて入っているか。
// fields は { measurement: [who, n, when, how], decision: [who, when, where] }（型の proof_scope=・proof_scope_decision=）。
// kind が無ければ measurement。配列を渡すと measurement だけ（決定は書けない型）。
// 測定＝調べたこと（母集団・件数・時期・方法）。決定＝決めた・定義したこと（誰が・いつ・どこに記録したか）。決定に who/n/when/how は答えられない。
export function proofScopeProblems(fields, proofs, scopes) {
  const byKind = Array.isArray(fields) ? { measurement: fields } : (fields ?? {});
  if (!Object.values(byKind).some((f) => f && f.length)) return [];
  const problems = [];
  for (const ref of proofs) {
    const s = (scopes ?? []).find((x) => x.ref === ref);
    if (!s) { problems.push(`${ref}: proof_scope が無い（測定なら ${(byKind.measurement ?? []).join('・')}、決定・定義なら kind: decision と ${(byKind.decision ?? []).join('・')} を書く）`); continue; }
    const kind = (s.kind ?? '').toString().trim() || 'measurement';
    const need = byKind[kind];
    if (!need || need.length === 0) { problems.push(`${ref}: kind「${kind}」はこの型に無い（${Object.keys(byKind).filter((k) => byKind[k]?.length).join('・')}）`); continue; }
    const bad = need.filter((f) => { const v = s[f]; return v === undefined || v === null || String(v).trim() === '' || PLACEHOLDER.test(String(v).trim()); });
    if (bad.length) problems.push(`${ref}: ${bad.join('・')} が無い（kind: ${kind}）`);
  }
  return problems;
}

// 出荷の状態。blockers は outline_check の blockers、verdict は総合の見出し。build_status（final／draft）とは別：
// final は「決まっていない事実が線を超えない」だけで、出荷できる意味ではない。
export function shipState(blockers, verdict, notes = [], repoChecks = null) {
  const b = blockers ?? {};
  const items = [];
  const add = (n, label) => { if (n > 0) items.push(`${label} ${n}`); };
  add(b.core, 'unapproved core'); add(b.proposal, 'proposals'); add(b.sample, 'samples');
  add(b.dead_action, 'dead actions'); add(b.ungrounded_promise, 'ungrounded promises'); add(b.open_facts, 'open facts');
  // repo 自身の必須 check の受け取り証（required_runs.mjs の repoChecksGate）。passed 以外は出荷を止める。状態の名前（missing・stale・failed・unmeasured・unchecked）をそのまま出す。
  if (repoChecks?.blocks) items.push(`repo checks ${repoChecks.state}`);
  if (verdict && verdict !== 'pass') items.push(`verdict ${verdict}`);
  // notes：止めはしないが確かめていないこと（Jev 未実行など）。ship の行にも名前で出す（黙って ready にしない）。
  const tail = notes.length ? ` — ${notes.join('、')}` : '';
  return { state: items.length ? 'blocked' : 'ready', line: (items.length ? `ship: blocked (${items.join(', ')})` : 'ship: ready') + tail, items, notes };
}

export function askFirst(ids, first) {
  const head = ids.filter((id) => (first ?? []).includes(id));
  return [...head, ...ids.filter((id) => !head.includes(id))];
}

// 総合の見出し：draft ＞ 未測定 ＞ 合格／不合格。審査は、未測定・不合格の間は立てない（blocked）。draft は診断だけ（合否は付けない）。
export function verdictOf({ ok, draft, gateStatus, failedChecks }) {
  const onlyGate = failedChecks.length > 0 && failedChecks.every((k) => k === 'required-runs') && gateStatus === 'unmeasured';
  const verdict = draft ? 'draft' : onlyGate ? 'unmeasured' : ok ? 'pass' : 'fail';
  const judging = !ok ? 'blocked' : draft ? 'diagnosis-only' : 'allowed';
  return { verdict, judging, unmeasuredOnly: onlyGate };
}

// ------------------------------------------------------------------ 規制のある分野（playbooks/persuade.md の 1・8）

export const REGULATED_FIELDS_PATH = resolve(dirname(fileURLToPath(import.meta.url)), '..', 'assets', 'regulated-fields.json');

// 閉じた一覧の id（assets/regulated-fields.json）。ここに id を書き写さない。
export function regulatedFieldIds(path = REGULATED_FIELDS_PATH) {
  const j = JSON.parse(readFileSync(path, 'utf8'));
  return { ids: j.fields.map((f) => f.id), none: j.none };
}

// raw: outline の regulated（{field: id か [id, …] か none, why: 1 行}）。required: 型が regulated=required か。
// -> { required, state（regulated／none／missing／invalid）, fields, why, audit_required, problems }
// 迷ったら規制あり：書いていない・壊れている決定でも、外部の監査（external-audit）は要る側に倒す。
export function regulatedDecision(raw, required, list = regulatedFieldIds()) {
  const out = (state, fields, why, problems) => ({ required, state, fields, why, audit_required: state !== 'none' && (required || raw !== null), problems });
  if (raw === null || raw === undefined) return out('missing', [], null, required ? ['outline に regulated が無い（規制のある分野の id か none と、理由 1 行を regulated: {field: …, why: …} で書く。persuade-rules.md の 1）'] : []);
  if (typeof raw !== 'object' || Array.isArray(raw)) return out('invalid', [], null, ['regulated は {field: …, why: …} で書く']);
  const problems = [];
  const why = typeof raw.why === 'string' ? raw.why.trim() : '';
  const rawField = raw.field;
  const fields = (Array.isArray(rawField) ? rawField : rawField === null || rawField === undefined ? [] : [rawField]).map((x) => String(x).trim()).filter(Boolean);
  if (!fields.length || fields.some((f) => PLACEHOLDER.test(f))) problems.push(`regulated.field が無い（${list.ids.join('・')} か ${list.none}）`);
  const unknown = fields.filter((f) => f !== list.none && !list.ids.includes(f) && !PLACEHOLDER.test(f));
  if (unknown.length) problems.push(`regulated.field の ${unknown.join(', ')} は閉じた一覧に無い（${list.ids.join('・')} か ${list.none}。assets/regulated-fields.json）`);
  if (fields.includes(list.none) && fields.length > 1) problems.push(`regulated.field の ${list.none} は、ほかの id と並べない`);
  if (!why || PLACEHOLDER.test(why)) problems.push('regulated.why が無い（当たる理由か、どれにも当たらない理由を 1 行）');
  for (const k of Object.keys(raw)) if (k !== 'field' && k !== 'why') problems.push(`regulated の知らないキー: ${k}`);
  if (problems.length) return out('invalid', fields, why || null, problems);
  return fields[0] === list.none ? out('none', [], why, []) : out('regulated', fields, why, []);
}

// 計測ホストの種類（script＝タグを読む／connect＝送り先（fetch・beacon）／img＝画像ピクセル）。CSP のどの directive を見るかを決める（deploy_lib の KIND_CHAINS）。
export const MEASUREMENT_HOST_KINDS = ['script', 'connect', 'img'];

// outline の measurement.host_kinds（ホスト → 種類。1 つは文字列、複数は配列）を正規化する。-> { kinds: {host: [kind…]}, problems }。
// 書くのは任意。書くホストは hosts の中にあり、種類は MEASUREMENT_HOST_KINDS のどれかで、1 つのホストに同じ種類を 2 度書かない。label は問題の頭に付ける名前。
export function normalizeHostKinds(raw, hosts, label = 'measurement.host_kinds') {
  const problems = [], kinds = {};
  if (raw === undefined || raw === null) return { kinds, problems };
  if (typeof raw !== 'object' || Array.isArray(raw)) return { kinds, problems: [`${label} は {ホスト: script|connect|img} の形で書く（ホストごとに 1 つ、複数なら [connect, img]）`] };
  for (const [host, v] of Object.entries(raw)) {
    const list = Array.isArray(v) ? v : [v];
    if (!hosts.includes(host)) problems.push(`${label} の「${host.slice(0, 60)}」が hosts に無い（宣言したホストにだけ種類を付ける）`);
    if (!list.length || !list.every((k) => typeof k === 'string')) { problems.push(`${label} の「${host.slice(0, 60)}」の種類が文字列（か文字列の配列）でない。${MEASUREMENT_HOST_KINDS.join('・')} のどれか`); continue; }
    const bad = list.filter((k) => !MEASUREMENT_HOST_KINDS.includes(k));
    if (bad.length) problems.push(`${label} の「${host.slice(0, 60)}」の種類「${bad.join(', ').slice(0, 60)}」が知らない種類。${MEASUREMENT_HOST_KINDS.join('・')} のどれか`);
    const dup = list.filter((k, i) => list.indexOf(k) !== i);
    if (dup.length) problems.push(`${label} の「${host.slice(0, 60)}」の種類が重複: ${[...new Set(dup)].join(', ')}`);
    if (!bad.length && !dup.length && hosts.includes(host)) kinds[host] = [...list];
  }
  return { kinds, problems };
}

// 計測タグのホストの宣言（outline の measurement: {hosts, reason, consent, host_kinds?}）。-> { state: 'none'|'declared'|'invalid', hosts, hostKinds, reason, consent, problems }
// 'invalid' は何も宣言していないのと同じに扱う（network は、その宣言のホストへのリクエストも未宣言として落とす）。
// consent は「同意・告知を書いた場所」で、根拠の読み方は事実と同じ 1 つ（factCheck：positioning の id・repo のパス・https の URL）。「提案：…」「対象外：…」は場所にならない。
const MEASUREMENT_KEYS = ['hosts', 'reason', 'consent', 'host_kinds'];
export function measurementDecision(raw, opts = {}) {
  const out = (state, hosts, reason, consent, problems, hostKinds = {}) => ({ state, hosts, hostKinds, reason, consent, problems });
  if (raw === null || raw === undefined) return out('none', [], null, null, []);
  if (typeof raw !== 'object' || Array.isArray(raw)) return out('invalid', [], null, null, ['measurement は {hosts: […], reason: …, consent: …} で書く']);
  const problems = [];
  const text = (v) => (typeof v === 'string' ? v.trim() : '');
  const reason = text(raw.reason), consent = text(raw.consent);
  const rawHosts = raw.hosts;
  const hosts = Array.isArray(rawHosts) ? rawHosts : [];
  if (!Array.isArray(rawHosts) || hosts.length === 0) problems.push('measurement.hosts が無い（呼ぶホストを [tags.example.com] のように 1 つずつ書く）');
  for (const h of hosts) { const why = hostProblem(h); if (why) problems.push(`measurement.hosts の「${String(h).slice(0, 60)}」: ${why}`); }
  const dup = hosts.filter((h, i) => typeof h === 'string' && hosts.indexOf(h) !== i);
  if (dup.length) problems.push(`measurement.hosts が重複: ${[...new Set(dup)].join(', ')}`);
  if (!reason || PLACEHOLDER.test(reason)) problems.push('measurement.reason が無い（なぜ計測するか・誰が決めたかを 1 行）');
  const c = factCheck(consent, { repoDir: opts.repoDir });
  if (c.state === 'missing') problems.push('measurement.consent が無い（同意・告知を書いた場所：公開済みのポリシーの記事・repo のパス・https の URL）');
  else if (c.state === 'open' || c.state === 'na') problems.push('measurement.consent が場所になっていない（「提案：」「対象外：」は不可。同意・告知を書いた場所を決めてから宣言する）');
  else if (c.state === 'unresolved') problems.push(`measurement.consent の場所が実在しない: ${c.why}`);
  const hk = normalizeHostKinds(raw.host_kinds, hosts.filter((h) => typeof h === 'string'));
  problems.push(...hk.problems);
  for (const k of Object.keys(raw)) if (!MEASUREMENT_KEYS.includes(k)) problems.push(`measurement の知らないキー: ${k}`);
  if (problems.length) return out('invalid', hosts.filter((h) => typeof h === 'string'), reason || null, consent || null, problems);
  return out('declared', hosts, reason, consent, [], hk.kinds);
}

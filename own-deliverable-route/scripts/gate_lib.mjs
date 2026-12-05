// gate_lib.mjs — outline の事実から決まる判定（ブラウザを使わない）。
//   draftState         開いている決める事実が型の線を超えたら draft（費用・運営者・行き先のどれか、または合計 N 件以上）
//   omitNeedsProblems  節を省いてよい条件（lp の data 節：data と third-party-data が、どちらも「対象外：理由」のときだけ）
//   proofScopeProblems 証拠ごとの who・n・when・how（母集団と条件）が outline にそろっているか
//   askFirst           オーナーへの質問の並び（third-party-data を先頭に）
// 線の値は型ファイルの `<!-- outline_check: … -->` が持つ（references/types/lp.md）。ここに値を書かない。
const MARK_OPEN = /^提案[：:]\s*(.*)$/s;
const MARK_NA = /^対象外[：:]\s*(.*)$/s;
const PLACEHOLDER = /^<.*>$/;

// 'missing'（書いていない・空・<…> のまま）／'open'（提案：…）／'na'（対象外：理由。理由が空なら missing 扱い）／'grounded'
export function factState(raw) {
  if (raw === undefined || raw === null) return 'missing';
  const v = String(raw).trim();
  if (v === '' || PLACEHOLDER.test(v)) return 'missing';
  if (MARK_OPEN.test(v)) return 'open';
  const na = MARK_NA.exec(v);
  if (na) return na[1].trim() === '' ? 'missing' : 'na';
  return 'grounded';
}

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

// scopes: [{ref, who, n, when, how}]。証拠（message.proofs）ごとに、型が求める項目がすべて入っているか。
export function proofScopeProblems(fields, proofs, scopes) {
  if (!fields || fields.length === 0) return [];
  const problems = [];
  for (const ref of proofs) {
    const s = (scopes ?? []).find((x) => x.ref === ref);
    if (!s) { problems.push(`${ref}: proof_scope が無い（${fields.join('・')} を書く）`); continue; }
    const bad = fields.filter((f) => { const v = s[f]; return v === undefined || v === null || String(v).trim() === '' || PLACEHOLDER.test(String(v).trim()); });
    if (bad.length) problems.push(`${ref}: ${bad.join('・')} が無い`);
  }
  return problems;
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

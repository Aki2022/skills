// judging_lib.mjs — 審査の判定の部分（ブラウザを使わない）。使い方は judging_kit.mjs と references/judging.md・judging-kit.md。
//   decideRun        審査員の返事（1 ファイル＝1 回の採点）から、所見を数えて判定する。点は参考値として並べるだけで、合否には使わない。
//   calibrateRefs    オーナーが可否を言った基準ページを同じ審査員に採点させた結果が、オーナーの言葉と合うかを見る。
//   makeHandout / verifyHandout / lookupSource   証拠の印の引き先を伏せた HTML を渡し、引き先を読ませる。
// 値（役・所見の種類・線・禁止の置き場）は assets/judging-policy.json が持つ。ここに数や名前を書かない。
import { readFileSync, writeFileSync, existsSync, readdirSync, realpathSync, statSync, mkdirSync } from 'node:fs';
import { createHash, randomInt } from 'node:crypto';
import { join, resolve, dirname, basename, relative, sep, posix } from 'node:path';
import { fileURLToPath } from 'node:url';
import { InputError } from './outline_lib.mjs';
import { PROOF_ID_RE } from './gate_lib.mjs';
import { layerRel } from '../../own-design-author/scripts/layer_paths.mjs';

const HERE = dirname(fileURLToPath(import.meta.url));
const ASSETS = join(HERE, '..', 'assets');
export const RUBRIC_PATH = join(HERE, '..', 'references', 'rubric.md');
export const POLICY_PATH = join(ASSETS, 'judging-policy.json');
export const POLICY = JSON.parse(readFileSync(POLICY_PATH, 'utf8'));
export const ROLE_IDS = Object.keys(POLICY.roles);

export const readJson = (p, what) => { try { return JSON.parse(readFileSync(p, 'utf8')); } catch (e) { throw new InputError(`${what}を読めない: ${basename(p)}（${e.code ?? 'JSON ではない'}）`); } };
export const sha256 = (buf) => createHash('sha256').update(buf).digest('hex');
// 採点の物差しの版。rubric.md か policy が変わったら変わる（基準ページの照合の後に物差しを変えていないかを見る）。
export const rubricSha = () => sha256(Buffer.concat([readFileSync(RUBRIC_PATH), readFileSync(POLICY_PATH)])).slice(0, 12);

export const norm = (s) => String(s ?? '').normalize('NFKC').toLowerCase().replace(/[\s\p{P}\p{S}]+/gu, '');
const normNonce = (s) => String(s ?? '').toUpperCase().replace(/[^A-Z0-9]/g, '');
const isStr = (v) => typeof v === 'string' && v.trim() !== '';

// 文字 2 つ組の Dice 係数。画像から読んだ見出しの小さな読み違いを許し、別の文は通さない。
export function dice(a, b) {
  const x = norm(a), y = norm(b);
  if (x === y) return x === '' ? 0 : 1;
  if (x.length < 2 || y.length < 2) return 0;
  const grams = (s) => { const m = new Map(); for (let i = 0; i < s.length - 1; i++) { const g = s.slice(i, i + 2); m.set(g, (m.get(g) ?? 0) + 1); } return m; };
  const gx = grams(x), gy = grams(y);
  let hit = 0;
  for (const [g, n] of gx) hit += Math.min(n, gy.get(g) ?? 0);
  return (2 * hit) / (x.length - 1 + y.length - 1);
}

const median = (xs) => { const a = [...xs].sort((p, q) => p - q); const m = a.length >> 1; return a.length % 2 ? a[m] : (a[m - 1] + a[m]) / 2; };

// ------------------------------------------------------------------ the repo: what a judge may read

const offLimitRels = () => POLICY.off_limits.map((o) => layerRel(o.entry, ...(o.sub ?? [])));

// 引き先のパスを repo の中の実在するファイルとして読んでよいか。読んでよければ null、だめなら理由。
function repoPathProblem(repo, raw) {
  const rel = String(raw ?? '').trim();
  if (!rel) return 'パスが空';
  if (rel.startsWith('/') || rel.startsWith('~') || /^[A-Za-z]:[\\/]/.test(rel) || rel.includes('\\')) return '絶対パス・~・\\ は読まない（repo の外を指す書き方）';
  if (rel.split('/').includes('..')) return '.. を含む（repo の外へ出る）';
  const root = resolve(repo), target = resolve(root, rel);
  if (!existsSync(target)) return 'repo に無い';
  const realRoot = realpathSync(root), real = realpathSync(target);
  if (real !== realRoot && !real.startsWith(realRoot + sep)) return 'symlink が repo の外を指している';
  if (!statSync(real).isFile()) return 'ファイルではない';
  const here = posix.normalize(rel.replace(/^\.\//, ''));
  const there = relative(realRoot, real).split(sep).join('/');
  for (const off of offLimitRels()) {
    for (const p of [here, there]) if (p === off || p.startsWith(off + '/')) return `審査員に見せない場所（${off}/）`;
  }
  return null;
}

export function proofKind(source) {
  const s = String(source ?? '').trim();
  if (/^https:\/\//i.test(s)) return 'https';
  if (s.startsWith('repo:')) return 'repo-path';
  if (PROOF_ID_RE.test(s)) return 'id';
  return 'repo-path';
}

function positioningEntry(repo, id) {
  const file = join(repo, ...layerRel('positioning_file').split('/'));
  if (!existsSync(file)) throw new InputError('positioning の記録が repo に無い');
  const lines = readFileSync(file, 'utf8').split('\n');
  const at = lines.findIndex((l) => new RegExp(`^\\s*(?:-\\s+)?id:\\s*${id.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\s*$`).test(l));
  if (at < 0) throw new InputError(`positioning に ${id} が無い`);
  const indent = (l) => l.length - l.trimStart().length;
  let start = at;
  if (!/^\s*-\s/.test(lines[at])) { while (start > 0 && !(/^\s*-\s/.test(lines[start]) && indent(lines[start]) < indent(lines[at]))) start--; }
  const base = indent(lines[start]);
  let end = start + 1;
  while (end < lines.length && (lines[end].trim() === '' || indent(lines[end]) > base)) end++;
  return lines.slice(start, end).join('\n').trimEnd();
}

// 引き先の中身。読んでよくなければ InputError。-> { text, note, truncated }
export function readSource(entry, repo, { cap = null } = {}) {
  const kind = entry.kind ?? proofKind(entry.source);
  if (kind === 'https') return { text: `URL: ${entry.source}\n（not fetched: 取りに行かない。印が指す先の名前だけ）`, note: 'url', truncated: false };
  if (!repo) throw new InputError('--repo が要る（引き先は repo の中にある）');
  if (kind === 'id') return { text: positioningEntry(resolve(repo), entry.source), note: 'positioning', truncated: false };
  const rel = String(entry.source).replace(/^repo:/, '');
  const why = repoPathProblem(repo, rel);
  if (why) throw new InputError(`この引き先は読めない: ${why}`);
  let buf = readFileSync(resolve(repo, rel));
  const truncated = cap !== null && buf.length > cap;
  if (truncated) buf = buf.subarray(0, cap);
  return { text: buf.toString('utf8') + (truncated ? `\n…（${cap} バイトで切った）` : ''), note: 'file', truncated };
}

export function lookupSource(packDir, id, repo) {
  const map = readJson(join(packDir, 'proof-map.json'), '印の一覧（proof-map.json）').proofs ?? {};
  const entry = map[id];
  if (!entry) throw new InputError(`${id} は印の一覧に無い`);
  return readSource(entry, repo, { cap: POLICY.source_cap_bytes }).text;
}

// ------------------------------------------------------------------ the hand-out (HTML with source paths stripped)

export function makeHandout(pagePath, packDir, outDir, repo) {
  const bytes = readFileSync(pagePath);
  const ident = readJson(join(packDir, 'identity.json'), 'identity');
  if (sha256(bytes) !== ident.content_sha256) throw new InputError(`このページは identity.json のページと違う（sha256 が合わない）。描き直すか、正しいページを渡す`);
  let html = bytes.toString('utf8');
  const ids = new Map();
  let comments = 0;
  html = html.replace(/<!--[\s\S]*?-->/g, () => { comments++; return ''; });
  html = html.replace(/(\sdata-proof\s*=\s*)("([^"]*)"|'([^']*)')/g, (all, head, _q, dq, sq) => {
    const src = (dq ?? sq ?? '').trim();
    if (!src) return all;
    if (!ids.has(src)) ids.set(src, `p-${String(ids.size + 1).padStart(3, '0')}`);
    return `${head}"${ids.get(src)}"`;
  });
  const proofs = {};
  for (const [src, id] of ids) proofs[id] = { source: src.replace(/^repo:/, ''), kind: proofKind(src) };
  mkdirSync(join(outDir, 'page'), { recursive: true });
  writeFileSync(join(outDir, 'page', 'index.html'), html);
  const notes = [];
  if (repo) {
    mkdirSync(join(outDir, 'sources'), { recursive: true });
    for (const [id, entry] of Object.entries(proofs)) {
      let text;
      try { text = readSource(entry, repo, { cap: POLICY.source_cap_bytes }).text; } catch (e) { text = `この引き先は読めない（${String(e.message).replace(/^この引き先は読めない: /, '')}）。所見に「読めなかった」と書き、推測で言い過ぎと言わない`; notes.push(`${id}: 読めない`); }
      writeFileSync(join(outDir, 'sources', `${id}.txt`), text);
    }
  } else notes.push('--repo が無いので、引き先を読む sources/ を作っていない');
  writeFileSync(join(packDir, 'proof-map.json'), JSON.stringify({ proofs }, null, 2) + '\n');
  writeFileSync(join(packDir, 'handout.json'), JSON.stringify({ source_sha256: ident.content_sha256, handout_sha256: sha256(Buffer.from(html)), proofs: ids.size, comments_removed: comments }, null, 2) + '\n');
  return { proofs: ids.size, comments, notes };
}

export function verifyHandout(packDir, handoutPath) {
  const problems = [];
  const meta = readJson(join(packDir, 'handout.json'), 'handout.json');
  const ident = readJson(join(packDir, 'identity.json'), 'identity');
  const map = readJson(join(packDir, 'proof-map.json'), '印の一覧').proofs ?? {};
  const bytes = readFileSync(handoutPath);
  const text = bytes.toString('utf8');
  if (sha256(bytes) !== meta.handout_sha256) problems.push('sha256 が作ったときと違う（渡す前に編集されている、または別のファイル）');
  if (meta.source_sha256 !== ident.content_sha256) problems.push('この handout は identity.json のページから作ったものではない');
  for (const entry of Object.values(map)) {
    if (entry.kind === 'https') continue;
    if (text.includes(entry.source)) problems.push(`引き先 ${entry.source} が handout に残っている（伏せていない）`);
  }
  return problems;
}

// ------------------------------------------------------------------ the integrity echo

export function buildEchoKey(headings) {
  if (!headings.length) throw new InputError('見出し（h1〜h3）が 1 つも無いページは、描画から読む細部を作れない');
  const alphabet = POLICY.echo.nonce_alphabet;
  const start = randomInt(headings.length);
  const roles = {};
  ROLE_IDS.forEach((role, i) => {
    const idx = (start + i) % headings.length;
    let nonce = '';
    while (nonce.length < POLICY.echo.nonce_length) nonce += alphabet[randomInt(alphabet.length)];
    roles[role] = { nonce, detail_index: idx + 1, detail: headings[idx] };
  });
  return { roles };
}

function echoProblem(doc, role, key) {
  const k = key?.roles?.[role];
  if (!k) return 'この役の echo の鍵が無い';
  const e = doc.echo;
  if (!e || typeof e !== 'object' || !isStr(e.nonce)) return 'echo.nonce が無い（渡した画像 nonce/<役>.png の確認コードを写していない）';
  if (normNonce(e.nonce) !== normNonce(k.nonce)) return 'nonce が違う（この役に渡した画像の確認コードではない。別の役の物か、写し間違い）';
  if (dice(e.detail, k.detail) < POLICY.echo.detail_similarity_min) return `detail が違う（${k.detail_index} 番目の見出しを、渡した画像かページから読んでいない）`;
  return null;
}

// ------------------------------------------------------------------ scoring files

const ALLOWED_FIELDS = new Set(['role', 'echo', 'scores', 'sections', 'questions', 'findings']);

function scaleProblems(doc, role, ident) {
  const out = [];
  const spec = POLICY.roles[role];
  const [lo, hi] = POLICY.score_range;
  const findings = Array.isArray(doc.findings) ? doc.findings : [];
  if (spec.scored) {
    if (!Array.isArray(doc.scores)) return ['scores が無い'];
    const seen = new Set();
    for (const s of doc.scores) {
      const id = s?.item;
      if (!spec.items.includes(id)) { out.push(`知らない項目 ${id}`); continue; }
      if (seen.has(id)) { out.push(`項目 ${id} が 2 回ある`); continue; }
      seen.add(id);
      const v = s.score;
      if (!Number.isInteger(v) || v < lo || v > hi) { out.push(`${id}: 点が ${lo}〜${hi} の整数でない（${v}）`); continue; }
      if (POLICY.explain_score.needs_missing_for_4.includes(v) && !isStr(s.missing_for_4)) out.push(`${id}: 3 点なのに、4 に足りないもの（missing_for_4）が無い`);
      if (v <= POLICY.explain_score.needs_evidence_at_or_below && !isStr(s.evidence)) out.push(`${id}: ${v} 点なのに、根拠の場所（evidence）が無い`);
      if (POLICY.explain_score.needs_a_finding.includes(v) && findings.length === 0) out.push(`${id}: 0 点なのに、所見（findings）が 1 つも無い`);
    }
    for (const id of spec.items) if (!seen.has(id)) out.push(`項目 ${id} が無い`);
  } else {
    if (!Array.isArray(doc.sections)) return ['sections が無い'];
    const known = new Set(ident.sections ?? []);
    const seen = new Set();
    for (const s of doc.sections) {
      if (known.size && !known.has(s?.id)) { out.push(`知らない節 ${s?.id}`); continue; }
      if (!['clear', 'snag', 'lost'].includes(s?.verdict)) { out.push(`節 ${s?.id}: verdict が clear・snag・lost のどれでもない`); continue; }
      seen.add(s.id);
    }
    for (const id of known) if (!seen.has(id)) out.push(`節 ${id} が無い（ページの節をすべて覆う）`);
  }
  return out;
}

// ------------------------------------------------------------------ findings

// 1 つの所見の形と証拠の実在を見る。-> { ok, reason, f }。f.mechanical＝調整役が機械で確かめられたか。
function checkFinding(raw, role, ctx) {
  const reject = (reason) => ({ ok: false, reason });
  if (!raw || typeof raw !== 'object') return reject('所見がオブジェクトでない');
  const { kind } = raw;
  if (!POLICY.kinds.includes(kind)) return reject(`知らない kind「${kind}」`);
  if (!POLICY.roles[role].kinds.includes(kind)) return reject(`${role} は ${kind} を挙げられない（この役が渡された材料では証拠を示せない）`);
  if (!isStr(raw.note)) return reject('note（何がどうなのか）が無い');
  const quote = isStr(raw.quote) ? raw.quote.trim() : null, section = isStr(raw.section) ? raw.section.trim() : null, image = isStr(raw.image) ? raw.image.trim() : null;
  if (!quote && !section && !image) return reject('locator（quote・section・image のどれか）が無い');
  if (kind === 'overclaim' && !(quote && isStr(raw.source) && isStr(raw.source_quote))) return reject('overclaim には quote（ページの文）・source（引き先の id）・source_quote（引き先の元の言い方）が要る');
  if (kind === 'fabricated-sample' && !quote) return reject('fabricated-sample には quote が要る');
  if (kind === 'visual-breakage' && !image) return reject('visual-breakage には image（画像の名前）が要る');
  if (kind === 'unclear-section' && !(section || quote)) return reject('unclear-section には section か quote が要る');
  if (kind === 'dead-action' && !(quote || section)) return reject('dead-action には quote（ボタンの文）か section が要る');
  let quoteOk = false, sectionOk = false;
  if (quote) {
    if (norm(quote).length < 4) return reject('quote が短くて場所を示せない');
    if (ctx.pageText != null) { if (!norm(ctx.pageText).includes(norm(quote))) return reject('quote がページに無い（ページの文のそのままの引用でない）'); quoteOk = true; }
  }
  if (section) {
    if (ctx.sections.length && !ctx.sections.includes(section)) return reject(`節 ${section} がページに無い`);
    sectionOk = ctx.sections.length > 0;
  }
  if (image && ctx.images.length && !ctx.images.includes(image)) return reject(`画像 ${image} が無い`);
  let mechanical = false;
  if (POLICY.mechanical_kinds.includes(kind)) {
    if (kind === 'overclaim') {
      const entry = ctx.proofs[raw.source.trim()];
      if (!entry) return reject(`source ${raw.source} が印の一覧に無い`);
      if (quoteOk && ctx.repo) {
        try { mechanical = norm(readSource(entry, ctx.repo).text).includes(norm(raw.source_quote)); } catch { mechanical = false; }
      }
    } else mechanical = quoteOk || (!quote && sectionOk);
  }
  const sectionKey = kind === 'unclear-section' ? (section ?? null) : null;
  return { ok: true, f: { kind, quote, section, image, source: raw.source?.trim() ?? null, source_quote: raw.source_quote?.trim() ?? null, note: raw.note.trim(), mechanical, sectionKey } };
}

function sameFinding(a, b) {
  if (a.kind !== b.kind) return false;
  if (a.sectionKey || b.sectionKey) return a.sectionKey === b.sectionKey;
  if (a.quote && b.quote) {
    const x = norm(a.quote), y = norm(b.quote);
    const [s, l] = x.length <= y.length ? [x, y] : [y, x];
    return s.length >= 8 ? l.includes(s) : s === l;
  }
  if (!a.quote && !b.quote) return (a.section ?? a.image) === (b.section ?? b.image);
  return false;
}

// ------------------------------------------------------------------ decide

function loadScorings(dir, key, ident, ctx, notes) {
  if (!existsSync(dir) || !statSync(dir).isDirectory()) throw new InputError(`審査員の返事のフォルダが無い: ${basename(dir)}`);
  const files = readdirSync(dir).filter((f) => f.endsWith('.json')).sort();
  const scorings = [];
  for (const file of files) {
    let doc;
    try { doc = JSON.parse(readFileSync(join(dir, file), 'utf8')); } catch { notes.push(`${file}: JSON として読めない（数えていない）`); continue; }
    const role = doc?.role;
    if (!POLICY.roles[role]) { notes.push(`${file}: role が ${ROLE_IDS.join('・')} のどれでもない（数えていない）`); continue; }
    const sc = { file, role, doc, ignored: Object.keys(doc).filter((k) => !ALLOWED_FIELDS.has(k)) };
    const echo = echoProblem(doc, role, key);
    if (echo) sc.void = echo;
    else sc.invalid = scaleProblems(doc, role, ident);
    scorings.push(sc);
  }
  return scorings;
}

function profileOf(valid, role) {
  if (!valid.length) return null;
  const items = {};
  for (const id of POLICY.roles[role].items) items[id] = median(valid.map((s) => s.doc.scores.find((x) => x.item === id).score));
  const total = Object.values(items).reduce((a, b) => a + b, 0);
  const max = POLICY.roles[role].items.length * POLICY.score_range[1];
  const totals = valid.map((s) => s.doc.scores.reduce((a, x) => a + x.score, 0));
  const percent = (100 * total) / max;
  const below = [];
  if (percent < POLICY.advisory.role_min_percent) below.push(`${role}: ${percent.toFixed(1)}% が参考の線 ${POLICY.advisory.role_min_percent}% に届かない`);
  for (const [id, v] of Object.entries(items)) if (v < POLICY.advisory.item_min) below.push(`${id}: 中央値 ${v} が参考の線 ${POLICY.advisory.item_min} 点に届かない`);
  return { scorings: valid.length, total, max, percent, min_item: Math.min(...Object.values(items)), items, spread: Math.max(...totals) - Math.min(...totals), below_advisory: below };
}

// 返事ごとの echo の確かめだけ（verify 用）。
export function scoringEchoes(dir, pack) {
  const ident = readJson(join(pack, 'identity.json'), 'identity');
  const key = readJson(join(pack, 'echo-key.json'), 'echo の鍵（echo-key.json）');
  return loadScorings(dir, key, ident, {}, []).map((s) => ({ file: s.file, role: s.role, void: s.void ?? null }));
}

const label = (g) => g.quote ?? g.section ?? g.image;
const findingKey = (g) => `${g.kind}|${norm(g.quote ?? g.section ?? g.image)}`;

// 判定の核。キャリブレーションと mode は含まない（decideRun が足す）。基準ページの審査にも同じ関数を使う。
export function evaluateRun({ dir, pack, repo = null }) {
  const ident = readJson(join(pack, 'identity.json'), 'identity');
  const key = readJson(join(pack, 'echo-key.json'), 'echo の鍵（echo-key.json）');
  const pageTextPath = join(pack, 'page-text.txt');
  const proofPath = join(pack, 'proof-map.json');
  const notes = [];
  const ctx = {
    pageText: existsSync(pageTextPath) ? readFileSync(pageTextPath, 'utf8') : null,
    sections: ident.sections ?? [], images: ident.images ?? [],
    proofs: existsSync(proofPath) ? (readJson(proofPath, '印の一覧').proofs ?? {}) : {},
    repo: repo ? resolve(repo) : null,
  };
  if (ctx.pageText == null) notes.push('page-text.txt が無い: quote がページにあるかを確かめていない');
  const scorings = loadScorings(dir, key, ident, ctx, notes);

  const groups = [], rejected = [];
  const addFinding = (sc, raw) => {
    const r = checkFinding(raw, sc.role, ctx);
    if (!r.ok) { rejected.push({ file: sc.file, role: sc.role, kind: raw?.kind ?? null, reason: r.reason }); return; }
    let g = groups.find((x) => sameFinding(x.f, r.f));
    if (!g) { g = { f: r.f, reported_by: [], mechanical: false }; groups.push(g); }
    if (!g.reported_by.includes(sc.file)) g.reported_by.push(sc.file);
    g.mechanical ||= r.f.mechanical;
  };
  for (const sc of scorings) {
    if (sc.void) continue;
    for (const raw of Array.isArray(sc.doc.findings) ? sc.doc.findings : []) addFinding(sc, raw);
    if (sc.role === 'r1') for (const s of Array.isArray(sc.doc.sections) ? sc.doc.sections : []) if (s?.verdict === 'lost') addFinding(sc, { kind: 'unclear-section', section: s.id, note: isStr(s.note) ? s.note : '初見の読者が分からないと答えた' });
  }
  if (!ctx.repo && groups.some((g) => g.f.kind === 'overclaim')) notes.push('--repo が無いので、overclaim の引き先を機械で確かめていない（2 回の採点が報告したものだけが確定）');

  const confirmed = [], unconfirmed = [];
  for (const g of groups) {
    const basis = [];
    if (g.mechanical) basis.push('mechanical');
    if (g.reported_by.length >= POLICY.confirm_by_scorings) basis.push('two-scorings');
    const out = { kind: g.f.kind, quote: g.f.quote, section: g.f.section, image: g.f.image, source: g.f.source, source_quote: g.f.source_quote, note: g.f.note, reported_by: g.reported_by, basis };
    (basis.length ? confirmed : unconfirmed).push(out);
  }

  const bookkeeping = (role) => {
    const mine = scorings.filter((s) => s.role === role);
    const valid = mine.filter((s) => !s.void && !(s.invalid?.length));
    return {
      scorings: mine.map((s) => s.file), valid_scorings: valid.length,
      void_scorings: mine.filter((s) => s.void).map((s) => ({ file: s.file, reason: s.void })),
      invalid_scorings: mine.filter((s) => !s.void && s.invalid?.length).map((s) => ({ file: s.file, reasons: s.invalid })),
      ignored_fields: [...new Set(mine.flatMap((s) => s.ignored))],
      valid,
    };
  };
  const roles = {};
  for (const role of ROLE_IDS.filter((r) => POLICY.roles[r].scored)) { const b = bookkeeping(role); roles[role] = { ...b, profile: profileOf(b.valid, role) }; }
  const rb = bookkeeping('r1');
  const sections = {};
  for (const id of ctx.sections) {
    const readings = scorings.filter((s) => s.role === 'r1' && !s.void && Array.isArray(s.doc.sections)).map((s) => s.doc.sections.find((x) => x?.id === id)?.verdict).filter(Boolean);
    sections[id] = { readings, split: new Set(readings).size > 1 };
  }
  const reader = {
    ...rb, sections,
    lost: ctx.sections.filter((id) => sections[id].readings.includes('lost')),
    snags: ctx.sections.filter((id) => sections[id].readings.includes('snag') && !sections[id].readings.includes('lost')),
  };
  const incomplete = [...Object.entries(roles), ['r1', reader]].filter(([, r]) => r.valid_scorings < POLICY.min_scorings_per_role).map(([role]) => role);
  for (const r of Object.values(roles)) delete r.valid;
  delete reader.valid;

  const reasons = confirmed.map((g) => `${g.kind}: 「${String(label(g)).slice(0, 40)}」 ${g.note}`);
  for (const role of incomplete) reasons.push(`${role}: 有効な採点が ${(role === 'r1' ? reader : roles[role]).valid_scorings} 回（${POLICY.min_scorings_per_role} 回が要る）`);
  const base = confirmed.length ? 'not-ready' : incomplete.length ? 'incomplete' : 'ready';
  return { base, reasons, confirmed, unconfirmed, rejected, roles, reader, notes, incomplete, ident };
}

const baseText = (e) => e.base === 'ready' ? 'ready' : e.base === 'not-ready' ? `not ready: 確定した所見 ${e.confirmed.length} 件` : `incomplete: ${e.incomplete.join('・')}`;

export function calibrationState(cal) {
  if (!cal) return { state: 'not-run', label: 'uncalibrated: calibration not run' };
  if (cal.state === 'no-reference') return { state: 'no-reference', label: 'uncalibrated: no owner reference' };
  if (cal.rubric_sha && cal.rubric_sha !== rubricSha()) return { state: 'stale', label: 'uncalibrated: rubric changed since calibration' };
  if (cal.state === 'failed') return { state: 'failed', label: cal.label, reasons: cal.reasons ?? [] };
  return { state: 'calibrated', label: cal.label };
}

function compareWithPrevious(now, prev) {
  const keys = (list) => new Set((list ?? []).map(findingKey));
  const before = keys(prev.confirmed_findings), after = new Set(now.confirmed.map(findingKey));
  const delta = {};
  for (const [r, v] of Object.entries(now.roles)) { const p = prev.roles?.[r]?.profile?.percent; if (v.profile && typeof p === 'number') delta[r] = Number((v.profile.percent - p).toFixed(1)); }
  const remaining = [...after].filter((k) => before.has(k)).length;
  return { confirmed_before: before.size, confirmed_now: after.size, resolved: [...before].filter((k) => !after.has(k)).length, new: [...after].filter((k) => !before.has(k)).length, remaining, role_percent_delta: delta, stalled: before.size > 0 && after.size >= before.size };
}

export function decideRun({ dir, pack, repo = null, calibration = null, prev = null }) {
  const e = evaluateRun({ dir, pack, repo });
  const mode = e.ident.mode ?? 'allowed';
  const cal = calibrationState(calibration);
  const out = {
    verdict: e.base, label: '', reasons: [...e.reasons], mode, calibration: cal,
    confirmed_findings: e.confirmed, unconfirmed_findings: e.unconfirmed, rejected_findings: e.rejected,
    counts: { confirmed: e.confirmed.length, unconfirmed: e.unconfirmed.length, rejected: e.rejected.length },
    roles: e.roles, reader: e.reader, notes: e.notes,
  };
  if (mode === 'diagnosis-only') {
    const state = e.ident.state_label ?? 'diagnosis-only';
    out.verdict = 'diagnosis-only';
    out.would_be = e.base;
    out.label = `${state}: would be ${e.base === 'not-ready' ? `not ready（確定した所見 ${e.confirmed.length} 件）` : e.base}`;
    out.reasons = [`診断のみ: ${state}`, ...e.reasons];
    out.diagnosis = { state, would_be: e.base, confirmed_findings: e.confirmed };
  } else if (cal.state === 'failed') {
    out.verdict = 'void';
    out.would_be = e.base;
    out.label = `void: ${cal.label}（この審査の判定は無効。もし有効なら ${baseText(e)}）`;
    out.reasons = [`基準ページの照合に失敗: ${(cal.reasons ?? []).join(' / ')}`, ...e.reasons];
  } else out.label = `${baseText(e)} — ${cal.label}`;
  if (prev) out.vs_previous = compareWithPrevious(e, prev);
  return out;
}

// ------------------------------------------------------------------ calibration against the owner's judgement

const JUDGEMENTS = ['acceptable', 'not-acceptable'];
const validDate = (s) => /^\d{4}-\d{2}-\d{2}$/.test(s) && !Number.isNaN(Date.parse(`${s}T00:00:00Z`)) && new Date(`${s}T00:00:00Z`).toISOString().startsWith(s);

export function referenceSetPath(repo) { return join(resolve(repo), ...layerRel(POLICY.reference_set.entry, ...POLICY.reference_set.sub).split('/')); }

function checkEntry(e) {
  if (!e || !/^[a-z0-9][a-z0-9-]*$/.test(e.id ?? '')) throw new InputError(`基準ページの id が使えない: ${e?.id}`);
  if (!JUDGEMENTS.includes(e.judgement)) throw new InputError(`${e.id}: judgement は ${JUDGEMENTS.join(' か ')}`);
  if (!isStr(e.owner_words)) throw new InputError(`${e.id}: owner_words（オーナーの言葉）が無い。AI がオーナーの判断を書かない`);
  if (!validDate(e.judged_on ?? '')) throw new InputError(`${e.id}: judged_on は YYYY-MM-DD の日付`);
  if (!isStr(e.page)) throw new InputError(`${e.id}: page（repo の中のパス）が無い`);
}

export function addReference(setPath, entry, repo) {
  checkEntry(entry);
  if (entry.page.startsWith('/') || entry.page.split('/').includes('..') || entry.page.includes('\\')) throw new InputError('--page は repo の中の相対パス');
  if (repo && !existsSync(resolve(repo, entry.page))) throw new InputError(`基準のページが repo に無い: ${entry.page}`);
  const data = existsSync(setPath) ? readJson(setPath, '基準ページの一覧') : { schema: 1, references: [] };
  if ((data.references ?? []).some((r) => r.id === entry.id)) throw new InputError(`id ${entry.id} は記録済み。考えが変わったときは新しい id で記録する（履歴は git）`);
  data.references = [...(data.references ?? []), entry];
  mkdirSync(dirname(setPath), { recursive: true });
  writeFileSync(setPath, JSON.stringify(data, null, 2) + '\n');
  return `Owner-reference: ${entry.id} ${entry.judgement} ${entry.judged_on}`;
}

export function calibrateRefs({ setPath, calDir, repo = null }) {
  const sha = rubricSha();
  const set = existsSync(setPath) ? readJson(setPath, '基準ページの一覧') : null;
  const refs = set?.references ?? [];
  if (!refs.length) return { state: 'no-reference', label: 'uncalibrated: no owner reference', rubric_sha: sha, references: [], reasons: [] };
  refs.forEach(checkEntry);
  const reasons = [], results = [], notes = [];
  for (const ref of refs) {
    const base = join(calDir, ref.id);
    if (!existsSync(join(base, 'judging')) || !existsSync(join(base, 'pack'))) { reasons.push(`${ref.id}: 基準ページの審査がされていない（not judged: ${ref.id}/pack と ${ref.id}/judging が要る）`); results.push({ id: ref.id, judgement: ref.judgement, ok: false }); continue; }
    const pack = join(base, 'pack');
    const ident = readJson(join(pack, 'identity.json'), `${ref.id} の identity`);
    if (repo && existsSync(resolve(repo, ref.page))) {
      if (sha256(readFileSync(resolve(repo, ref.page))) !== ident.content_sha256) reasons.push(`${ref.id}: 審査したページが、基準として記録したページと違う（記録の後に変わった）`);
    } else notes.push(`${ref.id}: 基準のページのファイルを見ていないので、審査したページと同じかは確かめていない`);
    if ((ident.mode ?? 'allowed') !== 'allowed') { reasons.push(`${ref.id}: 診断モードで描いた基準ページは照合に使えない`); results.push({ id: ref.id, judgement: ref.judgement, ok: false }); continue; }
    const e = evaluateRun({ dir: join(base, 'judging'), pack, repo });
    let ok = true;
    if (ref.judgement === 'acceptable') {
      if (e.base === 'incomplete') { ok = false; reasons.push(`${ref.id}: オーナーが可とした基準ページが incomplete（${e.incomplete.join('・')}）。所見のある not ready ではなく、採点が足りない・無効なだけ`); }
    } else if (e.base === 'ready') { ok = false; reasons.push(`${ref.id}: オーナーが不可とした基準ページが ready になった（審査員が、オーナーの見る欠点を所見にできなかった）`); }
    else if (e.base === 'incomplete') { ok = false; reasons.push(`${ref.id}: オーナーが不可とした基準ページを、incomplete のため not ready と示せなかった（${e.incomplete.join('・')}）`); }
    results.push({
      id: ref.id, judgement: ref.judgement, verdict: e.base, ok, confirmed_findings: e.confirmed.length,
      advisory_percent: Object.fromEntries(Object.entries(e.roles).filter(([, r]) => r.profile).map(([k, r]) => [k, Number(r.profile.percent.toFixed(1))])),
    });
  }
  const a = refs.filter((r) => r.judgement === 'acceptable').length, r = refs.length - a;
  const coverage = a && r ? 'both' : a ? 'accepted-only' : 'rejected-only';
  const failed = reasons.length > 0;
  const state = failed ? 'failed' : 'calibrated';
  const lbl = failed ? `uncalibrated: ${reasons[0]}` : `calibrated (${refs.length} reference${refs.length > 1 ? 's' : ''}: ${a} accepted, ${r} rejected${coverage === 'both' ? '' : `; ${coverage}`})`;
  return { state, label: lbl, coverage, rubric_sha: sha, reasons, notes, references: results };
}

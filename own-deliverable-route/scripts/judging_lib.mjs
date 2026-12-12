// judging_lib.mjs — 審査の判定の部分（ブラウザを使わない）。使い方は judging_kit.mjs と references/judging.md・judging-kit.md。
//   decideRun        審査員の返事（1 ファイル＝1 回の採点）から、所見を数えて判定する。点は参考値として並べるだけで、合否には使わない。
//   calibrateRefs    オーナーが可否を言った基準ページを同じ審査員に採点させた結果が、オーナーの言葉と合うかを見る。
//   makeHandout / verifyHandout / lookupSource   証拠の印の引き先を伏せた HTML を渡し、引き先を読ませる（印は `パス#項目` も、空白区切りの複数も書ける）。
//   候補の確かめ（vf）   所見は確かめ役が崩そうとして崩せなかったときだけ確定する（evaluateRun の verify）。
// 値（役・所見の種類・線・禁止の置き場）は assets/judging-policy.json が持つ。ここに数や名前を書かない。
import { readFileSync, writeFileSync, existsSync, readdirSync, realpathSync, statSync, mkdirSync, rmSync } from 'node:fs';
import { createHash, randomInt } from 'node:crypto';
import { join, resolve, dirname, basename, relative, sep, posix } from 'node:path';
import { fileURLToPath } from 'node:url';
import { InputError } from './outline_lib.mjs';
import { topLevelProblems, nameOf, problemsMessage } from './dispositions_shape.mjs';
import { PROOF_ID_RE, proofRefs } from './gate_lib.mjs';
import { layerRel, layerPath } from '../../own-design-author/scripts/layer_paths.mjs';

const HERE = dirname(fileURLToPath(import.meta.url));
const ASSETS = join(HERE, '..', 'assets');
export const RUBRIC_PATH = join(HERE, '..', 'references', 'rubric.md');
export const POLICY_PATH = join(ASSETS, 'judging-policy.json');
export const POLICY = JSON.parse(readFileSync(POLICY_PATH, 'utf8'));
export const ROLE_IDS = Object.keys(POLICY.roles);

export const readJson = (p, what) => { try { return JSON.parse(readFileSync(p, 'utf8')); } catch (e) { throw new InputError(`${what}を読めない: ${basename(p)}（${e.code ?? 'JSON ではない'}）`); } };
export const sha256 = (buf) => createHash('sha256').update(buf).digest('hex');
export const CRITERIA_PATH = join(HERE, '..', 'references', 'finding-criteria.md');
export const JUDGES_PATH = join(ASSETS, 'judges.json');
export const PROMPTS_DIR = join(ASSETS, 'judge-prompts');
// 採点の物差しの版。rubric.md・policy・所見の基準・審査員の設定・頼む文のどれかが変わったら変わる（基準ページの照合の後に物差しを変えていないかを見る）。
export const rubricSha = () => {
  const parts = [RUBRIC_PATH, POLICY_PATH, CRITERIA_PATH, JUDGES_PATH].map((p) => readFileSync(p));
  const prompts = existsSync(PROMPTS_DIR) ? readdirSync(PROMPTS_DIR).sort() : [];
  for (const f of prompts) parts.push(Buffer.from(`\n--${f}--\n`), readFileSync(join(PROMPTS_DIR, f)));
  return sha256(Buffer.concat(parts)).slice(0, 12);
};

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

const escRe = (x) => String(x).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
const indentOf = (l) => l.length - l.trimStart().length;

// yaml の中で `id: <id>` を持つ項目（リストの要素か、id を持つ mapping）か、id をキーにした項目（`<id>:`）のブロック。無ければ null。
function yamlBlock(text, id) {
  const lines = text.split('\n');
  const at = lines.findIndex((l) => new RegExp(`^\\s*(?:-\\s+)?id:\\s*["']?${escRe(id)}["']?\\s*(?:#.*)?$`).test(l));
  if (at < 0) {
    // `id: <id>` の欄が無い書き方：id をキーにした項目（`<id>:` の行と、それより深い行）
    const k = lines.findIndex((l) => new RegExp(`^\\s*["']?${escRe(id)}["']?:\\s*(?:#.*)?$`).test(l));
    if (k < 0) return null;
    let e = k + 1;
    while (e < lines.length && (lines[e].trim() === '' || indentOf(lines[e]) > indentOf(lines[k]))) e++;
    return lines.slice(k, e).join('\n').trimEnd();
  }
  let start = at, base = indentOf(lines[at]);
  if (!/^\s*-\s/.test(lines[at])) {
    // id が項目の先頭の行でない：1 段浅い親の行（`- name: …` か `key:`）まで戻る。親が無い（トップの id）ときはファイル全体
    const parent = (() => { for (let i = at - 1; i >= 0; i--) if (lines[i].trim() !== '' && indentOf(lines[i]) < indentOf(lines[at])) return i; return -1; })();
    start = Math.max(parent, 0);
    base = parent < 0 ? -1 : indentOf(lines[parent]);
  }
  let end = start + 1;
  while (end < lines.length && (lines[end].trim() === '' || indentOf(lines[end]) > base)) end++;
  return lines.slice(start, end).join('\n').trimEnd();
}

function positioningEntry(repo, id) {
  const file = join(repo, ...layerRel('positioning_file').split('/'));
  if (!existsSync(file)) throw new InputError('positioning の記録が repo に無い');
  const block = yamlBlock(readFileSync(file, 'utf8'), id);
  if (block === null) throw new InputError(`positioning に ${id} が無い`);
  return block;
}

const unreadable = (m) => new InputError(`この引き先は読めない: ${m}`);
const missingFragment = (file, frag) => unreadable(`${file} に ${frag} が無い`);

function findJsonById(node, id) {
  if (Array.isArray(node)) { for (const x of node) { const r = findJsonById(x, id); if (r !== undefined) return r; } return undefined; }
  if (node && typeof node === 'object') {
    if (node.id === id) return node;
    for (const v of Object.values(node)) { const r = findJsonById(v, id); if (r !== undefined) return r; }
  }
  return undefined;
}

const slug = (h) => String(h).trim().toLowerCase().replace(/[^\p{L}\p{N}\s_-]/gu, '').replace(/\s+/g, '-');

function markdownSection(text, frag) {
  const lines = text.split('\n');
  let fence = false;
  const heads = [];
  lines.forEach((l, i) => {
    if (/^\s*(```|~~~)/.test(l)) { fence = !fence; return; }
    const m = !fence && /^(#{1,6})\s+(.*?)\s*#*\s*$/.exec(l);
    if (m) heads.push({ i, level: m[1].length, text: m[2] });
  });
  const want = frag.trim();
  const h = heads.find((x) => x.text === want || slug(x.text) === slug(want));
  if (!h) return null;
  const next = heads.find((x) => x.i > h.i && x.level <= h.level);
  return lines.slice(h.i, next ? next.i : lines.length).join('\n').trimEnd();
}

// html：`id="<frag>"` の付いたタグから、同じ名前のタグの開閉を数えて閉じるところまで。限界：コメント・script の中のタグ・閉じない要素は数えない（閉じが見つからなければ 4000 文字で切る）。
function htmlElement(text, frag) {
  const m = new RegExp(`<([A-Za-z][\\w-]*)\\b[^>]*\\sid\\s*=\\s*("${escRe(frag)}"|'${escRe(frag)}')[^>]*>`).exec(text);
  if (!m) return null;
  if (/^(area|base|br|col|embed|hr|img|input|link|meta|source|track|wbr)$/i.test(m[1])) return m[0];
  return sliceElement(text, m);
}

// `パス#項目` の項目だけを取り出す。見つからなければ止まる（ファイル全体に黙って戻らない）。
function fragmentText(raw, file, frag) {
  const ext = (/\.([A-Za-z0-9]+)$/.exec(file) ?? [])[1]?.toLowerCase();
  let out;
  if (ext === 'json') {
    let doc;
    try { doc = JSON.parse(raw); } catch { throw unreadable(`${file} は JSON として読めない`); }
    const hit = findJsonById(doc, frag);
    out = hit === undefined ? null : JSON.stringify(hit, null, 2);
  } else if (ext === 'yaml' || ext === 'yml') out = yamlBlock(raw, frag);
  else if (ext === 'md' || ext === 'markdown') out = markdownSection(raw, frag);
  else if (ext === 'html' || ext === 'htm') out = htmlElement(raw, frag);
  else throw unreadable(`${file} は .${ext ?? '（拡張子なし）'}。# で項目を指せるのは json・yaml・md・html だけ`);
  if (out === null) throw missingFragment(file, frag);
  return out;
}

// 印の値を、パスと項目に分ける（最初の # で）。
export function splitRef(source) {
  const rel = String(source ?? '').trim().replace(/^repo:/, '');
  const at = rel.indexOf('#');
  return at < 0 ? { path: rel, fragment: null } : { path: rel.slice(0, at), fragment: rel.slice(at + 1) };
}

// 引き先の中身。読んでよくなければ InputError。-> { text, note, truncated, bytes }
export function readSource(entry, repo, { cap = null } = {}) {
  const kind = entry.kind ?? proofKind(entry.source);
  if (kind === 'https') return { text: `URL: ${entry.source}\n（not fetched: 取りに行かない。印が指す先の名前だけ）`, note: 'url', truncated: false };
  if (!repo) throw new InputError('--repo が要る（引き先は repo の中にある）');
  if (kind === 'id') return { text: positioningEntry(resolve(repo), entry.source), note: 'positioning', truncated: false };
  const { path: rel, fragment } = splitRef(entry.source);
  const why = repoPathProblem(repo, rel);
  if (why) throw new InputError(`この引き先は読めない: ${why}`);
  let buf = readFileSync(resolve(repo, rel));
  if (fragment !== null) {
    if (fragment === '') throw unreadable(`${rel} の # の後が空`);
    buf = Buffer.from(fragmentText(buf.toString('utf8'), rel, fragment), 'utf8');
  }
  const total = buf.length;
  const truncated = cap !== null && total > cap;
  if (truncated) buf = buf.subarray(0, cap);
  return { text: buf.toString('utf8') + (truncated ? `\n…（${cap} バイトで切った。元は ${total} バイト。切れた先に無いと決めつけない。全文は lookup --find で探す）` : ''), note: fragment === null ? 'file' : 'fragment', truncated, bytes: total };
}

// 空白・記号を無視して探す。当たった所の前後を返す（元の文字の位置で）。
function findInText(text, needle, { context = 150, max = 10 } = {}) {
  const src = String(text).normalize('NFC');
  let flat = '';
  const at = [];
  let i = 0;
  for (const ch of src) { const n = norm(ch); for (let k = 0; k < n.length; k++) at.push(i); flat += n; i += ch.length; }
  const want = norm(needle);
  const hits = [];
  if (!want) return hits;
  for (let from = 0; hits.length < max;) {
    const p = flat.indexOf(want, from);
    if (p < 0) break;
    const a = at[p], z = at[p + want.length - 1] + 1;
    hits.push({ at: a, context: src.slice(Math.max(0, a - context), z + context) });
    from = p + want.length;
  }
  return hits;
}

export function lookupSource(packDir, id, repo, { find = null } = {}) {
  const map = readJson(join(packDir, 'proof-map.json'), '印の一覧（proof-map.json）').proofs ?? {};
  const entry = map[id];
  if (!entry) throw new InputError(`${id} は印の一覧に無い`);
  if (find === null) return readSource(entry, repo, { cap: POLICY.source_cap_bytes }).text;
  const full = readSource(entry, repo);
  const hits = findInText(full.text, find);
  if (!hits.length) return `無い（全文 ${Buffer.byteLength(full.text, 'utf8')} バイトを探した）`;
  return hits.map((h, n) => `[${n + 1}/${hits.length}] 文字 ${h.at} 付近:\n${h.context}`).join('\n---\n');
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
    const refs = proofRefs(dq ?? sq ?? '');                       // 1 つの印に、空白で区切って複数の引き先を書ける
    if (!refs.length) return all;
    for (const ref of refs) if (!ids.has(ref)) ids.set(ref, `p-${String(ids.size + 1).padStart(3, '0')}`);
    return `${head}"${refs.map((r) => ids.get(r)).join(' ')}"`;
  });
  const proofs = {};
  for (const [src, id] of ids) proofs[id] = { source: src.replace(/^repo:/, ''), kind: proofKind(src) };
  const notes = [];
  // 引き先は切らない。上限（source_cap_bytes）を超えたら <id>.txt・<id>.2.txt… に分けて全部を渡す。分けても渡せない大きさなら、何も書かずに止まる。
  const files = [];
  if (repo) {
    for (const [id, entry] of Object.entries(proofs)) {
      let text;
      try { text = readSource(entry, repo).text; } catch (e) { files.push([`${id}.txt`, `この引き先は読めない（${String(e.message).replace(/^この引き先は読めない: /, '')}）。所見に「読めなかった」と書き、推測で言い過ぎと言わない`]); notes.push(`${id}: 読めない`); continue; }
      const total = Buffer.byteLength(text, 'utf8');
      if (total > POLICY.verify_source_cap_bytes) throw new InputError(`${id}（${entry.source}）の引き先は ${total} バイトで、渡せる上限 ${POLICY.verify_source_cap_bytes} バイトを超える。印を \`パス#項目\` にして、文の事実がある項目だけを指す`);
      const parts = sourceParts(text, POLICY.source_cap_bytes);
      parts.forEach((body, i) => files.push([partName(id, i + 1), partText(id, i + 1, parts.length, body)]));
      if (parts.length > 1) notes.push(`${id}: ${total} バイトを ${parts.length} 個に分けた（${partName(id, 1)}〜${partName(id, parts.length)}。切っていない）`);
    }
  } else notes.push('--repo が無いので、引き先を読む sources/ を作っていない');
  mkdirSync(join(outDir, 'page'), { recursive: true });
  writeFileSync(join(outDir, 'page', 'index.html'), html);
  if (repo) {
    rmSync(join(outDir, 'sources'), { recursive: true, force: true });                     // 前の handout の分けた残りを混ぜない
    mkdirSync(join(outDir, 'sources'), { recursive: true });
    for (const [name, text] of files) writeFileSync(join(outDir, 'sources', name), text);
  }
  writeFileSync(join(packDir, 'proof-map.json'), JSON.stringify({ proofs }, null, 2) + '\n');
  writeFileSync(join(packDir, 'handout.json'), JSON.stringify({ source_sha256: ident.content_sha256, handout_sha256: sha256(Buffer.from(html)), proofs: ids.size, comments_removed: comments }, null, 2) + '\n');
  return { proofs: ids.size, comments, notes };
}

// 大きい引き先を、行の切れ目で上限ごとに分ける（1 行が上限を超えるときは文字で分ける）。中身は 1 文字も落とさない。
export function sourceParts(text, cap) {
  const bytes = (x) => Buffer.byteLength(x, 'utf8');
  if (bytes(text) <= cap) return [text];
  const parts = [];
  let cur = '', curB = 0;
  const push = () => { if (cur) parts.push(cur); cur = ''; curB = 0; };
  for (let line of text.split(/(?<=\n)/)) {
    while (bytes(line) > cap) {
      push();
      let piece = '', pb = 0, i = 0;
      const chars = [...line];
      for (; i < chars.length && pb + bytes(chars[i]) <= cap; i++) { piece += chars[i]; pb += bytes(chars[i]); }
      parts.push(piece);
      line = chars.slice(i).join('');
    }
    if (curB + bytes(line) > cap) push();
    cur += line; curB += bytes(line);
  }
  push();
  return parts;
}
export const partName = (id, k) => (k === 1 ? `${id}.txt` : `${id}.${k}.txt`);
const partText = (id, k, n, body) => n === 1 ? body
  : `${k > 1 ? `〔${id} の ${k}/${n}。前は ${partName(id, k - 1)}〕\n` : ''}${body}${k < n ? `\n〔続きは ${partName(id, k + 1)}（${id} は ${n} 個に分けてある。全部を読む）〕\n` : ''}`;
// 渡した写し（sources/<id>.txt と分けた続き）を 1 つにつなぐ。分けたときの頭と尾の印は除く。無ければ null。
export function readSourceCopy(dir, id) {
  const first = join(dir, `${id}.txt`);
  if (!existsSync(first)) return null;
  const strip = (t) => t.replace(/^〔[^〕\n]*〕\n/, '').replace(/\n〔続きは [^〕\n]*〕\n$/, '');
  let text = strip(readFileSync(first, 'utf8'));
  for (let k = 2; existsSync(join(dir, partName(id, k))); k++) text += strip(readFileSync(join(dir, partName(id, k)), 'utf8'));
  return text;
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
    const path = splitRef(entry.source).path;
    for (const leak of new Set([entry.source, entry.kind === 'repo-path' ? path : entry.source])) if (leak && text.includes(leak)) problems.push(`引き先 ${leak} が handout に残っている（伏せていない）`);
  }
  return problems;
}

// ------------------------------------------------------------------ the integrity echo

const makeNonce = () => { let n = ''; while (n.length < POLICY.echo.nonce_length) n += POLICY.echo.nonce_alphabet[randomInt(POLICY.echo.nonce_alphabet.length)]; return n; };

// 役ごとの確認コードと「N 番目の見出し」。見出しは役ごとに別（見出しが足りるとき）。画像しか見ない役は、数えられる範囲（先頭 detail_index_max 個）から選ぶ。
// 確かめ役（vf）は確認コードだけ（見出しは無い）。
// images（画像の名前の並び）を渡すと、画像ごとの確認の文字も作る（render が画像の下の帯に描く。審査員は全部を写して返す）。
// marked（1 から数えた見出しの番号の並び）を渡すと、その見出しだけから選ぶ（render が印を付けた見出し。先頭の数個は、印のある見出しの先頭から）。
export function buildEchoKey(headings, images = [], marked = null) {
  if (!headings.length) throw new InputError('見出し（h1〜h3）が 1 つも無いページは、描画から読む細部を作れない');
  const max = POLICY.echo.detail_index_max ?? {};
  const used = new Set();
  const cands = marked ? marked.map((n) => n - 1).filter((i) => i >= 0 && i < headings.length) : headings.map((_, i) => i);
  if (!cands.length) throw new InputError('印のある見出しが 1 つも無い。審査員に写させる見出しを決められない');
  const pick = (limit) => {
    const pool = cands.slice(0, limit);
    const free = pool.filter((i) => !used.has(i));
    const from = free.length ? free : pool;
    const idx = from[randomInt(from.length)];
    used.add(idx);
    return idx;
  };
  const picked = {};
  for (const role of ROLE_IDS.filter((r) => max[r] !== undefined)) picked[role] = pick(max[role]);      // 制限のある役を先に決める
  for (const role of ROLE_IDS.filter((r) => max[r] === undefined)) picked[role] = pick(headings.length);
  const roles = {};
  for (const role of ROLE_IDS) roles[role] = { nonce: makeNonce(), detail_index: picked[role] + 1, detail: headings[picked[role]] };
  roles.vf = { nonce: makeNonce() };
  const codes = {};
  for (const name of images) codes[name] = makeNonce().slice(0, POLICY.echo.image_code_length);
  return { roles, images: codes };
}

// 渡した画像をすべて開いたか：画像ごとの確認の文字（画像の下の帯にだけ描いてある）を全部写しているか。開いていないと言った画像があっても無効。
function imagesProblem(e, key, images) {
  if (!images.length) return null;
  const codes = key?.images;
  if (!codes || typeof codes !== 'object' || !Object.keys(codes).length) return 'echo-key.json に画像ごとの確認の文字が無い（この版の render で描き直す）。画像を開いたかを確かめられない';
  const notOpened = Array.isArray(e.not_opened) ? e.not_opened.filter(isStr) : [];
  if (notOpened.length) return `開いていないと書いた画像がある: ${notOpened.join('・')}`;
  const got = e.images && typeof e.images === 'object' && !Array.isArray(e.images) ? e.images : {};
  const missing = images.filter((n) => !isStr(got[n]));
  const wrong = images.filter((n) => isStr(got[n]) && (!codes[n] || normNonce(got[n]) !== normNonce(codes[n])));
  if (missing.length || wrong.length) return [missing.length ? `画像の確認の文字が無い（開いていない）: ${missing.join('・')}` : null, wrong.length ? `画像の確認の文字が違う: ${wrong.join('・')}` : null].filter(Boolean).join('。');
  return null;
}

function echoProblem(doc, role, key, { detail = true, images = [] } = {}) {
  const k = key?.roles?.[role];
  if (!k) return 'この役の echo の鍵が無い';
  const e = doc.echo;
  if (!e || typeof e !== 'object' || !isStr(e.nonce)) return 'echo.nonce が無い（渡した画像 nonce/<役>.png の確認コードを写していない）';
  if (normNonce(e.nonce) !== normNonce(k.nonce)) return 'nonce が違う（この役に渡した画像の確認コードではない。別の役の物か、写し間違い）';
  if (detail && dice(e.detail, k.detail) < POLICY.echo.detail_similarity_min) return `detail が違う（#${k.detail_index} の印の見出しを、渡した画像かページから読んでいない）`;
  return imagesProblem(e, key, images);
}

// 頼む文（prompt.md）を読んだ証拠。brief が書いた prompt.md の sha256（名簿・jobs.json）と、返事の echo.prompt_sha256 が同じか。
// 記録が無い名簿・仕事の一覧（この確かめより前の brief）には、比べるものが無いので確かめない。
function promptProblem(doc, expected) {
  if (!expected) return null;
  const got = doc?.echo?.prompt_sha256;
  if (!isStr(got)) return 'echo.prompt_sha256 が無い（prompt.md の sha256 を写していない。頼む文を読んだ証拠が無い）';
  if (got.trim().toLowerCase() !== expected) return 'echo.prompt_sha256 が違う（brief が書いた prompt.md と別の文を読んでいる。貼り間違い・書き換え・読んでいない）';
  return null;
}

// ------------------------------------------------------------------ scoring files

const ALLOWED_FIELDS = new Set(['role', 'echo', 'scores', 'sections', 'questions', 'findings', 'advisories']);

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

// 1 つの所見の形と証拠の実在を見る。-> { ok, reason, f }。引用がページにあることは、所見として受け取る条件であって、確定の根拠ではない（確定は確かめ役か 2 回の採点）。
function checkFinding(raw, role, ctx) {
  const reject = (reason) => ({ ok: false, reason });
  if (!raw || typeof raw !== 'object') return reject('所見がオブジェクトでない');
  const { kind } = raw;
  if (!POLICY.kinds.includes(kind)) return reject(`知らない kind「${kind}」`);
  if (!POLICY.roles[role].kinds.includes(kind)) return reject(`${role} は ${kind} を挙げられない（この役が渡された材料では証拠を示せない）`);
  if (!isStr(raw.note)) return reject('note（何がどうなのか）が無い');
  // 画像の所見の場所は画像の名前だけ（画像しか見ない役は節の id も文の正確な引用も知らない。添えてきても場所には使わない）
  const visual = kind === 'visual-breakage';
  const quote = !visual && isStr(raw.quote) ? raw.quote.trim() : null, section = !visual && isStr(raw.section) ? raw.section.trim() : null, image = isStr(raw.image) ? raw.image.trim() : null;
  if (!quote && !section && !image) return reject('locator（quote・section・image のどれか）が無い');
  if (kind === 'overclaim' && !(quote && isStr(raw.source) && isStr(raw.source_quote))) return reject('overclaim には quote（ページの文）・source（引き先の id）・source_quote（引き先の元の言い方）が要る');
  if (kind === 'fabricated-sample' && !quote) return reject('fabricated-sample には quote が要る');
  if (kind === 'visual-breakage' && !image) return reject('visual-breakage には image（画像の名前）が要る');
  if (kind === 'unclear-section' && !(section || quote)) return reject('unclear-section には section か quote が要る');
  if (kind === 'dead-action' && !(quote || section)) return reject('dead-action には quote（ボタンの文）か section が要る');
  if (quote) {
    if (norm(quote).length < 4) return reject('quote が短くて場所を示せない');
    if (ctx.pageText != null && !norm(ctx.pageText).includes(norm(quote))) return reject('quote がページに無い（ページの文のそのままの引用でない）');
  }
  if (section && ctx.sections.length && !ctx.sections.includes(section)) return reject(`節 ${section} がページに無い`);
  if (image && ctx.images.length && !ctx.images.includes(image)) return reject(`画像 ${image} が無い`);
  if (kind === 'overclaim' && !ctx.proofs[raw.source.trim()]) return reject(`source ${raw.source} が印の一覧に無い`);
  const sectionKey = kind === 'unclear-section' ? (section ?? null) : null;
  return { ok: true, f: { kind, quote, section, image, source: raw.source?.trim() ?? null, source_quote: raw.source_quote?.trim() ?? null, note: raw.note.trim(), sectionKey } };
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

// 名簿（roster）：brief が、役 × 回数を決めたときに書く（<briefing>/roster.json）。decide は、名簿にある返事だけを数える。
// 名簿に無い返事は数えない（unexpected）。名簿にあって無い返事は、役と回の名前で報告する（missing）。名簿が無ければ ready にしない。
export function loadRoster(dir, rosterPath = null) {
  const path = rosterPath ? resolve(rosterPath) : join(dirname(resolve(dir)), 'roster.json');
  if (!existsSync(path)) return { recorded: false, expected: [] };
  const doc = readJson(path, '審査員の名簿（roster.json）');
  if (!Array.isArray(doc.expected) || !doc.expected.length) throw new InputError('名簿（roster.json）に expected（役ごと・回ごとの返事の一覧）が要る');
  const files = new Set();
  const expected = doc.expected.map((e) => {
    if (!POLICY.roles[e?.role] || !Number.isInteger(e.slot) || e.slot < 1 || !isStr(e.file) || e.file.includes('/') || !e.file.endsWith('.json') || files.has(e.file)) {
      throw new InputError(`名簿（roster.json）の項目が読めない（role・slot・file が要る。file は重複しない .json の名前）: ${JSON.stringify(e).slice(0, 80)}`);
    }
    files.add(e.file);
    return { id: isStr(e.id) ? e.id : `${e.role}-${e.slot}`, role: e.role, slot: e.slot, file: e.file, prompt_sha256: isStr(e.prompt_sha256) ? e.prompt_sha256.trim().toLowerCase() : null };
  });
  return { recorded: true, expected };
}

const REPLY_SHAPED = (doc) => !!doc && typeof doc === 'object' && !Array.isArray(doc) && [...ROLE_IDS, 'vf'].includes(doc.role) && !!doc.echo && typeof doc.echo === 'object';
const SCAN_DEPTH = 5, SCAN_MAX_FILES = 2000, SCAN_MAX_BYTES = 2_000_000;

// 審査の作業フォルダの下で、返事の形をした JSON を探す（answers/ の外にあるもの）。使わない。報告するだけ。
export function findMisplaced(root, skipDir) {
  const found = [];
  let seen = 0, capped = false;
  const walk = (d, depth) => {
    if (depth > SCAN_DEPTH || capped) return;
    let ents;
    try { ents = readdirSync(d, { withFileTypes: true }).sort((a, b) => a.name.localeCompare(b.name)); } catch { return; }
    for (const ent of ents) {
      const p = join(d, ent.name);
      if (ent.isSymbolicLink()) continue;
      if (ent.isDirectory()) { if (resolve(p) !== skipDir && ent.name !== 'node_modules' && ent.name !== '.git') walk(p, depth + 1); continue; }
      if (!ent.isFile() || !ent.name.endsWith('.json')) continue;
      if (++seen > SCAN_MAX_FILES) { capped = true; return; }
      let doc;
      try { if (statSync(p).size > SCAN_MAX_BYTES) continue; doc = JSON.parse(readFileSync(p, 'utf8')); } catch { continue; }
      if (REPLY_SHAPED(doc)) found.push({ path: relative(root, p).split(sep).join('/'), role: doc.role });
    }
  };
  walk(root, 0);
  return { found, capped };
}

// A file in the judging folder is read as a judge's reply when it is a slot of the roster, its name is a reply's (`<role>-<n>.json`) or its
// content has a reply's fields. The kit's own files (jobs.json, roster.json, candidates-key.json) are none of these: they are not replies,
// so a bad role is not asked of them. A file that is one of the three and has a bad role is still reported (loadScorings).
const REPLY_NAME = new RegExp(`^(?:${[...ROLE_IDS, 'vf'].join('|')})-\\d+\\.json$`);
const hasReplyFields = (doc) => !!doc && typeof doc === 'object' && !Array.isArray(doc) && Object.keys(doc).some((k) => ALLOWED_FIELDS.has(k));
function isNotReply(dir, file) {
  if (REPLY_NAME.test(file)) return false;
  let doc;
  try { doc = JSON.parse(readFileSync(join(dir, file), 'utf8')); } catch { return false; }   // unreadable stays reported, whatever its name
  return !hasReplyFields(doc);
}

function loadScorings(dir, key, ident, ctx, notes, roster = null) {
  if (!existsSync(dir) || !statSync(dir).isDirectory()) throw new InputError(`審査員の返事のフォルダが無い: ${basename(dir)}`);
  const files = readdirSync(dir).filter((f) => f.endsWith('.json')).sort();
  const slots = roster?.recorded ? new Map(roster.expected.map((e) => [e.file, e])) : null;
  const scorings = [], unexpected = [], wrongRole = [], unreadable = [], notReplies = [];
  for (const file of files) {
    if (!slots?.has(file) && isNotReply(dir, file)) { notReplies.push(file); continue; }
    if (slots && !slots.has(file)) { unexpected.push(file); notes.push(`${file}: 名簿（roster.json）に無い返事（数えていない）`); continue; }
    let doc;
    try { doc = JSON.parse(readFileSync(join(dir, file), 'utf8')); } catch { unreadable.push(file); notes.push(`${file}: JSON として読めない（数えていない）`); continue; }
    const role = doc?.role;
    if (!POLICY.roles[role]) { notes.push(`${file}: role が ${ROLE_IDS.join('・')} のどれでもない（数えていない）`); if (slots) wrongRole.push({ file, expected_role: slots.get(file).role, role: role ?? null }); continue; }
    if (slots && slots.get(file).role !== role) { wrongRole.push({ file, expected_role: slots.get(file).role, role }); notes.push(`${file}: 名簿では ${slots.get(file).role} の返事の名前だが、中の role は ${role}（数えていない）`); continue; }
    const sc = { file, role, doc, ignored: Object.keys(doc).filter((k) => !ALLOWED_FIELDS.has(k)) };
    const echo = echoProblem(doc, role, key, { images: ident.images ?? [] }) ?? promptProblem(doc, slots?.get(file)?.prompt_sha256);
    if (echo) sc.void = echo;
    else sc.invalid = scaleProblems(doc, role, ident);
    scorings.push(sc);
  }
  return { scorings, unexpected, wrongRole, unreadable, notReplies };
}

// 名簿と、実際にあった返事を突き合わせる。無い返事は役と回で名指しし、別の場所にある返事は報告だけする（使わない）。
function rosterReport(roster, ls, dir, workdir) {
  const present = new Set(ls.scorings.map((s) => s.file));
  const wrong = new Set(ls.wrongRole.map((w) => w.file)), bad = new Set(ls.unreadable);
  const missing = roster.expected.filter((e) => !present.has(e.file)).map((e) => ({ ...e, reason: wrong.has(e.file) ? 'wrong-role' : bad.has(e.file) ? 'unreadable' : 'absent' }));
  const root = workdir ? resolve(workdir) : dirname(resolve(dir));
  const scan = existsSync(root) ? findMisplaced(root, resolve(dir)) : { found: [], capped: false };
  const open = [...missing];
  const misplaced = scan.found.map((m) => { const slot = open.find((x) => x.role === m.role); if (slot) open.splice(open.indexOf(slot), 1); return { ...m, may_fill: slot?.file ?? null }; });
  return {
    recorded: roster.recorded, expected: roster.expected.length, present: roster.recorded ? roster.expected.length - missing.length : present.size,
    missing, misplaced, unexpected: ls.unexpected, wrong_role: ls.wrongRole, not_replies: ls.notReplies,
    incomplete_roles: [...new Set(missing.map((m) => m.role))].sort(), scan_capped: scan.capped,
  };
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
export function scoringEchoes(dir, pack, rosterPath = null) {
  const ident = readJson(join(pack, 'identity.json'), 'identity');
  const key = readJson(join(pack, 'echo-key.json'), 'echo の鍵（echo-key.json）');
  const roster = loadRoster(dir, rosterPath);
  const ls = loadScorings(dir, key, ident, {}, [], roster);
  return { echoes: ls.scorings.map((s) => ({ file: s.file, role: s.role, void: s.void ?? null })), roster: rosterReport(roster, ls, dir, null) };
}

const label = (g) => g.quote ?? g.section ?? g.image ?? g.item;
export const findingKey = (g) => `${g.kind}|${norm(g.quote ?? g.section ?? g.image ?? g.item)}`;

// ------------------------------------------------------------------ staged review: what changed since the last round

const squashHtml = (h) => h.replace(/>\s+</g, '><').replace(/\s+/g, ' ').trim();

// ページを節（data-section）ごとの hash にする。shell は、節の外（head・style・節と節のあいだ）の hash。render が pack に section-hashes.json として書く。
// 次の巡は、前の判定の section_hashes と比べて、変わった節を決める（空白だけの違いは変わりではない）。
export function sectionHashes(html) {
  const text = String(html).replace(/<!--[\s\S]*?-->/g, '');
  const re = /<([A-Za-z][\w-]*)\b[^>]*\sdata-section\s*=\s*(?:"([^"]*)"|'([^']*)')[^>]*>/g;
  const sections = {}, cuts = [];
  let end = -1;
  for (let m; (m = re.exec(text));) {
    if (m.index < end) continue;                                    // 節の中の節は、外の節の一部
    const slice = sliceElement(text, m);
    end = m.index + slice.length;
    cuts.push([m.index, end]);
    const id = (m[2] ?? m[3] ?? '').trim();
    if (id && !sections[id]) sections[id] = { sha: sha256(Buffer.from(squashHtml(slice))), text: norm(stripTags(slice)) };
  }
  let rest = '', at = 0;
  for (const [a, b] of cuts) { rest += text.slice(at, a); at = b; }
  rest += text.slice(at);
  return { shell: sha256(Buffer.from(squashHtml(rest))), sections };
}

// 前の判定（prev）と今の pack の section-hashes.json から、変わった節を決める。prev が無い（1 巡目）か、どちらかに hash が無ければ active: false（絞らない）。
export function stagedState(pack, prev) {
  const p = join(pack, 'section-hashes.json');
  const cur = existsSync(p) ? readJson(p, '節の hash（section-hashes.json）') : null;
  // 前の判定の節の hash は、sha の文字列（decide が書く形）でも {sha, text}（pack の形）でも読む
  const shaOf = (v) => (v && typeof v === 'object' ? v.sha : v);
  const before = prev?.section_hashes ? { shell: prev.section_hashes.shell, sections: Object.fromEntries(Object.entries(prev.section_hashes.sections ?? {}).map(([id, v]) => [id, shaOf(v)])) } : null;
  if (!prev || !cur || !before) return { active: false, cur, before, changed: new Set(), shellChanged: false, pageUnchanged: false };
  const shellChanged = before.shell !== cur.shell;
  const ids = Object.keys(cur.sections);
  const changed = new Set(ids.filter((id) => shellChanged || before.sections?.[id] !== cur.sections[id].sha));
  const sameSet = ids.length === Object.keys(before.sections ?? {}).length;
  return { active: true, cur, before, changed, shellChanged, pageUnchanged: !shellChanged && changed.size === 0 && sameSet };
}

// 所見の節。節の id を書いていればそれ、引用があれば、その引用を含む節（1 つに決まるときだけ）。決められなければ null。
export function sectionOfFinding(f, cur) {
  if (!cur) return null;
  if (f.section && cur.sections[f.section]) return f.section;
  if (f.quote) {
    const hits = Object.keys(cur.sections).filter((id) => cur.sections[id].text.includes(norm(f.quote)));
    if (hits.length === 1) return hits[0];
  }
  return null;
}

// 確定した所見への「理由つきの記録」。{schema: 1, dispositions: [{key, state: accepted|deferred, reason, section_sha256?}]}。理由の無いものは記録として数えない。
export const FINDING_DISPOSITIONS_SHAPE = `期待する形（finding-dispositions.json）:
{
  "schema": 1,
  "dispositions": [
    {
      "key": "<所見の key。decide の confirmed_findings から作る>",
      "state": "accepted | deferred",
      "reason": "<残す理由。無いものは記録として数えない>",
      "section_sha256": "<省いてよい。あれば、その節が変わると記録は外れる>"
    }
  ]
}
直した所見は記録せず、直す。`;

export function loadFindingDispositions(path) {
  if (!path || !existsSync(path)) return [];
  const file = basename(path);
  let doc;
  try { doc = JSON.parse(readFileSync(path, 'utf8')); } catch (e) { throw new InputError(`所見の記録（${file}）を JSON として読めない: ${e.message}\n${FINDING_DISPOSITIONS_SHAPE}`); }
  const { problems, entries } = topLevelProblems(doc);
  (entries ?? []).forEach((d, i) => {
    if (!d || typeof d !== 'object' || Array.isArray(d)) { problems.push(`${i + 1} 件目が項目（object）になっていない`); return; }
    const name = nameOf(d, i, 'key');
    if (!isStr(d.key)) problems.push(`${name} に key が要る（所見の key。decide の confirmed_findings から作る）`);
    if (!['accepted', 'deferred'].includes(d.state)) problems.push(`${name} の state が「${d.state}」。accepted か deferred のどちらか`);
  });
  if (problems.length) throw new InputError(problemsMessage(file, problems, FINDING_DISPOSITIONS_SHAPE));
  return doc.dispositions;
}

export const isRecorded = (f, dispositions, cur) => {
  const key = findingKey(f);
  const d = dispositions.find((x) => x.key === key);
  if (!d || !isStr(d.reason)) return false;
  if (!d.section_sha256) return true;
  const sec = sectionOfFinding(f, cur);
  return !!sec && cur.sections[sec].sha === d.section_sha256;
};

// ------------------------------------------------------------------ verification (確かめ役 vf)

const stripTags = (h) => h.replace(/<[^>]*>/g, ' ').replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&amp;/g, '&');

// 確かめ役のフォルダ（candidates が作る <vf-dir>/vf-N/）。中に handout のページと引き先の写しがある。
function vfFolders(verifyDir) {
  if (!verifyDir || !existsSync(verifyDir)) return [];
  return readdirSync(verifyDir).filter((f) => /^vf-\d+$/.test(f) && statSync(join(verifyDir, f)).isDirectory()).sort().map((f) => join(verifyDir, f));
}

// m（開きタグの正規表現の当たり）から、同じ名前のタグの開閉を数えて閉じるところまで。
export function sliceElement(text, m) {
  if (m[0].endsWith('/>')) return m[0];
  const re = new RegExp(`<(/?)${m[1]}\\b[^>]*>`, 'gi');
  re.lastIndex = m.index + m[0].length;
  let depth = 1, r;
  while ((r = re.exec(text))) {
    depth += r[1] ? -1 : (r[0].endsWith('/>') ? 0 : 1);
    if (depth === 0) return text.slice(m.index, r.index + r[0].length);
  }
  return text.slice(m.index, m.index + 4000);
}

// quote を含む、いちばん小さい data-proof 付きのかたまりの印（p-NNN の並び）。見つからなければ []。
export function elementProofIds(html, quote) {
  const want = norm(quote);
  let best = null;
  const re = /<([A-Za-z][\w-]*)\b[^>]*\sdata-proof\s*=\s*"([^"]*)"[^>]*>/g;
  for (let m; (m = re.exec(html));) {
    const slice = sliceElement(html, m);
    if (!norm(stripTags(slice)).includes(want)) continue;
    if (!best || slice.length < best.len) best = { len: slice.length, ids: m[2].split(/\s+/).filter(Boolean) };
  }
  return best ? best.ids : [];
}

const unresolvedOf = (reason) => ({ state: 'unresolved', reason });

// 確かめ役の返事を読み、候補ごとの裁定（upheld・refuted・unresolved）を返す。機械で確かめられない裁定は通さない。
function judgeCandidates(cands, verifyDir, key, ctx, notes) {
  const idByKey = new Map(Object.entries(readJson(join(verifyDir, 'candidates-key.json'), '候補の対応表（candidates-key.json）')).map(([id, k]) => [k, id]));
  const folders = vfFolders(verifyDir);
  const answersDir = join(verifyDir, 'answers');
  const vfPrompts = new Map();    // 確かめ役の返事の名前 -> candidates が書いた prompt.md の sha256（jobs.json に無ければ確かめない）
  try {
    const jobs = JSON.parse(readFileSync(join(verifyDir, 'jobs.json'), 'utf8'));
    for (const j of Array.isArray(jobs) ? jobs : []) if (isStr(j?.answer) && isStr(j?.prompt_sha256)) vfPrompts.set(basename(j.answer), j.prompt_sha256.trim().toLowerCase());
  } catch { /* jobs.json が無い・読めない確かめ役の置き場には、比べるものが無い */ }
  const answers = [];
  for (const file of existsSync(answersDir) ? readdirSync(answersDir).filter((f) => /^vf-.*\.json$/.test(f)).sort() : []) {
    let doc;
    try { doc = JSON.parse(readFileSync(join(answersDir, file), 'utf8')); } catch { notes.push(`${file}: JSON として読めない（確かめ役の返事として数えていない）`); continue; }
    const bad = doc?.role !== 'vf' ? 'role が vf でない' : (echoProblem(doc, 'vf', key, { detail: false }) ?? promptProblem(doc, vfPrompts.get(file)) ?? (Array.isArray(doc.rulings) ? null : 'rulings が無い'));
    if (bad) { notes.push(`${file}: ${bad}（確かめ役の返事として数えていない。この返事の候補は未解決）`); continue; }
    answers.push({ file, rulings: doc.rulings });
  }
  if (!answers.length) notes.push('確かめ役の有効な返事が無い（候補はすべて未解決）');

  const htmlPath = folders.map((f) => join(f, 'page', 'index.html')).find((p) => existsSync(p));
  const pageHtml = htmlPath ? readFileSync(htmlPath, 'utf8') : null;
  // 引き先の全文（repo があれば上限なしで読む。無ければ確かめ役に渡した写し）。読めなければ null。
  const textOf = (id) => {
    if (!ctx.proofs[id]) return null;
    if (ctx.repo) { try { return readSource(ctx.proofs[id], ctx.repo).text; } catch { /* 写しを試す */ } }
    for (const f of folders) { const t = readSourceCopy(join(f, 'sources'), id); if (t != null) return t; }
    return null;
  };
  const has = (text, q) => text != null && norm(text).includes(norm(q));

  const rule = (f, r) => {
    if (!r || typeof r !== 'object') return unresolvedOf('裁定が無い');
    if (r.ruling === 'cannot-tell') return unresolvedOf(`確かめ役が決められなかった: ${isStr(r.reason) ? r.reason : '理由なし'}`);
    if (r.ruling === 'upheld') {
      if (f.kind !== 'overclaim') return { state: 'upheld', reason: r.reason ?? null };
      if (!isStr(r.source_quote)) return unresolvedOf('upheld だが source_quote（引き先の元の言い方）が無く、確かめられない');
      const ids = [...new Set([...(pageHtml ? elementProofIds(pageHtml, f.quote) : []), f.source].filter(Boolean))];
      const texts = ids.map(textOf);
      if (texts.every((t) => t == null)) return unresolvedOf(`source_quote を確かめられない（引き先 ${ids.join('・') || '無し'} を読めなかった）`);
      if (!texts.some((t) => has(t, r.source_quote))) return unresolvedOf(`source_quote が、その文の引き先（${ids.join('・')}）のどこにも無い（確かめ役の引用が元に無い）`);
      return { state: 'upheld', reason: r.reason ?? null, rule: r.rule ?? null };
    }
    if (r.ruling === 'refuted') {
      if (!isStr(r.rule)) return unresolvedOf('refuted だが rule（当たった決まり）が無く、棄却を受け取らない');
      const given = [isStr(r.support_source), isStr(r.support_quote)];
      if (given[0] !== given[1]) return unresolvedOf('refuted の support は support_source と support_quote の両方が要る。片方だけの棄却は受け取らない（所見は消えない）');
      if (given[0]) {
        const sid = r.support_source.trim();
        if (!ctx.proofs[sid]) return unresolvedOf(`support_source ${sid} が印の一覧に無い。棄却を受け取らない（所見は消えない）`);
        const t = textOf(sid);
        if (t == null) return unresolvedOf(`support_source ${sid} を読めず、support_quote を確かめられない。棄却を受け取らない`);
        if (!has(t, r.support_quote)) return unresolvedOf(`support_quote が support_source ${sid} に無い。棄却を受け取らない（作った根拠では所見を消さない）`);
      }
      return { state: 'refuted', rule: r.rule.trim(), reason: r.reason ?? null };
    }
    return unresolvedOf(`裁定「${r.ruling}」は upheld・refuted・cannot-tell のどれでもない`);
  };

  return cands.map((c) => {
    const kid = idByKey.get(findingKey(c.f));
    if (!kid) return unresolvedOf('候補を作った後で、この所見の構成が変わった（candidates を作り直す）');
    if (!answers.length) return { ...unresolvedOf('確かめ役の有効な返事が無い'), candidate_id: kid };
    const outcomes = answers.map((a) => rule(c.f, a.rulings.find((x) => x?.id === kid)));
    if (new Set(outcomes.map((o) => o.state)).size > 1) return { ...unresolvedOf(`確かめ役の裁定が割れた（${outcomes.map((o) => o.state).join('・')}）`), candidate_id: kid };
    return { ...outcomes[0], candidate_id: kid };
  });
}

// ------------------------------------------------------------------ decide

// 覚え書きは数えない・判定に影響しない。だが誰も読まなかった（1 巡で 17〜24 件）。kind と場所（節・引き先）で数えて、読む入口にする。
export function summarizeAdvisories(list) {
  const by_kind = {}, groups = new Map();
  for (const a of list) {
    by_kind[a.kind] = (by_kind[a.kind] ?? 0) + 1;
    const where = a.section ?? a.source ?? '(場所なし)';
    const k = `${a.kind}\u0000${where}`;
    if (!groups.has(k)) groups.set(k, { kind: a.kind, where, count: 0 });
    groups.get(k).count++;
  }
  return { total: list.length, by_kind, groups: [...groups.values()].sort((x, y) => y.count - x.count || x.kind.localeCompare(y.kind) || x.where.localeCompare(y.where)) };
}

// 判定の核。キャリブレーションと mode は含まない（decideRun が足す）。基準ページの審査にも同じ関数を使う。
// verify（candidates が作った確かめ役のフォルダ）が無いと、確かめが要る所見は「確かめ待ち」のまま確定しない。
export function evaluateRun({ dir, pack, repo = null, verify = null, rosterPath = null, workdir = null, prev = null, dispositions = [] }) {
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
  const roster0 = loadRoster(dir, rosterPath);
  const ls = loadScorings(dir, key, ident, ctx, notes, roster0);
  const scorings = ls.scorings;
  const roster = rosterReport(roster0, ls, dir, workdir);

  const groups = [], rejected = [], advisories = [], suppressed = [];
  // 段階の審査：2 巡目からは、変わった節だけが新しい所見を出せる。直っていない確定済みの所見の再掲と、棄却されたあとで変わっていない所見の再掲は、別に扱う。
  const st = stagedState(pack, prev);
  if (prev && !st.active) notes.push(st.cur ? '前の判定に section_hashes が無い（この版より前の判定）: 変わった節を決められないので、所見を絞っていない' : 'pack に section-hashes.json が無い（この版の render で描き直す）: 変わった節を決められないので、所見を絞っていない');
  const prevKeys = new Set((prev?.confirmed_findings ?? []).map(findingKey));
  const stagedWhy = (f) => {
    if (!st.cur) return null;
    const key = findingKey(f), sec = sectionOfFinding(f, st.cur);
    const rec = (prev?.refuted_records ?? []).find((x) => x.key === key);
    if (rec && (sec ? st.cur.sections[sec].sha === rec.sha : (rec.section == null && st.pageUnchanged))) return { section: sec, why: 'previously-refuted' };
    if (st.active && sec && !st.changed.has(sec) && !prevKeys.has(key)) return { section: sec, why: 'new-in-unchanged-section' };
    return null;
  };
  const addFinding = (sc, raw) => {
    const r = checkFinding(raw, sc.role, ctx);
    if (!r.ok) { rejected.push({ file: sc.file, role: sc.role, kind: raw?.kind ?? null, reason: r.reason }); return; }
    const gated = stagedWhy(r.f);
    if (gated) {
      const dup = suppressed.find((x) => x.kind === r.f.kind && x.why === gated.why && x.section === gated.section && x.quote === r.f.quote);
      if (dup) { if (!dup.reported_by.includes(sc.file)) dup.reported_by.push(sc.file); } else suppressed.push({ kind: r.f.kind, section: gated.section ?? r.f.section, quote: r.f.quote, why: gated.why, note: r.f.note, reported_by: [sc.file] });
      return;
    }
    let g = groups.find((x) => sameFinding(x.f, r.f));
    if (!g) { g = { f: r.f, reported_by: [] }; groups.push(g); }
    if (!g.reported_by.includes(sc.file)) g.reported_by.push(sc.file);
  };
  const addAdvisory = (sc, raw) => {
    if (!raw || typeof raw !== 'object' || !POLICY.advisory_kinds.includes(raw.kind) || !isStr(raw.note)) { notes.push(`${sc.file}: advisories の 1 件が形に合わない（無視した）`); return; }
    const quote = isStr(raw.quote) ? raw.quote.trim() : null;
    const k = `${raw.kind}|${quote ? norm(quote) : `-|${norm(raw.source ?? raw.note)}`}`;
    let a = advisories.find((x) => x.k === k);
    if (!a) { a = { k, kind: raw.kind, quote, source: isStr(raw.source) ? raw.source.trim() : null, section: isStr(raw.section) ? raw.section.trim() : null, note: raw.note.trim(), reported_by: [] }; advisories.push(a); }
    if (!a.reported_by.includes(sc.file)) a.reported_by.push(sc.file);
  };
  for (const sc of scorings) {
    if (sc.void) continue;
    for (const raw of Array.isArray(sc.doc.findings) ? sc.doc.findings : []) addFinding(sc, raw);
    for (const raw of Array.isArray(sc.doc.advisories) ? sc.doc.advisories : []) addAdvisory(sc, raw);
    if (sc.role === 'r1') for (const s of Array.isArray(sc.doc.sections) ? sc.doc.sections : []) if (s?.verdict === 'lost') addFinding(sc, { kind: 'unclear-section', section: s.id, note: isStr(s.note) ? s.note : '初見の読者が分からないと答えた' });
  }
  if (!ctx.repo && groups.some((g) => g.f.kind === 'overclaim')) notes.push('--repo が無いので、overclaim の引き先は確かめ役に渡した sources/ の写し（上限で切れている）でしか確かめられない');

  const confirmed = [], unconfirmed = [], candidates = [];
  const view = (g) => ({ kind: g.f.kind, quote: g.f.quote, section: g.f.section, image: g.f.image, source: g.f.source, source_quote: g.f.source_quote, note: g.f.note, reported_by: g.reported_by });
  for (const g of groups) {
    if (POLICY.confirmation.verify_kinds.includes(g.f.kind)) candidates.push({ id: `c-${String(candidates.length + 1).padStart(3, '0')}`, f: g.f, reported_by: g.reported_by });
    else if (g.reported_by.length >= POLICY.confirmation.unverified_kinds_need_scorings) confirmed.push({ ...view(g), basis: ['two-scorings'] });
    else unconfirmed.push(view(g));
  }
  const refuted = [], unresolved = [], awaiting = [], refutedNow = [];
  if (candidates.length) {
    if (verify) {
      const rulings = judgeCandidates(candidates, verify, key, ctx, notes);
      candidates.forEach((c, i) => {
        const r = rulings[i], base = { candidate_id: r.candidate_id ?? c.id, ...view(c) };
        if (r.state === 'upheld') confirmed.push({ ...base, basis: ['verified'], ...(r.rule ? { rule: r.rule } : {}), ...(r.reason ? { verifier_reason: r.reason } : {}) });
        else if (r.state === 'refuted') { refuted.push({ ...base, rule: r.rule, ...(r.reason ? { verifier_reason: r.reason } : {}) }); const sec = sectionOfFinding(c.f, st.cur); refutedNow.push({ key: findingKey(c.f), kind: c.f.kind, section: sec, sha: sec ? st.cur.sections[sec].sha : null }); }
        else unresolved.push({ ...base, reason: r.reason });
      });
    } else for (const c of candidates) awaiting.push({ candidate_id: c.id, ...view(c) });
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
  // 水準に届かない項目：policy の below_standard.items にある項目（見逃しを塞ぐ項目と、その線）だけ。有効な採点のうち need_scorings 回以上が線以下の点を付けたら確定した所見。
  // 審査員が書く所見ではなく、点から道具が作る（点 2 以下には evidence が要るので、場所は採点が持っている）。
  const BS = POLICY.below_standard;
  for (const [role, r] of Object.entries(roles)) for (const item of POLICY.roles[role].items) {
    const line = BS.items[item];
    if (line == null) continue;
    const low = r.valid.map((s) => ({ file: s.file, x: s.doc.scores.find((x) => x.item === item) })).filter((v) => v.x.score <= line);
    if (!low.length) continue;
    const scores = low.map((v) => v.x.score);
    const f = { kind: BS.kind, role, item, scores, evidence: low.map((v) => v.x.evidence ?? null), note: `${item}: ${low.length} 回の採点が ${scores.join('・')} 点（線は ${line} 点以下）`, reported_by: low.map((v) => v.file) };
    if (low.length >= BS.need_scorings) confirmed.push({ ...f, basis: ['two-scorings'] });
    else unconfirmed.push(f);
  }
  const short = [...Object.entries(roles), ['r1', reader]].filter(([, r]) => r.valid_scorings < POLICY.min_scorings_per_role).map(([role]) => role);
  // 名簿にあって届いていない返事のある役も incomplete（有効な採点が線に届いていても、あるものだけで集計しない）。名簿が無ければ、揃ったか分からないので ready にしない。
  const incomplete = [...new Set([...short, ...roster.incomplete_roles])];
  if (!roster.recorded) incomplete.push('roster');
  for (const r of Object.values(roles)) delete r.valid;
  delete reader.valid;

  // 理由つきで記録された確定済みの所見は、止めない（dispositioned_findings に残す）。記録は、節が変わったら（section_sha256 が合わなければ）外れる。
  const dispositioned = [];
  for (let i = confirmed.length - 1; i >= 0; i--) {
    if (st.cur && !confirmed[i].section_sha256) { const sec = sectionOfFinding(confirmed[i], st.cur); if (sec) confirmed[i] = { ...confirmed[i], section_sha256: st.cur.sections[sec].sha }; }
    if (isRecorded(confirmed[i], dispositions, st.cur)) dispositioned.unshift(...confirmed.splice(i, 1));
  }
  // 棄却の記録は、次の巡へ持ち越す（節が変わっていなければ。変わったら外す）。
  const keepRecords = (prev?.refuted_records ?? []).filter((x) => st.cur && (x.section ? st.cur.sections[x.section]?.sha === x.sha : st.pageUnchanged));
  const refutedRecords = [...keepRecords, ...refutedNow.filter((n) => !keepRecords.some((k) => k.key === n.key))];
  const reasons = confirmed.map((g) => `${g.kind}: 「${String(label(g)).slice(0, 40)}」 ${g.note}`);
  for (const g of unresolved) reasons.push(`未解決（人が確かめる所）: ${g.kind}「${String(label(g)).slice(0, 40)}」 ${g.reason}`);
  if (awaiting.length) reasons.push(`確かめ待ち ${awaiting.length} 件（candidates で確かめ役に渡し、返事を decide --verify に渡す）`);
  for (const role of short) reasons.push(`${role}: 有効な採点が ${(role === 'r1' ? reader : roles[role]).valid_scorings} 回（${POLICY.min_scorings_per_role} 回が要る）`);
  for (const m of roster.missing) reasons.push(`返事が無い: ${m.role} の ${m.slot} 回目（${m.file}。${{ absent: '書かれていない', unreadable: '読めない', 'wrong-role': '中の role が違う' }[m.reason]}）。${m.role} は incomplete`);
  for (const m of roster.misplaced) reasons.push(`別の場所にある返事（misplaced。数えていない）: ${m.path}（${m.role}）${m.may_fill ? `。${m.may_fill} の場所に書き直すか、審査員をやり直す` : ''}`);
  if (roster.unexpected.length) reasons.push(`名簿に無い返事（数えていない）: ${roster.unexpected.join('・')}`);
  if (!roster.recorded) reasons.push('名簿（brief が書く roster.json）が無い。審査員の返事が全部そろったか確かめられないので ready にしない（brief からやり直すか、--roster で渡す）');
  const unverified = awaiting.length > 0 || unresolved.length > 0;
  const base = confirmed.length ? 'not-ready' : unverified ? 'unverified' : incomplete.length ? 'incomplete' : 'ready';
  const vfAnswers = verify && existsSync(join(verify, 'answers')) ? readdirSync(join(verify, 'answers')).filter((f) => /^vf-.*\.json$/.test(f)).sort() : [];
  const advisoryList = advisories.map(({ k, ...a }) => a);
  return { base, reasons, confirmed, unconfirmed, rejected, refuted, unresolved, awaiting, candidates, suppressed, dispositioned, refutedRecords, staged: st, advisories: advisoryList, advisory_summary: summarizeAdvisories(advisoryList), roster, roles, reader, notes, incomplete, ident, answerFiles: [...scorings.map((s) => s.file), ...vfAnswers] };
}

const gapText = (e) => (e.roster.missing.length ? `／返事が足りない ${e.roster.missing.length} 件（${e.roster.missing.map((m) => m.id).join('・')}）` : '');
const baseText = (e) => (e.base === 'ready' ? 'ready'
  : e.base === 'not-ready' ? `not ready: 確定した所見 ${e.confirmed.length} 件`
    : e.base === 'unverified' ? `unverified: ${e.awaiting.length ? `確かめ待ち ${e.awaiting.length} 件` : `未解決 ${e.unresolved.length} 件（人が確かめる所）`}`
      : `incomplete: ${e.incomplete.join('・')}`) + gapText(e);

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
  return { confirmed_before: before.size, confirmed_now: after.size, resolved: [...before].filter((k) => !after.has(k)).length, new: [...after].filter((k) => !before.has(k)).length, remaining, role_percent_delta: delta, stalled: before.size > 0 && remaining === before.size };
}

// 返事のファイルごとに、設定が「立てるはずだった」モデルを並べる（jobs.json は brief と candidates が書く）。実際に動いたモデルを確かめるものではない。
function judgesOf(answerFiles, jobsPaths, notes) {
  if (!jobsPaths.length) return { judges: [], judges_unlisted: [], judges_recorded: false };
  const jobs = new Map();
  for (const p of jobsPaths) {
    const list = readJson(p, '審査員の仕事の一覧（jobs.json）');
    if (!Array.isArray(list)) throw new InputError(`jobs.json は配列でなければならない: ${basename(p)}`);
    for (const j of list) if (j?.answer) jobs.set(basename(j.answer), j);
  }
  const allowed = readJson(JUDGES_PATH, '審査員の設定').allowed_models ?? [];
  const judges = [], unlisted = [];
  for (const file of answerFiles) {
    const j = jobs.get(file);
    if (!j) { unlisted.push(file); notes.push(`${file}: 対応する仕事（jobs.json）が無い。どのモデルで審査したか分からない（judges_unlisted）`); continue; }
    judges.push({ file, job: j.id ?? null, role: j.role ?? null, model: j.model ?? null });
    if (!allowed.includes(j.model)) { unlisted.push(file); notes.push(`${file}: モデル ${j.model} は許可された一覧（${allowed.join('・')}）に無い（judges_unlisted）`); }
  }
  return { judges, judges_unlisted: unlisted, judges_recorded: true };
}

export function decideRun({ dir, pack, repo = null, calibration = null, prev = null, verify = null, jobs = [], rosterPath = null, workdir = null, dispositions = [] }) {
  const e = evaluateRun({ dir, pack, repo, verify, rosterPath, workdir, prev, dispositions });
  const mode = e.ident.mode ?? 'allowed';
  const cal = calibrationState(calibration);
  const out = {
    verdict: e.base, label: '', reasons: [...e.reasons], mode, calibration: cal,
    confirmed_findings: e.confirmed.map((g) => ({ ...g, key: findingKey(g) })), unconfirmed_findings: e.unconfirmed, rejected_findings: e.rejected,
    refuted_findings: e.refuted, unresolved_findings: e.unresolved, awaiting_verification_findings: e.awaiting,
    advisories: e.advisories, advisory_summary: e.advisory_summary, roster: e.roster,
    counts: { confirmed: e.confirmed.length, unconfirmed: e.unconfirmed.length, rejected: e.rejected.length, candidates: e.candidates.length, refuted: e.refuted.length, unresolved: e.unresolved.length, awaiting_verification: e.awaiting.length },
    roles: e.roles, reader: e.reader, notes: e.notes,
    // 段階の審査：巡の数と、次の巡が「何が変わったか」を決める材料
    round: prev ? (Number.isInteger(prev.round) ? prev.round : 1) + 1 : 1,
    section_hashes: e.staged.cur ? { shell: e.staged.cur.shell, sections: Object.fromEntries(Object.entries(e.staged.cur.sections).map(([id, v]) => [id, v.sha])) } : null,
    changed_sections: e.staged.active ? [...e.staged.changed] : null,
    suppressed_findings: e.suppressed, dispositioned_findings: e.dispositioned, refuted_records: e.refutedRecords,
  };
  if (out.round >= POLICY.max_rounds && e.base !== 'ready') {
    out.escalate = 'owner';
    out.reasons.unshift(`上限 ${POLICY.max_rounds} 巡に届いて ready でない: これ以降の直しはオーナーの判断（巡を足さない）`);
  }
  Object.assign(out, judgesOf(e.answerFiles, jobs, e.notes));
  if (mode === 'diagnosis-only') {
    const state = e.ident.state_label ?? 'diagnosis-only';
    out.verdict = 'diagnosis-only';
    out.would_be = e.base;
    out.label = `${state}: would be ${e.base === 'not-ready' ? `not ready（確定した所見 ${e.confirmed.length} 件）${gapText(e)}` : baseText(e)}`;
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
    const verify = existsSync(join(base, 'verify')) ? join(base, 'verify') : null;          // candidates の出力（確かめ役の返事つき）
    const e = evaluateRun({ dir: join(base, 'judging'), pack, repo, verify });
    let ok = true;
    if (ref.judgement === 'acceptable') {
      if (e.base === 'incomplete') { ok = false; reasons.push(`${ref.id}: オーナーが可とした基準ページが incomplete（${e.incomplete.join('・')}）。所見のある not ready ではなく、採点が足りない・無効なだけ`); }
    } else if (e.base === 'unverified') { ok = false; reasons.push(`${ref.id}: オーナーが不可とした基準ページの所見が、確かめられていない（unverified: 確かめ待ち ${e.awaiting.length} 件・未解決 ${e.unresolved.length} 件）。${ref.id}/verify に確かめ役の返事が要る`); }
    else if (e.base === 'ready') { ok = false; reasons.push(`${ref.id}: オーナーが不可とした基準ページが ready になった（審査員が、オーナーの見る欠点を所見にできなかった）`); }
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

// claim_gate の報告（jev-report.json）の置き場。repo の build の置き場（layer の規則が決める。既定 ux/build）の下の jev-reports/。
// ページや claims.json の隣には置かない（配信するフォルダの中のページの隣に置くと、報告が配信・commit される。報告は文の抜粋を持つ）。
// ファイル名は、入力のパスから決める（同じページは同じ場所に上書きされ、走れなかったときに古い結果を残さない）。どの版の報告かは、中の page_sha256 が決める。
export const JEV_REPORTS_DIR = 'jev-reports';
export function jevReportPath(repo, mode, input) {
  const real = existsSync(input) ? realpathSync(input) : resolve(input);
  return layerPath(resolve(repo), 'build', JEV_REPORTS_DIR, `${mode}-${sha256(Buffer.from(real)).slice(0, 16)}.json`);
}

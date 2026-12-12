// deploy_lib.mjs — 配信ビルドの出力（deploy output）に、ページが参照するファイルがそろっているか。ブラウザもネットワークも使わない。
//   localReferences   ページ（と、手元の CSS を再帰的に）が参照する手元のファイルの、出力の根からの相対パス
//   walkReferences    同じものを、参照元つきで
//   checkDeployLayout 出力の中に、ページ・参照するファイルがあるか／自前のフォントが固定環境の pin と同じ中身か。さらに（出荷の前に機械で見られるもの）：
//                     links＝手元の `<a href>` の行き先が出力にあるか／head-meta＝canonical と OGP がそろい、サイトの中を指し、og:image のファイルが出力にあるか／
//                     csp-hosts＝宣言した CSP（ページの meta・出力の `_headers`・project root の firebase.json の hosting headers）が、宣言した計測ホストを許すか。
//                     読まない配信設定（vercel.json・netlify.toml など）が CSP を宣言しうるなら未確認（合格にしない）／tracked＝参照するファイルが git の index にあるか（ディスクにあるだけを通さない）
// 規則（references/outline-check.md の「配信ビルドの出力を確かめる」）：確かめるのはソースの木ではなく配信される形。
// ファイルでない参照（外のホスト・data:・#片・mailto: などのスキーム・`<a>` の行き先）は数えない。根からの絶対パス（/x）は出力の根に解く。
// `<a href>` だけは例外：このサイト自身の origin（canonical か --site-origin）の絶対 URL は、手元のリンクとして行き先を確かめる。
import { readFileSync, realpathSync, statSync, existsSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { spawnSync } from 'node:child_process';
import { resolve, relative, isAbsolute, sep, posix, dirname, join } from 'node:path';
import { hostProblem } from '../../own-design-author/scripts/measurement_hosts.mjs';
import { MEASUREMENT_HOST_KINDS, normalizeHostKinds } from './gate_lib.mjs';

export class DeployInputError extends Error {}

// ファイルとして配信される参照を持つタグ。<link> は rel で絞る（canonical・alternate・preconnect などはファイルでない）
const FILE_RELS = /(?:^|\s)(?:stylesheet|icon|shortcut|apple-touch-icon|manifest|preload|modulepreload|prefetch|mask-icon)(?:\s|$)/i;
const TAGS = 'link|script|img|source|video|audio|track|iframe';

const isLocal = (u) => { const t = u.trim(); return t !== '' && !t.startsWith('#') && !/^(?:[a-z][a-z0-9+.-]*:|\/\/)/i.test(t); };
const strip = (u) => u.trim().split(/[?#]/)[0];
const decode = (s) => { try { return decodeURIComponent(s); } catch { return s; } };

// 参照を、出力の根からの相対パスに解く。根の外へ出るなら '../…' のまま返す（欠けている扱い）
function resolveRef(ref, baseRel) {
  const p = decode(strip(ref));
  if (p === '') return null;
  const joined = p.startsWith('/') ? posix.normalize('.' + p) : posix.normalize(posix.join(posix.dirname(baseRel), p));
  return joined === '.' ? null : joined;
}

function attrs(tag) {
  const out = {};
  for (const m of tag.matchAll(/([a-zA-Z_:][-a-zA-Z0-9_:.]*)\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'>]+))/g)) out[m[1].toLowerCase()] = m[2] ?? m[3] ?? m[4] ?? '';
  return out;
}

function srcsetUrls(value) {
  const out = [];
  let rest = value.trim();
  while (rest) {
    const m = /^\S+/.exec(rest);
    if (!m) break;
    let url = m[0];
    rest = rest.slice(url.length);
    if (url.endsWith(',')) url = url.replace(/,+$/, '');
    else rest = rest.replace(/^[^,]*,?/, '');
    if (url) out.push(url);
    rest = rest.trim();
  }
  return out;
}

const stripComments = (s) => s.replace(/<!--[\s\S]*?-->/g, '');

// CSS の中の参照：url(...)（片だけ・data: は除く）と @import "…"。@font-face の src の url は fonts にも出す
export function cssReferences(css) {
  const text = css.replace(/\/\*[\s\S]*?\*\//g, '');
  const urls = [], fonts = [];
  for (const m of text.matchAll(/url\(\s*(["']?)([^"')]*)\1\s*\)/gi)) urls.push(m[2]);
  for (const m of text.matchAll(/@import\s+(["'])([^"']+)\1/gi)) urls.push(m[2]);
  for (const face of text.matchAll(/@font-face\s*\{([^}]*)\}/gi)) for (const m of face[1].matchAll(/url\(\s*(["']?)([^"')]*)\1\s*\)/gi)) fonts.push(m[2]);
  return { urls, fonts };
}

// 参照元つきの歩き。outDir に実在する手元の CSS は中まで読む（重複は 1 度だけ）
export function walkReferences(html, pageRel, outDir) {
  const found = [], fontRefs = [];
  const seenCss = new Set();
  const add = (ref, from, kind) => { if (!isLocal(ref)) return; const path = resolveRef(ref, from); if (path) found.push({ path, from, kind }); };
  const addFont = (ref, from) => { if (!isLocal(ref)) return; const path = resolveRef(ref, from); if (path) fontRefs.push({ path, from }); };
  const scanCss = (css, from) => {
    const { urls, fonts } = cssReferences(css);
    for (const u of urls) {
      add(u, from, 'css-url');
      const path = isLocal(u) ? resolveRef(u, from) : null;
      if (path && /\.css$/i.test(path)) readCss(path);
    }
    for (const u of fonts) addFont(u, from);
  };
  const readCss = (rel) => {
    if (seenCss.has(rel)) return;
    seenCss.add(rel);
    const file = resolve(outDir, rel);
    try { if (statSync(file).isFile() && !relative(realpathSync(outDir), realpathSync(file)).startsWith('..')) scanCss(readFileSync(file, 'utf8'), rel); } catch { /* 無い CSS は欠けている参照として別に落ちる */ }
  };
  const doc = stripComments(html);
  for (const m of doc.matchAll(new RegExp(`<(${TAGS})\\b[^>]*>`, 'gi'))) {
    const tag = m[1].toLowerCase(), a = attrs(m[0]);
    if (tag === 'link') {
      if (a.href !== undefined && FILE_RELS.test(a.rel ?? '')) {
        add(a.href, pageRel, 'link');
        if (/stylesheet/i.test(a.rel)) { const path = isLocal(a.href) ? resolveRef(a.href, pageRel) : null; if (path) readCss(path); }
      }
      continue;
    }
    for (const k of ['src', 'poster']) if (a[k] !== undefined) add(a[k], pageRel, tag);
    if (a.srcset !== undefined) for (const u of srcsetUrls(a.srcset)) add(u, pageRel, tag);
  }
  for (const m of doc.matchAll(/<style\b[^>]*>([\s\S]*?)<\/style>/gi)) scanCss(m[1], pageRel);
  for (const m of doc.matchAll(/\bstyle\s*=\s*(?:"([^"]*)"|'([^']*)')/gi)) scanCss(m[1] ?? m[2] ?? '', pageRel);
  return { refs: found, fontRefs };
}

export function localReferences(html, pageRel, outDir) {
  return [...new Set(walkReferences(html, pageRel, outDir).refs.map((r) => r.path))].sort();
}

// 'ok'／'missing'（無い）／'outside'（根の外を指す symlink・.. ）／'notfile'
export function fileState(outDir, rel) {
  if (rel.startsWith('../') || rel === '..' || isAbsolute(rel)) return 'outside';
  let root, real;
  try { root = realpathSync(outDir); } catch { return 'missing'; }
  const target = resolve(root, rel);
  if (!existsSync(target)) return 'missing';
  try { real = realpathSync(target); } catch { return 'missing'; }
  if (relative(root, real).startsWith('..') || isAbsolute(relative(root, real))) return 'outside';
  return statSync(real).isFile() ? 'ok' : 'notfile';
}

const sha256 = (file) => createHash('sha256').update(readFileSync(file)).digest('hex');

// 固定環境（render-environment.json）が pin したフォントの SHA-256：repo のフォント（fonts[].sha256）と、pin した CDN のファイル（remote_fonts.files の値）
export function pinnedFontShas(environmentPath) {
  let cfg;
  try { cfg = JSON.parse(readFileSync(environmentPath, 'utf8')); } catch { throw new DeployInputError('固定環境（render-environment.json）を JSON として読めない'); }
  const shas = new Set();
  for (const f of cfg?.fonts ?? []) if (typeof f?.sha256 === 'string') shas.add(f.sha256);
  for (const v of Object.values(cfg?.remote_fonts?.files ?? {})) if (typeof v === 'string') shas.add(v);
  if (!shas.size) throw new DeployInputError('固定環境が pin したフォントが 1 つも無い（fonts と remote_fonts.files）。比べる先が無い');
  return shas;
}

// ---------------------------------------------------------------- links：手元の <a href> の行き先が出力にあるか
// 行き先は、ファイル・`dir/`（その中の index.html）・クリーン URL（`name` → `name.html` か `name/index.html`）のどれかで解ける。外のホスト・スキーム（mailto: tel: javascript:）・#片だけは数えない。
// ただしこのサイト自身の origin（origins＝canonical の origin と --site-origin）の絶対 URL（`https://<site>/privacy.html`・`//<site>/x`）は手元のリンク：外のホストとして数えると、
// 自分のページへのリンクを 1 つも確かめないまま「0 件で合格」になる。external＝origins の外の http(s) のリンク（数えない。0 件の警告・origin 不明の判定に使う）。
export function classifyLinks(html, pageRel, origins = []) {
  const local = [], external = [];
  for (const m of stripComments(html).matchAll(/<(?:a|area)\b[^>]*>/gi)) {
    const href = attrs(m[0]).href;
    if (href === undefined) continue;
    const h = href.trim();
    if (isLocal(h)) { const path = resolveRef(h, pageRel); if (path) local.push({ path, href: h, from: pageRel }); continue; }
    if (!/^(?:https?:)?\/\//i.test(h)) continue;                 // mailto: tel: javascript: data: …（行き先のファイルが無い）
    let own = null;
    for (const o of origins) { try { if (new URL(h, o).origin === o) { own = new URL(h, o); break; } } catch { /* 読めない URL は外のものとして数える */ } }
    if (!own) { external.push(h); continue; }
    const path = resolveRef(own.pathname, pageRel);
    if (path) local.push({ path, href: h, from: pageRel });
  }
  return { local, external };
}

export const linkTargets = (html, pageRel, origins = []) => classifyLinks(html, pageRel, origins).local;

// --site-origin の値：http(s) の origin だけ（path・query・fragment・user 情報は書かない。末尾の / だけ許す）。書き方が悪ければ DeployInputError
export function normalizeSiteOrigin(value) {
  let u;
  try { u = new URL(value); } catch { throw new DeployInputError(`--site-origin「${String(value).slice(0, 60)}」が URL でない（https://site.example の形）`); }
  if (!/^https?:$/.test(u.protocol) || u.username || u.password || u.search || u.hash || !['', '/'].includes(u.pathname)) throw new DeployInputError(`--site-origin「${String(value).slice(0, 60)}」は origin（https://site.example）だけを書く（path・query・fragment は要らない）`);
  return u.origin;
}

export function linkState(outDir, rel) {
  if (rel === './' || rel === '.') rel = '';
  const candidates = rel === '' || rel.endsWith('/') ? [posix.join(rel, 'index.html')] : [rel, `${rel}/index.html`, `${rel}.html`];
  let first = null;
  for (const c of candidates) { const st = fileState(outDir, c); if (st === 'ok') return 'ok'; first ??= st; }
  return first ?? 'missing';
}

// ---------------------------------------------------------------- head-meta：canonical と OGP
const metaContent = (metas, key) => metas.filter((a) => [a.property, a.name].some((v) => (v ?? '').toLowerCase() === key)).map((a) => (a.content ?? '').trim());
const absoluteUrl = (v) => { try { const u = new URL(v); return /^https?:$/.test(u.protocol) ? u : null; } catch { return null; } };

export function headMeta(html, outDir) {
  const doc = stripComments(html);
  const metas = [...doc.matchAll(/<meta\b[^>]*>/gi)].map((m) => attrs(m[0]));
  const canonicals = [...doc.matchAll(/<link\b[^>]*>/gi)].map((m) => attrs(m[0])).filter((a) => /(?:^|\s)canonical(?:\s|$)/i.test(a.rel ?? ''));
  const problems = [], imagePaths = [];
  let site = null;
  if (canonicals.length === 0) problems.push('canonical が無い');
  else if (canonicals.length > 1) problems.push(`canonical が ${canonicals.length} 個ある（1 つだけ）`);
  else {
    const href = (canonicals[0].href ?? '').trim(), u = absoluteUrl(href);
    if (!href) problems.push('canonical の href が空');
    else if (!u) problems.push(`canonical「${href.slice(0, 60)}」が絶対 URL でない（https://… で書く）`);
    else site = u.origin;
  }
  const one = (key) => metaContent(metas, key).find((v) => v) ?? null;
  for (const key of ['og:title', 'og:url', 'og:image']) if (!one(key)) problems.push(`${key} が無い`);
  const ogUrl = one('og:url');
  if (ogUrl) {
    const u = absoluteUrl(ogUrl);
    if (!u) problems.push(`og:url「${ogUrl.slice(0, 60)}」が絶対 URL でない`);
    else if (site && u.origin !== site) problems.push(`og:url が ${u.origin}（サイトの外。canonical は ${site}）`);
  }
  for (const key of ['og:image', 'twitter:image']) {
    const v = one(key);
    if (!v) continue;
    const u = absoluteUrl(v);
    if (!u) { problems.push(`${key}「${v.slice(0, 60)}」が絶対 URL でない（相対パスは SNS のクローラが解けない。https://… で書く）`); continue; }
    if (site && u.origin !== site) { problems.push(`${key} が ${u.origin}（サイトの外。canonical は ${site}）`); continue; }
    if (!site) continue;
    const rel = decode(u.pathname).replace(/^\/+/, '');
    imagePaths.push(rel);
    if (rel === '' || fileState(outDir, rel) !== 'ok') problems.push(`${key} のファイル ${rel || '（パスが無い）'} が出力に無い`);
  }
  return { problems, site, imagePaths };
}

// ---------------------------------------------------------------- csp-hosts：宣言した CSP が、宣言した計測ホストを許すか
// CSP の宣言元（すべて見たあとでだけ「CSP は宣言されていない」と言える）：
//   ページの <meta http-equiv="Content-Security-Policy">／出力の `_headers`（Cloudflare Pages・Netlify の形。このページの道に当たる区画）／
//   project root（配信設定のある folder）の firebase.json の hosting headers（`hosting` は 1 つの object でも配列でもよい。headers の source は glob で、ページの道に当たるものだけ）。
// 読まない配信設定（UNPARSED_HOSTING_CONFIGS）が project root にあり、CSP の語を含むなら、その中身は分からない：blind（未確認。合格にしない）。CSP の語を含まなければ宣言していないことが分かる。
const headerPatternMatches = (pattern, paths) => {
  const re = new RegExp('^' + pattern.split('*').map((p) => p.replace(/[.+?^${}()|[\]\\]/g, '\\$&')).join('.*') + '$');
  return paths.some((p) => re.test(p));
};

// このページが配信される道（ファイル名の道・ディレクトリの index・クリーン URL）。どれかに当たれば、その区画はこのページに掛かる
const pagePaths = (pageRel) => {
  const dir = posix.dirname(pageRel), base = posix.basename(pageRel);
  const paths = ['/' + pageRel];
  if (base === 'index.html') paths.push(dir === '.' ? '/' : `/${dir}/`, dir === '.' ? '/' : `/${dir}`);
  else if (/\.html$/i.test(base)) paths.push('/' + pageRel.replace(/\.html$/i, ''));
  return paths;
};

export const HOSTING_CONFIG = 'firebase.json';
// 読まない配信設定。名前だけで知る（増やすときはここ）。project root にあれば、CSP の語を含むか文字列で見る
export const UNPARSED_HOSTING_CONFIGS = ['vercel.json', 'netlify.toml', 'staticwebapp.config.json', 'customHttp.yml', '.htaccess'];

// firebase.json の headers の source（glob）を正規表現に。`**`・`*`・`?`・`{a,b}`・`@(a|b)` `+(…)` `*(…)` `?(…)`・`[…]` を読む。`!(…)` など読めない書き方は null（当てずっぽうにしない）。
// firebase は glob の先頭に `/` を足して請求の道（`/index.html`）と照らす
export function firebaseGlob(source) {
  let p = String(source).trim();
  if (!p || /!\(/.test(p)) return null;
  if (!p.startsWith('/')) p = '/' + p;
  const esc = (c) => c.replace(/[.+?^${}()|[\]\\*]/g, '\\$&');
  const closers = [];
  let re = '';
  for (let i = 0; i < p.length; i++) {
    const c = p[i], n = p[i + 1];
    if ('@+*?'.includes(c) && n === '(') { closers.push({ '@': ')', '+': ')+', '*': ')*', '?': ')?' }[c]); re += '(?:'; i++; continue; }
    if (c === '*' && n === '*') { if (p[i + 2] === '/') { re += '(?:.*/)?'; i += 2; } else { re += '.*'; i++; } continue; }
    if (c === '*') { re += '[^/]*'; continue; }
    if (c === '?') { re += '[^/]'; continue; }
    if (c === '{') { closers.push(')'); re += '(?:'; continue; }
    if (c === '}' && closers.length) { re += closers.pop(); continue; }
    if (c === ')' && closers.length) { re += closers.pop(); continue; }
    if (c === '|' && closers.length) { re += '|'; continue; }
    if (c === ',' && closers.length) { re += '|'; continue; }
    if (c === '[') { const end = p.indexOf(']', i + 1); if (end > i + 1) { re += p.slice(i, end + 1); i = end; continue; } }
    re += esc(c);
  }
  if (closers.length) return null;
  try { return new RegExp('^' + re + '$'); } catch { return null; }
}

const samePath = (a, b) => { const real = (x) => { try { return realpathSync(x); } catch { return resolve(x); } }; return real(a) === real(b); };

// firebase.json から、このページ・この出力に掛かる CSP。-> { policies, blind: [理由…] }
function firebasePolicies(file, outDir, paths) {
  const policies = [], blind = [];
  let cfg;
  try { cfg = JSON.parse(readFileSync(file, 'utf8')); } catch { return { policies, blind: [`${HOSTING_CONFIG} を JSON として読めない`] }; }
  let targets = cfg?.hosting ?? [];
  if (!Array.isArray(targets)) targets = [targets];
  targets = targets.filter((t) => t && typeof t === 'object');
  const mine = targets.filter((t) => typeof t.public === 'string' && samePath(resolve(dirname(file), t.public), outDir));
  for (const t of mine.length ? mine : targets) {                // この出力を public にする target が 1 つも無ければ、全 target を掛ける（安全側）
    for (const h of Array.isArray(t.headers) ? t.headers : []) {
      const csp = (Array.isArray(h?.headers) ? h.headers : []).filter((x) => typeof x?.key === 'string' && x.key.trim().toLowerCase() === 'content-security-policy' && typeof x.value === 'string' && x.value.trim());
      if (!csp.length) continue;
      const re = typeof h.source === 'string' ? firebaseGlob(h.source) : null;
      if (!re) { blind.push(`${HOSTING_CONFIG} の headers の source「${String(h.source).slice(0, 40)}」の書き方を読めない（CSP が掛かるか分からない）`); continue; }
      if (paths.some((p) => re.test(p))) for (const x of csp) policies.push({ source: HOSTING_CONFIG, policy: x.value.trim() });
    }
  }
  return { policies, blind };
}

// project root：--project-root があればそれ。無ければ出力 folder から上へ、配信設定を持つ最初の folder（repo の root まで。repo の外なら出力と 1 つ上だけ）。無ければ null
export function findProjectRoot(outDir, explicit = null) {
  if (explicit) {
    try { if (!statSync(explicit).isDirectory()) throw 0; } catch { throw new DeployInputError(`--project-root が folder でない: ${explicit}`); }
    return resolve(explicit);
  }
  const start = realpathSync(outDir), chain = [];
  let repoRoot = null;
  for (let d = start; ; d = dirname(d)) {
    chain.push(d);
    if (existsSync(join(d, '.git'))) { repoRoot = d; break; }
    if (dirname(d) === d) break;
  }
  const dirs = repoRoot ? chain : chain.slice(0, 2);
  return dirs.find((d) => [HOSTING_CONFIG, ...UNPARSED_HOSTING_CONFIGS].some((f) => existsSync(join(d, f)))) ?? null;
}

// 全部の宣言元を見る。-> { policies: [{source, policy}], looked: [見たものの名前], blind: [読めなかった理由], projectRoot }
export function collectCsp({ html, outDir, pageRel, projectRoot = null }) {
  const policies = [], looked = ['ページの meta', '出力の _headers'], blind = [];
  for (const m of stripComments(html).matchAll(/<meta\b[^>]*>/gi)) {
    const a = attrs(m[0]);
    if ((a['http-equiv'] ?? '').toLowerCase() === 'content-security-policy' && (a.content ?? '').trim()) policies.push({ source: 'ページの meta', policy: a.content.trim() });
  }
  const paths = pagePaths(pageRel);
  if (fileState(outDir, '_headers') === 'ok') {
    let applies = false;
    for (const raw of readFileSync(resolve(outDir, '_headers'), 'utf8').split('\n')) {
      if (!raw.trim() || raw.trim().startsWith('#')) continue;
      if (!/^\s/.test(raw)) { applies = headerPatternMatches(raw.trim(), paths); continue; }
      const m = raw.trim().match(/^content-security-policy\s*:\s*(.+)$/i);
      if (applies && m) policies.push({ source: '_headers', policy: m[1].trim() });
    }
  }
  const root = findProjectRoot(outDir, projectRoot);
  if (root && existsSync(join(root, HOSTING_CONFIG))) {
    looked.push(HOSTING_CONFIG);
    const r = firebasePolicies(join(root, HOSTING_CONFIG), realpathSync(outDir), paths);
    policies.push(...r.policies);
    blind.push(...r.blind);
  }
  for (const name of UNPARSED_HOSTING_CONFIGS) {
    if (!root || !existsSync(join(root, name))) continue;
    let text = null;
    try { text = readFileSync(join(root, name), 'utf8'); } catch { /* 読めない配信設定は、宣言していないとは言えない */ }
    if (text === null) blind.push(`${name} を読めない（CSP を宣言しているか分からない）`);
    else if (/content-security-policy/i.test(text)) blind.push(`${name} が CSP の宣言を含む（この検査はこの形式を読まない）`);
    else looked.push(`${name}（CSP の語なし）`);
  }
  return { policies, looked, blind, projectRoot: root };
}

// 互換：ページの meta と出力の _headers だけ
export const cspPolicies = (html, outDir, pageRel) => collectCsp({ html, outDir, pageRel, projectRoot: outDir }).policies.filter((p) => p.source === 'ページの meta' || p.source === '_headers');

const parsePolicy = (policy) => Object.fromEntries(policy.split(';').map((d) => d.trim().split(/\s+/)).filter((t) => t[0]).map((t) => [t[0].toLowerCase(), t.slice(1)]));
const KIND_CHAINS = { script: ['script-src-elem', 'script-src', 'default-src'], connect: ['connect-src', 'default-src'], img: ['img-src', 'default-src'] };

// ソースの一覧が host を許すか。-> null（許さない）／{ via: 'named', token }（host か *.親 を名指ししている）／{ via: 'wildcard', token }（* か http(s): のスキームだけが通している）。
// 'none'・引用符つきのキーワード・data: などは許さない側に数えない。名指しがあれば、ワイルドカードが並んでいても名指しを返す（名指しは、その host を通す意思の表れ）
export function sourcesMatch(sources, host) {
  host = host.toLowerCase();
  let wildcard = null;
  for (const t of sources) {
    const tok = t.trim();
    if (!tok || tok.startsWith("'")) continue;
    if (tok === '*' || /^https?:$/i.test(tok)) { wildcard ??= { via: 'wildcard', token: tok }; continue; }
    if (/^[a-z][a-z0-9+.-]*:$/i.test(tok)) continue;
    const h = tok.replace(/^[a-z][a-z0-9+.-]*:\/\//i, '').replace(/\/.*$/, '').replace(/:(?:\d+|\*)$/, '').toLowerCase();
    if (h.startsWith('*.') ? host.endsWith('.' + h.slice(2)) : h === host) return { via: 'named', token: tok };
  }
  return wildcard;
}
export const sourcesAllow = (sources, host) => sourcesMatch(sources, host) !== null;

// 1 つの directive の鎖（KIND_CHAINS）が host をどう扱うか。'open'（鎖に directive が無い＝制限なし）／'named'（host を名指し）／'wildcard'（ワイルドカードだけが通す）／'blocked'。
function kindState(dirs, kind, host) {
  const name = KIND_CHAINS[kind].find((n) => dirs[n] !== undefined);
  if (name === undefined) return { state: 'open', name: null };
  const m = dirs[name].includes("'none'") ? null : sourcesMatch(dirs[name], host);
  return m ? { state: m.via, name, token: m.token } : { state: 'blocked', name };
}

// 1 つの policy が host を許すか。-> { status: 'ok'|'blocked'|'unchecked', allowed（status が ok）, checked, wildcard }。
// 種類（kinds：script・connect・img）を宣言した host：宣言した種類の directive の鎖だけを見る。どの種類も塞がれていなければ ok（その鎖のワイルドカードも許す）。複数の種類は全部が通ること。
// 種類を宣言していない host：どの種類に使うかが分からないので、
//   script が通す（名指し・ワイルドカード・制限なし）→ ok。計測タグは script で読まれる。
//   script は塞がれているが、connect か img が host を名指ししている（送り先だけのホスト）→ ok。
//   script は塞がれ、connect か img の通し方がワイルドカード（*・https: など）だけ → unchecked。ワイルドカードは他の host も通すので、この host を通す意思の証拠にならない。種類を宣言すれば確かめられる。
//   それ以外 → blocked。`script-src 'self'` だけの CSP は、connect・img が制限なしでも blocked（タグの script が塞がれる。いちばん多い塞ぎ方）。
export function policyAllowsHost(policy, host, kinds = null) {
  const dirs = parsePolicy(policy), checked = [], wildcard = [];
  const mark = (k, st) => st.state === 'open' ? `${k}: 制限なし` : `${st.name} ${st.state === 'blocked' ? '×' : st.state === 'wildcard' ? `△（「${st.token}」だけ）` : '○'}`;
  const done = (status) => ({ status, allowed: status === 'ok', checked: [...new Set(checked)], wildcard });
  if (kinds && kinds.length) {
    let blocked = false;
    for (const k of kinds) { const st = kindState(dirs, k, host); checked.push(`${k} を宣言: ${mark(k, st)}`); if (st.state === 'blocked') blocked = true; }
    return done(blocked ? 'blocked' : 'ok');
  }
  const state = {};
  for (const k of Object.keys(KIND_CHAINS)) { state[k] = kindState(dirs, k, host); checked.push(mark(k, state[k])); }
  if (state.script.state !== 'blocked') return done('ok');
  if (['connect', 'img'].some((k) => state[k].state === 'named')) return done('ok');
  for (const k of ['connect', 'img']) if (state[k].state === 'wildcard') wildcard.push({ kind: k, directive: state[k].name, token: state[k].token });
  return done(wildcard.length ? 'unchecked' : 'blocked');
}

// --measurement-host-kinds の値（host=kind[+kind] をカンマ区切り。outline の measurement.host_kinds と同じ内容）を読む。書き方が悪ければ DeployInputError。-> { host: [kind…] }
export function parseHostKinds(value, measurementHosts) {
  if (measurementHosts === null) throw new DeployInputError('--measurement-host-kinds は --measurement-hosts と一緒に使う（種類を付けるホストの宣言が無い）');
  if (measurementHosts.length === 0) throw new DeployInputError('--measurement-host-kinds は --measurement-hosts none と一緒に使えない（種類を付けるホストが無い）');
  const raw = {};
  for (const pair of String(value).split(',')) {
    const t = pair.trim();
    const i = t.indexOf('=');
    if (i < 0) throw new DeployInputError(`--measurement-host-kinds の「${t.slice(0, 60)}」に = が無い（ホスト=種類 の形。種類は ${MEASUREMENT_HOST_KINDS.join('・')}。複数は script+connect）`);
    const host = t.slice(0, i).trim(), kinds = t.slice(i + 1).trim();
    const why = hostProblem(host);
    if (why) throw new DeployInputError(`--measurement-host-kinds のホスト「${host.slice(0, 60)}」: ${why}`);
    if (kinds === '') throw new DeployInputError(`--measurement-host-kinds の「${host}」の kind が空（${MEASUREMENT_HOST_KINDS.join('・')} のどれか）`);
    if (Object.hasOwn(raw, host)) throw new DeployInputError(`--measurement-host-kinds のホスト「${host}」が重複`);
    raw[host] = kinds.split('+').map((k) => k.trim());
  }
  const { kinds, problems } = normalizeHostKinds(raw, measurementHosts, '--measurement-host-kinds');
  if (problems.length) throw new DeployInputError(problems.join('／'));
  return kinds;
}

// ---------------------------------------------------------------- tracked：参照するファイルが git の index にあるか
// outDir が git の作業ツリーの中にあるときだけ見られる。外・git が無い → 'unchecked'（合格にしない）。出力そのものが .gitignore の対象（ビルドの成果物）なら 'not_applicable'（元のソースの追跡は、ここでは見ていない）。
export function checkTracked(outDir, paths, pageRel) {
  const git = (args, literal = true) => spawnSync('git', [...(literal ? ['--literal-pathspecs'] : []), '-C', outDir, ...args], { encoding: 'utf8' });
  const inside = git(['rev-parse', '--is-inside-work-tree']);
  if (inside.error || inside.status !== 0 || inside.stdout.trim() !== 'true') return { state: 'unchecked', why: `出力フォルダが git の作業ツリーの中に無い（か git が使えない）。git の index と照らせず、ディスクにあるだけのファイルを見分けられない。確かめていない（合格にしない）` };
  const listed = (list) => { const r = git(['ls-files', '-z', '--', ...list]); return r.status === 0 ? new Set(r.stdout.split('\0').filter(Boolean)) : null; };
  const tracked = listed(paths);
  if (tracked === null) return { state: 'unchecked', why: 'git ls-files が失敗した。確かめていない（合格にしない）' };
  if (!tracked.has(pageRel) && git(['check-ignore', '-q', '--', pageRel], false).status === 0) return { state: 'not_applicable', why: '出力フォルダは .gitignore の対象（ビルドの成果物）。この検査の対象外（元のソースが追跡されているかは見ていない）' };
  return { state: 'checked', untracked: paths.filter((p) => !tracked.has(p)).sort() };
}

// measurementHosts: outline の measurement.hosts（宣言なしは []）。null＝渡していない（CSP が宣言されているのに渡さなければ未確認）
// projectRoot: 配信設定（firebase.json など）のある folder。null＝出力 folder から探す。siteOrigin: このサイト自身の origin（null＝canonical の origin だけ）
export function checkDeployLayout({ outDir, pagePath, environmentPath = null, measurementHosts = null, hostKinds = null, projectRoot = null, siteOrigin = null }) {
  if (!existsSync(outDir) || !statSync(outDir).isDirectory()) throw new DeployInputError(`配信ビルドの出力フォルダが無い: ${outDir}`);
  if (projectRoot) findProjectRoot(outDir, projectRoot);          // 指した folder が無ければ、ページが無くても入力エラー
  const pageRel = posix.normalize(pagePath.split(sep).join('/')).replace(/^\.\//, '');
  const checks = {};
  const pageState = fileState(outDir, pageRel);
  checks.page = { ok: pageState === 'ok', detail: pageState === 'ok' ? `ページ ${pageRel} が出力にある` : `ページ ${pageRel} が出力に無い（${pageState}）。配信されるのは出力の中だけ` };
  const references = { total: 0, missing: [] };
  const fonts = { checked: 0, mismatched: [], pinned: 0 };
  const unchecked = [], uncheckedWhy = {}, warnings = [];
  const extra = { links: { total: 0, missing: [], origins: [] }, headMeta: null, tracked: { untracked: [], not_applicable: false } };
  if (pageState === 'ok') {
    const html = readFileSync(resolve(outDir, pageRel), 'utf8');
    const { refs, fontRefs } = walkReferences(html, pageRel, outDir);
    const byPath = new Map();
    for (const r of refs) if (!byPath.has(r.path)) byPath.set(r.path, r);
    references.total = byPath.size;
    for (const r of byPath.values()) { const st = fileState(outDir, r.path); if (st !== 'ok') references.missing.push({ path: r.path, from: r.from, why: st }); }
    references.missing.sort((a, b) => a.path.localeCompare(b.path));
    checks.references = { ok: references.missing.length === 0, detail: references.missing.length
      ? `出力に無い参照 ${references.missing.length} 件: ${references.missing.slice(0, 5).map((m) => `${m.path}（${m.from} が参照・${m.why}）`).join(', ')}${references.missing.length > 5 ? ' …' : ''}`
      : `ページが参照する手元のファイル ${references.total} 件が、すべて出力にある` };
    if (environmentPath) {
      const pins = pinnedFontShas(environmentPath);
      fonts.pinned = pins.size;
      const seen = new Set();
      for (const f of fontRefs) {
        if (seen.has(f.path)) continue;
        seen.add(f.path);
        if (fileState(outDir, f.path) !== 'ok') continue;     // 無いフォントは references が落とす
        fonts.checked++;
        const digest = sha256(resolve(outDir, f.path));
        if (!pins.has(digest)) fonts.mismatched.push({ path: f.path, sha256: digest });
      }
      checks['fonts-bytes'] = { ok: fonts.mismatched.length === 0, detail: fonts.mismatched.length
        ? `フォントの中身が固定環境の pin と違う ${fonts.mismatched.length} 件: ${fonts.mismatched.slice(0, 3).map((m) => `${m.path}（${m.sha256.slice(0, 12)}…）`).join(', ')}（測った書体と別のバイト。測った版を配信に置く）`
        : `自前のフォント ${fonts.checked} 件が、固定環境の pin（${pins.size} 件）と同じ中身` };
    } else { unchecked.push('fonts-bytes'); uncheckedWhy['fonts-bytes'] = '固定環境（--repo か --environment）が無く、フォントの中身を pin と照らしていない。確かめていない（合格にしない）'; }

    // head-meta：canonical と OGP（links が canonical の origin を使うので先に）
    const hm = headMeta(html, resolve(outDir));
    extra.headMeta = { site: hm.site, problems: hm.problems };
    checks['head-meta'] = { ok: hm.problems.length === 0, detail: hm.problems.length
      ? `canonical・OGP の問題 ${hm.problems.length} 件: ${hm.problems.join('／')}`
      : `canonical と OGP（og:title・og:url・og:image）がそろい、${hm.site} の中を指す${hm.imagePaths.length ? `。共有画像のファイル ${[...new Set(hm.imagePaths)].join(', ')} が出力にある` : ''}` };

    // links：手元の <a href> の行き先。このサイト自身の origin（canonical・--site-origin）の絶対 URL も手元のリンク
    const own = [...new Set([siteOrigin, hm.site].filter(Boolean))];
    extra.links.origins = own;
    const cl = classifyLinks(html, pageRel, own);
    const seenLink = new Map();
    for (const l of cl.local) if (!seenLink.has(l.path)) seenLink.set(l.path, l);
    extra.links.total = seenLink.size;
    extra.links.external = cl.external.length;
    for (const l of seenLink.values()) if (linkState(outDir, l.path) !== 'ok') extra.links.missing.push({ path: l.path, href: l.href, from: l.from });
    extra.links.missing.sort((a, b) => a.path.localeCompare(b.path));
    const blindLinks = own.length === 0 && cl.external.length > 0;     // origin が分からず、絶対 URL が自分のページか外かを分けられない
    if (extra.links.missing.length) checks.links = { ok: false, detail: `出力に無い内部リンク ${extra.links.missing.length} 件: ${extra.links.missing.slice(0, 5).map((m) => `${m.path}（${m.from} の「${m.href}」）`).join(', ')}${extra.links.missing.length > 5 ? ' …' : ''}（行き先を作るか、リンクを外す。クリックして 404 になる）${blindLinks ? `。なお絶対 URL ${cl.external.length} 件は、サイトの origin が分からず内部か外かを分けていない` : ''}` };
    else if (blindLinks) { unchecked.push('links'); uncheckedWhy.links = `ページに絶対 URL のリンクが ${cl.external.length} 件あるが、サイト自身の origin が分からない（canonical が無い・絶対 URL でない）ので、自分のページへのリンクか外のリンクかを分けられない。--site-origin <https://サイトの origin> を足す（か canonical を直す）。確かめていない（合格にしない）`; }
    else if (seenLink.size === 0 && cl.external.length > 0) {
      warnings.push(`links: 手元のリンクが 0 件で、外のリンクが ${cl.external.length} 件ある。自分のページ（プライバシー・規約など）への絶対 URL が origin（${own.join(', ')}）と違う書き方なら、確かめていない。意図したものか見る`);
      checks.links = { ok: true, detail: `手元のリンク 0 件（警告：ページには外のリンクが ${cl.external.length} 件ある。origin ${own.join(', ')} の外として数えた。自分のページへのリンクを取りこぼしていないか見る）` };
    } else checks.links = { ok: true, detail: `手元のリンク ${extra.links.total} 件の行き先が、すべて出力にある${own.length ? `（origin ${own.join(', ')} の絶対 URL も手元として数えた）` : ''}` };

    // csp-hosts：宣言した CSP（ページの meta・_headers・firebase.json）が、宣言した計測ホストを許すか。「宣言されていない」は、既知の宣言元をすべて見たあとでだけ
    const csp = collectCsp({ html, outDir, pageRel, projectRoot });
    extra.csp = { host_kinds: hostKinds ?? {}, sources_looked: csp.looked, declared_in: [...new Set(csp.policies.map((p) => p.source))], unread: csp.blind, project_root: csp.projectRoot ? (relative(resolve(outDir), csp.projectRoot) || '.') : null };
    const declaredIn = [...new Set(csp.policies.map((p) => p.source))].join('・');
    const lookedAt = `見た宣言元: ${csp.looked.join('・')}${csp.projectRoot ? '' : '。出力の外の配信設定（firebase.json など）は見つからなかった。ホスティングの管理画面で付けるヘッダは見えない'}`;
    const blocked = [], wildOnly = [];
    for (const host of measurementHosts ?? []) for (const p of csp.policies) {
      const r = policyAllowsHost(p.policy, host, hostKinds?.[host]);
      if (r.status === 'blocked') blocked.push(`${host}（${p.source}: ${r.checked.join('・')}）`);
      else if (r.status === 'unchecked') wildOnly.push(`${host}（${p.source}: ${r.wildcard.map((w) => `${w.directive} の「${w.token}」`).join('・')} だけが通している）`);
    }
    const kindNote = hostKinds && Object.keys(hostKinds).length ? `。種類を宣言した ${Object.keys(hostKinds).length} 件（${Object.entries(hostKinds).map(([h, k]) => `${h}=${k.join('+')}`).join(', ')}）は、その種類の directive の鎖だけを見た` : '';
    if (measurementHosts !== null && measurementHosts.length === 0) checks['csp-hosts'] = { ok: true, detail: csp.policies.length ? 'CSP は宣言されているが、計測ホストの宣言が無い（none）。許すホストを照らす対象が無い' : `計測ホストの宣言が無い（none）。許すホストを照らす対象が無い。${lookedAt}` };
    else if (blocked.length) checks['csp-hosts'] = { ok: false, detail: `CSP が宣言した計測ホストを塞いでいる ${blocked.length} 件: ${blocked.join(', ')}（種類を宣言していないホストは script-src が通すか、connect-src・img-src が名指ししていることが要る。宣言した種類のホストは、その種類の directive が通すことが要る。本番ではタグが動かない）` };
    else if (wildOnly.length || csp.blind.length) {
      unchecked.push('csp-hosts');
      const parts = [];
      if (wildOnly.length) parts.push(`宣言した計測ホストが、ワイルドカード（* か https: などのスキーム）だけで通っている（script-src は塞いでいる）：${wildOnly.join('、')}。ワイルドカードはどのホストも通すので、このホストを通す意思の証拠にならず、どの種類（script・connect・img）に使うホストかも分からない。種類を outline の measurement.host_kinds に宣言して --measurement-host-kinds <ホスト=script|connect|img,…> を足す（か、connect-src・img-src にホストを名指しする）。確かめていない（合格にしない）`);
      if (csp.blind.length) parts.push(`CSP が宣言されていないと言えない：${csp.blind.join('／')}。この検査が読めない宣言元に、計測ホストを塞ぐ CSP があるかを人が見て確かめる（計測ホストが無いなら --measurement-hosts none）。確かめていない（合格にしない）`);
      uncheckedWhy['csp-hosts'] = parts.join('／');
    }
    else if (csp.policies.length === 0) checks['csp-hosts'] = { ok: true, detail: `CSP はこのページに宣言されていない。許すホストを照らす対象が無い。${lookedAt}` };
    else if (measurementHosts === null) { unchecked.push('csp-hosts'); uncheckedWhy['csp-hosts'] = `CSP が宣言されている（${declaredIn}）が、計測ホストの宣言を渡していない。--measurement-hosts <outline の measurement.hosts をカンマ区切り。無ければ none> を足す。確かめていない（合格にしない）`; }
    else checks['csp-hosts'] = { ok: true, detail: `宣言した計測ホスト ${measurementHosts.length} 件を、CSP（${declaredIn}）が塞いでいない（種類を宣言していないホストは、script-src が通すか、connect-src・img-src が名指ししている。ワイルドカードだけの通過は未確認にする）${kindNote}。${lookedAt}` };

    // tracked：参照するファイルが git の index にあるか
    const trackedPaths = [...new Set([pageRel, ...byPath.keys(), ...hm.imagePaths])].filter((p) => fileState(outDir, p) === 'ok').sort();
    const tr = checkTracked(resolve(outDir), trackedPaths, pageRel);
    if (tr.state === 'unchecked') { unchecked.push('tracked'); uncheckedWhy.tracked = tr.why; }
    else if (tr.state === 'not_applicable') { extra.tracked.not_applicable = true; checks.tracked = { ok: true, detail: tr.why }; }
    else {
      extra.tracked.untracked = tr.untracked;
      checks.tracked = { ok: tr.untracked.length === 0, detail: tr.untracked.length
        ? `git に載っていない（ディスクにあるだけ）ファイル ${tr.untracked.length} 件: ${tr.untracked.slice(0, 5).join(', ')}${tr.untracked.length > 5 ? ' …' : ''}（クリーンな checkout には無いまま出る。git add する）`
        : `ページと、ページが参照するファイル ${trackedPaths.length} 件が、すべて git の index にある` };
    }
  } else {
    checks.references = { ok: false, detail: 'ページが出力に無いので、参照を歩けない' };
  }
  const ok = Object.values(checks).every((c) => c.ok) && unchecked.length === 0;
  return { page: pageRel, checks, references, fonts, links: extra.links, head_meta: extra.headMeta, csp: extra.csp ?? null, tracked: extra.tracked, warnings, unchecked, unchecked_why: uncheckedWhy, ok };
}

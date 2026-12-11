// deploy_lib.mjs — 配信ビルドの出力（deploy output）に、ページが参照するファイルがそろっているか。ブラウザもネットワークも使わない。
//   localReferences   ページ（と、手元の CSS を再帰的に）が参照する手元のファイルの、出力の根からの相対パス
//   walkReferences    同じものを、参照元つきで
//   checkDeployLayout 出力の中に、ページ・参照するファイルがあるか／自前のフォントが固定環境の pin と同じ中身か。さらに（出荷の前に機械で見られるもの）：
//                     links＝手元の `<a href>` の行き先が出力にあるか／head-meta＝canonical と OGP がそろい、サイトの中を指し、og:image のファイルが出力にあるか／
//                     csp-hosts＝宣言した CSP（ページの meta か出力の `_headers`）が、宣言した計測ホストを許すか／tracked＝参照するファイルが git の index にあるか（ディスクにあるだけを通さない）
// 規則（references/outline-check.md の「配信ビルドの出力を確かめる」）：確かめるのはソースの木ではなく配信される形。
// ファイルでない参照（外のホスト・data:・#片・mailto: などのスキーム・`<a>` の行き先）は数えない。根からの絶対パス（/x）は出力の根に解く。
import { readFileSync, realpathSync, statSync, existsSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { spawnSync } from 'node:child_process';
import { resolve, relative, isAbsolute, sep, posix } from 'node:path';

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
export function linkTargets(html, pageRel) {
  const out = [];
  for (const m of stripComments(html).matchAll(/<(?:a|area)\b[^>]*>/gi)) {
    const href = attrs(m[0]).href;
    if (href === undefined || !isLocal(href)) continue;
    const path = resolveRef(href, pageRel);
    if (path) out.push({ path, href: href.trim(), from: pageRel });
  }
  return out;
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
// CSP は、ページの <meta http-equiv="Content-Security-Policy"> と、出力の `_headers`（Cloudflare Pages・Netlify の形。このページの道に当たる区画の Content-Security-Policy）から集める。
const headerPatternMatches = (pattern, paths) => {
  const re = new RegExp('^' + pattern.split('*').map((p) => p.replace(/[.+?^${}()|[\]\\]/g, '\\$&')).join('.*') + '$');
  return paths.some((p) => re.test(p));
};

export function cspPolicies(html, outDir, pageRel) {
  const found = [];
  for (const m of stripComments(html).matchAll(/<meta\b[^>]*>/gi)) {
    const a = attrs(m[0]);
    if ((a['http-equiv'] ?? '').toLowerCase() === 'content-security-policy' && (a.content ?? '').trim()) found.push({ source: 'ページの meta', policy: a.content.trim() });
  }
  if (fileState(outDir, '_headers') === 'ok') {
    const dir = posix.dirname(pageRel), base = posix.basename(pageRel);
    const paths = ['/' + pageRel, ...(base === 'index.html' ? [dir === '.' ? '/' : `/${dir}/`, dir === '.' ? '/' : `/${dir}`] : [])];
    let applies = false;
    for (const raw of readFileSync(resolve(outDir, '_headers'), 'utf8').split('\n')) {
      if (!raw.trim() || raw.trim().startsWith('#')) continue;
      if (!/^\s/.test(raw)) { applies = headerPatternMatches(raw.trim(), paths); continue; }
      const m = raw.trim().match(/^content-security-policy\s*:\s*(.+)$/i);
      if (applies && m) found.push({ source: '_headers', policy: m[1].trim() });
    }
  }
  return found;
}

const parsePolicy = (policy) => Object.fromEntries(policy.split(';').map((d) => d.trim().split(/\s+/)).filter((t) => t[0]).map((t) => [t[0].toLowerCase(), t.slice(1)]));
const KIND_CHAINS = { script: ['script-src-elem', 'script-src', 'default-src'], connect: ['connect-src', 'default-src'], img: ['img-src', 'default-src'] };

// ソースの一覧が host を許すか。'none'・引用符つきのキーワード・data: などは許さない側に数えない（host を許すのは、*・http(s): のスキーム・host の名指し・*. の名指しだけ）
export function sourcesAllow(sources, host) {
  host = host.toLowerCase();
  for (const t of sources) {
    const tok = t.trim();
    if (!tok || tok.startsWith("'")) continue;
    if (tok === '*' || /^https?:$/i.test(tok)) return true;
    if (/^[a-z][a-z0-9+.-]*:$/i.test(tok)) continue;
    const h = tok.replace(/^[a-z][a-z0-9+.-]*:\/\//i, '').replace(/\/.*$/, '').replace(/:(?:\d+|\*)$/, '').toLowerCase();
    if (h.startsWith('*.') ? host.endsWith('.' + h.slice(2)) : h === host) return true;
  }
  return false;
}

// 1 つの policy が host を許すか。種類ごとの状態：'listed'（制限があり、host が載っている）／'open'（その種類に directive が無い＝制限なし）／'blocked'。
// 通る条件：script が listed か open（計測タグは script で読まれる）、または connect・img のどちらかが host を明示して載せている（送り先だけのホスト）。
// `script-src 'self'` だけの CSP は、connect・img が open でも通らない（タグの script が塞がれる。いちばん多い塞ぎ方）。どの種類にどのホストを使うかまでは、ここでは分からない（報告に書く）。
export function policyAllowsHost(policy, host) {
  const dirs = parsePolicy(policy), state = {}, checked = [];
  for (const [kind, chain] of Object.entries(KIND_CHAINS)) {
    const name = chain.find((n) => dirs[n] !== undefined);
    if (name === undefined) { state[kind] = 'open'; checked.push(`${kind}: 制限なし`); continue; }
    state[kind] = !dirs[name].includes("'none'") && sourcesAllow(dirs[name], host) ? 'listed' : 'blocked';
    checked.push(`${name} ${state[kind] === 'listed' ? '○' : '×'}`);
  }
  return { allowed: state.script !== 'blocked' || state.connect === 'listed' || state.img === 'listed', checked: [...new Set(checked)] };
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
export function checkDeployLayout({ outDir, pagePath, environmentPath = null, measurementHosts = null }) {
  if (!existsSync(outDir) || !statSync(outDir).isDirectory()) throw new DeployInputError(`配信ビルドの出力フォルダが無い: ${outDir}`);
  const pageRel = posix.normalize(pagePath.split(sep).join('/')).replace(/^\.\//, '');
  const checks = {};
  const pageState = fileState(outDir, pageRel);
  checks.page = { ok: pageState === 'ok', detail: pageState === 'ok' ? `ページ ${pageRel} が出力にある` : `ページ ${pageRel} が出力に無い（${pageState}）。配信されるのは出力の中だけ` };
  const references = { total: 0, missing: [] };
  const fonts = { checked: 0, mismatched: [], pinned: 0 };
  const unchecked = [], uncheckedWhy = {};
  const extra = { links: { total: 0, missing: [] }, headMeta: null, tracked: { untracked: [], not_applicable: false } };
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

    // links：手元の <a href> の行き先
    const seenLink = new Map();
    for (const l of linkTargets(html, pageRel)) if (!seenLink.has(l.path)) seenLink.set(l.path, l);
    extra.links.total = seenLink.size;
    for (const l of seenLink.values()) if (linkState(outDir, l.path) !== 'ok') extra.links.missing.push({ path: l.path, href: l.href, from: l.from });
    extra.links.missing.sort((a, b) => a.path.localeCompare(b.path));
    checks.links = { ok: extra.links.missing.length === 0, detail: extra.links.missing.length
      ? `出力に無い内部リンク ${extra.links.missing.length} 件: ${extra.links.missing.slice(0, 5).map((m) => `${m.path}（${m.from} の「${m.href}」）`).join(', ')}${extra.links.missing.length > 5 ? ' …' : ''}（行き先を作るか、リンクを外す。クリックして 404 になる）`
      : `手元のリンク ${extra.links.total} 件の行き先が、すべて出力にある` };

    // head-meta：canonical と OGP
    const hm = headMeta(html, resolve(outDir));
    extra.headMeta = { site: hm.site, problems: hm.problems };
    checks['head-meta'] = { ok: hm.problems.length === 0, detail: hm.problems.length
      ? `canonical・OGP の問題 ${hm.problems.length} 件: ${hm.problems.join('／')}`
      : `canonical と OGP（og:title・og:url・og:image）がそろい、${hm.site} の中を指す${hm.imagePaths.length ? `。共有画像のファイル ${[...new Set(hm.imagePaths)].join(', ')} が出力にある` : ''}` };

    // csp-hosts：宣言した CSP が、宣言した計測ホストを許すか
    const policies = cspPolicies(html, outDir, pageRel);
    if (policies.length === 0) checks['csp-hosts'] = { ok: true, detail: 'CSP はこのページに宣言されていない（ページの meta にも出力の _headers にも無い）。許すホストを照らす対象が無い' };
    else if (measurementHosts === null) { unchecked.push('csp-hosts'); uncheckedWhy['csp-hosts'] = `CSP が宣言されている（${[...new Set(policies.map((p) => p.source))].join('・')}）が、計測ホストの宣言を渡していない。--measurement-hosts <outline の measurement.hosts をカンマ区切り。無ければ none> を足す。確かめていない（合格にしない）`; }
    else if (measurementHosts.length === 0) checks['csp-hosts'] = { ok: true, detail: `CSP は宣言されているが、計測ホストの宣言が無い（none）。許すホストを照らす対象が無い` };
    else {
      const blocked = [];
      for (const host of measurementHosts) for (const p of policies) { const r = policyAllowsHost(p.policy, host); if (!r.allowed) blocked.push(`${host}（${p.source}: ${r.checked.join('・')}）`); }
      checks['csp-hosts'] = { ok: blocked.length === 0, detail: blocked.length
        ? `CSP が宣言した計測ホストを塞いでいる ${blocked.length} 件: ${blocked.join(', ')}（script-src・connect-src・img-src のどれにも載っていない。本番ではタグが動かない）`
        : `宣言した計測ホスト ${measurementHosts.length} 件を、CSP（${[...new Set(policies.map((p) => p.source))].join('・')}）が塞いでいない（script-src・connect-src・img-src のどれかで許す。どの種類に使うかまでは見ていない）` };
    }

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
  return { page: pageRel, checks, references, fonts, links: extra.links, head_meta: extra.headMeta, tracked: extra.tracked, unchecked, unchecked_why: uncheckedWhy, ok };
}

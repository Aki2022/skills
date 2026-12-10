// deploy_lib.mjs — 配信ビルドの出力（deploy output）に、ページが参照するファイルがそろっているか。ブラウザもネットワークも使わない。
//   localReferences   ページ（と、手元の CSS を再帰的に）が参照する手元のファイルの、出力の根からの相対パス
//   walkReferences    同じものを、参照元つきで
//   checkDeployLayout 出力の中に、ページ・参照するファイルがあるか／自前のフォントが固定環境の pin と同じ中身か
// 規則（references/outline-check.md の「配信ビルドの出力を確かめる」）：確かめるのはソースの木ではなく配信される形。
// ファイルでない参照（外のホスト・data:・#片・mailto: などのスキーム・`<a>` の行き先）は数えない。根からの絶対パス（/x）は出力の根に解く。
import { readFileSync, realpathSync, statSync, existsSync } from 'node:fs';
import { createHash } from 'node:crypto';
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

export function checkDeployLayout({ outDir, pagePath, environmentPath = null }) {
  if (!existsSync(outDir) || !statSync(outDir).isDirectory()) throw new DeployInputError(`配信ビルドの出力フォルダが無い: ${outDir}`);
  const pageRel = posix.normalize(pagePath.split(sep).join('/')).replace(/^\.\//, '');
  const checks = {};
  const pageState = fileState(outDir, pageRel);
  checks.page = { ok: pageState === 'ok', detail: pageState === 'ok' ? `ページ ${pageRel} が出力にある` : `ページ ${pageRel} が出力に無い（${pageState}）。配信されるのは出力の中だけ` };
  const references = { total: 0, missing: [] };
  const fonts = { checked: 0, mismatched: [], pinned: 0 };
  const unchecked = [];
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
    } else unchecked.push('fonts-bytes');
  } else {
    checks.references = { ok: false, detail: 'ページが出力に無いので、参照を歩けない' };
  }
  const ok = Object.values(checks).every((c) => c.ok) && unchecked.length === 0;
  return { page: pageRel, checks, references, fonts, unchecked, ok };
}

// brand_source.mjs — どのブランドの核でページを作ったか、その色がページに使われている色と合うか。ブラウザを使わない。
//   resolveBrandCore   repo の核の記録 → repo の提案 → 作業フォルダの案（カンプから起こしたもの）の順で、使う核を決める（置き場は own-design-author の layer-paths）
//   allowedColours     token（解決済みマニフェストと DTCG の token）と、決めた核が指す token の色の集合
//   colourLiterals / normaliseColour   custom property の値から色の書き方を取り出し、比べられる形にそろえる
// 読めないものは黙って推測せず InputError（outline_check では exit 2）。
import { readFileSync, existsSync, readdirSync, statSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { InputError, blankQuoted } from './outline_lib.mjs';
import { layerPath, layerRel } from '../../own-design-author/scripts/layer_paths.mjs';

const fail = (msg) => { throw new InputError(msg); };

// ------------------------------------------------------------------ 色をそろえる

const clamp = (n, lo, hi) => Math.min(hi, Math.max(lo, n));
const h2 = (n) => Math.round(clamp(n, 0, 255)).toString(16).padStart(2, '0');
const withAlpha = (r, g, b, a) => `#${h2(r)}${h2(g)}${h2(b)}${a >= 0.9995 ? '' : h2(a * 255)}`;

function num(tok) {
  const t = tok.trim();
  if (t.endsWith('%')) return { v: parseFloat(t) / 100, pct: true };
  return { v: parseFloat(t), pct: false };
}

function hslToRgb(h, s, l) {
  const a = s * Math.min(l, 1 - l);
  const f = (n) => { const k = (n + h / 30) % 12; return l - a * Math.max(-1, Math.min(k - 3, 9 - k, 1)); };
  return [f(0) * 255, f(8) * 255, f(4) * 255];
}

export function normaliseColour(lit) {
  const s = lit.trim().toLowerCase();
  let m = /^#([0-9a-f]{3,8})$/.exec(s);
  if (m) {
    const x = m[1];
    if (x.length === 3 || x.length === 4) {
      const [r, g, b, a] = [...x].map((c) => parseInt(c + c, 16));
      return withAlpha(r, g, b, a === undefined ? 1 : a / 255);
    }
    if (x.length === 6 || x.length === 8) {
      const [r, g, b] = [0, 2, 4].map((i) => parseInt(x.slice(i, i + 2), 16));
      return withAlpha(r, g, b, x.length === 8 ? parseInt(x.slice(6, 8), 16) / 255 : 1);
    }
    return `raw:${s}`;
  }
  m = /^(rgba?|hsla?)\(([^)]*)\)$/.exec(s);
  if (m) {
    const parts = m[2].replace(/[,/]/g, ' ').trim().split(/\s+/);
    if (parts.length === 3 || parts.length === 4) {
      const alpha = parts[3] === undefined ? 1 : (() => { const n = num(parts[3]); return n.pct ? n.v : n.v; })();
      if (m[1].startsWith('rgb')) {
        const c = parts.slice(0, 3).map((p) => { const n = num(p); return n.pct ? n.v * 255 : n.v; });
        if (c.every(Number.isFinite) && Number.isFinite(alpha)) return withAlpha(c[0], c[1], c[2], alpha);
      } else {
        const hue = parseFloat(parts[0]);
        const sat = num(parts[1]).v, lig = num(parts[2]).v;
        if ([hue, sat, lig, alpha].every(Number.isFinite)) { const [r, g, b] = hslToRgb(((hue % 360) + 360) % 360, sat, lig); return withAlpha(r, g, b, alpha); }
      }
    }
  }
  return `raw:${s.replace(/\s+/g, '')}`;
}

const NAMED_COLOURS = new Set('black white red green blue yellow orange purple pink gray grey silver gold navy teal maroon olive lime aqua fuchsia cyan magenta brown beige ivory tan'.split(' '));

// custom property の値の中の、色の書き方（16 進・色の関数・色の名前そのもの）。var() と transparent・currentColor は色の書き直しではない。
export function colourLiterals(value) {
  const v = blankQuoted(value);
  const out = [];
  for (const m of v.matchAll(/#(?:[0-9a-fA-F]{8}|[0-9a-fA-F]{6}|[0-9a-fA-F]{3,4})(?![0-9a-zA-Z_-])/g)) out.push(m[0]);
  for (const m of v.matchAll(/(?<![A-Za-z0-9_-])(rgba?|hsla?|hwb|lab|lch|oklab|oklch|color|device-cmyk)\(/gi)) {
    let depth = 1, i = m.index + m[0].length;
    for (; i < v.length && depth > 0; i++) { if (v[i] === '(') depth++; else if (v[i] === ')') depth--; }
    out.push(v.slice(m.index, i));
  }
  if (out.length === 0 && NAMED_COLOURS.has(v.trim().toLowerCase())) out.push(v.trim());
  return out;
}

// ------------------------------------------------------------------ 核と token を読む

const readJson = (p) => { try { return JSON.parse(readFileSync(p, 'utf8')); } catch (e) { return fail(`${p} を JSON として読めない（${e.code ?? String(e.message).split('\n')[0]}）`); } };

function hexesOfValue(v) {
  if (typeof v === 'string') return colourLiterals(v);
  if (v && typeof v === 'object') {
    if (typeof v.hex === 'string') return [v.hex];
    if (Array.isArray(v.components) && v.components.length >= 3 && (v.colorSpace ?? 'srgb') === 'srgb') {
      const c = v.components.slice(0, 3).map((x) => x * 255);
      return [withAlpha(c[0], c[1], c[2], typeof v.alpha === 'number' ? v.alpha : 1)];
    }
  }
  return [];
}

// DTCG の token ファイル（$type・$value か type・value。group の $type は下へ引き継ぐ）から、色の値を取る。
export function coloursOfTokenFile(path) {
  const found = [];
  const walk = (node, inherited) => {
    if (!node || typeof node !== 'object' || Array.isArray(node)) return;
    const type = node.$type ?? node.type ?? inherited;
    const val = node.$value ?? node.value;
    if (val !== undefined && (type === 'color' || type === undefined)) { for (const h of hexesOfValue(val)) found.push(h); }
    for (const [k, v] of Object.entries(node)) if (!k.startsWith('$') && typeof v === 'object') walk(v, node.$type ?? inherited);
  };
  walk(readJson(path), undefined);
  return found;
}

// 解決済みマニフェスト（layer-paths の `resolved` の web.json）の色：css_variables のうち色のもの、と palette.color。
export function coloursOfManifest(path) {
  const m = readJson(path);
  const found = [];
  for (const v of Object.values(m.css_variables ?? {})) if (typeof v === 'string') found.push(...colourLiterals(v));
  for (const v of m.palette?.color ?? []) if (typeof v === 'string') found.push(...colourLiterals(v));
  return found;
}

const tokenFilesIn = (dir) => (existsSync(dir) && statSync(dir).isDirectory()
  ? readdirSync(dir).filter((f) => f.endsWith('.tokens.json')).sort().map((f) => join(dir, f)) : []);

const sameText = (a, b) => readFileSync(a, 'utf8').replace(/\s+$/gm, '').trim() === readFileSync(b, 'utf8').replace(/\s+$/gm, '').trim();

// 順は playbooks/persuade.md の 2：記録 → 提案 → 作業フォルダの案（カンプから起こしたもの）→ 無い。
// 返すもの：source（record・proposal・derived・none）、使った核のファイル、色を読む token のファイル、problems（順を守っていない所）。
export function resolveBrandCore(repoDir, workDir) {
  const repo = resolve(repoDir);
  if (!existsSync(repo) || !statSync(repo).isDirectory()) fail(`--repo の dir が無い: ${repoDir}`);
  const design = layerPath(repo, 'design_dir');
  const work = workDir ? resolve(workDir) : null;
  const record = layerPath(repo, 'brand_core');
  const proposal = layerPath(repo, 'brand_core_proposal');
  const workCore = work ? join(work, 'brand-core.yaml') : null;
  const manifest = join(layerPath(repo, 'resolved'), 'web.json');
  const tokenFiles = tokenFilesIn(join(design, 'tokens'));
  const problems = [];
  let source, core, coreTokens = [];
  if (existsSync(record)) { source = 'record'; core = record; }
  else if (existsSync(proposal)) { source = 'proposal'; core = proposal; coreTokens = tokenFilesIn(dirname(proposal)); }
  else if (workCore && existsSync(workCore)) { source = 'derived'; core = workCore; coreTokens = tokenFilesIn(work).filter((f) => f.endsWith('brand-core.tokens.json')); }
  else { source = 'none'; core = null; }
  // repo に核があるのに、作業フォルダで別の核を起こしていないか（カンプから新しい核を起こすのは、repo に核が無いときだけ）
  if ((source === 'record' || source === 'proposal') && workCore && existsSync(workCore) && !sameText(workCore, core)) {
    problems.push(`repo に核がある（${layerRel(source === 'record' ? 'brand_core' : 'brand_core_proposal')}）のに、作業フォルダに内容の違う brand-core.yaml がある（別の核を起こしている）`);
  }
  if (source === 'record' && work) {
    const workTokens = tokenFilesIn(work).filter((f) => f.endsWith('brand-core.tokens.json'));
    if (workTokens.length) problems.push('repo に核の記録があるのに、作業フォルダに提案値の token（brand-core.tokens.json）がある（新しい色を起こしている）');
  }
  // 色の出どころ：repo の token（解決済みマニフェストと tokens/）か、核の token のファイル（提案の proposals/brand-core.tokens.json・作業フォルダの案）。
  // 同じ色が両方にあれば repo の token とする（提案の色が既に repo の token にあるとき、提案の token ファイルは無い）。
  const colours = new Set();
  const places = new Map();
  const read = [];
  const take = (list, place) => list.forEach((c) => { const n = normaliseColour(c); colours.add(n); if (!places.has(n)) places.set(n, place); });
  if (existsSync(manifest)) { take(coloursOfManifest(manifest), 'repo_tokens'); read.push('解決済みマニフェスト'); }
  for (const f of tokenFiles) { take(coloursOfTokenFile(f), 'repo_tokens'); read.push(f.slice(repo.length + 1)); }
  for (const f of coreTokens) { take(coloursOfTokenFile(f), 'core_tokens_file'); read.push(work && f.startsWith(work + '/') ? `（作業フォルダ）${f.slice(work.length + 1)}` : f.slice(repo.length + 1)); }
  const coreLabel = { record: 'brand-core.yaml', proposal: 'proposals/brand-core.yaml', derived: '（作業フォルダ）brand-core.yaml', none: null }[source];
  return { source, core: coreLabel, read, colours, places, problems, proposalTokensMissing: source === 'proposal' && coreTokens.length === 0, coreTokensFile: coreTokens.length > 0 };
}

// fonts_source.mjs — デザインが指す web フォントを、build folder に自前で置いているか。ブラウザを使わない。
//   requiredWebFonts   repo の固定環境（render-environment.json の fonts と remote_fonts.families）が名指しする family と、repo にあるファイル
//   declaredFaces      ページの CSS（<style>・手元の <link rel=stylesheet>）の @font-face：family と、読めるファイル
//   checkFonts         1 つずつ：自前で置いた／repo のファイルを写していない（失格）／ファイルが無い＝逸脱（facts.fonts に「提案：」で残っていれば記録、無ければ失格）
// repo にファイルがある書体は、ファイルの中身（sha256）で照らす（固定環境の family 名は実フォントの名前で、@font-face の名前と違うことがある）。
// repo にファイルが無い書体だけ、@font-face の family 名で照らす。
// 規則（references/outline-check.md）：フォントは build folder に自前で置く。ホスト指定のフォントでファイルが repo に無いときは、
// 黙って別の書体に置き換えず、ledger の fonts.deviations に記録し、facts.fonts の「提案：」でオーナー・design への質問にする。
import { readFileSync, existsSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { dirname, resolve } from 'node:path';
import { layerPath } from '../../own-design-author/scripts/layer_paths.mjs';
import { factState } from './gate_lib.mjs';

const readJson = (p) => { try { return JSON.parse(readFileSync(p, 'utf8')); } catch { return null; } };

const sha = (path) => createHash('sha256').update(readFileSync(path)).digest('hex');

export function requiredWebFonts(repoDir) {
  const envPath = layerPath(repoDir, 'render_environment');
  const env = existsSync(envPath) ? readJson(envPath) : null;
  if (!env) return [];
  const byFamily = new Map();
  const entry = (family) => { if (!byFamily.has(family)) byFamily.set(family, { family, local: null, shas: new Set() }); return byFamily.get(family); };
  for (const f of env.fonts ?? []) {
    if (typeof f?.family !== 'string') continue;
    const e = entry(f.family);
    if (typeof f.path === 'string' && existsSync(resolve(repoDir, f.path))) { e.local ??= f.path; e.shas.add(sha(resolve(repoDir, f.path))); }
  }
  for (const fam of env.remote_fonts?.families ?? []) if (typeof fam === 'string') entry(fam);
  return [...byFamily.values()];
}

const isRemote = (u) => /^(?:[a-z][a-z0-9+.-]*:|\/\/)/i.test(u) && !/^data:/i.test(u) && !/^file:/i.test(u);

export function declaredFaces(html, pageDir) {
  const sheets = [];
  for (const m of html.matchAll(/<style\b[^>]*>([\s\S]*?)<\/style>/gi)) sheets.push({ css: m[1], dir: pageDir });
  for (const t of html.matchAll(/<link\b[^>]*>/gi)) {
    if (!/rel\s*=\s*["']?stylesheet/i.test(t[0])) continue;
    const href = /href\s*=\s*["']([^"']+)["']/i.exec(t[0])?.[1];
    if (!href || isRemote(href)) continue;
    const p = resolve(pageDir, href.split(/[?#]/)[0]);
    if (existsSync(p)) sheets.push({ css: readFileSync(p, 'utf8'), dir: dirname(p) });
  }
  const faces = [];
  for (const { css, dir } of sheets) {
    for (const m of css.replace(/\/\*[\s\S]*?\*\//g, '').matchAll(/@font-face\s*\{([^}]*)\}/gi)) {
      const family = /font-family\s*:\s*(["']?)([^;"'}]+)\1/i.exec(m[1])?.[2]?.trim();
      if (!family) continue;
      const urls = [...m[1].matchAll(/url\(\s*(["']?)([^"')]+)\1\s*\)/gi)].map((u) => u[2].trim());
      const files = urls.filter((u) => !/^data:/i.test(u) && !isRemote(u)).map((u) => resolve(dir, u.split(/[?#]/)[0])).filter((p) => existsSync(p));
      const inline = urls.some((u) => /^data:/i.test(u));
      faces.push({ family, urls: urls.length, local: inline || files.length > 0, files, remote: urls.filter(isRemote).length });
    }
  }
  return faces;
}

export function checkFonts({ repoDir, html, pageDir, factFonts, failedFonts = [] }) {
  const required = requiredWebFonts(repoDir);
  const faces = declaredFaces(html, pageDir);
  const selfHosted = [], deviations = [], problems = [];
  const state = factState(factFonts);
  for (const r of required) {
    const hosted = r.shas.size
      ? faces.some((f) => f.files.some((p) => { try { return r.shas.has(sha(p)); } catch { return false; } }))
      : faces.some((f) => f.family.toLowerCase() === r.family.toLowerCase() && f.local);
    if (hosted) { selfHosted.push(r.family); continue; }
    if (r.local) { problems.push(`「${r.family}」を build folder に自前で置いていない（@font-face が無いか、指すファイルが無い）。repo の ${r.local} を build folder に写して @font-face で読む`); continue; }
    if (state === 'open') { deviations.push(r.family); continue; }
    problems.push(`「${r.family}」はデザインが指す web フォントだが、ファイルが repo に無い。黙って別の書体に置き換えない：ledger の fonts.deviations に記録し、outline の facts.fonts に「提案：…」でオーナー・design への質問を書く（今は facts.fonts が ${state}）`);
  }
  if (failedFonts.length) problems.push(`フォントの読み込みに失敗: ${[...new Set(failedFonts)].slice(0, 3).join(', ')}（失敗した読み込みのある描画は無効）`);
  return { required: required.map((r) => r.family), self_hosted: selfHosted, deviations, problems };
}

#!/usr/bin/env node
// judging_kit.mjs — 審査を同じ材料で回すための道具（references/judging.md）。
//
//   node judging_kit.mjs render <playwright の dir か auto> <page.html> <out-dir> [--ledger ledger.json] [--repo <repo>] [--slice <px>]
//       調整役が 1 度だけ、この skill の描画（file: の URL。サーバーは立てない＝ポートがぶつかって別のサイトを採点することが無い）で、
//       1280px と 375px のスクリーンショットを縦に切って out-dir に置く（pc-01.png … sp-01.png …）。あわせて identity.json（題名・最初の見出し・
//       ページの sha256 と、それをつないだ 1 行 `line`）を書く。審査員全員に同じ画像と同じ `line` を渡し、返事に `identity_line` で写させる。
//       画像・フォントの読み込みが 1 つでも失敗した描画は無効（VOID.json を書き、画像は出さない。exit 2）。
//       --ledger の judging が blocked（不合格・未測定）なら始めない（exit 2）。diagnosis-only（draft）なら mode に残す。
//   node judging_kit.mjs verify <identity.json> <返事.json>...
//       各審査員の返事の identity_line が identity.json の line と同じか。違えば、その審査は無効（exit 1）。
//   node judging_kit.mjs decide <scores.json>
//       役ごとの採点から合否を決める。合格には、役ごとに 2 回の採点が 1 点（総得点）以内で並ぶこと。離れていれば 3 回目を求め、3 回の中央値で決める。
//       線は assets/thresholds.json。mode が diagnosis-only（draft）なら、結果の行は draft（合格・不合格を付けない）。
// 終了コード：0 続けてよい（render 成功・echo 一致・合格か draft）／1 無効・不合格・採点が足りない／2 入力エラー・描画が無効・審査を始められない。
import { readFileSync, writeFileSync, existsSync, mkdirSync, readdirSync, unlinkSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { basename, dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { InputError } from './outline_lib.mjs';
import { loadChromium, PW_HELP } from './pw_loader.mjs';

const say = (s = '') => process.stderr.write(s + '\n');
const out = (s = '') => process.stdout.write(s + '\n');
const HERE = dirname(fileURLToPath(import.meta.url));
const norm = (s) => (s ?? '').replace(/\s+/g, ' ').trim();
const readJson = (p, what) => { try { return JSON.parse(readFileSync(p, 'utf8')); } catch (e) { throw new InputError(`${what}を読めない: ${basename(p)}（${e.code ?? 'JSON ではない'}）`); } };

// ------------------------------------------------------------------ render

async function drawOnce(browser, url, width, height, sliceH, files, prefix) {
  const page = await browser.newPage({ viewport: { width, height } });
  const failed = [];
  await page.route('**/*', (r) => {
    const u = r.request().url();
    if (/^(file|data|blob|about):/i.test(u)) return r.continue();
    if (['image', 'font', 'stylesheet'].includes(r.request().resourceType())) failed.push(`外へのリクエスト ${u.slice(0, 80)}`);
    return r.abort();
  });
  page.on('requestfailed', (req) => {
    if (/^file:/i.test(req.url()) && ['image', 'font', 'stylesheet'].includes(req.resourceType())) failed.push(`${req.resourceType()} ${basename(new URL(req.url()).pathname)} を読めない`);
  });
  await page.goto(url, { waitUntil: 'load' });
  const probe = await page.evaluate(async () => {
    await Promise.all([...document.images].map((i) => { i.loading = 'eager'; return i.decode().then(() => 1, () => 0); }));
    await document.fonts.ready;
    return {
      title: document.title ?? '',
      h1: (document.querySelector('h1')?.textContent ?? document.querySelector('h2')?.textContent ?? '').trim(),
      badImages: [...document.images].filter((i) => !(i.complete && i.naturalWidth > 0)).map((i) => (i.getAttribute('src') ?? '').slice(0, 60)),
      badFonts: [...document.fonts].filter((f) => f.status === 'error').map((f) => f.family),
      height: Math.max(document.documentElement.scrollHeight, document.body?.scrollHeight ?? 0),
    };
  });
  await page.waitForTimeout(300);
  for (const b of probe.badImages) failed.push(`image ${b} を読めない`);
  for (const f of probe.badFonts) failed.push(`font ${f} を読めない`);
  let n = 0;
  if (failed.length === 0) {
    for (let y = 0; y < probe.height; y += sliceH) {
      n++;
      const h = Math.min(sliceH, probe.height - y);
      const png = await page.screenshot({ fullPage: true, clip: { x: 0, y, width, height: h } });
      files.push([`${prefix}-${String(n).padStart(2, '0')}.png`, png]);
    }
  }
  await page.close();
  return { probe, failed: [...new Set(failed)], slices: n };
}

async function runRender(pos, opt) {
  if (pos.length !== 3) throw new InputError('使い方: node judging_kit.mjs render <playwright の dir か auto> <page.html> <out-dir> [--ledger ledger.json] [--repo <repo>] [--slice <px>]');
  const [pwDir, pagePath, outDir] = pos;
  if (!existsSync(pagePath)) throw new InputError(`ページを読めない: ${basename(pagePath)}`);
  const sliceH = opt.slice ? Number(opt.slice) : 1600;
  if (!Number.isInteger(sliceH) || sliceH < 200) throw new InputError('--slice は 200 以上の整数（px）');
  let mode = 'allowed';
  if (opt.ledger) {
    const l = readJson(opt.ledger, '控え');
    if (l.judging === 'blocked') {
      say(`審査を始めない: 控えの judging が blocked（verdict ${l.verdict ?? '?'}）。${l.machine_gate?.unmeasured?.length ? `走っていない必須の検査: ${l.machine_gate.unmeasured.join(', ')}。` : ''}機械の門を緑にしてから（playbooks/persuade.md の 8）`);
      return 2;
    }
    if (l.judging === 'diagnosis-only') mode = 'diagnosis-only';
  }
  mkdirSync(outDir, { recursive: true });
  for (const f of readdirSync(outDir)) if (/^(pc|sp)-\d+\.png$|^identity\.json$|^VOID\.json$/.test(f)) unlinkSync(join(outDir, f));
  const bytes = readFileSync(pagePath);
  const chromium = await loadChromium(pwDir, opt.repo ? resolve(opt.repo) : null);
  let browser;
  try { browser = await chromium.launch(); } catch (e) { throw new InputError(`ブラウザを起動できない: ${String(e.message).split('\n')[0]}。${PW_HELP}`); }
  const url = pathToFileURL(resolve(pagePath)).href;
  const files = [];
  let pc, sp;
  try { pc = await drawOnce(browser, url, 1280, 800, sliceH, files, 'pc'); sp = await drawOnce(browser, url, 375, 700, sliceH, files, 'sp'); }
  finally { await browser.close(); }
  const reasons = [...pc.failed.map((x) => `1280px: ${x}`), ...sp.failed.map((x) => `375px: ${x}`)];
  if (reasons.length) {
    writeFileSync(join(outDir, 'VOID.json'), JSON.stringify({ void: true, reasons }, null, 2) + '\n');
    say(`VOID: 画像・フォントの読み込みに失敗した描画は無効（審査員に渡さない）: ${reasons.slice(0, 4).join(' / ')}`);
    return 2;
  }
  for (const [name, png] of files) writeFileSync(join(outDir, name), png);
  const sha = createHash('sha256').update(bytes).digest('hex');
  const title = norm(pc.probe.title), h1 = norm(pc.probe.h1);
  const identity = { void: false, page: basename(pagePath), title, h1, content_sha256: sha, line: `${title} | ${h1} | ${sha.slice(0, 12)}`, slices: { pc: pc.slices, sp: sp.slices }, mode };
  writeFileSync(join(outDir, 'identity.json'), JSON.stringify(identity, null, 2) + '\n');
  say(`描画 1 回：pc ${pc.slices} 枚・sp ${sp.slices} 枚（${sliceH}px ずつ）。identity: ${identity.line}`);
  say(`全員に同じ画像と、この identity を渡し、返事の identity_line に写させる（node judging_kit.mjs verify）。${mode === 'diagnosis-only' ? '\nmode: diagnosis-only（draft）。結果の行は draft と書く（合否は付けない）。' : ''}`);
  return 0;
}

// ------------------------------------------------------------------ verify

function runVerify(pos) {
  if (pos.length < 2) throw new InputError('使い方: node judging_kit.mjs verify <identity.json> <返事.json>...');
  const ident = readJson(pos[0], 'identity');
  const want = norm(ident.line);
  if (!want) throw new InputError('identity.json に line が無い');
  let bad = 0;
  for (const f of pos.slice(1)) {
    let got = '';
    try { const j = JSON.parse(readFileSync(f, 'utf8')); got = norm(j.identity_line ?? j.identity?.line ?? ''); } catch { got = norm((readFileSync(f, 'utf8').split('\n')[0] ?? '')); }
    if (got === want) out(`OK ${basename(f)}: identity が一致`);
    else { bad++; out(`VOID ${basename(f)}: identity が違う（${got ? `返ってきたのは「${got.slice(0, 80)}」` : 'identity_line が無い'}）。この審査は無効：別のページを見ている`); }
  }
  return bad ? 1 : 0;
}

// ------------------------------------------------------------------ decide

const pct = (s) => (100 * s.total) / s.max;
const median = (xs) => { const a = [...xs].sort((x, y) => x - y); return a[Math.floor(a.length / 2)]; };

export function decideRole(scorings, th) {
  const n = scorings.length;
  if (n === 0) return { need: 'two scorings', total: null };
  if (n === 1) return { need: 'second scoring', total: scorings[0].total, max: scorings[0].max };
  const [a, b] = scorings;
  let used, rule, total;
  if (n === 2 && Math.abs(a.total - b.total) > 1) return { need: 'third scoring', total: null, max: a.max, scorings: [a.total, b.total] };
  if (n === 2) { used = scorings; rule = 'two-within-one-point'; total = (a.total + b.total) / 2; }
  else {
    // 3 回以上：中央値（総得点）。2 回が 1 点以内に並んでいても、3 回目まで取ったなら中央値で決める
    used = scorings; rule = n === 3 ? 'median-of-three' : `median-of-${n}`; total = median(scorings.map((x) => x.total));
  }
  const max = a.max;
  const percent = (100 * total) / max;
  const mustFix = used.reduce((m, x) => m + (x.must_fix ?? 0), 0);
  const minItem = Math.min(...used.map((x) => x.min_item ?? 4));
  const problems = [];
  if (percent < th.judgeMinEach) problems.push(`${percent.toFixed(1)}% が線 ${th.judgeMinEach}% に届かない`);
  if (mustFix > th.criticalMustFixMax) problems.push(`must_fix ${mustFix} 件`);
  if (minItem < 4 * th.itemMinEach / 100) problems.push(`項目の最低 ${minItem} 点が線（${4 * th.itemMinEach / 100} 点）に届かない`);
  return { rule, total, max, percent, must_fix: mustFix, min_item: minItem, ok: problems.length === 0, problems };
}

function runDecide(pos) {
  if (pos.length !== 1) throw new InputError('使い方: node judging_kit.mjs decide <scores.json>');
  const scores = readJson(pos[0], '採点');
  const th = readJson(join(HERE, '..', 'assets', 'thresholds.json'), '合格の線');
  const roles = {};
  for (const [role, list] of Object.entries(scores.roles ?? {})) {
    if (!Array.isArray(list) || list.some((x) => typeof x?.total !== 'number' || typeof x?.max !== 'number' || x.max <= 0)) throw new InputError(`役 ${role} の採点は {total, max} のリストでなければならない`);
    roles[role] = decideRole(list, th);
  }
  const names = Object.keys(roles);
  if (names.length === 0) throw new InputError('採点が 1 役も無い');
  const incomplete = names.filter((r) => roles[r].need);
  let verdict, reasons = [];
  if (incomplete.length) { verdict = 'incomplete'; reasons = incomplete.map((r) => `${r}: ${roles[r].need}が要る`); }
  else {
    const avg = names.reduce((s, r) => s + roles[r].percent, 0) / names.length;
    for (const r of names) if (!roles[r].ok) reasons.push(`${r}: ${roles[r].problems.join('・')}`);
    if (avg < th.judgeAvgMin) reasons.push(`平均 ${avg.toFixed(1)}% が線 ${th.judgeAvgMin}% に届かない`);
    const unclear = scores.reader?.unclear;
    if (typeof unclear === 'number' && unclear > th.freshReaderUnclearMax) reasons.push(`初見の読者の「分からない」が ${unclear} 節`);
    verdict = reasons.length ? 'fail' : 'pass';
  }
  const mode = scores.mode ?? 'allowed';
  // draft（事実が決まっていない）の間は、合否を付けない。診断として理由は残す。
  const shown = mode === 'diagnosis-only' && verdict !== 'incomplete' ? 'draft' : verdict;
  out(JSON.stringify({ verdict: shown, diagnosis: mode === 'diagnosis-only' ? { would_be: verdict, reasons } : undefined, roles, reasons: mode === 'diagnosis-only' ? [] : reasons }, null, 2));
  say(`結果: ${shown}${reasons.length ? `（${reasons.join('／')}）` : ''}`);
  return shown === 'pass' || shown === 'draft' ? 0 : 1;
}

// ------------------------------------------------------------------ main

function parseArgs(argv) {
  const pos = [], opt = {};
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '--ledger' || a === '--repo' || a === '--slice') { if (i + 1 >= argv.length) throw new InputError(`${a} に値が要る`); opt[a.slice(2)] = argv[++i]; }
    else if (a.startsWith('--')) throw new InputError(`知らないオプション ${a}`);
    else pos.push(a);
  }
  return { pos, opt };
}

if (process.argv[1] && fileURLToPath(import.meta.url) === process.argv[1]) {
  try {
    const [sub, ...rest] = process.argv.slice(2);
    const { pos, opt } = parseArgs(rest);
    if (sub === 'render') process.exitCode = await runRender(pos, opt);
    else if (sub === 'verify') process.exitCode = runVerify(pos);
    else if (sub === 'decide') process.exitCode = runDecide(pos);
    else throw new InputError('使い方: node judging_kit.mjs render|verify|decide …（先頭のコメント）');
  } catch (e) {
    if (e instanceof InputError) { say(`入力エラー: ${e.message}`); process.exitCode = 2; }
    else { say(`想定外のエラー: ${e.stack ?? e}`); process.exitCode = 2; }
  }
}

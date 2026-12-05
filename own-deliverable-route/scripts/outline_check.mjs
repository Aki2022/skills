#!/usr/bin/env node
// outline_check.mjs — outline と、組んだページを機械で突き合わせて、控え（ledger）を書き出す。
//
//   node outline_check.mjs <playwright の dir> <outline.yaml> <page.html> [--ledger out.json] [--types <型の dir>]
//   node outline_check.mjs --diff <ledgerA.json> <ledgerB.json>
//
// <playwright の dir> は node_modules/playwright を持つ dir（呼ぶ側が渡す。ここでは決めない）。
// 終了コード：0 合格／1 検査に落ちた／2 入力エラー（ファイルが無い・型が無い・outline が読めない・節の印が 0 件 など。合格にしない）。
// 控えは --ledger があればそのファイルへ、無ければ標準出力へ。人が読む報告は標準エラーへ。
import { createRequire } from 'node:module';
import { readFileSync, writeFileSync, existsSync } from 'node:fs';
import { dirname, join, resolve, basename } from 'node:path';
import { pathToFileURL } from 'node:url';
import { InputError, loadOutline, loadTypeSections, expectedSections, scanColours, diffLedgers, DEFAULT_TYPES_DIR } from './outline_lib.mjs';

const say = (s = '') => process.stderr.write(s + '\n');

function parseArgs(argv) {
  const pos = [], opt = {};
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '--diff') opt.diff = true;
    else if (a === '--ledger' || a === '--types') { if (i + 1 >= argv.length) throw new InputError(`${a} に値が要る`); opt[a.slice(2)] = argv[++i]; }
    else if (a.startsWith('--')) throw new InputError(`知らないオプション ${a}`);
    else pos.push(a);
  }
  return { pos, opt };
}

function readLedger(p) {
  let text;
  try { text = readFileSync(p, 'utf8'); } catch (e) { throw new InputError(`控えを読めない: ${basename(p)}（${e.code ?? e.message}）`); }
  try { return JSON.parse(text); } catch { throw new InputError(`控えが JSON ではない: ${basename(p)}`); }
}

function runDiff(pos) {
  if (pos.length !== 2) throw new InputError('使い方: node outline_check.mjs --diff <ledgerA.json> <ledgerB.json>');
  const [a, b] = pos.map(readLedger);
  const d = diffLedgers(a, b);
  const out = (s) => process.stdout.write(s + '\n');
  out(`比較: A=${a.id}  B=${b.id}`);
  const row = (name, differs) => out(`  ${name}: ${differs ? '違う' : '同じ'}`);
  row('message（主のメッセージ）', d.axes.message);
  row('sections.order（節の順）', d.axes['sections.order']);
  row('sections.presence（節の有無）', d.axes['sections.presence']);
  row('action.label（行動の文言）', d.axes['action.label']);
  out(`B が宣言した変更（variant.changes）: [${d.declared.join(', ')}]`);
  for (const w of d.warnings) out(`警告: ${w}`);
  if (d.undeclared.length) {
    out(`宣言していない違いあり: ${d.undeclared.join(', ')}`);
    return 1;
  }
  out(Object.values(d.axes).some(Boolean) ? '違いは宣言した軸だけ' : '違いなし（3 つの軸とも同じ）');
  return 0;
}

const norm = (s) => (s ?? '').replace(/\s+/g, ' ').trim();
const head = (s, n = 40) => norm(s).slice(0, n);

async function measure(browser, url, width, height) {
  const page = await browser.newPage({ viewport: { width, height } });
  const external = [], failedImages = [];
  await page.route('**/*', (r) => {
    const u = r.request().url();
    if (/^(file|data|blob|about):/i.test(u)) return r.continue();
    external.push(u);
    return r.abort();
  });
  page.on('requestfailed', (req) => { if (req.resourceType() === 'image' && /^file:/i.test(req.url())) failedImages.push(basename(new URL(req.url()).pathname)); });
  await page.goto(url, { waitUntil: 'load' });
  await page.waitForTimeout(400);
  const dom = await page.evaluate(async () => {
    const sectionOf = (e) => e.closest('[data-section]')?.getAttribute('data-section') ?? null;
    const text = (e) => (e.tagName === 'INPUT' ? e.value : e.textContent ?? '');
    const visible = (e) => {
      const r = e.getBoundingClientRect();
      const v = typeof e.checkVisibility === 'function' ? e.checkVisibility({ checkOpacity: true, checkVisibilityCSS: true }) : true;
      return v && r.width > 0 && r.height > 0;
    };
    const imgs = [...document.images];
    await Promise.all(imgs.map((i) => { i.loading = 'eager'; return i.decode().then(() => 1, () => 0); }));
    return {
      overflow: Math.max(document.documentElement.scrollWidth, document.body ? document.body.scrollWidth : 0) - window.innerWidth,
      images: imgs.map((i) => ({ src: i.getAttribute('src') ?? '', ok: i.complete && i.naturalWidth > 0 })),
      sections: [...document.querySelectorAll('[data-section]')].map((e) => e.getAttribute('data-section')),
      actions: [...document.querySelectorAll('[data-action]')].map((e) => ({ id: e.getAttribute('data-action'), label: text(e), section: sectionOf(e), visible: visible(e) })),
      proofs: [...document.querySelectorAll('[data-proof]')].map((e) => ({ section: sectionOf(e), text: text(e), source: e.getAttribute('data-proof') })),
      proposals: [...document.querySelectorAll('[data-proposal]')].map((e) => ({ section: sectionOf(e), text: text(e) })),
      samples: [...document.querySelectorAll('[data-sample]')].map((e) => ({ section: sectionOf(e), text: text(e) })),
    };
  });
  await page.close();
  return { ...dom, external, failedImages };
}

async function runCheck(pos, opt) {
  if (pos.length !== 3) throw new InputError('使い方: node outline_check.mjs <playwright の dir> <outline.yaml> <page.html> [--ledger out.json]');
  const [pwDir, outlinePath, pagePath] = pos;
  const outline = loadOutline(outlinePath);
  const type = loadTypeSections(outline.type, opt.types ? resolve(opt.types) : DEFAULT_TYPES_DIR);
  const expected = expectedSections(type, outline.sections);
  if (!existsSync(pagePath)) throw new InputError(`ページを読めない: ${basename(pagePath)}`);
  const html = readFileSync(pagePath, 'utf8');

  let chromium;
  try {
    const req = createRequire(join(resolve(pwDir), 'node_modules', '/'));
    ({ chromium } = req('playwright'));
  } catch (e) { throw new InputError(`playwright を読めない（${pwDir}/node_modules/playwright）: ${String(e.message).split('\n')[0]}`); }
  let browser;
  try { browser = await chromium.launch(); } catch (e) { throw new InputError(`ブラウザを起動できない: ${String(e.message).split('\n')[0]}`); }
  const url = pathToFileURL(resolve(pagePath)).href;
  let wide, narrow;
  try {
    wide = await measure(browser, url, 1280, 800);
    narrow = await measure(browser, url, 375, 700);
  } finally { await browser.close(); }

  if (wide.sections.length === 0) throw new InputError('節の印（data-section）が 1 つも無い。印の無いページは検査できない（合格にしない）');

  const warnings = [...outline.warnings, ...expected.warnings];
  const checks = {};
  const record = (key, ok, detail) => { checks[key] = { ok, detail }; };

  // 1. 節がそろっていて、順が合う
  const got = wide.sections;
  const missing = expected.ids.filter((s) => !got.includes(s));
  const extra = got.filter((s) => !expected.ids.includes(s));
  const dup = got.filter((s, i) => got.indexOf(s) !== i);
  const common = (xs, ys) => xs.filter((x) => ys.includes(x));
  const orderOk = JSON.stringify(common(got, expected.ids)) === JSON.stringify(common(expected.ids, got));
  const problems = [];
  if (missing.length) problems.push(`無い: ${missing.join(', ')}`);
  if (extra.length) problems.push(`余計: ${extra.join(', ')}`);
  if (dup.length) problems.push(`重複: ${[...new Set(dup)].join(', ')}`);
  if (!orderOk) problems.push(`順が違う（ページ: ${got.join(' > ')}／あるべき: ${expected.ids.join(' > ')}）`);
  record('sections', problems.length === 0, problems.length ? problems.join('／') : `${got.length} 節がそろい、順も合う`);

  // 2. 主の行動
  const mine = (m) => m.actions.filter((a) => a.id === outline.action.id);
  const countOf = (m) => mine(m).filter((a) => a.section !== null && a.visible).length;
  const labels = [...new Set(mine(wide).concat(mine(narrow)).map((a) => norm(a.label)))];
  const wrong = labels.filter((l) => l !== norm(outline.action.label));
  const aProblems = [];
  if (countOf(wide) < type.minActions) aProblems.push(`1280px で見える主の行動が ${countOf(wide)} か所（${type.minActions} 以上。ヘッダー＝節の印の外は数えない）`);
  if (countOf(narrow) < type.minActions) aProblems.push(`375px で見える主の行動が ${countOf(narrow)} か所（${type.minActions} 以上）`);
  if (wrong.length) aProblems.push(`文言が action.label「${outline.action.label}」と違う: ${wrong.map((l) => `「${l}」`).join(', ')}`);
  record('action', aProblems.length === 0, aProblems.length ? aProblems.join('／') : `主の行動 ${countOf(wide)} か所（1280px）・${countOf(narrow)} か所（375px）、文言「${outline.action.label}」`);
  const otherActions = [...new Set(wide.actions.map((a) => a.id).filter((id) => id !== outline.action.id))];
  if (otherActions.length) warnings.push(`outline に無い行動の id がある: ${otherActions.join(', ')}（数えない。軽い行動なら outline に書く）`);

  // 3. 横のはみ出し
  const over = [];
  if (wide.overflow > 0) over.push(`1280px で ${wide.overflow}px`);
  if (narrow.overflow > 0) over.push(`375px で ${narrow.overflow}px`);
  record('overflow', over.length === 0, over.length ? `横にはみ出す: ${over.join('・')}` : '1280px・375px とも、はみ出し 0');

  // 4. 画像
  const bad = [...new Set([...wide.images, ...narrow.images].filter((i) => !i.ok).map((i) => i.src.slice(0, 60)).concat(wide.failedImages, narrow.failedImages))];
  record('images', bad.length === 0, bad.length ? `読み込めない画像: ${bad.join(', ')}` : `画像 ${wide.images.length} 枚すべて読み込めた`);

  // 5. 外のネットワーク
  const ext = [...new Set([...wide.external, ...narrow.external])];
  record('network', ext.length === 0, ext.length ? `外へのリクエスト ${ext.length} 件: ${ext.slice(0, 3).map((u) => u.slice(0, 80)).join(', ')}` : '外へのリクエスト 0');

  // 6. data-proof の中身
  const emptyProofs = wide.proofs.filter((p) => norm(p.source) === '');
  record('proof-nonempty', emptyProofs.length === 0,
    emptyProofs.length ? `data-proof が空: ${emptyProofs.length} 件（${emptyProofs.slice(0, 3).map((p) => `${p.section ?? '節の外'}「${head(p.text, 20)}」`).join(', ')}）` : `data-proof ${wide.proofs.length} 件、すべて中身あり`);
  if (wide.proofs.length === 0) warnings.push('data-proof が 1 件も無い（事実を述べる所に引き先の印が要る）');

  // 7. 色は名前で参照する
  const offenders = scanColours(html, dirname(resolve(pagePath)), basename(pagePath));
  record('colour-by-name', offenders.length === 0,
    offenders.length ? `色の書き直しが ${offenders.length} か所（custom property の定義の外）: ${offenders.slice(0, 5).map((o) => `${o.file}:${o.line} ${o.prop} ${o.literal}`).join(' / ')}${offenders.length > 5 ? ' …' : ''}`
      : '色の書き直しは custom property の定義の中だけ');

  const ok = Object.values(checks).every((c) => c.ok);
  const blockers = { sample: wide.samples.length, proposal: wide.proposals.length };
  const proofSources = [...new Set(wide.proofs.map((p) => norm(p.source)).filter(Boolean))].sort();
  const ledger = {
    id: outline.id, type: outline.type, brand: outline.brand, target: outline.target, tone: outline.tone,
    variant: outline.variant,
    action: outline.action,
    message: outline.message,
    expected_sections: expected.ids,
    sections: wide.sections.map((id, n) => ({ id, order: n + 1 })),
    actions: wide.actions.map((a, n) => ({ id: a.id, label: norm(a.label), section: a.section, visible: { wide: a.visible, narrow: narrow.actions[n]?.visible ?? null } })),
    proofs: wide.proofs.map((p) => ({ section: p.section, text: head(p.text), source: p.source })),
    proof_sources: proofSources,
    proposals: wide.proposals.map((p) => ({ section: p.section, text: head(p.text) })),
    samples: wide.samples.map((p) => ({ section: p.section, text: head(p.text) })),
    counts: { sections: wide.sections.length, actions: wide.actions.length, proofs: wide.proofs.length, proposals: wide.proposals.length, samples: wide.samples.length },
    blockers,
    checks, warnings, ok,
  };

  say(`outline_check: ${outline.id}（型 ${outline.type}、ブランド ${outline.brand ?? '未記入'}）`);
  for (const [k, c] of Object.entries(checks)) say(`${c.ok ? 'OK' : 'NG'} ${k}: ${c.detail}`);
  for (const w of warnings) say(`警告: ${w}`);
  say(`出荷の前に止まるもの: 見本 ${blockers.sample}・提案 ${blockers.proposal}${blockers.sample + blockers.proposal ? '（残っている間は出荷の承認依頼を作らない）' : ''}`);
  const nFail = Object.values(checks).filter((c) => !c.ok).length;
  say(ok ? '結果: 合格' : `結果: 不合格（${nFail} 項目）`);

  const json = JSON.stringify(ledger, null, 2) + '\n';
  if (opt.ledger) writeFileSync(opt.ledger, json); else process.stdout.write(json);
  return ok ? 0 : 1;
}

try {
  const { pos, opt } = parseArgs(process.argv.slice(2));
  process.exitCode = opt.diff ? runDiff(pos) : await runCheck(pos, opt);
} catch (e) {
  if (e instanceof InputError) { say(`入力エラー: ${e.message}`); process.exitCode = 2; }
  else { say(`想定外のエラー: ${e.stack ?? e}`); process.exitCode = 2; }
}

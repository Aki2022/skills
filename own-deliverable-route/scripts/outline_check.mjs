#!/usr/bin/env node
// outline_check.mjs — outline と、組んだページを機械で突き合わせて、控え（ledger）を書き出す。
//
//   node outline_check.mjs <playwright の dir か auto> <outline.yaml> <page.html> [--ledger out.json] [--types <型の dir>] [--repo <repo の root>] [--receipts <receipts.json>]
//   node outline_check.mjs --diff <ledgerA.json> <ledgerB.json>
//
// <playwright の dir> は node_modules/playwright を持つ dir。`auto` なら own-design-author の playwright_runtime.mjs が探す
// （OWN_PLAYWRIGHT_DIR → project → 端末の共通置き場。自動では入れない。決め方は references/outline-check.md）。
// --repo <repo の root>：ブランドの核の出どころと、ページの色が token・核の色だけかを見る。
// --receipts <receipts.json>：必須の検査（pre-build・static-audit・render-measure）の受け取り証（required_runs.mjs record が書く）。
//   ux/design/ のある repo では、受け取り証の無い必須の検査は「未測定」（合格にしない・審査員を立てない）。
//   outline の regulated が規制あり（か、決定が無い・壊れている）なら external-audit も必須（repo に関係なく）。
//   repo 自身の必須 check（repo_checks.mjs run が書く repo-checks の受け取り証）は、出荷の止める項目：今 commit する木（--repo の index の木）の受け取り証が無い・古い・赤・
//   走れなかったなら、ship の行は blocked（repo checks <状態>）。--repo が無ければ確かめようがないので、それも blocked。審査員の前の機械の門（required-runs）には入れない。
// 終了コード：0 合格／1 検査に落ちた／2 入力エラー（ファイルが無い・型が無い・outline が読めない・節の印が 0 件 など。合格にしない）／3 未測定（落ちた検査は無いが、必須の検査が走っていない）。
// 控えは --ledger があればそのファイルへ、無ければ標準出力へ。人が読む報告は標準エラーへ。
import { readFileSync, writeFileSync, existsSync } from 'node:fs';
import { dirname, join, resolve, basename } from 'node:path';
import { pathToFileURL } from 'node:url';
import { InputError, loadOutline, loadTypeSections, expectedSections, scanColours, diffLedgers, checkFacts, DEFAULT_TYPES_DIR } from './outline_lib.mjs';
import { resolveBrandCore, colourLiterals, normaliseColour } from './brand_source.mjs';
import { layerPath, layerRel } from '../../own-design-author/scripts/layer_paths.mjs';
import { draftState, omitNeedsProblems, proofScopeProblems, askFirst, verdictOf, factCheck, shipState, proofRefs, regulatedDecision, measurementDecision } from './gate_lib.mjs';
import { classify, stubFor } from '../../own-design-author/scripts/measurement_hosts.mjs';
import { REQUIRED_RUNS, gateOf, readReceipts, sha256File, advisoryNotes, repoChecksGate, CONTEXTS_NOT_CHECKED_NOTE } from './required_runs.mjs';
import { treeState } from './repo_checks_lib.mjs';
import { checkFonts } from './fonts_source.mjs';
import { heroDecision, keywordMatchAcrossWidths, heroMarkProblems, HERO_MARKS } from './hero_gate.mjs';
import { loadChromium, PW_HELP } from './pw_loader.mjs';
import { repeatedFacts, faqDuplication, faqIsDuplicative, deadActions, ungroundedPromises, rawEmails, FAIL_AT_SECTIONS } from './page_checks.mjs';

const say = (s = '') => process.stderr.write(s + '\n');

function parseArgs(argv) {
  const pos = [], opt = {};
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '--diff') opt.diff = true;
    else if (a === '--ledger' || a === '--types' || a === '--repo' || a === '--receipts') { if (i + 1 >= argv.length) throw new InputError(`${a} に値が要る`); opt[a.slice(2)] = argv[++i]; }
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

// declared: outline の measurement.hosts（宣言が完全なときだけ）。宣言したホストへのリクエストは、ネットワークへ出さず空の応答で返して数える。
// それ以外の外へのリクエストは、止めて external に数える（宣言していない）。
// 測る画面の幅（px）。hero の検査の報告が幅を名指すときも、この 1 つを使う
const VIEWPORT = { wide: 1280, narrow: 375 };

async function measure(browser, url, width, height, declared = new Set()) {
  const page = await browser.newPage({ viewport: { width, height } });
  const external = [], failedImages = [], failedFonts = [], measurementHits = {};
  await page.route('**/*', (r) => {
    const u = r.request().url();
    if (/^(file|data|blob|about):/i.test(u)) return r.continue();
    const c = classify(u, declared);
    if (c.kind === 'declared') {
      measurementHits[c.host] = (measurementHits[c.host] ?? 0) + 1;
      return r.fulfill(stubFor(r.request().resourceType()));
    }
    external.push(u);
    return r.abort();
  });
  page.on('requestfailed', (req) => {
    if (!/^file:/i.test(req.url())) return;
    if (req.resourceType() === 'image') failedImages.push(basename(new URL(req.url()).pathname));
    if (req.resourceType() === 'font') failedFonts.push(basename(new URL(req.url()).pathname));
  });
  await page.goto(url, { waitUntil: 'load' });
  await page.waitForTimeout(400);
  const dom = await page.evaluate(async (heroMarks) => {
    const sectionOf = (e) => e.closest('[data-section]')?.getAttribute('data-section') ?? null;
    const text = (e) => (e.tagName === 'INPUT' ? e.value : e.textContent ?? '');
    const visible = (e) => {
      const r = e.getBoundingClientRect();
      const v = typeof e.checkVisibility === 'function' ? e.checkVisibility({ checkOpacity: true, checkVisibilityCSS: true }) : true;
      return v && r.width > 0 && r.height > 0;
    };
    const imgs = [...document.images];
    await Promise.all(imgs.map((i) => { i.loading = 'eager'; return i.decode().then(() => 1, () => 0); }));
    const inlineOnly = (e) => [...e.querySelectorAll('*')].every((c) => /^(inline|contents)/.test(getComputedStyle(c).display));
    // 1 文字ずつの折り返しと、語の途中の折り返し。文字ごとの矩形から、見た目の行を作る。
    const linesOf = (el) => {
      const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
      const chars = [];
      for (let n = walker.nextNode(); n; n = walker.nextNode()) {
        const p = n.parentElement;
        if (!p || !visible(p)) { continue; }
        for (let i = 0; i < n.data.length; i++) {
          const ch = n.data[i];
          const range = document.createRange();
          range.setStart(n, i); range.setEnd(n, i + 1);
          const rc = range.getClientRects()[0];
          chars.push({ ch, rc: /\s/.test(ch) || !rc || rc.width === 0 ? null : rc });
        }
      }
      let line = -1, prevTop = null, prevH = 0;
      for (const c of chars) {
        if (!c.rc) { c.line = null; continue; }
        if (prevTop === null || Math.abs(c.rc.top - prevTop) > Math.max(prevH, c.rc.height) * 0.5) line++;
        prevTop = c.rc.top; prevH = c.rc.height; c.line = line;
      }
      return chars;
    };
    // 行の始まりになっている文字の番号（見た目の折り返しの位置）
    const startsOf = (chars) => { const out = []; let prev = null; chars.forEach((c, i) => { if (c.line === null) return; if (prev !== null && c.line !== prev) out.push(i); prev = c.line; }); return out; };
    const midWord = [], oneChar = [];
    const phraseOk = typeof CSS !== 'undefined' && CSS.supports('word-break', 'auto-phrase');
    for (const el of document.querySelectorAll('h1,h2,h3,a,button,span,label,th,td,li,p,dt,dd,summary,figcaption')) {
      if (!visible(el)) continue;
      const t = (el.textContent ?? '').replace(/\s+/g, '');
      if (t.length < 2 || t.length > 90) continue;
      const isHead = /^H[1-3]$/.test(el.tagName);
      if (!isHead && !inlineOnly(el)) continue;
      if (!isHead && el.parentElement && /^(H[1-6])$/.test(el.parentElement.tagName)) continue;
      const chars = linesOf(el);
      const painted = chars.filter((c) => c.line !== null);
      const lineCount = painted.length ? painted[painted.length - 1].line + 1 : 0;
      if (lineCount < 2) continue;
      const perLine = Array.from({ length: lineCount }, (_, k) => painted.filter((c) => c.line === k).length);
      if (perLine.filter((n) => n <= 1).length / lineCount >= 0.6) oneChar.push({ text: t.slice(0, 20), tag: el.tagName.toLowerCase(), lines: lineCount });
      if (isHead && phraseOk) {
        // ブラウザ自身の句の切れ目（word-break: auto-phrase）で同じ幅に折った位置と比べる。違えば、実際の折り返しは句の途中。
        const actual = startsOf(chars);
        const had = el.style.getPropertyValue('word-break'), prio = el.style.getPropertyPriority('word-break');
        el.style.setProperty('word-break', 'auto-phrase', 'important');
        const phrase = startsOf(linesOf(el));
        if (had) el.style.setProperty('word-break', had, prio); else el.style.removeProperty('word-break');
        if (JSON.stringify(actual) !== JSON.stringify(phrase)) {
          const text = chars.map((c) => c.ch).join('');
          const at = actual.find((i) => !phrase.includes(i)) ?? actual[0] ?? 0;
          midWord.push({ text: t.slice(0, 24), at: `${text.slice(Math.max(0, at - 2), at)}|${text.slice(at, at + 2)}`, tag: el.tagName.toLowerCase() });
        }
      }
    }
    const climb = (e) => {
      // 行動の隣にある説明（押した先で起きることの 1 行）。節の中で 240 字までの親があればその文、
      // 行動が節の直下に並んでいるときは、前後の要素の文。
      let best = null;
      for (let p = e.parentElement; p && p !== document.body && !p.hasAttribute('data-section'); p = p.parentElement) {
        if ((p.textContent ?? '').length > 240) break;
        best = p;
      }
      if (best) return best.textContent ?? '';
      return [e.previousElementSibling, e.nextElementSibling].filter(Boolean).map((x) => (x.textContent ?? '').slice(0, 160)).join(' ');
    };
    // 印（#id）の先：あるか・その行動を含むか（自分の節に戻るだけ）・入力欄があるか・外へ出るリンクがあるか
    const targetOf = (e) => {
      const href = e.getAttribute('href');
      if (!href || !href.startsWith('#') || href.length < 2) return { exists: null, containsAction: false, hasForm: false, hasOutbound: false };
      let el = null;
      try { el = document.getElementById(decodeURIComponent(href.slice(1))); } catch { el = null; }
      if (!el) return { exists: false, containsAction: false, hasForm: false, hasOutbound: false };
      const outbound = [...el.matches('a[href]') ? [el] : [], ...el.querySelectorAll('a[href]')].some((a) => { const h = (a.getAttribute('href') ?? '').trim(); return h !== '' && !h.startsWith('#') && !/^javascript:/i.test(h); });
      return { exists: true, containsAction: el.contains(e), hasForm: el.matches('form,input,textarea,select') || !!el.querySelector('form,input,textarea,select'), hasOutbound: outbound };
    };
    return {
      sectionTexts: [...document.querySelectorAll('[data-section]')].map((e) => ({ id: e.getAttribute('data-section'), text: e.innerText ?? e.textContent ?? '' })),
      midWord, oneChar, phraseOk,
      overflow: Math.max(document.documentElement.scrollWidth, document.body ? document.body.scrollWidth : 0) - window.innerWidth,
      images: imgs.map((i) => ({ src: i.getAttribute('src') ?? '', ok: i.complete && i.naturalWidth > 0 })),
      sections: [...document.querySelectorAll('[data-section]')].map((e) => e.getAttribute('data-section')),
      actions: [...document.querySelectorAll('[data-action]')].map((e) => { const t = targetOf(e); return { id: e.getAttribute('data-action'), label: text(e), section: sectionOf(e), visible: visible(e),
        tag: e.tagName.toLowerCase(), href: e.getAttribute('href'), context: climb(e),
        targetExists: t.exists, targetContainsAction: t.containsAction, targetHasForm: t.hasForm, targetHasOutbound: t.hasOutbound }; }),
      proofs: [...document.querySelectorAll('[data-proof]')].map((e) => ({ section: sectionOf(e), text: text(e), source: e.getAttribute('data-proof') })),
      // 最初の画面の、ボタンの隣の 1 行の印（data-cta-microcopy）。印の中の文と、その文を支える data-proof（印の要素か、hero の中の祖先）
      heroMicro: [...document.querySelectorAll('[data-section="hero"] [data-cta-microcopy]')].map((e) => {
        const hero = e.closest('[data-section="hero"]');
        const holder = e.closest('[data-proof]');
        return { text: (e.innerText ?? e.textContent ?? '').trim(), visible: visible(e), proof: holder && hero.contains(holder) ? holder.getAttribute('data-proof') : null };
      }),
      // hero の権威・特典の行の印（data-hero-authority・data-hero-offer）。印の要素が見えるか・文があるか・その要素自身の data-proof（祖先のは数えない）
      heroMarked: Object.fromEntries(Object.entries(heroMarks).map(([name, attr]) => [name, [...document.querySelectorAll(`[data-section="hero"] [${attr}]`)].map((e) => ({
        text: (e.innerText ?? e.textContent ?? '').trim(), visible: visible(e), proof: e.getAttribute('data-proof') }))])),
      proposals: [...document.querySelectorAll('[data-proposal]')].map((e) => ({ section: sectionOf(e), text: text(e) })),
      samples: [...document.querySelectorAll('[data-sample]')].map((e) => ({ section: sectionOf(e), text: text(e) })),
    };
  }, HERO_MARKS);
  await page.close();
  return { ...dom, external, failedImages, failedFonts, measurementHits };
}

async function runCheck(pos, opt) {
  if (pos.length !== 3) throw new InputError('使い方: node outline_check.mjs <playwright の dir> <outline.yaml> <page.html> [--ledger out.json]');
  const [pwDir, outlinePath, pagePath] = pos;
  const outline = loadOutline(outlinePath);
  const type = loadTypeSections(outline.type, opt.types ? resolve(opt.types) : DEFAULT_TYPES_DIR);
  const expected = expectedSections(type, outline.sections);
  if (!existsSync(pagePath)) throw new InputError(`ページを読めない: ${basename(pagePath)}`);
  const html = readFileSync(pagePath, 'utf8');

  const repoDir = opt.repo ? resolve(opt.repo) : null;
  const chromium = await loadChromium(pwDir, repoDir);
  let browser;
  try { browser = await chromium.launch(); } catch (e) { throw new InputError(`ブラウザを起動できない: ${String(e.message).split('\n')[0]}。ブラウザ本体は playwright 自身の共有キャッシュにある（${PW_HELP}）`); }
  const url = pathToFileURL(resolve(pagePath)).href;
  // 計測タグのホストの宣言（outline の measurement）。不完全な宣言は何も宣言していないのと同じ（そのホストへのリクエストも未宣言として落とす）
  const measurementDecl = measurementDecision(outline.measurement, { repoDir });
  const declaredHosts = new Set(measurementDecl.state === 'declared' ? measurementDecl.hosts : []);
  let wide, narrow;
  try {
    wide = await measure(browser, url, VIEWPORT.wide, 800, declaredHosts);
    narrow = await measure(browser, url, VIEWPORT.narrow, 700, declaredHosts);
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

  // 5. 外のネットワーク：宣言していないホストへのリクエストが 0。宣言（outline の measurement）は、完全で、実際に呼ばれているものだけが通る
  const ext = [...new Set([...wide.external, ...narrow.external])];
  const hits = Object.fromEntries([...declaredHosts].map((h) => [h, { wide: wide.measurementHits[h] ?? 0, narrow: narrow.measurementHits[h] ?? 0 }]));
  const stale = [...declaredHosts].filter((h) => hits[h].wide + hits[h].narrow === 0);
  const netProblems = [];
  if (measurementDecl.state === 'invalid') netProblems.push(`計測の宣言（measurement）が不完全で、何も宣言していない扱い: ${measurementDecl.problems.join('／')}`);
  if (ext.length) netProblems.push(`宣言していない外へのリクエスト ${ext.length} 件: ${ext.slice(0, 3).map((u) => u.slice(0, 80)).join(', ')}${measurementDecl.state === 'none' ? '（計測タグなら outline の measurement に、ホスト・理由・同意の場所を宣言する。references/outline-check.md）' : ''}`);
  if (stale.length) netProblems.push(`宣言したホストが使われていない（古い宣言）: ${stale.join(', ')}（ページが呼ばないホストは宣言から消す）`);
  const hitText = Object.entries(hits).map(([h, n]) => `${h} 1280px ${n.wide}・375px ${n.narrow}`).join(' / ');
  record('network', netProblems.length === 0, netProblems.length ? netProblems.join('／')
    : declaredHosts.size ? `外へのリクエスト 0（宣言した計測ホストへは空の応答を返し、ネットワークへ出していない: ${hitText}）` : '外へのリクエスト 0');

  // 6. data-proof の中身
  const emptyProofs = wide.proofs.filter((p) => proofRefs(p.source).length === 0);
  record('proof-nonempty', emptyProofs.length === 0,
    emptyProofs.length ? `data-proof が空: ${emptyProofs.length} 件（${emptyProofs.slice(0, 3).map((p) => `${p.section ?? '節の外'}「${head(p.text, 20)}」`).join(', ')}）` : `data-proof ${wide.proofs.length} 件、すべて中身あり`);
  if (wide.proofs.length === 0) warnings.push('data-proof が 1 件も無い（事実を述べる所に引き先の印が要る）');

  // 7. 色は名前で参照する
  const offenders = scanColours(html, dirname(resolve(pagePath)), basename(pagePath));
  record('colour-by-name', offenders.length === 0,
    offenders.length ? `色の書き直しが ${offenders.length} か所（custom property の定義の外）: ${offenders.slice(0, 5).map((o) => `${o.file}:${o.line} ${o.prop} ${o.literal}`).join(' / ')}${offenders.length > 5 ? ' …' : ''}`
      : '色の書き直しは custom property の定義の中だけ');

  // 8. 色の出どころ：どの核を使ったか（記録 → 提案 → カンプから起こした案の順）と、ページの色が token・核の色だけか
  let brandCore = { source: 'unchecked' };
  let coreBlocker = 0;
  if (repoDir) {
    const core = resolveBrandCore(repoDir, dirname(resolve(outlinePath)));
    const defs = scanColours(html, dirname(resolve(pagePath)), basename(pagePath), { definitions: true });
    const bad = [];
    const used = new Map();   // ページが使った色（そろえた形）→ どこで見つかったか（repo_tokens／core_tokens_file／unresolved）
    for (const d of defs) {
      for (const lit of colourLiterals(d.value)) {
        const n = normaliseColour(lit);
        if (!core.colours.has(n)) bad.push({ file: d.file, line: d.line, prop: d.prop, literal: lit });
        used.set(n, core.places.get(n) ?? 'unresolved');
      }
    }
    const colourPlaces = { repo_tokens: 0, core_tokens_file: 0, unresolved: 0 };
    for (const place of used.values()) colourPlaces[place]++;
    brandCore = { source: core.source, core: core.core, tokens_read: core.read, colours_allowed: core.colours.size, page_definitions: defs.length,
      colour_places: colourPlaces, proposal_tokens_file: core.coreTokensFile };
    record('core-order', core.problems.length === 0,
      core.problems.length ? core.problems.join('／') : `核の出どころ: ${{ record: `repo の記録（${layerRel('brand_core')}）`, proposal: `repo の提案（${layerRel('brand_core_proposal')}）`, derived: 'カンプから起こした案（repo に核が無い）', none: '核は無い' }[core.source]}`);
    record('colour-source', bad.length === 0,
      bad.length ? `token にも核にも無い色が ${bad.length} か所: ${bad.slice(0, 5).map((o) => `${o.file}:${o.line} ${o.prop} ${o.literal}`).join(' / ')}${bad.length > 5 ? ' …' : ''}（色は既にある token から取る。無い色を足すなら核の案と提案値の token として）${core.proposalTokensMissing ? `。提案の色は、repo の token（${layerRel('design_dir')}/tokens/）に既にあればそこから、無ければ提案の token のファイル ${layerRel('brand_core_proposal').replace(/brand-core\.yaml$/, 'brand-core.tokens.json')} から取る（今、そのファイルは無い）。ファイルを書くのは提案を作る側（own-design-author の提案の書き方。references/brand-core.md）で、ページ側で作らない。無ければ「design への提案」とオーナーの質問に書く` : ''}`
        : `ページの色の定義 ${defs.length} 件はすべて token か核の色（許す色 ${core.colours.size} 色）`);
    if (core.source === 'none') warnings.push('ブランドの核がどこにも無い（記録・提案・作業フォルダの案）。色は token だけで見た');
    if (core.source === 'proposal' || core.source === 'derived') coreBlocker = 1;
  } else {
    warnings.push('--repo が無い：ブランドの核の出どころと、ページの色が token・核の色だけかを検査していない（repo の root を渡す）');
  }

  // 9. 数字の事実が、同じ数＋単位で 3 節以上に出ていないか
  const repeats = repeatedFacts(wide.sectionTexts);
  record('number-repeat', repeats.length === 0,
    repeats.length ? `同じ数が ${FAIL_AT_SECTIONS} 節以上に出ている: ${repeats.slice(0, 5).map((r) => `「${r.fact}」${r.sections.join('・')}`).join(' / ')}${repeats.length > 5 ? ' …' : ''}（数は、いちばん効く 1〜2 節に置く）`
      : `同じ数＋単位が ${FAIL_AT_SECTIONS} 節以上に出る所は無い`);

  // 10. faq が、ほかの節の言い直しになっていないか
  const faq = faqDuplication(wide.sectionTexts);
  if (faq) {
    record('faq-duplicate', !faqIsDuplicative(faq),
      faqIsDuplicative(faq) ? `faq の文 ${faq.sentences} 個のうち ${faq.duplicated} 個が、ほかの節とほぼ同じ: ${faq.samples.map((x) => `「${x.text}」＝${x.section}`).join(' / ')}（faq は、ほかの節に無い実務の問いに答える）`
        : `faq の文 ${faq.sentences} 個のうち、ほかの節とほぼ同じなのは ${faq.duplicated} 個`);
  }

  // 11. 折り返し：見出しが語の途中で切れる、ラベルが 1 文字ずつ折れる
  const wraps = [];
  for (const [w, m] of [[1280, wide], [375, narrow]]) {
    for (const x of m.midWord) wraps.push(`${w}px 見出し「${x.text}」が句の途中（${x.at}）で折れる`);
    for (const x of m.oneChar) wraps.push(`${w}px ${x.tag}「${x.text}」が ${x.lines} 行・1 文字ずつ折れる`);
  }
  if (!wide.phraseOk) warnings.push('このブラウザは word-break: auto-phrase を持たない：見出しの句の途中の折り返しは検査していない（1 文字ずつの折り返しだけ見た）');
  const wrapsUniq = [...new Set(wraps)];
  record('line-break', wrapsUniq.length === 0,
    wrapsUniq.length ? `折り返しの崩れ ${wrapsUniq.length} 件: ${wrapsUniq.slice(0, 4).join(' / ')}${wrapsUniq.length > 4 ? ' …' : ''}（見出しに word-break: auto-phrase と text-wrap: balance を付ける・幅か文を変える。references/practice.md の 7）` : '見出しの語の途中の折り返しと、1 文字ずつの折り返しは無い');

  // 12. 型が決める事実（費用・期間・やめ方など）が、根拠か「提案：質問」か「対象外：理由」でそろっているか
  let facts = null;
  if (type.facts.length) {
    facts = checkFacts(type.facts, outline.facts, { repoDir });
    facts.open = askFirst(facts.open, type.askFirst);   // 先に聞く事実（lp は third-party-data）をオーナーへの質問の先頭に
    const bad = [...facts.missing.map((x) => `${x} が無い`), ...facts.problems, ...omitNeedsProblems(type.omitNeeds, expected.ids, outline.facts)];
    record('decision-facts', bad.length === 0,
      bad.length ? `型が決める事実 ${facts.required} 件のうち: ${bad.join('／')}（根拠の場所・「提案：オーナーへの質問」・「対象外：理由」のどれかで書く）`
        : `型が決める事実 ${facts.required} 件: 根拠あり ${facts.grounded.length}・対象外 ${facts.na.length}・オーナーに聞く ${facts.open.length}`);
    if (facts.unknown.length) warnings.push(`outline の facts に、型が決めない id がある: ${facts.unknown.join(', ')}`);
    if (facts.open.length) warnings.push(`オーナーに聞く事実が ${facts.open.length} 件ある（${facts.open.join(', ')}）。ページに「確認中」と書く前に、手順書 3 の門で先に聞く`);
  }

  // 13. 証拠ごとの範囲。測定は who・n・when・how（母集団と条件）、決定・定義は who・when・where（誰が・いつ・どこに記録したか）。型が `proof_scope=` を持つときだけ
  if (type.proofScope.length) {
    const kinds = { measurement: type.proofScope, decision: type.proofScopeDecision };
    const ps = proofScopeProblems(kinds, outline.message.proofs, outline.proofScope);
    const fieldsText = `測定 ${type.proofScope.join('・')}${type.proofScopeDecision.length ? `／決定 ${type.proofScopeDecision.join('・')}` : ''}`;
    record('proof-scope', ps.length === 0, ps.length ? `証拠の範囲（${fieldsText}）が足りない: ${ps.join('／')}（測定は元の調査の母集団と条件、決定・定義は決めた人・日・記録した場所を outline に書き、ページの文はそれより広く言わない）`
      : `証拠 ${outline.message.proofs.length} 件すべてに範囲がある（${fieldsText}）`);
    const known = new Set(outline.message.proofs);
    const stray = outline.proofScope.filter((e) => !known.has(e.ref)).map((e) => e.ref);
    if (stray.length) warnings.push(`proof_scope に、message.proofs に無い ref がある: ${stray.join(', ')}`);

    // 13b. ページの data-proof が、outline の持つ ref（message.proofs と、facts の根拠）を指しているか
    const held = new Set([...outline.message.proofs.map(norm), ...Object.values(outline.facts ?? {}).filter((v) => factCheck(v).state === 'grounded').map(norm)]);
    const strays = [...new Set(wide.proofs.flatMap((p) => proofRefs(p.source)).filter((x) => !held.has(x)))];       // 複数の ref を持つ印は、ref ごとに見る
    record('proof-refs', strays.length === 0, strays.length
      ? `data-proof が、outline に無い ref を指している: ${strays.slice(0, 5).join(', ')}${strays.length > 5 ? ' …' : ''}（message.proofs に足して proof_scope を書くか、marks を outline の ref に直す）`
      : `data-proof ${wide.proofs.length} 件はすべて outline の ref（message.proofs と facts の根拠 ${held.size} 件）を指す`);
  }

  // 14. web フォント：デザインが指すフォントを build folder に自前で置いたか（置けないなら記録した逸脱＋オーナーへの質問）。--repo があるときだけ
  let fonts = null;
  if (repoDir) {
    fonts = checkFonts({ repoDir, html, pageDir: dirname(resolve(pagePath)), factFonts: outline.facts?.fonts, failedFonts: [...wide.failedFonts, ...narrow.failedFonts] });
    record('fonts', fonts.problems.length === 0, fonts.problems.length ? fonts.problems.join('／')
      : `デザインが指す web フォント ${fonts.required.length} 件: 自前で置いた ${fonts.self_hosted.length}・逸脱を記録 ${fonts.deviations.length}`);
    if (fonts.deviations.length) warnings.push(`web フォントを自前で置けない（ファイルが repo に無い）: ${fonts.deviations.join(', ')}。逸脱として記録した。オーナー・design への質問に載せる`);
  }

  // 14b. 最初の画面（hero）の項目：権威 1 つ・特典・ボタンの隣の 1 行・広告のキーワード（型が hero=required のとき）。
  //      outline の側（hero-fields・hero-trust-strip）と、ページの側（hero-microcopy・hero-authority・hero-offer・message-match）。
  //      権威は hero に 1 つだけ置き、ほかの手がかりは trust-strip に置く（オーナーの決定 2026-12-12）。見出しの長さ・ボタンの数は検査にしない（2026-12-03 の決定）
  let heroLedger = null;
  if (type.heroRequired) {
    const hd = heroDecision(outline, type, { repoDir, trustStripExpected: expected.ids.includes('trust-strip') });
    warnings.push(...hd.warnings);
    record('hero-fields', hd.groups.fields.length === 0, hd.groups.fields.length ? hd.groups.fields.join('／') : 'authority・offer・cta_microcopy・ad_traffic・ad_keywords がそろい、根拠の id がすべて outline にある');
    record('hero-trust-strip', hd.groups.trust_strip.length === 0, hd.groups.trust_strip.length ? hd.groups.trust_strip.join('／')
      : hd.trust_strip.state === 'not-declared' ? 'outline が trust-strip の手がかりを持たないので、hero の権威との重複は見ていない（警告）' : 'trust-strip の手がかりは hero の権威と別（または対象外）');
    // 権威・特典：outline が根拠を宣言したなら、その行そのものに印（data-hero-authority・data-hero-offer）が要る。印の要素は hero の中で
    // 1280px・375px の両方に見え、その要素自身の data-proof が宣言した根拠を含む。同じ ref を引く別の行・祖先の data-proof・印の無い行では満たさない
    for (const name of Object.keys(HERO_MARKS)) {
      const d = hd[name];
      if (d?.state !== 'ref') {
        record(`hero-${name}`, true, d?.state === 'none' ? `対象外（${d.reason}）` : `outline 側で ${name} が決まっていない（hero-fields が見る）`);
        if (d?.state === 'none' && [...wide.heroMarked[name], ...narrow.heroMarked[name]].length) warnings.push(`hero.${name} は「対象外」なのに、ページの hero に ${HERO_MARKS[name]} の印がある（outline か印のどちらかが古い）`);
        continue;
      }
      const mp = heroMarkProblems({ name, attr: HERO_MARKS[name], declared: d, wide: wide.heroMarked[name], narrow: narrow.heroMarked[name], widths: VIEWPORT, proofRefs });
      record(`hero-${name}`, mp.length === 0, mp.length ? mp.join('／') : `hero の ${HERO_MARKS[name]} の行が 1280px・375px の両方に見え、その行自身の data-proof に ${d.canonical} がある`);
    }

    // ボタンの隣の 1 行：outline が根拠つきの 1 行を約束したなら、印（data-cta-microcopy）が hero に要る。数を含む文は data-proof で支える（宣言した id の根拠だけ）
    const mc = hd.cta_microcopy;
    const micro = [...wide.heroMicro, ...narrow.heroMicro];
    if (mc?.state === 'ids') {
      const mp = [];
      const shown = (m) => m.heroMicro.some((x) => x.visible && x.text !== '');
      if (!shown(wide)) mp.push('1280px の hero に、見える data-cta-microcopy の 1 行が無い（ボタンの隣の 1 行に印を付ける）');
      if (!shown(narrow)) mp.push('375px の hero に、見える data-cta-microcopy の 1 行が無い');
      const allowed = new Set(mc.refs);
      for (const x of micro.filter((m) => m.visible && /[0-9]/.test(String(m.text).normalize('NFKC')))) {
        const refs = proofRefs(x.proof);
        if (refs.length === 0) mp.push(`数を含む 1 行「${head(x.text, 24)}」に data-proof が無い（数は outline の事実の id が支える根拠に結ぶ: ${[...allowed].join(', ')}）`);
        else {
          const stray = refs.filter((r) => !allowed.has(r));
          if (stray.length) mp.push(`1 行「${head(x.text, 24)}」の data-proof ${stray.join(', ')} が、outline の hero.cta_microcopy（${mc.ids.join(', ')}）が頼る根拠（${[...allowed].join(', ')}）に無い`);
        }
      }
      const uniq = [...new Set(mp)];
      record('hero-microcopy', uniq.length === 0, uniq.length ? uniq.join('／') : `hero に 1 行の印があり、頼る事実 ${mc.ids.join(', ')} と合っている`);
    } else {
      record('hero-microcopy', true, mc?.state === 'none' ? `対象外（${mc.reason}）` : 'outline 側で cta_microcopy が決まっていない（hero-fields が見る）');
      if (mc?.state === 'none' && micro.length) warnings.push('hero.cta_microcopy は「対象外」なのに、ページの hero に data-cta-microcopy の印がある（outline か印のどちらかが古い）');
    }

    // 広告のキーワードと最初の画面の言葉：宣言したキーワードの全部が、1280px でも 375px でも、hero の見える文に出ている（広告が約束した言葉を 1 つでも欠かさない）
    const heroText = (m) => m.sectionTexts.filter((t) => t.id === 'hero').map((t) => t.text).join('\n');
    let messageMatch = null;
    if (hd.ad_keywords.length) {
      const mm = keywordMatchAcrossWidths(hd.ad_keywords, heroText(wide), heroText(narrow), [VIEWPORT.wide, VIEWPORT.narrow]);
      messageMatch = { keywords: hd.ad_keywords, matched: mm.matched, missing: mm.missing, matched_wide: mm.matched_wide, matched_narrow: mm.matched_narrow, missing_wide: mm.missing_wide, missing_narrow: mm.missing_narrow };
      const noHero = !wide.sectionTexts.some((t) => t.id === 'hero');
      const detail = mm.ok ? `広告のキーワード ${hd.ad_keywords.length} 件の全部が hero の見える文に出ている（${VIEWPORT.wide}px・${VIEWPORT.narrow}px とも）`
        : noHero ? 'ページに hero 節が無い（sections の検査も見る）'
        : `広告のキーワードが hero の見える文に出ていない: ${mm.missing.map((m) => `「${m.keyword}」（${m.widths.map((w) => `${w}px`).join('・')}）`).join('、')}。宣言したキーワードは全部が要る（広告が約束した言葉を、見に来た人が見つけられるように）。最初の画面の見出し・説明を広告の言葉に合わせる（別の節にあるだけでは数えない）。この LP の広告が約束していないキーワードは hero.ad_keywords に書かない`;
      record('message-match', mm.ok, detail);
    }
    heroLedger = { authority: hd.authority, offer: hd.offer, cta_microcopy: hd.cta_microcopy, ad_traffic: hd.ad_traffic, ad_keywords: hd.ad_keywords,
      trust_strip: hd.trust_strip, message_match: messageMatch,
      microcopy_on_page: { wide: wide.heroMicro.length, narrow: narrow.heroMicro.length } };
  }

  // 15. 規制のある分野の決定（playbooks/persuade.md の 1）。型が regulated=required なら outline に要る。閉じた一覧は assets/regulated-fields.json
  const regulated = regulatedDecision(outline.regulated, type.regulatedRequired);
  if (type.regulatedRequired || outline.regulated !== null) {
    record('regulated', regulated.problems.length === 0, regulated.problems.length ? `${regulated.problems.join('／')}。決めるまで、外部の基準の監査（external-audit）は必須として扱う（迷ったら規制あり）`
      : regulated.state === 'none' ? `規制のある分野: none（${regulated.why}）` : `規制のある分野: ${regulated.fields.join(', ')}（${regulated.why}）。外部の基準の監査（external-audit）が必須`);
  }

  // 16. 必須の検査が実際に走ったか（pre-build・static-audit・render-measure の受け取り証。ux/design/ のある repo だけ必須）と、
  //     規制ありのときの external-audit（repo に関係なく必須）
  let gate;
  const designRuns = repoDir && existsSync(layerPath(repoDir, 'design_dir')) ? Object.keys(REQUIRED_RUNS) : [];
  // 走らせた監査は、規制ありでなくても拘束する（受け取り証があれば、直しも記録もされていない止める所見（Blocks-ship: yes か P0・P1）で赤になる）
  const receiptRuns = readReceipts(opt.receipts ? resolve(opt.receipts) : null);
  const requiredRuns = [...designRuns, ...(regulated.audit_required || receiptRuns['external-audit'] ? ['external-audit'] : []), ...(receiptRuns['deploy-layout'] ? ['deploy-layout'] : [])];
  if (receiptRuns['jev-outline']) requiredRuns.push('jev-outline');      // 組む前の Jev の段は、走らせたときだけ拘束する（赤なら組み始めない）
  if (requiredRuns.length === 0) gate = { required: [], passed: [], passed_with_warnings: [], failed: [], unmeasured: [], advisory_not_run: [], status: repoDir ? 'not_required' : 'unchecked', detail: {} };
  else {
    gate = gateOf(requiredRuns, receiptRuns, sha256File(resolve(pagePath)));
    // Jev の段は参考（止めない）。走っていないときは、止めずに、名前つきで警告する（黙って通さない）。
    for (const n of gate.advisory_not_run) warnings.push(`${gate.detail[n]}。この段は参考で出荷は止めないが、Jev に突き合わせていない（引き渡しの先頭にそう書く。審査員には Jev の「見る場所」が付かない）`);
    // 検査が受け取り証に残した注意（例: 判定台帳に本文が残っている）は、黙らせず警告に出す。止めるのは台帳の ship の門（design・infoarch）
    for (const n of gate.notes ?? []) warnings.push(`必須の検査の注意（${n}）。この ledger はコミットする。注意の中の対処を済ませてから出す`);
    record('required-runs', gate.status === 'passed', gate.status === 'passed' ? `必須の検査 ${gate.required.length - gate.advisory_not_run.length} 件が走った: ${gate.passed.join(', ')}${gate.passed_with_warnings.length ? `（警告つき: ${gate.passed_with_warnings.join(', ')}）` : ''}${gate.advisory_not_run.length ? `。走っていない（止めない）: ${advisoryNotes(gate).join('、')}` : ''}`
      : `${gate.status === 'failed' ? '赤' : '未測定'}の必須の検査: ${[...gate.failed, ...gate.unmeasured].map((n) => `${n}（${gate.detail[n]}）`).join('／')}。`
        + `${gate.unmeasured.length ? '走っていない検査は「確かめていない」で、合格にしない。理由を ledger に残し、引き渡しの先頭にそう書き、審査員を立てない（playbooks/persuade.md の 8）。' : ''}`
        + `${gate.unmeasured.includes('external-audit') ? '外部の基準の監査は、own-website-audit の報告（Target の行に page_sha256）を required_runs.mjs record … external-audit --page <html> -- node required_runs.mjs audit-report <報告> --page <html> で残す（references/outline-check.md）。' : ''}`);
  }

  // 連絡先：ページに生のメールアドレスがあるとき、outline の raw_contact.allowed に許される根拠が要る（persuade-rules.md の 5）。警告だけ（落とさない）
  const emails = rawEmails(html);
  const rawContact = { emails: emails.count, masked: emails.masked, allowed: !!outline.rawContact?.allowed, reason: outline.rawContact?.allowed ?? null };
  if (emails.count && !rawContact.allowed) warnings.push(`raw-contact: ページに生のメールアドレスが ${emails.count} 件ある（${emails.masked.join(', ')}）。outline に raw_contact: {allowed: <repo のガードが許している根拠>} が無い。連絡先は、公開済みの連絡ページかプライバシーポリシーの連絡先の記事へのリンクにする。repo のガードが止めるなら、例外を足さず、オーナーへの質問にする（persuade-rules.md の 5）`);

  // 行動の送り先：約束した先に、行動が実際にはつながっていない（同じページの印・空の href）
  const dead = deadActions(wide.actions);
  if (dead.length) warnings.push(`どこへもつながっていない行動が ${dead.length} 件（出荷の前に止まる）: ${dead.slice(0, 3).map((d) => `${d.section}「${d.label}」${d.href ?? '(href 無し)'}＝${d.reason}`).join(' / ')}（自分の節に戻る印・フォームもリンクも無い節への印・無い印・約束した先が空の印）`);
  // 約束した出来事（オンラインの説明・確認のメール）に、outline の action-destination の根拠が無い
  const destinationGrounded = factCheck(outline.facts?.['action-destination'], { repoDir }).state === 'grounded';
  const promised = ungroundedPromises(wide.actions, destinationGrounded);
  if (promised.length) warnings.push(`行動の隣が約束している出来事に、outline の facts.action-destination の根拠が無い ${promised.length} 件（出荷の前に止まる）: ${promised.slice(0, 3).map((x) => `${x.section}「${x.promise}」`).join(' / ')}`);

  const ok = Object.values(checks).every((c) => c.ok);
  const draft = draftState(type, outline.facts);
  const failedChecks = Object.entries(checks).filter(([, c]) => !c.ok).map(([k]) => k);
  const verdict = verdictOf({ ok, draft: draft.draft, gateStatus: gate.status, failedChecks });
  const blockers = { sample: wide.samples.length, proposal: wide.proposals.length, core: coreBlocker, dead_action: dead.length, ungrounded_promise: promised.length, open_facts: facts ? facts.open.length : 0, repo_checks: 0 };
  // repo 自身の必須 check：今 commit する木に結んだ受け取り証があるか（repo_checks.mjs run）。無い・古い・赤・走れなかった・確かめようが無いは、出荷を止める。
  const repoState = repoDir ? treeState(repoDir) : { tree: null, why: '--repo が無い' };
  const repoChecks = repoChecksGate(receiptRuns, repoState);
  blockers.repo_checks = repoChecks.blocks ? 1 : 0;
  const contextNotes = repoChecks.state === 'passed' && repoChecks.contexts?.state !== 'covered' ? [CONTEXTS_NOT_CHECKED_NOTE] : [];
  const ship = shipState(blockers, verdict.verdict, [...advisoryNotes(gate), ...contextNotes], repoChecks);
  const proofSources = [...new Set(wide.proofs.flatMap((p) => proofRefs(p.source)))].sort();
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
    facts: facts ? { required: facts.required, grounded: facts.grounded.length, not_applicable: facts.na.length, open: facts.open.length, open_ids: facts.open } : null,
    build_status: draft.draft ? 'draft' : 'final', draft_reasons: draft.reasons,
    hero: heroLedger,
    machine_gate: gate, fonts,
    repo_checks: repoChecks,
    regulated: { required: regulated.required, state: regulated.state, fields: regulated.fields, why: regulated.why, audit_required: regulated.audit_required },
    raw_contact: rawContact,
    measurement: { state: measurementDecl.state, hosts: hits, host_kinds: measurementDecl.hostKinds, reason: measurementDecl.reason, consent: measurementDecl.consent, undeclared: ext, stale, problems: measurementDecl.problems },
    verdict: verdict.verdict, judging: verdict.judging,
    brand_core: brandCore,
    dead_actions: dead,
    ungrounded_promises: promised,
    repeated_facts: repeats,
    faq: faq ? { sentences: faq.sentences, duplicated: faq.duplicated } : null,
    proposals: wide.proposals.map((p) => ({ section: p.section, text: head(p.text) })),
    samples: wide.samples.map((p) => ({ section: p.section, text: head(p.text) })),
    counts: { sections: wide.sections.length, actions: wide.actions.length, proofs: wide.proofs.length, proposals: wide.proposals.length, samples: wide.samples.length },
    blockers,
    ship,
    checks, warnings, ok,
  };

  say(`outline_check: ${outline.id}（型 ${outline.type}、ブランド ${outline.brand ?? '未記入'}、規制のある分野 ${regulated.state === 'regulated' ? regulated.fields.join(',') : regulated.state}${regulated.audit_required ? '・外部の監査が必須' : ''}）`);
  for (const [k, c] of Object.entries(checks)) say(`${c.ok ? 'OK' : 'NG'} ${k}: ${c.detail}`);
  for (const w of warnings) say(`警告: ${w}`);
  const nBlock = blockers.sample + blockers.proposal + blockers.core + blockers.dead_action + blockers.ungrounded_promise + blockers.open_facts + blockers.repo_checks;
  say(`出荷の前に止まるもの: 見本 ${blockers.sample}・提案 ${blockers.proposal}・未承認の核 ${blockers.core}・つながっていない行動 ${blockers.dead_action}・根拠の無い約束 ${blockers.ungrounded_promise}・オーナーに聞く事実 ${blockers.open_facts}・repo の必須 check ${repoChecks.blocks ? repoChecks.state : '緑'}${nBlock ? '（残っている間は出荷の承認依頼を作らない）' : ''}`);
  say(`repo の必須 check: ${repoChecks.state} — ${repoChecks.detail}`);
  const nFail = failedChecks.length;
  if (draft.draft) {
    say(`機械の検査: ${ok ? '合格' : `不合格 ${nFail} 項目`}（draft の間、この結果は合否としては使わない）`);
    say(`結果: draft — 事実が決まっていない（${draft.reasons.join('／')}）。審査は診断だけ（合否は付けない）`);
  } else if (verdict.unmeasuredOnly) {
    say(`結果: unmeasured — 走っていない必須の検査: ${gate.unmeasured.join(', ')}。合格にしない・審査員を立てない`);
  } else say(ok ? '結果: 合格（機械の検査が通っただけ。出荷できるかは、最後の ship の行）' : `結果: 不合格（${nFail} 項目）`);
  say(ship.line);   // 最後の 1 行：build_status の final は、出荷できる意味ではない

  const json = JSON.stringify(ledger, null, 2) + '\n';
  if (opt.ledger) writeFileSync(opt.ledger, json); else process.stdout.write(json);
  return ok ? 0 : verdict.unmeasuredOnly ? 3 : 1;
}

try {
  const { pos, opt } = parseArgs(process.argv.slice(2));
  process.exitCode = opt.diff ? runDiff(pos) : await runCheck(pos, opt);
} catch (e) {
  if (e instanceof InputError) { say(`入力エラー: ${e.message}`); process.exitCode = 2; }
  else { say(`想定外のエラー: ${e.stack ?? e}`); process.exitCode = 2; }
}

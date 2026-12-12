#!/usr/bin/env node
// judging_kit.mjs — 審査を同じ材料で回し、所見から判定する道具（references/judging.md・judging-kit.md）。
//
//   render <playwright の dir か auto> <page.html> <out-dir> [--ledger ledger.json] [--diagnose] [--repo <repo>] [--jev-report <file>] [--slice <px>]
//       調整役が 1 度だけ、file: の URL（サーバーは立てない）で 1280px と 375px を縦に切って out-dir/images/ に置く。
//       切り方は policy の slice（高さ・隣との重なり・下の帯）。画像ごとの確認の文字を下の帯に描き、echo-key.json の images に置く。
//       審査員に渡すのは images/ と、役ごとの nonce/<役>.png。調整役のファイル（identity.json・echo-key.json・page-text.txt）は
//       out-dir の直下に置き、審査員には渡さない。画像・フォントの読み込みが 1 つでも失敗した描画は無効（VOID.json。exit 2）。
//       --ledger の judging が blocked なら始めない（exit 2）。--diagnose を付けると、控えを書き換えずに診断として描く。
//   handout <page.html> <pack-dir> <out-dir> [--repo <repo>]
//       証拠の印（data-proof）の引き先とコメントを伏せた HTML（out-dir/page/index.html）と、引き先の中身（out-dir/sources/<id>.txt）を作る。
//   verify-handout <pack-dir> <handout.html>      渡す HTML が、identity のページから作ったもので、引き先を漏らしていないか。
//       印の値は `パス#項目`（json・yaml・md・html の項目だけ）も、空白区切りの複数も書ける。複数なら引き先ごとに id を振る。
//   lookup <pack-dir> <proof-id> --repo <repo> [--find <text>]   印の id から引き先の中身を出す（審査員に見せない場所は拒む）。--find は、上限で切らない全文から、空白を無視して探す。
//   brief <pack-dir> <out-dir> [--handout <handout-dir>] [--target <target.txt>] [--types <dir>] [--note <text>] [--prev <decision.json>] [--judges <judges.json>]
//       設定（assets/judges.json）から、役ごと・回ごとの作業フォルダ <out-dir>/<役>-<n>/（渡すものと prompt.md）と jobs.json を作る。調整役は頼む文を書かない。
//   candidates <judging-dir> --pack <pack-dir> --out <vf-dir> [--handout <handout-dir>] [--repo <repo>] [--judges <judges.json>]
//       確かめが要る所見の候補を <vf-dir>/vf-1/ に作る（確かめ役 vf に渡す）。調整役の対応表は <vf-dir>/candidates-key.json。
//   verify <pack-dir> <judging-dir> [--roster <roster.json>]   返事ごとの echo（その役の画像の確認コードと見出し）が合うか。名簿にあって無い返事も出す。
//   decide <judging-dir> --pack <pack-dir> [--repo <repo>] [--calibration <calibration.json>] [--prev <decision.json>] [--verify <vf-dir>] [--jobs <jobs.json>] [--roster <roster.json>] [--workdir <dir>] [--out <decision.json>]
//       審査員の返事（1 ファイル＝1 回の採点）から、所見を数えて判定する。点は参考値。確かめが要る所見は、--verify の確かめ役の裁定が upheld のときだけ確定する。
//       名簿（brief が書く roster.json。既定は <judging-dir> の隣）にある返事だけを数え、無い返事は役と回で報告して incomplete にする。別の場所にある返事の形の JSON（<workdir>。既定は <judging-dir> の親）は misplaced と報告する（使わない）。
//   calibrate <reference-set.json> <calibration-dir> [--repo <repo>] [--out <calibration.json>]   （--repo だけでも可：置き場は policy）
//   reference add <reference-set.json> --id <id> --page <repo の中のパス> --judgement acceptable|not-acceptable --owner-words <言葉> --judged-on YYYY-MM-DD
// 終了コード：0 続けてよい（render 成功・echo 一致・ready・calibrated か基準なし）／1 無効・ready でない（unverified を含む）・照合に失敗／2 入力エラー・描画が無効・審査を始められない。
import { readFileSync, writeFileSync, existsSync, mkdirSync, readdirSync, unlinkSync, realpathSync, copyFileSync } from 'node:fs';
import { basename, dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { InputError } from './outline_lib.mjs';
import { loadChromium, PW_HELP } from './pw_loader.mjs';
import {
  POLICY, ROLE_IDS, sha256, readJson, buildEchoKey, scoringEchoes, decideRun, calibrateRefs, addReference, referenceSetPath, makeHandout, verifyHandout, lookupSource, sectionHashes, loadFindingDispositions, jevReportPath,
} from './judging_lib.mjs';
import { briefRun, candidatesRun } from './judging_brief.mjs';

const say = (s = '') => process.stderr.write(s + '\n');
const out = (s = '') => process.stdout.write(s + '\n');

// ------------------------------------------------------------------ the ledger state → mode and a label that says exactly which state

const arr = (v) => (Array.isArray(v) ? v : []);
const collapse = (s) => (s ?? '').replace(/\s+/g, ' ').trim();

export function stateOf(ledger) {
  if (!ledger) return { mode: 'allowed' };
  const draft = ledger.verdict === 'draft' || ledger.build_status === 'draft';
  const red = [...new Set([...arr(ledger.machine_gate?.failed), ...arr(ledger.machine_gate?.unmeasured),
    ...Object.entries(ledger.checks ?? {}).filter(([k, v]) => v && v.ok === false && k !== 'required-runs').map(([k]) => k)])];
  if (ledger.judging === 'blocked' || red.length || draft) {
    const parts = [];
    if (draft) parts.push('draft');
    if (ledger.judging === 'blocked' || red.length) parts.push(`machine gate red: ${red.length ? red.join(', ') : 'ledger blocked'}`);
    return { mode: 'diagnosis-only', blocked: ledger.judging === 'blocked', label: `diagnosis-only (${parts.join('; ')})`, red };
  }
  if (ledger.judging === 'diagnosis-only') return { mode: 'diagnosis-only', blocked: false, label: 'diagnosis-only (draft)', red: [] };
  return { mode: 'allowed' };
}

// ------------------------------------------------------------------ render

async function drawOnce(browser, url, width, height, sliceH, overlap, files, prefix) {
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
    // 宣言されただけで使われていない書体は "unloaded" のまま残り、ファイルが無くても error にならない。読み込みを 1 度試させて見つける。
    await Promise.all([...document.fonts].filter((f) => f.status === 'unloaded').map((f) => f.load().catch(() => null)));
    await document.fonts.ready;
    return {
      title: document.title ?? '',
      h1: (document.querySelector('h1')?.textContent ?? document.querySelector('h2')?.textContent ?? '').trim(),
      heads: [...document.querySelectorAll('h1,h2,h3')].map((h) => {
        const r = h.getClientRects().length ? h.getBoundingClientRect() : null;
        return { text: (h.innerText ?? h.textContent ?? '').trim(), top: r ? Math.round(r.top + window.scrollY) : null };
      }),
      sections: [...new Set([...document.querySelectorAll('[data-section]')].map((e) => e.getAttribute('data-section')))],
      text: document.body?.innerText ?? '',
      badImages: [...document.images].filter((i) => !(i.complete && i.naturalWidth > 0)).map((i) => (i.getAttribute('src') ?? '').slice(0, 60)),
      badFonts: [...document.fonts].filter((f) => f.status === 'error').map((f) => f.family),
      height: Math.max(document.documentElement.scrollHeight, document.body?.scrollHeight ?? 0),
    };
  });
  await page.waitForTimeout(300);
  probe.headings = probe.heads.filter((h) => h.text).map((h) => h.text);
  for (const b of probe.badImages) failed.push(`image ${b} を読めない`);
  for (const f of probe.badFonts) failed.push(`font ${f} を読めない`);
  let n = 0;
  if (failed.length === 0) {
    // 隣どうしを overlap px 重ねる（1 枚の下の端の中身が、次の画像の上に続く。切れ目を崩れと読み違えないため）
    // 最後に細い帯が残るなら、前の画像に足す（policy の min_tail_px）。
    for (const { y, h } of slicePlan(probe.height, sliceH, overlap, POLICY.slice.min_tail_px)) {
      n++;
      const png = await page.screenshot({ fullPage: true, clip: { x: 0, y, width, height: h } });
      files.push([`images/${prefix}-${String(n).padStart(2, '0')}.png`, png, width, { y, h }]);
    }
  }
  await page.close();
  return { probe, failed: [...new Set(failed)], slices: n };
}

// 縦の切り方。隣どうしを overlap px 重ねる。最後の画像が足す新しい中身が minTail px に満たないなら、その分を前の画像に足して終える
// （重なりだけの細い帯を 1 枚にしない。足した画像は height + minTail px より低い）。
export function slicePlan(pageH, sliceH, overlap, minTail) {
  const out = [];
  for (let y = 0; ; y += sliceH - overlap) {
    const rest = pageH - y;
    if (rest <= sliceH || rest - sliceH < minTail) { out.push({ y, h: Math.max(1, rest) }); return out; }
    out.push({ y, h: sliceH });
  }
}

// 見出し（h1〜h3）の印：画像ごとに、その画像に頭が入る見出しの番号（ページの上からの順。1 から）と、画像の中の高さ。
// 番号は 1280px の見出しの並び（buildEchoKey と同じ）。375px では同じ要素の位置を使う。下の端 mark_px に頭がある見出しは、次の画像に任せる。
// 横に並んだ見出し（頭の高さの差が policy の slice.mark_px 未満）には印を付けない（番号が重なって読めない。どれの印かも決まらない）。
function headingMarks(pcHeads, heads, slices, last) {
  const MARK = POLICY.slice.mark_px;
  const order = pcHeads.map((h, i) => (h.text ? i : -1)).filter((i) => i >= 0);
  const all = order.map((dom, i) => ({ n: i + 1, top: heads[dom]?.text ? heads[dom].top : null })).filter((m) => m.top !== null);
  const alone = all.filter((m) => !all.some((o) => o !== m && Math.abs(o.top - m.top) < MARK));
  return slices.map(({ y, h }, k) => alone.filter((m) => m.top >= y && m.top < y + h - (k === last ? 0 : MARK)).map((m) => ({ n: m.n, y: m.top - y })));
}

// 役ごとの確認コードの画像。文字列でプロンプトに書かせず、画像のファイルとして渡す。
async function nonceImage(browser, code) {
  const page = await browser.newPage({ viewport: { width: 520, height: 150 } });
  await page.setContent(`<body style="margin:0;background:#fff;color:#111"><div style="font:700 64px/150px ui-monospace,Menlo,monospace;text-align:center;letter-spacing:.08em">${code}</div></body>`);
  const png = await page.screenshot();
  await page.close();
  return png;
}

// 画像の下に帯を足し、画像の名前・確認の文字・続く先を描く（帯はページの外。審査員は確認の文字を全部写して返す）。
// 左にも帯を足し、見出しの頭の高さに番号の印（#1・#2…）を描く。審査員は見出しを数えず、番号の印で探す（ラベルや小さな帯を見出しと数え違えた）。
async function stampImage(browser, png, width, label, band, marks, gutter) {
  const page = await browser.newPage({ viewport: { width: width + gutter, height: 100 } });
  const esc = (x) => String(x).replace(/[&<>]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' })[c]);
  const tags = marks.map((m) => `<div style="position:absolute;left:0;top:${m.y}px;width:${gutter}px;text-align:center;font:700 16px/22px ui-monospace,Menlo,monospace">#${m.n}</div>`).join('');
  await page.setContent(`<body style="margin:0;background:#fff"><div style="display:flex"><div style="position:relative;flex:none;width:${gutter}px;background:#222;color:#fff">${tags}</div><img style="display:block;width:${width}px" src="data:image/png;base64,${png.toString('base64')}"></div><div style="box-sizing:border-box;height:${band}px;padding:0 10px;background:#222;color:#fff;font:700 18px/${band}px ui-monospace,Menlo,monospace;white-space:nowrap;overflow:hidden">${esc(label)}</div></body>`);
  const out = await page.screenshot({ fullPage: true });
  await page.close();
  return out;
}

// claim_gate の報告（jev-report.json）を、このページの版のものに限って pack に写す。別の版のものは写さない（brief は「Jev 未実行」と伝える）。
// 探す順：--jev-report で渡された 1 つ → repo の build の置き場の下（claim_gate の既定。judging_lib.mjs の jevReportPath）→ ページの隣（昔の置き場。読むだけ。
// claim_gate はもう書かない）。どれも、中の page_sha256 が今のページと合うものだけを写す。
function copyJevReport(pagePath, outDir, sha, repo, explicit) {
  const candidates = [];
  if (explicit) candidates.push(resolve(explicit));
  else {
    if (repo) { try { candidates.push(jevReportPath(repo, 'page', pagePath)); } catch { /* 置き場を決められない repo は、次の候補へ */ } }
    candidates.push(join(dirname(resolve(pagePath)), 'jev-report.json'));
  }
  const src = candidates.find((c) => existsSync(c));
  if (!src) { say('Jev の報告（claim_gate の jev-report.json）が無い。--repo を付けて render するか、--jev-report で渡す。審査員に Jev の参考は渡らない'); return; }
  let rep = null;
  try { rep = JSON.parse(readFileSync(src, 'utf8')); } catch { /* 読めない報告は写さない */ }
  if (!rep || rep.page_sha256 !== sha) { say('Jev の報告は、このページの版のものでない（古い）ので、pack に写さない。claim_gate を走らせ直す'); return; }
  copyFileSync(src, join(outDir, 'jev-report.json'));
}

const PACK_FILES = /^(pc|sp)-\d+\.png$|^(identity|echo-key|proof-map|handout|VOID|section-hashes|jev-report)\.json$|^page-text\.txt$/;

async function runRender(pos, opt) {
  if (pos.length !== 3) throw new InputError('使い方: node judging_kit.mjs render <playwright の dir か auto> <page.html> <out-dir> [--ledger ledger.json] [--diagnose] [--repo <repo>] [--slice <px>]');
  const [pwDir, pagePath, outDir] = pos;
  if (!existsSync(pagePath)) throw new InputError(`ページを読めない: ${basename(pagePath)}`);
  const SL = POLICY.slice;
  const sliceH = opt.slice ? Number(opt.slice) : SL.height_px;
  if (!Number.isInteger(sliceH) || sliceH < 200 || sliceH <= SL.overlap_px * 2) throw new InputError(`--slice は 200 以上で、重なり（${SL.overlap_px}px）の 2 倍より大きい整数（px）`);
  const ledger = opt.ledger ? readJson(opt.ledger, '控え') : null;
  const st = stateOf(ledger);
  if (st.blocked && !opt.diagnose) {
    say(`審査を始めない: 控えの judging が blocked（verdict ${ledger.verdict ?? '?'}）。${st.red?.length ? `赤か走っていない検査: ${st.red.join(', ')}。` : ''}機械の門を緑にしてから（playbooks/persuade.md の 8）。直す前の診断だけ回すなら --diagnose（控えは書き換えない）`);
    return 2;
  }
  let mode = st.mode, stateLabel = st.label;
  if (opt.diagnose && mode === 'allowed') { mode = 'diagnosis-only'; stateLabel = `diagnosis-only (requested; ${ledger ? 'the ledger allows judging' : 'no ledger'})`; }
  mkdirSync(outDir, { recursive: true });
  for (const sub of ['', 'images', 'nonce']) {
    const d = join(outDir, sub);
    if (existsSync(d)) for (const f of readdirSync(d)) if (sub ? /\.png$/.test(f) : PACK_FILES.test(f)) unlinkSync(join(d, f));
  }
  const bytes = readFileSync(pagePath);
  const chromium = await loadChromium(pwDir, opt.repo ? resolve(opt.repo) : null);
  let browser;
  try { browser = await chromium.launch(); } catch (e) { throw new InputError(`ブラウザを起動できない: ${String(e.message).split('\n')[0]}。${PW_HELP}`); }
  const url = pathToFileURL(resolve(pagePath)).href;
  const files = [];
  let pc, sp, echoKey, nonces = [];
  const marksByImage = {};
  try {
    pc = await drawOnce(browser, url, 1280, 800, sliceH, SL.overlap_px, files, 'pc');
    sp = await drawOnce(browser, url, 375, 700, sliceH, SL.overlap_px, files, 'sp');
    const reasons0 = [...pc.failed, ...sp.failed];
    if (!reasons0.length) {
      const names = files.map(([n]) => n.replace(/^images\//, ''));
      for (const [d, prefix] of [[pc, 'pc'], [sp, 'sp']]) {
        const idx = files.map((f, i) => (f[0].startsWith(`images/${prefix}-`) ? i : -1)).filter((i) => i >= 0);
        const marks = headingMarks(pc.probe.heads, d.probe.heads, idx.map((i) => files[i][3]), idx.length - 1);
        idx.forEach((i, k) => { marksByImage[names[i]] = marks[k]; });
      }
      const marked = [...new Set(Object.values(marksByImage).flat().map((m) => m.n))].sort((a, b) => a - b);
      if (!marked.length) throw new InputError('印を付けられる見出し（h1〜h3。横に並ばないもの）が 1 つも無い。審査員に写させる見出しを決められない');
      echoKey = buildEchoKey(pc.probe.headings, names, marked);
      for (let i = 0; i < files.length; i++) {
        const [name, png, width] = files[i];
        const base = names[i].replace(/\.png$/, ''), next = names[i + 1]?.slice(0, 2) === base.slice(0, 2) ? names[i + 1].replace(/\.png$/, '') : null;
        files[i] = [name, await stampImage(browser, png, width, `${base}  ${echoKey.images[names[i]]}  ${next ? `↓ ${next} に続く` : 'ページの終わり'}`, SL.code_band_px, marksByImage[names[i]], SL.mark_gutter_px)];
      }
      for (const role of [...ROLE_IDS, 'vf']) nonces.push([`nonce/${role}.png`, await nonceImage(browser, echoKey.roles[role].nonce)]);
    }
  } finally { await browser.close(); }
  const reasons = [...pc.failed.map((x) => `1280px: ${x}`), ...sp.failed.map((x) => `375px: ${x}`)];
  if (reasons.length) {
    writeFileSync(join(outDir, 'VOID.json'), JSON.stringify({ void: true, reasons }, null, 2) + '\n');
    say(`VOID: 画像・フォントの読み込みに失敗した描画は無効（審査員に渡さない）: ${reasons.slice(0, 4).join(' / ')}`);
    return 2;
  }
  mkdirSync(join(outDir, 'images'), { recursive: true });
  mkdirSync(join(outDir, 'nonce'), { recursive: true });
  for (const [name, png] of [...files, ...nonces]) writeFileSync(join(outDir, name), png);
  const sha = sha256(bytes);
  const title = collapse(pc.probe.title), h1 = collapse(pc.probe.h1);
  const identity = {
    void: false, page: basename(pagePath), title, h1, content_sha256: sha, line: `${title} | ${h1} | ${sha.slice(0, 12)}`,
    slices: { pc: pc.slices, sp: sp.slices }, slice: { height_px: sliceH, overlap_px: SL.overlap_px, code_band_px: SL.code_band_px },
    page_height: { pc: pc.probe.height, sp: sp.probe.height }, sections: pc.probe.sections, images: files.map(([n]) => n.replace(/^images\//, '')), mode,
    heading_marks: { gutter_px: SL.mark_gutter_px, images: marksByImage },
    ...(mode === 'diagnosis-only' ? { state_label: stateLabel } : {}),
  };
  writeFileSync(join(outDir, 'identity.json'), JSON.stringify(identity, null, 2) + '\n');
  writeFileSync(join(outDir, 'echo-key.json'), JSON.stringify(echoKey, null, 2) + '\n');
  writeFileSync(join(outDir, 'page-text.txt'), pc.probe.text);
  copyJevReport(pagePath, outDir, sha, opt.repo ?? null, opt['jev-report'] ?? null);
  writeFileSync(join(outDir, 'section-hashes.json'), JSON.stringify(sectionHashes(bytes.toString('utf8')), null, 2) + '\n');      // 次の巡が「変わった節」を決める材料（審査員に渡さない）
  say(`描画 1 回：pc ${pc.slices} 枚・sp ${sp.slices} 枚（${sliceH}px ずつ、隣と ${SL.overlap_px}px 重ねる。下の帯に画像ごとの確認の文字、左の帯に見出しの番号の印）。審査員に渡すのは images/ と、役ごとの nonce/<役>.png（identity.json・echo-key.json・page-text.txt は調整役のもの。渡さない）`);
  say(`nonce の確認コードと写す見出しの文字は文字列でプロンプトに書かない（brief が書かない形で頼む文を作る）。確かめ役 vf の確認コードは nonce/vf.png。HTML を渡す役は、次に handout を作る`);
  if (mode === 'diagnosis-only') say(`mode: ${stateLabel}。結果の行にそう書く（合否は付けない）。`);
  return 0;
}

// ------------------------------------------------------------------ the rest

function runHandout(pos, opt) {
  if (pos.length !== 3) throw new InputError('使い方: node judging_kit.mjs handout <page.html> <pack-dir> <out-dir> [--repo <repo>]');
  const r = makeHandout(pos[0], pos[1], pos[2], opt.repo ? resolve(opt.repo) : null);
  say(`handout: ${join(pos[2], 'page', 'index.html')}（引き先の印 ${r.proofs} 件を p-NNN に置き換え、コメント ${r.comments} 件を除いた）。mk には ${join(pos[2], 'sources')}/ も渡す`);
  for (const n of r.notes) say(`注意: ${n}`);
  return 0;
}

function runVerifyHandout(pos) {
  if (pos.length !== 2) throw new InputError('使い方: node judging_kit.mjs verify-handout <pack-dir> <handout.html>');
  const problems = verifyHandout(pos[0], pos[1]);
  for (const p of problems) out(`VOID ${basename(pos[1])}: ${p}`);
  if (!problems.length) out(`OK ${basename(pos[1])}: identity のページから作った handout で、引き先は伏せられている`);
  return problems.length ? 1 : 0;
}

function runLookup(pos, opt) {
  if (pos.length !== 2) throw new InputError('使い方: node judging_kit.mjs lookup <pack-dir> <proof-id> --repo <repo> [--find <text>]');
  out(lookupSource(pos[0], pos[1], opt.repo ?? null, { find: opt.find ?? null }));
  return 0;
}

function runBrief(pos, opt) {
  if (pos.length !== 2) throw new InputError('使い方: node judging_kit.mjs brief <pack-dir> <out-dir> [--handout <handout-dir>] [--target <target.txt>] [--types <dir>] [--note <text>] [--prev <decision.json>]');
  const r = briefRun({ pack: pos[0], out: pos[1], handout: opt.handout ?? null, target: opt.target ?? null, types: opt.types ?? null, note: opt.note ?? '', prev: opt.prev ?? null, judges: opt.judges ?? null, dispositions: opt.dispositions ?? null });
  for (const j of r.jobs) out(`${j.id}\t${j.model}\t${j.folder}`);
  if (r.jev.state === 'ok') say(`Jev の参考 ${r.jev.count} 件を、頼む文に「見る場所」として添えた（未検証の目印。所見ではない）${r.jev.omitted ? `。上限で ${r.jev.omitted} 件を省いた` : ''}`);
  else say(`Jev 未実行: ${r.jev.reason}。審査員には Jev の参考を渡していない（0 件の意味ではない）`);
  say(`brief: ${r.jobs.length} 件の仕事を ${r.out}/jobs.json に書いた。調整役は、jobs.json の各行を、そのモデルで、prompt.md を頼む文としてそのまま立てる（頼む文を書き足さない・書き換えない）。返事は answers/ に書かれる`);
  return 0;
}

function runCandidates(pos, opt) {
  if (pos.length !== 1 || !opt.pack || !opt.out) throw new InputError('使い方: node judging_kit.mjs candidates <judging-dir> --pack <pack-dir> --out <vf-dir> [--handout <handout-dir>] [--repo <repo>]');
  const r = candidatesRun({ judging: pos[0], pack: opt.pack, out: opt.out, handout: opt.handout ?? null, repo: opt.repo ?? null, judges: opt.judges ?? null, prev: opt.prev ? readJson(opt.prev, '前の巡の判定') : null, dispositions: loadFindingDispositions(opt.dispositions ?? null) });
  for (const n of r.notes) say(`注意: ${n}`);
  if (!r.count) { say('候補は 0 件: no verifier needed（確かめ役は要らない）。decide に --verify を付けても付けなくてもよい'); return 0; }
  for (const j of r.jobs) out(`${j.id}\t${j.model}\t${j.folder}`);
  say(`候補 ${r.count} 件。${opt.out}/jobs.json の確かめ役を、そのモデルで立て、返事（${opt.out}/answers/vf-1.json）を decide --verify ${opt.out} に渡す`);
  return 0;
}

function runVerify(pos, opt) {
  if (pos.length !== 2) throw new InputError('使い方: node judging_kit.mjs verify <pack-dir> <judging-dir> [--roster <roster.json>]');
  let bad = 0;
  const { echoes, roster } = scoringEchoes(pos[1], pos[0], opt.roster ?? null);
  for (const e of echoes) {
    if (e.void) { bad++; out(`VOID ${e.file}: ${e.void}。この採点は無効（渡した材料を見ていない）`); } else out(`OK ${e.file}: echo が一致`);
  }
  for (const m of roster.missing) { bad++; out(`MISSING ${m.file}: ${m.role} の ${m.slot} 回目の返事が無い（${m.reason}）。決まった場所に書かれていない`); }
  for (const f of roster.unexpected) out(`UNEXPECTED ${f}: 名簿に無い返事（数えない）`);
  if (!roster.recorded) { bad++; out('NO-ROSTER: 名簿（brief が書く roster.json）が無い。返事が全部そろったか確かめられない'); }
  return bad ? 1 : 0;
}

function runDecide(pos, opt) {
  if (pos.length !== 1 || !opt.pack) throw new InputError('使い方: node judging_kit.mjs decide <judging-dir> --pack <pack-dir> [--repo <repo>] [--calibration <calibration.json>] [--prev <decision.json>] [--verify <vf-dir>] [--jobs <jobs.json>] [--roster <roster.json>] [--workdir <dir>] [--out <decision.json>]');
  const d = decideRun({
    dir: pos[0], pack: opt.pack, repo: opt.repo ?? null,
    calibration: opt.calibration ? readJson(opt.calibration, '基準ページの照合の結果') : null,
    prev: opt.prev ? readJson(opt.prev, '前の巡の判定') : null,
    dispositions: loadFindingDispositions(opt.dispositions ?? (opt.prev ? join(dirname(resolve(opt.prev)), 'finding-dispositions.json') : null)),
    verify: opt.verify ?? null, rosterPath: opt.roster ?? null, workdir: opt.workdir ?? null,
    jobs: (opt.jobs ?? []).flatMap((x) => x.split(',')).map((x) => x.trim()).filter(Boolean),
  });
  const json = JSON.stringify(d, null, 2) + '\n';
  if (opt.out) writeFileSync(opt.out, json);
  out(json.trimEnd());
  say(`結果: ${d.label}${d.reasons.length ? `\n  ${d.reasons.slice(0, 8).join('\n  ')}` : ''}`);
  const adv = d.advisory_summary;
  if (adv.total) say(`覚え書き ${adv.total} 件（${Object.entries(adv.by_kind).map(([k, n]) => `${k} ${n}`).join('・')}）。数えないが、次の巡の前に読む（場所ごとの数は advisory_summary.groups）。本物の欠陥は直す一覧に写す`);
  return d.verdict === 'ready' ? 0 : 1;
}

function runCalibrate(pos, opt) {
  let setPath, calDir;
  if (pos.length === 2) [setPath, calDir] = pos;
  else if (pos.length === 1 && opt.repo) { setPath = referenceSetPath(opt.repo); calDir = pos[0]; }
  else throw new InputError('使い方: node judging_kit.mjs calibrate <reference-set.json> <calibration-dir> [--repo <repo>] [--out <calibration.json>]（--repo だけなら一覧は policy の置き場）');
  const r = calibrateRefs({ setPath, calDir, repo: opt.repo ?? null });
  const json = JSON.stringify(r, null, 2) + '\n';
  if (opt.out) writeFileSync(opt.out, json);
  out(json.trimEnd());
  say(`基準ページの照合: ${r.label}`);
  return r.state === 'failed' ? 1 : 0;
}

function runReference(pos, opt) {
  if (pos[0] !== 'add' || pos.length !== 2) throw new InputError('使い方: node judging_kit.mjs reference add <reference-set.json> --id … --page … --judgement acceptable|not-acceptable --owner-words … --judged-on YYYY-MM-DD');
  const trailer = addReference(pos[1], { id: opt.id, page: opt.page, judgement: opt.judgement, owner_words: opt['owner-words'], judged_on: opt['judged-on'] }, opt.repo ?? null);
  say(`記録した。オーナーの言葉と日付を、commit メッセージか PR 本文にも書く:`);
  out(trailer);
  return 0;
}

// ------------------------------------------------------------------ main

const VALUE_OPTS = new Set(['ledger', 'repo', 'slice', 'pack', 'calibration', 'prev', 'out', 'id', 'page', 'judgement', 'owner-words', 'judged-on', 'handout', 'target', 'types', 'note', 'judges', 'verify', 'find', 'jobs', 'roster', 'workdir', 'dispositions', 'jev-report']);
const REPEAT_OPTS = new Set(['jobs']);                 // 何度書いてもよい（値を集める）
const FLAG_OPTS = new Set(['diagnose']);

export function parseArgs(argv) {
  const pos = [], opt = {};
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a.startsWith('--') && VALUE_OPTS.has(a.slice(2))) {
      if (i + 1 >= argv.length) throw new InputError(`${a} に値が要る`);
      const k = a.slice(2), v = argv[++i];
      if (REPEAT_OPTS.has(k)) (opt[k] ??= []).push(v); else opt[k] = v;
    }
    else if (a.startsWith('--') && FLAG_OPTS.has(a.slice(2))) opt[a.slice(2)] = true;
    else if (a.startsWith('--')) throw new InputError(`知らないオプション ${a}`);
    else pos.push(a);
  }
  return { pos, opt };
}

// Node gives import.meta.url as the real path but argv[1] as typed; through a skill link (an account's skills/ links to
// the canon) they differ, and comparing them raw ran nothing and exited 0. Compare real paths.
const startedDirectly = (() => { try { return !!process.argv[1] && realpathSync(process.argv[1]) === realpathSync(fileURLToPath(import.meta.url)); } catch { return false; } })();
if (startedDirectly) {
  try {
    const [sub, ...rest] = process.argv.slice(2);
    const { pos, opt } = parseArgs(rest);
    const run = { render: runRender, handout: runHandout, 'verify-handout': runVerifyHandout, lookup: runLookup, brief: runBrief, candidates: runCandidates, verify: runVerify, decide: runDecide, calibrate: runCalibrate, reference: runReference }[sub];
    if (!run) throw new InputError('使い方: node judging_kit.mjs render|handout|verify-handout|lookup|brief|candidates|verify|decide|calibrate|reference …（先頭のコメント）');
    process.exitCode = await run(pos, opt);
  } catch (e) {
    if (e instanceof InputError) { say(`入力エラー: ${e.message}`); process.exitCode = 2; }
    else { say(`想定外のエラー: ${e.stack ?? e}`); process.exitCode = 2; }
  }
}

#!/usr/bin/env node
/**
 * 描画後の審美・レイアウトを決定論的に実測する（成果物の種類の名前は付けない。当てる検査は --profile が決める）。
 *
 * 設計方針: ここに主観を入れない。「美しいか」は判定しない。
 * 判定するのは「意図した設計が実際の画面で成立しているか」だけで、すべて数値で出す。
 * 主観の採点は references/marketing-rubric.md 側（独立レビュアー）の仕事。
 *
 * 存在チェック（lang があるか、alt があるか）は既存の validator が持っている。
 * このスクリプトが足すのは **描画結果の実測** — 存在しても効いていない、
 * 通っているのに見えていない、を捕まえる層。
 *
 * 画素の評価は必ず **スクリーンショット**（合成後）に対して行う。
 * img を canvas に drawImage すると元画像を読むだけで、scrim・filter・重なりが
 * 反映されず「実際にどう見えているか」を測れない（v1 でこの誤りを踏んだ）。
 *
 * 使い方:
 *   node measure_render.mjs <url> --profile <id> --manifest ux/design/.resolved/web.json [--viewports <widths>] [--schemes <schemes>] [--json out.json] [--state '{"name":"open","steps":[{"click":"#open"}]}'] [--target-label <env or env#state>]
 *   --measurement-hosts <a,b>: the bare hostnames the page's measurement tag calls (the outline's `measurement.hosts`). Needs --environment. A declared host is answered with
 *     an empty stub and counted (report.measurement), never sent to the network; any other remote host is aborted and fails the run (undeclared-remote-request).
 *   --viewports / --schemes: with --environment, copy the fixed environment's `viewports` widths and `schemes` (the same set, any order: the run follows the environment's order).
 *     A different set stops with exit 2 and one stderr line naming the cause (viewports-mismatch / schemes-mismatch print the pinned and the given values).
 *   --target-label: the gate's name for this render. Only a thin-layer repository's deviations scoped to targets read it.
 *
 * 閾値とプロファイル（当てる検査・当てない検査と理由・幅と配色）は own-design-author/references/measurement-profiles.json。
 * プロファイルを省く・知らない id を渡すと実行しない（合格にしない）。
 * 結果の measured は実際に測った件数（runs と targets）。0 件は合格にしない。
 *
 * 終了コード: 0 = 失格なし / 1 = 失格あり（測った件数 0 を含む） / 2 = 実行不能
 */

import { writeFileSync, existsSync, unlinkSync } from "node:fs";
import { layerRel, repoFromResolved } from "../../own-design-author/scripts/layer_paths.mjs";
import {hostProblem} from "../../own-design-author/scripts/measurement_hosts.mjs";
import {loadEnvironment,verifyRuntime,configureFonts,trackFonts,renderEvidence,compareRepeats,fixedLaunchOptions,describeRenderFailure,parseState,applyState,settleFonts,stableCapture} from "../../own-design-author/scripts/fixed_render.mjs";
import { loadManifest, collectDesign, collectItemChecks } from "../../own-design-author/scripts/resolved_contract.mjs";
import { contrastKit, kitSource } from "../../own-design-author/scripts/contrast_kit.mjs";
import { loadRegistry, profileOf } from "../../own-design-author/scripts/measurement_profiles.mjs";
import {loadPlaywright as locateRuntime, pinnedVersion, locateCompanion} from "../../own-design-author/scripts/playwright_runtime.mjs";
import {FOLDER_ORIGIN, openFolder, folderFile} from "../../own-design-author/scripts/folder_origin.mjs";
import {judgedRuns, measuredCounts, measuredLine} from "./render_runs.mjs";

// Playwright comes from the project, else the per-machine runtime of the version pinned in --environment.
function loadPlaywright() {
  const i = process.argv.indexOf("--environment");
  return locateRuntime({version: pinnedVersion(i === -1 ? null : process.argv[i + 1])});
}

const args = process.argv.slice(2);
// Every option takes a value, so the page is the first argument that is neither an option nor an option's value.
const positional = (() => { for (let i = 0; i < args.length; i++) { if (args[i].startsWith("--")) { i++; continue; } return args[i]; } return undefined; })();
let url = positional;
if (!url) {
  console.error(`使い方: node measure_render.mjs <url> --profile <id> --manifest ${layerRel('resolved', 'web.json')} [--viewports <widths>]`);
  console.error(`build folder のページ（サーバーを立てない）: node measure_render.mjs <ページの相対パス> --folder <build folder> --profile <id> --manifest … --environment ${layerRel('render_environment')} --viewports … --schemes …`);
  process.exit(2);
}
const flag = (name, fallback) => {
  const i = args.indexOf(`--${name}`);
  return i === -1 ? fallback : args[i + 1];
};
// --folder <dir>: the page (a path inside the folder) is measured from the folder on a synthetic origin; no server, no file: URL.
// Fonts there are accepted by the content hash the fixed environment pins, so it needs --environment (folder_origin.mjs).
const folderFlag = flag('folder', null);
let folderRoot = null;
if (folderFlag !== null) {
  if (!flag('environment', null)) { console.error('--folder は --environment と一緒に使う（固定環境でだけ、フォントを中身の hash で照らして測る）'); process.exit(2); }
  try { folderRoot = openFolder(folderFlag); } catch { console.error('--folder の dir が無い'); process.exit(2); }
  if (/^[a-z][a-z0-9+.-]*:/i.test(url) || !folderFile(folderRoot, '/' + url.replace(/^\/+/, ''))) {
    console.error('--folder を使うときのページは、その dir の中のファイルの相対パス（例: index.html）。URL・dir の外・無いファイルは測らない');
    process.exit(2);
  }
  url = FOLDER_ORIGIN + '/' + url.replace(/^\/+/, '');
}
const registry = loadRegistry();
const profile = flag('profile', null);
let profileDef;
let state;
try { state = parseState(flag('state', null)); }
catch { console.error('invalid --state; expected {"name":..., "steps":[...]} with click/focus/fill/submit steps'); process.exit(2); }
const viewportsFlag = flag("viewports", null);
const schemesFlag = flag("schemes", null);
const jsonOut = flag("json", null);
// Declared measurement hosts: validated before any file or browser is touched; each problem names the entry, the last stderr line carries it.
let measurementHosts = null;
if (args.includes("--measurement-hosts")) {
  const raw = flag("measurement-hosts", "");
  const hosts = typeof raw === "string" ? raw.split(",") : [];
  const bad = hosts.map((h) => [h, hostProblem(h)]).find(([, why]) => why);
  const dup = hosts.find((h, i) => hosts.indexOf(h) !== i);
  const cause = !raw || raw.startsWith("--") ? "needs a comma list of bare hostnames" : bad ? `「${bad[0].slice(0, 60) || "(空の項目)"}」: ${bad[1]}` : dup ? `${dup} が重複` : null;
  if (cause) { console.error(`invalid --measurement-hosts: ${cause}`); process.exit(2); }
  if (!flag("environment", null)) { console.error("--measurement-hosts は --environment と一緒に使う（固定環境でだけ、リクエストを宣言したホストに照らして測る）"); process.exit(2); }
  measurementHosts = hosts;
}
// The rendered target this run measures (the gate's label: the URL's environment variable, or `<env>#<state>`). A thin-layer
// repository's deviations may be scoped to targets; a run without a label matches only the deviations scoped to '*' or to selectors.
const targetLabel = flag('target-label', undefined);
// A report left by an earlier run must not outlive a run that stops, whatever the reason.
let staleReportError = null;
try { if (jsonOut && flag('environment', null) && existsSync(jsonOut)) unlinkSync(jsonOut); } catch (error) { staleReportError = error; }
const manifestPath = flag('manifest', layerRel('resolved', 'web.json'));
// The repository comes from the manifest path text alone, before any file is touched: a repository that moved to a
// layout this version does not read stops here with the layout message (not a bare ENOENT, and before any browser).
let repoRoot;
try { repoRoot = repoFromResolved(manifestPath); }
catch (error) {
  if (String(error.message).startsWith('LAYER_LAYOUT_FOREIGN_ROOT')) { console.error(error.message); process.exit(2); }
}
// No profile, no measurement: which checks apply is the profile's decision, and a run without one is not a pass.
try { profileDef = profileOf(registry, profile); }
catch { console.error(`invalid measurement profile; expected one of: ${Object.keys(registry.profiles).join(', ')} (--profile <id>)`); process.exit(2); }
let manifest;
try {
  if (staleReportError) throw staleReportError;
  manifest = loadManifest(manifestPath);
}
catch (e) {
  // Our own messages name the changed input (repo-relative path and short hashes). A filesystem error carries an absolute path, so it is not echoed.
  const why = e instanceof Error && !e.code ? ` (${String(e.message).slice(0, 300)})` : '';
  console.error(`resolved manifest unavailable, invalid or stale; rerun L0${why}`);
  process.exit(2);
}
let viewports = (viewportsFlag ?? profileDef.viewports.join(","))
  .split(",")
  .map((v) => Number(v.trim()))
  .filter(Boolean);
let schemes = (schemesFlag ?? profileDef.schemes.join(",")).split(",").filter(Boolean);
if (!viewports.length || !schemes.length) { console.error('zero measurement runs'); process.exit(2); }
// The checks this profile applies; a check outside it is never evaluated and is reported as skipped with its reason.
const applies = new Set(profileDef.applies);


/**
 * 閾値。値は own-design-author/references/measurement-profiles.json が持ち、根拠と緩めた履歴は
 * references/measurement-thresholds.md に残す。ここには数値を書かない。黙って緩めると検査が意味を失う。
 */
const T = {
  ...registry.thresholds,
  contrastMin: manifest.minimums.text_contrast,
  largeContrastMin: manifest.minimums.large_text_contrast,
  tapTargetMin: manifest.minimums.target_size_px,
};

// ---- ページ内で走る DOM/CSSOM 計測（画素は扱わない） ----
function collect(T) {
  const px = (v) => parseFloat(v) || 0;
  const vis = (el) => {
    const s = getComputedStyle(el);
    if (s.display === "none" || s.visibility === "hidden" || s.opacity === "0")
      return false;
    const r = el.getBoundingClientRect();
    return r.width > 0 && r.height > 0;
  };
  const all = [...document.querySelectorAll("body *")].filter(vis);

  const srgb = (c) => {
    const m = c.match(/[\d.]+/g);
    if (!m) return null;
    const [r, g, b, a = 1] = m.map(Number);
    return { r, g, b, a };
  };
  // The contrast arithmetic is the design skill's contrast kit, injected into the page before this runs.
  if (!window.__contrastKit) throw new Error("contrast kit not injected");
  const ratio = window.__contrastKit.ratio;
  // 透明を遡って合成する。透明のまま比べると常に緑になる。
  // 不透明な背景色を遡って探す。途中に背景画像・グラデ・重ねた <img> がある場合は
  // CSS だけでは合成結果が分からないので null を返し、Node 側の画素評価へ回す。
  const imgBoxes = [...document.querySelectorAll("img")]
    .filter(vis)
    .map((im) => ({ el: im, r: im.getBoundingClientRect() }));
  const overlapsImage = (el) => {
    const a = el.getBoundingClientRect();
    return imgBoxes.some(
      ({ el: im, r: b }) =>
        !el.contains(im) &&
        a.left < b.right &&
        a.right > b.left &&
        a.top < b.bottom &&
        a.bottom > b.top,
    );
  };
  const effectiveBg = (el) => {
    let node = el;
    while (node && node !== document.documentElement) {
      const st = getComputedStyle(node);
      // 自分（または祖先）が不透明な面を持つならそれが背景。背後に画像が
      // 重なっていても関係ない（ボタンなど）。この順序を逆にすると誤検知する。
      const c = srgb(st.backgroundColor);
      if (c && c.a > 0.95) return c;
      if (st.backgroundImage && st.backgroundImage !== "none") return null;
      if (overlapsImage(node)) return null;
      node = node.parentElement;
    }
    const c = srgb(getComputedStyle(document.body).backgroundColor);
    return c && c.a > 0.95 ? c : { r: 255, g: 255, b: 255, a: 1 };
  };
  // SVG の文字の背後の色。同じ <svg> の中で文字より前に描かれる図形のうち、点を塗りで覆うものを
  // 描画順に重ねる（線は細いので数えない）。単色でない塗りがあれば null（未検証）。
  // 一番下は <svg> を置いた HTML 側の背景。それが画像なら undefined を返し、画素の評価へ回す。
  const svgBackgroundAt = (text, x, y) => {
    const svg = text.closest("svg");
    let bg = effectiveBg(svg);
    if (!bg) return undefined;
    const shapes = [...svg.querySelectorAll("rect,circle,ellipse,path,polygon")]
      .filter((shape) => shape.compareDocumentPosition(text) & Node.DOCUMENT_POSITION_FOLLOWING)
      // defs・clipPath などの中の図形は描かれない。描かれない図形を背景に数えると判定が狂う。
      .filter((shape) => !shape.closest("defs,clipPath,mask,pattern,symbol,marker"))
      .filter((shape) => shape.checkVisibility({ visibilityProperty: true, opacityProperty: true }));
    for (const shape of shapes) {
      const st = getComputedStyle(shape);
      if (st.fill === "none") continue;
      const matrix = shape.getScreenCTM();
      if (!matrix) continue;
      const local = new DOMPoint(x, y).matrixTransform(matrix.inverse());
      if (!shape.isPointInFill(local)) continue;
      if (!/^rgba?\(/.test(st.fill)) return null;
      const c = srgb(st.fill);
      const alpha = (c.a ?? 1) * Number(st.fillOpacity) * Number(st.opacity);
      bg = { r: c.r * alpha + bg.r * (1 - alpha), g: c.g * alpha + bg.g * (1 - alpha),
        b: c.b * alpha + bg.b * (1 - alpha), a: 1 };
    }
    return bg;
  };
  const isSvgText = (el) =>
    el instanceof SVGElement && ["text", "tspan", "textPath"].includes(el.localName) && !!el.closest("svg");
  let svgTextMeasured = 0;
  const hasText = (el) =>
    [...el.childNodes].some(
      (n) => n.nodeType === 3 && n.textContent.trim().length > 0,
    );
  // 横スクロールできる祖先の中の要素は「はみ出し」ではない（意図した内部スクロール）
  const inScroller = (el) => {
    let node = el.parentElement;
    while (node && node !== document.body) {
      const ox = getComputedStyle(node).overflowX;
      if (ox === "auto" || ox === "scroll") return true;
      node = node.parentElement;
    }
    return false;
  };

  // Native checkbox/radio labels enlarge the hit target only when associated,
  // contiguous with that control, and reachable through the rendered hit map.
  // This is geometry/native semantics evidence, not a test of application event handlers.
  const labelTarget = control => {
    if (!control.matches('input[type=checkbox],input[type=radio]') || control.disabled) return null;
    for (const label of control.labels || []) {
      if (label.control !== control || !vis(label) || getComputedStyle(label).pointerEvents === 'none') continue;
      const original = control.getBoundingClientRect(), area = label.getBoundingClientRect();
      if (area.width < T.tapTargetMin || area.height < T.tapTargetMin ||
          original.left < area.left || original.right > area.right ||
          original.top < area.top || original.bottom > area.bottom) continue;
      const scroll = [];
      for (let node = label.parentElement; node; node = node.parentElement)
        scroll.push([node, node.scrollLeft, node.scrollTop]);
      const before = [window.scrollX, window.scrollY];
      let reachable = false;
      try {
        label.scrollIntoView({block:'center',inline:'nearest',behavior:'instant'});
        const box = label.getBoundingClientRect();
        const points = [[box.left+1,box.top+1],[box.right-1,box.top+1],
          [box.left+1,box.bottom-1],[box.right-1,box.bottom-1],
          [(box.left+box.right)/2,(box.top+box.bottom)/2]];
        reachable = points.every(([x,y]) => {
          const hit = document.elementFromPoint(x,y);
          return hit === control || (hit && (hit === label || label.contains(hit)) &&
            !hit.closest('a[href],button,input,select,textarea,[role=button],[role=link]'));
        });
      } finally {
        for (const [node,left,top] of scroll) node.scrollTo({left,top,behavior:'instant'});
        window.scrollTo({left:before[0],top:before[1],behavior:'instant'});
      }
      if (reachable) return area;
    }
    return null;
  };

  const kinds = {
    fontSize: new Set(),
    lineHeight: new Set(),
    radius: new Set(),
  };
  const spacingSeen = new Map();
  const spacingOutliers = [];
  const contrastFails = [];
  const pendingContrast = [];
  const tapFails = [];
  const overflow = [];
  const tooSmall = [];
  const bodySizes = [];
  let bodyLineHeightMin = Infinity;

  for (const el of all) {
    const s = getComputedStyle(el);
    kinds.fontSize.add(s.fontSize);
    if (px(s.borderTopLeftRadius) > 0) kinds.radius.add(s.borderTopLeftRadius);

    for (const p of [
      "marginTop",
      "marginBottom",
      "paddingTop",
      "paddingBottom",
      "paddingLeft",
      "paddingRight",
      "rowGap",
      "columnGap",
    ]) {
      const v = px(s[p]);
      if (v > 0) spacingSeen.set(v, (spacingSeen.get(v) || 0) + 1);
    }

    if (hasText(el)) {
      const size = px(s.fontSize);
      const lh = px(s.lineHeight) / size;
      if (Number.isFinite(lh) && lh > 0) kinds.lineHeight.add(lh.toFixed(2));
      if (size < T.textFontSizeFloor) {
        tooSmall.push({
          tag: el.tagName.toLowerCase(),
          text: el.textContent.trim().slice(0, 24),
          fontSize: size,
        });
      }
      // 本文＝長文を持つ p/li。最頻サイズを本文サイズとみなす（注記に引きずられない）
      if (["p", "li", "dd"].includes(el.tagName.toLowerCase())) {
        const chars = el.textContent.trim().length;
        if (chars > 40) {
          bodySizes.push(size);
          if (Number.isFinite(lh))
            bodyLineHeightMin = Math.min(bodyLineHeightMin, lh);
        }
      }

      // SVG の文字は fill で塗られ、背後は SVG 内の図形が決める。CSS の color と外側の背景で
      // 比べると、黒地に黒字でも合格してしまう。塗りの色を取り、背後は実画素で測る。
      const svgText = isSvgText(el);
      if (svgText) {
        svgTextMeasured++;
        const paint = /^rgba?\(/.test(s.fill) ? srgb(s.fill) : null;
        const opaque = paint && paint.a > 0.95 && Number(s.fillOpacity) > 0.95 && Number(s.opacity) > 0.95;
        const rect = el.getBoundingClientRect();
        if (!opaque || rect.width < 1 || rect.height < 1) {
          contrastFails.push({
            tag: el.tagName.toLowerCase(),
            text: el.textContent.trim().slice(0, 28),
            skipped: "SVG の文字の塗りが不透明な単色でなく未検証（緑にはしない）",
          });
        } else {
          // 文字の箱の中心と四隅寄りの 5 点で背後を求め、最も低い比で判定する。
          const points = [[0.5, 0.5], [0.25, 0.25], [0.75, 0.25], [0.25, 0.75], [0.75, 0.75]]
            .map(([fx, fy]) => svgBackgroundAt(el, rect.left + rect.width * fx, rect.top + rect.height * fy));
          const large = size >= 24 || (size >= 18.66 && Number(s.fontWeight) >= 700);
          const min = large ? T.largeContrastMin : T.contrastMin;
          if (points.some((bg) => bg === null)) {
            contrastFails.push({
              tag: el.tagName.toLowerCase(),
              text: el.textContent.trim().slice(0, 28),
              skipped: "SVG の文字の背後に単色でない塗りがあり未検証（緑にはしない）",
            });
          } else if (points.some((bg) => bg === undefined)) {
            // <svg> が画像の上にある: 背後は画素でしか分からない
            pendingContrast.push({
              tag: el.tagName.toLowerCase(),
              text: el.textContent.trim().slice(0, 28),
              fg: [paint.r, paint.g, paint.b],
              fontSize: size,
              bold: Number(s.fontWeight) >= 700,
              svg: true,
              x: Math.round(rect.left + window.scrollX),
              y: Math.round(rect.top + window.scrollY),
              w: Math.round(rect.width),
              h: Math.round(rect.height),
            });
          } else {
            const r = Math.min(...points.map((bg) => ratio(paint, bg)));
            if (r < min) {
              contrastFails.push({
                tag: el.tagName.toLowerCase(),
                text: el.textContent.trim().slice(0, 28),
                ratio: Number(r.toFixed(2)),
                min,
                fontSize: size,
                measuredBy: "svg-fill",
              });
            }
          }
        }
      }

      const fg = svgText ? null : srgb(s.color);
      const bg = effectiveBg(el);
      if (fg && !bg) {
        const rect = el.getBoundingClientRect();
        pendingContrast.push({
          tag: el.tagName.toLowerCase(),
          text: el.textContent.trim().slice(0, 28),
          fg: [fg.r, fg.g, fg.b],
          fontSize: size,
          bold: Number(s.fontWeight) >= 700,
          x: Math.round(rect.left + window.scrollX),
          y: Math.round(rect.top + window.scrollY),
          w: Math.round(rect.width),
          h: Math.round(rect.height),
        });
      }
      if (fg && bg) {
        const r = ratio(fg, bg);
        const bold = Number(s.fontWeight) >= 700;
        const large = size >= 24 || (size >= 18.66 && bold);
        const min = large ? T.largeContrastMin : T.contrastMin;
        if (r < min) {
          contrastFails.push({
            tag: el.tagName.toLowerCase(),
            text: el.textContent.trim().slice(0, 28),
            ratio: Number(r.toFixed(2)),
            min,
            fontSize: size,
          });
        }
      }
    }

    // タップ領域。文中のインラインリンクは WCAG 2.5.8 の例外なので除く。
    if (el.matches("a,button,[role=tab],[role=button],summary,input,select")) {
      const display = s.display;
      const inlineInText =
        el.tagName === "A" &&
        (display === "inline" || display === "inline-block") &&
        el.parentElement &&
        hasText(el.parentElement);
      if (!inlineInText) {
        const r = labelTarget(el) || el.getBoundingClientRect();
        if (r.height < T.tapTargetMin || r.width < T.tapTargetMin) {
          tapFails.push({
            tag: el.tagName.toLowerCase(),
            label: (el.innerText || el.getAttribute("aria-label") || "").slice(
              0,
              24,
            ),
            w: Math.round(r.width),
            h: Math.round(r.height),
          });
        }
      }
    }

    const r = el.getBoundingClientRect();
    if (
      r.width > 0 &&
      (r.left < -1 || r.right > window.innerWidth + 1) &&
      !inScroller(el)
    ) {
      overflow.push({
        tag: el.tagName.toLowerCase(),
        cls: (el.className || "").toString().slice(0, 30),
        left: Math.round(r.left),
        right: Math.round(r.right),
      });
    }
  }

  // 余白のスケール外検出。
  // 旧実装は「出現回数上位 12 値をトークンとみなし、残りを外れ値」としていたが、
  // 使われる余白の種類がそもそも 12 以下のページでは **何も外れ値にならず、
  // 検査が常に空振りしていた**（実測: 13/27/41px を仕込んでも 0 件）。
  // 実際のトークン体系は「ある基準単位の倍数」なので、基準単位を推定して
  // 割り切れない値を外れ値にする。これなら種類数に依存しない。
  const spacingRanked = [...spacingSeen.entries()].sort((a, b) => b[1] - a[1]);
  const base = (() => {
    // 4 と 8 のうち、より多くの値を説明できる方を基準にする。
    // どちらも説明率が低いならトークン体系が無いとみなし、検査を見送る。
    let best = null;
    for (const unit of [8, 4]) {
      const hit = spacingRanked.filter(([v]) => Math.abs(v % unit) < 0.51 || Math.abs((v % unit) - unit) < 0.51);
      const ratio = spacingRanked.length ? hit.length / spacingRanked.length : 0;
      if (ratio >= 0.6 && (!best || ratio > best.ratio)) best = { unit, ratio };
    }
    return best;
  })();
  if (base) {
    for (const [v, n] of spacingRanked) {
      const m = v % base.unit;
      if (Math.min(m, base.unit - m) > 0.51) {
        spacingOutliers.push({ value: v, count: n, base: base.unit });
      }
    }
  }

  // 本文サイズは最頻値で見る
  const freq = new Map();
  for (const s of bodySizes) freq.set(s, (freq.get(s) || 0) + 1);
  const bodyFontSize =
    [...freq.entries()].sort((a, b) => b[1] - a[1])[0]?.[0] ?? null;

  // 行長：80 文字を超える段落が実際に描かれた 1 行の長さ（いちばん広い行の幅 ÷ font-size。全角 1 字が 1）。
  // 箱の幅ではない：広い箱に収まる 1 行の文や、改行で区切った短い行は、長い行ではない。
  const measures = [...document.querySelectorAll("p,li,dd")]
    .filter((el) => vis(el) && el.textContent.trim().length > 80)
    .map((el) => {
      const fs = px(getComputedStyle(el).fontSize);
      const lines = new Map();
      const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        if (!node.textContent.trim()) continue;
        const range = document.createRange();
        range.selectNodeContents(node);
        for (const r of range.getClientRects()) {
          if (r.width <= 0 || r.height <= 0) continue;
          // 同じ行の断片（インラインの境目で分かれた矩形）は、上端が近いものとして 1 行に束ねる
          const key = Math.round(r.top / Math.max(1, r.height / 2));
          const line = lines.get(key) || { left: Infinity, right: -Infinity };
          line.left = Math.min(line.left, r.left); line.right = Math.max(line.right, r.right);
          lines.set(key, line);
        }
      }
      const widest = Math.max(0, ...[...lines.values()].map((l) => l.right - l.left));
      return widest / fs;
    });

  // 詰まりすぎ（どの組み方にも当てる床）。文字を載せる最も内側の箱が、全角で T.crowdedMinChars 字に満たない幅のまま
  // 2 行以上に折れていれば、列が文字を押し潰している。1 行で収まる短いラベルや数字は対象外。
  const textBoxes = "p,li,dd,dt,h1,h2,h3,h4,h5,h6,blockquote,figcaption,td,th,summary";
  const renderedTextLines = (el, fs) => {
    const tops = [];
    const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      if (!node.textContent.trim()) continue;
      const range = document.createRange();
      range.selectNodeContents(node);
      for (const r of range.getClientRects()) if (r.width > 0 && r.height > 0) tops.push(r.top);
    }
    tops.sort((a, b) => a - b);
    let lines = 0;
    let last = -Infinity;
    for (const t of tops) {
      if (t - last > fs / 2) lines++;
      last = t;
    }
    return lines;
  };
  const crowded = [];
  for (const el of document.querySelectorAll(textBoxes)) {
    if (!vis(el) || el.querySelector(textBoxes)) continue;
    const s = getComputedStyle(el);
    if (!s.writingMode.startsWith("horizontal")) continue;
    const text = el.textContent.trim();
    if (!text) continue;
    const fs = px(s.fontSize);
    const box = el.getBoundingClientRect();
    const width = box.width - px(s.paddingLeft) - px(s.paddingRight);
    // 行数は文字が実際に占める行で数える。箱の高さは使わない（表のセルの箱は行の高さまで伸びるので、
    // 隣のボタンで行が伸びただけの 1 行のセルが 2 行に見える）。
    const lines = renderedTextLines(el, fs);
    const chars = width / fs;
    if (lines >= 2 && chars < T.crowdedMinChars)
      crowded.push({ tag: el.tagName.toLowerCase(), text: text.slice(0, 20), chars: Number(chars.toFixed(1)), lines });
  }

  const heads = [...document.querySelectorAll("h1,h2,h3,h4,h5,h6")]
    .filter(vis)
    .map((h) => Number(h.tagName[1]));
  const headJumps = [];
  for (let i = 1; i < heads.length; i++) {
    if (heads[i] - heads[i - 1] > 1)
      headJumps.push(`h${heads[i - 1]} → h${heads[i]}`);
  }

  // フォントのサイレントフォールバック。宣言の第一候補が実際に使える状態か。
  const fontFallbacks = [];
  const seen = new Set();
  for (const el of all) {
    if (!hasText(el)) continue;
    const first = getComputedStyle(el)
      .fontFamily.split(",")[0]
      .trim()
      .replace(/^["']|["']$/g, "");
    if (
      !first ||
      seen.has(first) ||
      /^(sans-serif|serif|monospace|system-ui|ui-\w+|-apple-system)$/i.test(
        first,
      )
    )
      continue;
    seen.add(first);
    // document.fonts.check() は CJK webfont（unicode-range で ~120 分割）では
    // 当てにならない。必要な subset だけが loaded になるため、任意の文字での
    // 判定が false を返す。確実に判るのは「その family の FontFace が
    // 1 つも loaded でない」= まったく読めていない場合だけ。
    const faces = [...document.fonts].filter((f) => f.family === first);
    if (faces.length && !faces.some((f) => f.status === "loaded")) {
      fontFallbacks.push(first);
    }
  }

  // 孤立折り返し（見出しの最終行が数文字）
  // Range.getClientRects() は「視覚的な行」でなく「インラインボックス」を返す。
  // 見出しに <span> や <br> があると 2 行の見出しが 6 矩形になり、最後の矩形＝
  // 最終行と誤認する（実測: 最終行 20.3 文字を 3 文字と判定していた）。
  // top 座標でグルーピングすると視覚的な行に戻せる。行数は要素高さ÷行高でも
  // 検算し、食い違うときは判定を見送る（誤検知より未検証を選ぶ）。
  const orphans = [];
  for (const h of document.querySelectorAll("h1,h2,h3")) {
    if (!vis(h)) continue;
    const st = getComputedStyle(h);
    const lh = px(st.lineHeight);
    const fs = px(st.fontSize);
    if (!lh || !fs) continue;
    const range = document.createRange();
    range.selectNodeContents(h);
    const rects = [...range.getClientRects()].filter((r) => r.width > 1);
    if (!rects.length) continue;
    // 同じ行に属する矩形は top がほぼ一致する。行高の半分を許容幅にする。
    const rows = new Map();
    for (const r of rects) {
      const key = Math.round(r.top / (lh / 2));
      rows.set(key, (rows.get(key) || 0) + r.width);
    }
    const lines = [...rows.entries()].sort((a, b) => a[0] - b[0]);
    if (lines.length < 2) continue;
    const expected = Math.round(h.getBoundingClientRect().height / lh);
    if (expected !== lines.length) continue; // 数え方が一致しないなら判定しない
    const lastChars = lines[lines.length - 1][1] / fs;
    if (lastChars < T.orphanMinChars) {
      orphans.push({
        text: h.textContent.trim().slice(0, 30),
        lastLineChars: Number(lastChars.toFixed(1)),
        lines: lines.length,
      });
    }
  }

  // ファーストビュー
  const vh = window.innerHeight;
  const inFold = (el) => {
    if (!el) return null;
    const r = el.getBoundingClientRect();
    return r.top + window.scrollY < vh && r.bottom + window.scrollY <= vh;
  };
  const primaryCta =
    document.querySelector("[data-cta]:not([data-cta*=sticky])") ||
    document.querySelector("main a[href]");
  const sticky = [...document.querySelectorAll("a,button")].some(
    (el) =>
      getComputedStyle(el).position === "fixed" ||
      (el.parentElement &&
        getComputedStyle(el.parentElement).position === "fixed"),
  );

  // 最初の画面の主の絵。印は data-hero-visual。印が無ければ、最初の画面の節（data-section="hero"。無ければ h1 を含む節）の中で
  // いちばん大きく描かれた絵。印があれば印が決める（探す規則より強い）。見つからない・隠れている・画面の外は、黙って通さない。
  const vw = window.innerWidth;
  const hasUrl = (el) => /url\(/.test(getComputedStyle(el).backgroundImage);
  const describeVisual = (el, via) => {
    const r = el.getBoundingClientRect();
    const top = r.top + window.scrollY;
    const left = r.left + window.scrollX;
    const inter =
      Math.max(0, Math.min(top + r.height, vh) - Math.max(top, 0)) *
      Math.max(0, Math.min(left + r.width, vw) - Math.max(left, 0));
    const fraction = r.width * r.height > 0 ? inter / (r.width * r.height) : 0;
    const img = el.matches("img") ? el : el.querySelector("img");
    const bg = !img ? /url\(["']?(.*?)["']?\)/.exec(getComputedStyle(el).backgroundImage) : null;
    return {
      found: true,
      via,
      kind: el.localName,
      url: img ? img.currentSrc || img.src : bg ? new URL(bg[1], document.baseURI).href : null,
      visibleFraction: Number(fraction.toFixed(2)),
      area: Math.round(r.width * r.height),
      reason: fraction >= T.foldVisualMinVisible ? null : top + r.height > vh ? "below-fold" : "off-screen",
    };
  };
  const heroVisual = (() => {
    const marked = [...document.querySelectorAll("[data-hero-visual]")];
    if (marked.length) {
      const shown = marked.find(vis);
      return shown ? describeVisual(shown, "mark") : { found: false, via: "mark", reason: "hidden" };
    }
    const root =
      document.querySelector('[data-section="hero"]') ||
      document.querySelector("h1")?.closest("section, header, [data-hero]");
    if (!root) return { found: false, via: null, reason: "not-found", note: "no hero section" };
    const area = (el) => {
      const r = el.getBoundingClientRect();
      return r.width * r.height;
    };
    const isVisual = (el) =>
      el.localName === "svg"
        ? !el.parentElement?.closest("svg")
        : !el.closest("svg") && (/^(img|picture|video|canvas)$/.test(el.localName) || hasUrl(el));
    const candidates = [...root.querySelectorAll("*")]
      .filter((el) => isVisual(el) && vis(el) && area(el) >= T.foldVisualMinArea)
      .sort((a, b) => area(b) - area(a));
    return candidates.length
      ? describeVisual(candidates[0], "largest-in-hero")
      : { found: false, via: "largest-in-hero", reason: "not-found" };
  })();
  // 主の行動の隣の 1 行。印は data-cta-microcopy。印が無ければ判定しない（印を求めるのは outline_check の側）。
  const microEls = [...document.querySelectorAll("[data-cta-microcopy]")];
  const microEl = microEls.find(vis) || null;
  const gapBetween = (a, b) => {
    const dx = Math.max(0, Math.max(a.left, b.left) - Math.min(a.right, b.right));
    const dy = Math.max(0, Math.max(a.top, b.top) - Math.min(a.bottom, b.bottom));
    return Math.round(Math.hypot(dx, dy));
  };
  const microcopy = {
    marked: microEls.length > 0,
    hidden: microEls.length > 0 && !microEl,
    inFold: microEl ? inFold(microEl) : null,
    gap: microEl && primaryCta ? gapBetween(microEl.getBoundingClientRect(), primaryCta.getBoundingClientRect()) : null,
  };

  // 画像領域（画素評価は Node 側のスクリーンショットで行う）
  const imageRegions = [];
  for (const img of document.querySelectorAll("img")) {
    if (!vis(img) || !img.complete || !img.naturalWidth) continue;
    const r = img.getBoundingClientRect();
    if (r.width * r.height < 20000) continue;
    const s = getComputedStyle(img);
    const natural = img.naturalWidth / img.naturalHeight;
    const shown = r.width / r.height;
    const cropped =
      s.objectFit === "cover"
        ? 1 - Math.min(natural, shown) / Math.max(natural, shown)
        : 0;
    imageRegions.push({
      src: (img.currentSrc || img.src).slice(-40),
      x: Math.round(r.left + window.scrollX),
      y: Math.round(r.top + window.scrollY),
      w: Math.round(r.width),
      h: Math.round(r.height),
      objectFit: s.objectFit,
      croppedRatio: Number(cropped.toFixed(2)),
    });
  }

  return {
    kinds: {
      fontSize: kinds.fontSize.size,
      lineHeight: kinds.lineHeight.size,
      radius: kinds.radius.size,
      lineHeightValues: [...kinds.lineHeight].sort(),
    },
    spacingOutliers,
    contrastFails,
    pendingContrast,
    svgTextMeasured,
    tapFails,
    overflow,
    tooSmall,
    horizontalScroll:
      document.documentElement.scrollWidth >
      document.documentElement.clientWidth,
    crowded,
    measureMaxCh: measures.length
      ? Number(Math.max(...measures).toFixed(1))
      : null,
    bodyFontSize,
    bodyLineHeight: Number.isFinite(bodyLineHeightMin)
      ? Number(bodyLineHeightMin.toFixed(2))
      : null,
    headJumps,
    fontFallbacks,
    orphans,
    fold: {
      viewportH: vh,
      h1Visible: inFold(document.querySelector("h1")),
      primaryCtaVisible: inFold(primaryCta),
      hasStickyCta: sticky,
      heroVisual,
      microcopy,
    },
    imageRegions,
  };
}

/** 合成後のスクリーンショットから、領域の知覚明度（L*）分位を測る */
async function measureRegion(page, region) {
  // 2 回続けて同じ画素になるまで撮る。1 回撮りでは画像のラスタ途中を拾い、同じページの 2 回の描画で値が揺れた。
  const shot = await stableCapture(page, {
    fullPage: true, // clip はページ座標。fullPage 無しだと折り返し下が撮れず undefined になる
    clip: { x: region.x, y: region.y, width: region.w, height: region.h },
  });
  const b64 = shot.toString("base64");
  return page.evaluate(async (b64) => {
    const img = new Image();
    img.src = `data:image/png;base64,${b64}`;
    await img.decode();
    const c = document.createElement("canvas");
    const w = (c.width = Math.min(320, img.width));
    const h = (c.height = Math.min(320, img.height));
    const ctx = c.getContext("2d", { willReadFrequently: true });
    ctx.drawImage(img, 0, 0, w, h);
    const d = ctx.getImageData(0, 0, w, h).data;
    const ls = [];
    for (let i = 0; i < d.length; i += 4) {
      const Y = window.__contrastKit.luminance(d[i], d[i + 1], d[i + 2]);
      // Y → L*（知覚明度 0..100）。線形輝度のまま比べると暗部の差を潰す。
      const t = Y > 0.008856 ? Math.cbrt(Y) : 7.787 * Y + 16 / 116;
      ls.push(116 * t - 16);
    }
    // 最頻値（5 刻みのヒストグラム peak）。文字が乗った狭い領域でも、
    // 面積で勝る背景側が peak を取る。中央値だと文字色を拾ってしまう。
    const bins = new Map();
    for (const l of ls) {
      const k = Math.round(l / 5) * 5;
      bins.set(k, (bins.get(k) || 0) + 1);
    }
    const mode = [...bins.entries()].sort((a, b) => b[1] - a[1])[0][0];
    // 焦点画素 = 支配的な明度から 20 以上離れた画素。灯りのような小さな焦点は
    // 全体の 1% 未満しか占めないので、分位ではなく「面積」で見る。
    const standout = ls.filter((l) => Math.abs(l - mode) > 20).length;
    ls.sort((a, b) => a - b);
    const q = (p) => Number(ls[Math.floor((ls.length - 1) * p)].toFixed(1));
    return {
      p5: q(0.05),
      p50: q(0.5),
      p95: q(0.95),
      mode,
      standoutRatio: Number((standout / ls.length).toFixed(4)),
    };
  }, b64);
}

// 主の絵の転送量と形式。形式は先頭のバイトで決める（拡張子や Content-Type を信じない）。測れなかったら、そう書く（緑にしない）。
const sniffFormat = (b) =>
  b.length >= 12 && b.subarray(0, 4).toString("latin1") === "RIFF" && b.subarray(8, 12).toString("latin1") === "WEBP" ? "webp"
  : b.length >= 8 && b[0] === 0x89 && b.subarray(1, 4).toString("latin1") === "PNG" ? "png"
  : b.length >= 3 && b[0] === 0xff && b[1] === 0xd8 ? "jpeg"
  : b.length >= 4 && b.subarray(0, 4).toString("latin1") === "GIF8" ? "gif"
  : b.length >= 12 && b.subarray(4, 8).toString("latin1") === "ftyp" && /avif|avis/.test(b.subarray(8, 12).toString("latin1")) ? "avif"
  : b.length >= 2 && b.subarray(0, 2).toString("latin1") === "BM" ? "bmp"
  : /^\s*(<\?xml|<svg)/i.test(b.subarray(0, 256).toString("utf8")) ? "svg"
  : null;
async function heroWeight(visual, responses) {
  if (!visual?.found || !visual.url) return null;
  if (/^data:/i.test(visual.url)) {
    const m = /^data:([^;,]*)(;base64)?,(.*)$/is.exec(visual.url);
    if (!m) return { unmeasured: "unreadable data: URL" };
    const body = m[2] ? Buffer.from(m[3], "base64") : Buffer.from(decodeURIComponent(m[3]));
    return { bytes: body.length, format: sniffFormat(body) ?? (m[1].split("/")[1] ?? null) };
  }
  const res = responses.get(visual.url);
  if (!res) return { unmeasured: "no response seen for the visual" };
  try {
    const body = await res.body();
    const sizes = await res.request().sizes().catch(() => null);
    const wire = /^https?:/i.test(visual.url) && sizes && sizes.responseBodySize > 0 ? sizes.responseBodySize : body.length;
    return { bytes: wire, format: sniffFormat(body) ?? (res.headers()["content-type"] ?? "").replace(/^image\//, "").split(/[;+]/)[0] ?? null };
  } catch (e) {
    return { unmeasured: String(e.message).split("\n")[0].slice(0, 80) };
  }
}

async function assetsReady(page) {
  await page.evaluate(() =>
    document.querySelectorAll("img").forEach((i) => (i.loading = "eager")),
  );
  await page.evaluate(async () => {
    await Promise.race([
      Promise.all([document.fonts.ready, ...[...document.images].map(image => image.decode())]),
      new Promise((_, reject) => setTimeout(() => reject(Error('visible assets did not become ready')), 10000)),
    ]);
  });
  await page.waitForTimeout(700);
}

const runtime = loadPlaywright();
const { chromium } = runtime.playwright;
// axe-core comes from AXE_CORE_PATH, else the project, else the Playwright runtime's directory.
const axePath = process.env.AXE_CORE_PATH || locateCompanion('axe-core/axe.min.js', {runtimeDir: runtime.dir});
let fixed=null,environment=null;
try {
  if(flag('environment',null)){
    fixed=loadEnvironment(flag('environment',null),repoRoot,viewports,schemes);
    // The flags only have to name the environment's set; the run follows the environment's own order (the order the ship contract expects).
    viewports=fixed.config.viewports.map(v=>v.width);schemes=[...fixed.config.schemes];
  }
} catch(error) {
  // One line, with the cause: the launcher of a stopped measurement shows only the last stderr line.
  const first=String(error&&error.message||'').split('\n')[0];
  console.error(error&&error.code&&String(first).startsWith('render-environment ')||String(first).startsWith('LAYER_LAYOUT_FOREIGN_ROOT')?first:'render-environment unavailable: '+(first||'unknown cause'));
  process.exit(2);
}
let browser;
try{browser=await chromium.launch(fixed?fixedLaunchOptions(chromium):{});}
catch{console.error('browser runtime unavailable');process.exit(2);}
try{if(fixed)environment=await verifyRuntime(fixed,chromium,runtime.version,browser);}
catch(error){await browser.close();console.error(error&&error.code==='runtime-mismatch'?error.message:'fixed runtime mismatch');process.exit(2);}
const report = {
  url,
  profile,
  state,
  applied: [...profileDef.applies],
  skipped: profileDef.skips.map((row) => ({id: row.id, reason: row.reason})),
  // What was actually measured (the judged (scheme, viewport) pairs, a fixed run's reproducibility render not counted, and the
  // design targets they judged). Filled once the runs end.
  measured: {runs: 0, targets: 0},
  measuredAt: fixed?fixed.config.clock:new Date().toISOString(),
  environment,
  runs: [],
  failures: [],
  // Declared measurement hosts (null when none): per judged (scheme/width) the stubbed request counts per host, and the remote hosts nobody declared.
  measurement: measurementHosts ? {declared_hosts: [...measurementHosts], requests: {}, undeclared: {}} : undefined,
  uncovered: [...(manifest.coverage?.uncovered || []), 'pseudo-elements', 'shadow-dom', 'iframe-documents',...(fixed?[]:['fixed-render-environment'])],
};

// Stage reached when rendering stopped; reported with a fixed code, never a raw stack.
let stage='context';
try {
for(let repeat=0;repeat<(fixed?2:1);repeat++){
for (const scheme of schemes) {
  for (const width of viewports) {
    const context = await browser.newContext(fixed?{
      viewport:fixed.config.viewports.find(v=>v.width===width),colorScheme:scheme,
      deviceScaleFactor:fixed.config.device_scale_factor,reducedMotion:fixed.config.reduced_motion,
      locale:fixed.config.locale,timezoneId:fixed.config.timezone,serviceWorkers:'block',
    }:{viewport:{width,height:width<500?812:900},colorScheme:scheme,deviceScaleFactor:1});
    const requests=fixed?await configureFonts(context,fixed,url,folderRoot,measurementHosts??undefined):null;
    const page = await context.newPage();
    if(fixed){await trackFonts(page,context,requests);await page.clock.setFixedTime(new Date(fixed.config.clock));}
    const consoleErrors = [];
    page.on(
      "console",
      (m) => m.type() === "error" && consoleErrors.push(m.text()),
    );
    page.on("pageerror", (e) => consoleErrors.push(String(e)));
    // console のテキストには URL が出ないため、favicon の 404 まで欠陥に見える。
    // 実レスポンスを見て、ページが本当に要求した資源だけを対象にする。
    const badRequests = [];
    const thirdPartyIssues = [];
    const responses = new Map();      // 主の絵の転送量を測るために、URL ごとの応答を覚える
    page.on("response", (res) => responses.set(res.url(), res));
    const pageOrigin = new URL(url).origin;
    page.on("response", (res) => {
      const u = res.url();
      if (res.status() < 400 || /\/favicon\.\w+$/.test(u)) return;
      const line = `${res.status()} ${u.slice(-70)}`;
      // 自ホストの資源だけを失格にする。第三者 CDN の失敗（headless 特有の
      // font subset 404 など）で常に赤くすると、本物の欠陥が埋もれる。
      if (u.startsWith(pageOrigin)) badRequests.push(line);
      else thirdPartyIssues.push(line);
    });

    // Background prefetch/analytics streams do not define visual readiness.
    stage='navigate';
    await page.goto(url, { waitUntil: "domcontentloaded", timeout: 60000 });
    // 遅延読み込みを確定させる（未読込を「壊れている」と誤判定しないため）
    stage='assets';
    // A page without scripts fires DOMContentLoaded before its stylesheets arrive; until they do, no web font
    // face exists and the font set looks idle. The load event waits for stylesheets (a failed one still ends).
    if (fixed) await page.waitForLoadState('load', {timeout: 10000}).catch(() => { throw Error('visible assets did not become ready'); });
    await assetsReady(page);
    // A declared state renders the page after its steps; the same readiness wait follows the last step.
    if (state) {
      stage='state';
      await applyState(page, state);
      stage='assets';
      await assetsReady(page);
    }

    // Every measurement reads the page with its fonts settled, not only the glyph evidence.
    if (fixed) await settleFonts(page);
    stage='collect';
    await page.evaluate(kitSource);
    const data = await page.evaluate(collect, T);
    data.fold.heroVisual.weight = await heroWeight(data.fold.heroVisual, responses);
    data.design = await page.evaluate(collectDesign, manifest);
    data.item_checks = await page.evaluate(collectItemChecks, targetLabel === undefined ? manifest
      : {...manifest, item_checks: {...manifest.item_checks, target: targetLabel}});
    stage='axe';
    data.axe = {violations:[], incomplete:[], unavailable:false};
    if (axePath && existsSync(axePath)) {
      await page.addScriptTag({path:axePath});
      data.axe = await page.evaluate(async () => {
        const result = await window.axe.run(document, {runOnly:{type:'rule', values:['color-contrast']}});
        // axe は <svg> の中の背景を決められず incomplete にする。その文字は上の自前の計測が受け持つ。
        const svgText = node => {
          const target = node.target.length === 1 && typeof node.target[0] === 'string' ? document.querySelector(node.target[0]) : null;
          return !!target && target instanceof SVGElement && ['text', 'tspan', 'textPath'].includes(target.localName) && !!target.closest('svg');
        };
        let svgTextDelegated = 0;
        const incomplete = [];
        for (const v of result.incomplete) {
          const kept = v.id === 'color-contrast' ? v.nodes.filter(node => !svgText(node)) : v.nodes;
          svgTextDelegated += v.nodes.length - kept.length;
          // どの要素を・なぜ決められなかったかを残す（違反ではない。確かめられないものを合格にしないための失格）
          if (kept.length) incomplete.push({id:v.id, count:kept.length,
            targets:kept.slice(0, 3).map(node => String(node.target).slice(0, 80)),
            why:[...new Set(kept.flatMap(node => (node.any || []).map(c => (c.data && c.data.messageKey) || c.id)))].slice(0, 3)});
        }
        return {violations:result.violations.map(v => ({id:v.id, count:v.nodes.length})),
          incomplete, svgTextDelegated, unavailable:false};
      });
      // 自前で測った SVG の文字が axe から預かった数に届かなければ、預かった分は未検証のまま残す。
      if (data.axe.svgTextDelegated > data.svgTextMeasured) {
        data.axe.incomplete.push({id:'color-contrast', count:data.axe.svgTextDelegated - data.svgTextMeasured,
          targets:[], why:['svg-text-not-measured'], note:'svg text not measured by the pixel check'});
      }
      // Item-enforced axe rules: measured here, judged per adopted item by design-check, never an L2 failure.
      const axeItems = {'axe:button-name':['button-name'], 'axe:list':['list','listitem'],
        'axe:label':['label','select-name'], 'axe:link-name':['link-name']};
      const wanted = Object.keys(axeItems).filter(id => (manifest.item_checks?.collect || []).includes(id));
      if (wanted.length) {
        const rules = wanted.flatMap(id => axeItems[id]);
        // A deviation (thin layer) silences one axe check inside its scope: its target and/or the nodes inside its selectors.
        const devs = (manifest.item_checks?.deviations || []).filter(d => wanted.includes(d.check)
          && (!d.targets || d.targets.includes('*') || (targetLabel !== undefined && d.targets.includes(targetLabel))));
        const owner = Object.fromEntries(Object.entries(axeItems).flatMap(([id, ids]) => ids.map(rule => [rule, id])));
        const found = await page.evaluate(async ({rules, devs, owner}) => {
          const result = await window.axe.run(document, {runOnly:{type:'rule', values:rules}});
          return result.violations.map(v => ({id:v.id, nodes:v.nodes.map(n => {
            const el = n.target.length === 1 && typeof n.target[0] === 'string' ? document.querySelector(n.target[0]) : null;
            const by = devs.find(d => d.check === owner[v.id] && (!d.selectors
              || (el && d.selectors.some(selector => { try { return !!el.closest(selector); } catch { return false; } }))));
            return {target:String(n.target).slice(0, 80), by:by ? by.id : null};
          })}));
        }, {rules, devs, owner});
        for (const id of wanted) {
          const nodes = found.filter(v => axeItems[id].includes(v.id)).flatMap(v => v.nodes);
          const kept = nodes.filter(n => !n.by);
          for (const n of nodes) if (n.by && data.item_checks.deviations?.[n.by]) data.item_checks.deviations[n.by].suppressed++;
          data.item_checks.results[id] = {checked:true, count:kept.length, sample:kept.slice(0, 4).map(n => n.target)};
        }
      }
    } else data.axe.unavailable = true;
    // 404 等はテキストに URL が出ないので、favicon を除いた実リクエストで置き換える。
    data.consoleErrors = [
      ...consoleErrors.filter((t) => !/Failed to load resource/.test(t)),
      ...badRequests,
    ];
    data.thirdPartyIssues = thirdPartyIssues;

    // 画像・グラデの上に乗った文字は、背後の実画素からコントラストを出す。
    // CSS の背景色だけで判定すると body の地と比べてしまい誤検知になる。
    stage='contrast';
    for (const t of data.pendingContrast) {
      try {
        const q = await measureRegion(page, t);
        const L = q.mode; // 背後の代表明度（最頻値）
        const Y = L > 8 ? ((L + 16) / 116) ** 3 : L / 903.3;
        const fgY = contrastKit.luminance(t.fg[0], t.fg[1], t.fg[2]);
        const ratio = contrastKit.ratioOfLuminances(fgY, Y);
        const large = t.fontSize >= 24 || (t.fontSize >= 18.66 && t.bold);
        const min = large ? T.largeContrastMin : T.contrastMin;
        if (ratio < min) {
          data.contrastFails.push({
            tag: t.tag,
            text: t.text,
            ratio: Number(ratio.toFixed(2)),
            min,
            fontSize: t.fontSize,
            // SVG の文字の背後は平らな図形で、画像の上の近似とは違い失格に数える。
            measuredBy: t.svg ? "svg-pixel" : "pixel",
          });
        }
      } catch {
        data.contrastFails.push({
          tag: t.tag,
          text: t.text,
          skipped: "画素を取得できず未検証（緑にはしない）",
        });
      }
    }
    delete data.pendingContrast;

    // 合成後の画素で画像領域を評価する
    stage='images';
    data.imageLightness = [];
    for (const region of data.imageRegions) {
      try {
        const q = await measureRegion(page, region);
        if (typeof q.standoutRatio !== "number") {
          throw new Error("standoutRatio が返っていない（計測の破損）");
        }
        // サンプル比から実寸の面積（CSS px²）へ戻す
        data.imageLightness.push({
          ...region,
          ...q,
          standoutArea: Math.round(q.standoutRatio * region.w * region.h),
        });
      } catch (e) {
        data.imageLightness.push({
          ...region,
          skipped: String(e).slice(0, 60),
          // 落ち着かなかった画素は「測れなかった」ではなく、描画が揺れている事実として失格にする
          ...(e?.code === "render-unstable" ? { unstable: true } : {}),
        });
      }
    }
    stage='evidence';
    if(fixed)data.render_evidence=await renderEvidence(page,context,fixed,requests);
    stage='context';
    report.runs.push({ scheme, width, ...(fixed?{repeat}:{}), ...data });
    if (requests?.measurement) {
      // Kept beside the runs, not in them: a run row is compared between the two renders; the request counts are evidence, not a measurement of the page.
      if (repeat === 0) report.measurement.requests[`${scheme}/${width}`] = requests.measurement.declared;
      for (const [host, n] of Object.entries(requests.measurement.undeclared)) report.measurement.undeclared[host] = (report.measurement.undeclared[host] ?? 0) + n;
    }
    await context.close();
  }
}
}
report.measured = measuredCounts(report.runs);
if(fixed){
  stage='recheck';
  const reloaded=loadEnvironment(fixed.path,fixed.root,viewports,schemes);
  if(reloaded.config_sha256!==fixed.config_sha256)throw Error('environment changed');
  await verifyRuntime(reloaded,chromium,runtime.version,browser);
}
} catch (error) {
  const failure=describeRenderFailure(error,stage);
  report.execution_error=failure.code;
  report.measured = measuredCounts(report.runs);
  report.environment={...(report.environment||{}),repeat_equal:false};
  report.failures.push({id:'render-execution-failed',stage,error:failure.code,detail:failure.message,
    at:report.runs.length+' completed runs',...(Number.isInteger(error?.stateStep)?{state_step:error.stateStep}:{})});
  if(!report.uncovered.includes('render-execution-failed'))report.uncovered.push('render-execution-failed');
  // A failed render still leaves a fresh diagnostic report; the gate reads its reason.
  if(jsonOut)writeFileSync(jsonOut,JSON.stringify(report,null,2));
  console.error('rendering failed: '+failure.code+' at '+stage+': '+failure.message);process.exitCode=2;
} finally {
  await browser.close();
}
if(process.exitCode===2)process.exit(2);

// A check outside the profile is never judged (its id is listed under `skipped` with the reason).
const fail = (id, detail) => { if (applies.has(id)) report.failures.push({ id, ...detail }); };
// 校正が足りない / 環境差が出る項目は警告に置く。失格に混ぜると
// 「常に赤い検査」になり、本物の欠陥が埋もれる。
report.warnings = [];
const warn = (id, detail) => { if (applies.has(id)) report.warnings.push({ id, ...detail }); };
// 最初の画面の行：通ったもの・評価しなかったもの。失格と警告だけの要約では、通った行と走らなかった行が同じに見える。要約にだけ出す（JSON は変えない）。
const firstViewPassed = [];
const firstViewSkipped = [];
const pass = (id, detail) => { if (applies.has(id)) firstViewPassed.push({ id, ...detail }); };
const notEvaluated = (id, at, why) => { if (applies.has(id)) firstViewSkipped.push({ id, at, why }); };
const VISUAL_VIA = { mark: "via mark", "largest-in-hero": "via largest image in hero" };
// Each (scheme, viewport) pair is judged once: a fixed environment's second render is only compared (compareRepeats).
for (const r of judgedRuns(report.runs)) {
  const at = `${r.scheme}/${r.width}px`;
  if (!r.design.targetCount) fail('zero-targets', {at});
  if (r.design.variantError) fail('design-palette', {at, variant_error:r.design.variantError});
  if (r.design.failures.length) fail('design-palette', {at, count:r.design.failures.length, sample:r.design.failures.slice(0, 8)});
  // 設計の禁止（design.yaml の prohibitions）は、対応する画面規則の数で見る。規則の無い禁止は coverage.uncovered に出る。
  // 測れていない禁止は合格にしない。
  for (const p of manifest.prohibitions || []) {
    if (!p.rule) continue;
    const row = r.item_checks?.results?.['rule:' + p.rule];
    if (!row || row.checked !== true) fail('design-prohibition', {at, prohibition:p.id, note:'prohibition not measured; unverified'});
    else if (row.count) fail('design-prohibition', {at, prohibition:p.id, statement:p.statement, count:row.count, sample:row.sample});
  }
  if (r.axe.unavailable) fail('axe-unavailable', {at, note:'axe-core not available; unverified'});
  if (r.axe.violations.length) fail('axe-contrast', {at, violations:r.axe.violations});
  // 違反ではない：axe が判定を決められなかった要素。確かめられていないので失格にする（合格にはしない）。axe-contrast（違反）と区別する。
  if (r.axe.incomplete.length) fail('axe-incomplete', {at, kind:'unverified', note:'axe could not decide these elements (not a violation); unverified contrast is not a pass', incomplete:r.axe.incomplete});
  if (r.kinds.fontSize > T.fontSizeKinds)
    fail("type-scale", { at, got: r.kinds.fontSize, max: T.fontSizeKinds });
  if (r.kinds.lineHeight > T.lineHeightKinds)
    fail("line-height-scale", {
      at,
      got: r.kinds.lineHeight,
      values: r.kinds.lineHeightValues,
      max: T.lineHeightKinds,
    });
  if (r.kinds.radius > T.radiusKinds)
    fail("radius-scale", { at, got: r.kinds.radius, max: T.radiusKinds });
  if (r.spacingOutliers.length)
    fail("spacing-off-scale", { at, outliers: r.spacingOutliers.slice(0, 6) });
  // CSS で背景が確定できたものは決定論。ここは失格にする。
  const cssContrast = r.contrastFails.filter((c) => c.measuredBy !== "pixel");
  if (cssContrast.length)
    fail("contrast", { at, count: cssContrast.length, sample: cssContrast.slice(0, 4) });
  // 画像の上の文字は背景の代表色を近似するしかなく、狭い箱では文字自身を拾う。
  // v1 では警告に留め、目視で確かめる（校正が済むまで失格にしない）。
  const pixelContrast = r.contrastFails.filter((c) => c.measuredBy === "pixel");
  if (pixelContrast.length)
    warn("contrast-over-image", {
      at,
      count: pixelContrast.length,
      sample: pixelContrast.slice(0, 4),
      note: "画像の上の文字。近似値なので目視で確認する",
    });
  if (r.tapFails.length)
    fail("tap-target", {
      at,
      count: r.tapFails.length,
      sample: r.tapFails.slice(0, 4),
    });
  if (r.tooSmall.length)
    fail("text-too-small", {
      at,
      floor: T.textFontSizeFloor,
      sample: r.tooSmall.slice(0, 3),
    });
  if (r.horizontalScroll) fail("horizontal-scroll", { at });
  if (r.overflow.length)
    fail("element-overflow", { at, sample: r.overflow.slice(0, 4) });
  if (r.measureMaxCh && r.measureMaxCh > T.measureMaxCh)
    fail("line-length", { at, got: r.measureMaxCh, max: T.measureMaxCh });
  if (r.crowded.length)
    fail("text-crowding", { at, count: r.crowded.length, min: T.crowdedMinChars, sample: r.crowded.slice(0, 4) });
  if (r.bodyFontSize !== null && r.bodyFontSize < T.bodyFontSizeMin)
    fail("body-font-size", { at, got: r.bodyFontSize, min: T.bodyFontSizeMin });
  if (r.bodyLineHeight !== null && r.bodyLineHeight < T.bodyLineHeightMin)
    fail("body-line-height", {
      at,
      got: r.bodyLineHeight,
      min: T.bodyLineHeightMin,
    });
  if (r.headJumps.length) fail("heading-jump", { at, jumps: r.headJumps });
  if(fixed && (r.render_evidence.fallbacks.length || r.render_evidence.rejected_font_requests))
    fail('font-fallback',{at,families:r.render_evidence.fallbacks,rejected_requests:r.render_evidence.rejected_font_requests,
      rejected_fonts:r.render_evidence.rejected_fonts});
  if(fixed){
    const actual=r.render_evidence,expected=fixed.config;
    if(actual.clock!==expected.clock||actual.dpr!==expected.device_scale_factor||!actual.reduced_motion||
      actual.locale!==expected.locale||actual.timezone!==expected.timezone||
      actual.viewport.width!==r.width||actual.viewport.height!==expected.viewports.find(v=>v.width===r.width).height)
      fail('render-environment-mismatch',{at});
  }
  if (r.fontFallbacks.length)
    // headless では webfont の subset 読み込みが実ブラウザと揺れる。
    // 実ブラウザで確認するまで失格にしない。
    warn("font-silent-fallback", { at, families: r.fontFallbacks });
  if (r.orphans.length)
    fail("heading-orphan", { at, sample: r.orphans.slice(0, 3) });
  if (r.consoleErrors.length)
    fail("console-error", { at, sample: r.consoleErrors.slice(0, 3) });
  if (r.fold.h1Visible === false) fail("fold-h1", { at });
  if (r.fold.primaryCtaVisible === false && !r.fold.hasStickyCta)
    fail("fold-cta", { at });
  // 最初の画面の主の絵。見つからない（not-found）・隠れている（hidden）・画面の外（below-fold / off-screen）は、どれも失格（黙って通さない）。
  const hv = r.fold.heroVisual;
  if (!hv.found || hv.reason)
    fail("fold-visual", { at, reason: hv.reason, via: hv.via, visibleFraction: hv.visibleFraction, min: T.foldVisualMinVisible,
      ...(hv.note ? { note: hv.note } : {}) });
  else pass("fold-visual", { at, via: VISUAL_VIA[hv.via] ?? `via ${hv.via}`, visibleFraction: hv.visibleFraction });
  // 主の絵の転送量と形式（警告。閾値は未校正）。ベクターと動画は量らない（url が無い）。測れなかったことは、緑にせず書く。
  const hw = hv.weight;
  if (hw?.unmeasured) warn("hero-image-weight", { at, kind: "unmeasured", reason: hw.unmeasured, src: hv.url?.slice(-60) });
  else if (hw && hw.bytes > T.heroImageMaxBytes)
    warn("hero-image-weight", { at, kind: "too-heavy", bytes: hw.bytes, max: T.heroImageMaxBytes, format: hw.format, src: hv.url?.slice(-60) });
  else if (hw && ["png", "jpeg", "gif", "bmp"].includes(hw.format) && hw.bytes >= T.heroImageLegacyMinBytes)
    warn("hero-image-weight", { at, kind: "legacy-format", bytes: hw.bytes, min: T.heroImageLegacyMinBytes, format: hw.format, src: hv.url?.slice(-60),
      note: "WebP か AVIF なら同じ絵がより軽い" });
  else if (hw) pass("hero-image-weight", { at, via: `${hw.format}・${hw.bytes} バイト` });
  // 主の行動の隣の 1 行（印があるときだけ）。最初の画面の外・隠れは失格、ボタンから遠いだけは警告。
  const mc = r.fold.microcopy;
  if (!mc.marked) {
    notEvaluated("fold-microcopy", at, "ページに data-cta-microcopy の印が無い（印を求めるのは outline_check の hero-microcopy）");
    notEvaluated("microcopy-distance", at, "ページに data-cta-microcopy の印が無い");
  } else if (mc.hidden) {
    fail("fold-microcopy", { at, reason: "hidden" });
    notEvaluated("microcopy-distance", at, "fold-microcopy が落ちたため測っていない");
  } else if (!mc.inFold) {
    fail("fold-microcopy", { at, reason: "below-fold" });
    notEvaluated("microcopy-distance", at, "fold-microcopy が落ちたため測っていない");
  } else {
    pass("fold-microcopy", { at });
    if (mc.gap === null) notEvaluated("microcopy-distance", at, "主の行動のボタンが見つからず、距離を測れない");
    else if (mc.gap > T.microcopyMaxGapPx) warn("microcopy-distance", { at, gap: mc.gap, max: T.microcopyMaxGapPx });
    else pass("microcopy-distance", { at, via: `ボタンから ${mc.gap}px` });
  }
  for (const im of r.imageLightness) {
    // 切り取り率は要素の寸法から出るので、画素が測れなくても判定する
    if (im.croppedRatio > T.imageCropMax)
      fail("image-over-crop", {
        at,
        src: im.src,
        croppedRatio: im.croppedRatio,
        max: T.imageCropMax,
        note: "object-fit: cover の切り取りが大きく、意図した構図が画面に出ていない",
      });
    if (im.unstable) {
      fail("image-unstable", { at, src: im.src, note: "画像領域の画素が 3 回撮っても落ち着かない" });
      continue;
    }
    if (im.skipped) {
      // 未検証を緑にしない。測れなかったこと自体を報告する。
      warn("image-unverified", { at, src: im.src, reason: im.skipped });
      continue;
    }
    if (typeof im.standoutArea !== "number") {
      fail("measurement-broken", {
        at,
        src: im.src,
        note: "standoutArea が数値でない",
      });
      continue;
    }
    if (im.standoutArea < T.imageStandoutArea)
      warn("image-sunk", {
        at,
        src: im.src,
        standoutArea: im.standoutArea,
        min: T.imageStandoutArea,
        mode: im.mode,
        note: "合成後の画像に、支配的な明度から離れた画素がほとんど無い。scrim や重なりで焦点が潰れ、絵が地に沈んでいる",
      });
  }
}

// A remote host nobody declared was aborted (so the measurement did not depend on it) and is a failure: declare it in the outline, or remove it.
if (report.measurement && Object.keys(report.measurement.undeclared).length)
  fail("undeclared-remote-request", {hosts: Object.keys(report.measurement.undeclared).sort(), note: "宣言していない外のホストへのリクエスト（止めた）。計測タグなら outline の measurement に宣言する"});
if(fixed)compareRepeats(report);
const out = JSON.stringify(report, null, 2);
if (jsonOut) writeFileSync(jsonOut, out);

const byId = report.failures.reduce((acc, f) => {
  (acc[f.id] ||= []).push(f);
  return acc;
}, {});
console.log(`\n■ ${url}`);
console.log(measuredLine(report));
if (!report.failures.length) {
  console.log("  失格なし\n");
} else {
  console.log(
    `  失格 ${report.failures.length} 件 / ${Object.keys(byId).length} 種\n`,
  );
  const labels = {'axe-incomplete': '← 違反ではない：axe が判定を決められなかった要素。未確認は合格にしない（違反は axe-contrast）'};
  for (const [id, list] of Object.entries(byId)) {
    console.log(`  ✗ ${id} (${list.length})${labels[id] ? ' ' + labels[id] : ''}`);
    const s = JSON.stringify(list[0]);
    console.log(`    ${s.slice(0, 230)}${s.length > 230 ? "…" : ""}`);
  }
  if (byId['font-fallback'] && /^file:/i.test(url))
    console.log("  注: file: の URL は固定環境のフォントを照合できない。build folder は --folder <dir> <ページの相対パス> で測る（サーバーは要らない）");
  console.log("");
}
if (report.warnings.length) {
  const wById = report.warnings.reduce((acc, w) => {
    (acc[w.id] ||= []).push(w);
    return acc;
  }, {});
  console.log(`  警告 ${report.warnings.length} 件（要目視・要校正。失格ではない）`);
  for (const [id, list] of Object.entries(wById)) {
    console.log(`  ! ${id} (${list.length}) ${JSON.stringify(list[0]).slice(0, 150)}`);
  }
  console.log("");
}
// 最初の画面の行：通ったもの（絵の見つけ方つき）と、評価しなかったもの（理由つき）。無言の「失格なし」を、走った証拠に変える
if (firstViewPassed.length || firstViewSkipped.length) {
  console.log("  最初の画面の行（通った: ✓ ／ 評価しなかった: -）");
  const group = (items) => items.reduce((acc, x) => { (acc[x.id] ||= []).push(x); return acc; }, {});
  for (const [id, list] of Object.entries(group(firstViewPassed)))
    console.log(`  ✓ ${id}: ${list.map((x) => `${x.at}${x.via ? `（${x.via}${x.visibleFraction !== undefined ? `・見える割合 ${x.visibleFraction}` : ""}）` : ""}`).join("、")}`);
  for (const [id, list] of Object.entries(group(firstViewSkipped)))
    console.log(`  - ${id}: ${list.map((x) => `${x.at}（${x.why}）`).join("、")}`);
  console.log("");
}
if (report.uncovered.length) console.log(`  未カバー: ${report.uncovered.join(", ")}（準拠合格の対象外）`);
if (jsonOut) console.log(`  詳細: ${jsonOut}\n`);
process.exit(report.failures.length ? 1 : 0);

#!/usr/bin/env node
// claim_gate.mjs — 段階の審査（機械 → Jev → LLM）の Jev の段。主張を、その引き先の原文と突き合わせる。
//
//   node claim_gate.mjs outline --claims <claims.json> --repo <repo> [--outline <outline.yaml>] [--spans <spans.json>] [--dispositions <jev-dispositions.json>] [--execute] [--usage-ledger <f>] [--work <dir>]
//       段 0（組む前）。claims.json の主張 1 件ごとに、引き先の原文（repo のパス・パス#項目・positioning の id）を読み、
//       機械（読める・引用が原文にある・主張の数が原文にある）→ Jev（主張 × 原文の 3 問）の順に確かめる。
//   node claim_gate.mjs page <index.html> --repo <repo> [同じオプション]   （--help で全オプション・終了コード・dispositions の形）
//       段 2（機械の門のあと・審査員の前）。組んだページの文（data-proof のかたまりは 1 件）を、同じ道で確かめる。
//       data-proof の引き先に加えて、文ごとに「見本の印の無い見本」「読み手に不利な条件の欠け」「禁じた断定」を Jev に問う。
//   --emit-set <file>   主張の一覧（claim set）を書くだけで止まる（Jev は呼ばない。終了コード 0）。収集の確認用。
//   --report <file>     結果の報告（jev-report.json）の置き場。既定は repo の build の置き場の下（既定 ux/build/jev-reports/。自分を git の対象から外す）。入力（ページ・claims.json）のフォルダの中は断る。走れなかったときも書く。judging_kit render が拾い、brief が審査員へ「見る場所」として渡す。
//
// 道具の本体は own-infoarch-author/scripts/claim_judge.py（Jev は own-design-author の既存の道具・policy・台帳を使う）。
// ここは、ページと引き先を読んで claim set にするところだけを持つ。引き先の読み方は judging_lib.mjs の readSource の 1 つ。
// Jev の所見は、精度が証明されるまで「参考」：止めない（終了コード 0、status advisory）。止めるのは、機械の検査の所見と、昇格した種類（execution-policy.json の
//   claim_gate.blocking_kinds。精度の測定の証拠が要る）の所見だけ。
// 終了コード：0 止める所見が無い（か、全部が理由つきで記録されている。参考の所見は残っていてよい）／1 止める所見が open／2 走れなかった（鍵が無い・サービスが落ちている・
//   対象 0 件・台帳に無い判定があるのに --execute が無い・入力が悪い・途中（partial: N of M judged。上限までを問って台帳に残し、走らせ直すと残りだけを問う））。2 は合格ではない（required_runs.mjs は未測定にする）。
import {
  appendFileSync,
  readFileSync,
  writeFileSync,
  existsSync,
  mkdirSync,
  mkdtempSync,
  rmSync,
  realpathSync,
} from "node:fs";
import { dirname, join, relative, resolve, isAbsolute } from "node:path";
import { createHash } from "node:crypto";
import { spawnSync } from "node:child_process";
import { tmpdir } from "node:os";
import { fileURLToPath } from "node:url";
import { readSource, proofKind, jevReportPath } from "./judging_lib.mjs";
import { proofRefs } from "./gate_lib.mjs";
import { InputError, loadOutline } from "./outline_lib.mjs";

const HERE = dirname(fileURLToPath(import.meta.url));
const SKILLS = join(HERE, "..", "..");
const JUDGE = join(SKILLS, "own-infoarch-author", "scripts", "claim_judge.py");
const DEP_PYTHON = join(
  SKILLS,
  "own-design-author",
  "scripts",
  "dependency-python",
);
const EXEC_POLICY = join(
  SKILLS,
  "own-design-author",
  "references",
  "execution-policy.json",
);

export const HELP = `claim_gate.mjs — 段階の審査（機械 → Jev → LLM）の Jev の段。主張を、その引き先の原文と突き合わせる。

使い方:
  node claim_gate.mjs outline --claims <claims.json> --repo <repo> [オプション]   段 0（組む前）。claims.json の主張を確かめる
  node claim_gate.mjs page <index.html> --repo <repo> [オプション]                段 2（機械の門のあと・審査員の前）。ページの文を確かめる
  node claim_gate.mjs --help | -h                                                 この説明

オプション:
  --repo <dir>            git の repo の root（引き先の原文と、共有の判定台帳が置かれる所）。必須。--execute は、台帳に書けると確かめてから Jev を呼ぶ
  --claims <file>         outline のとき必須。{"schema": 1, "scope": "<outline の id>", "claims": [{"id", "text", "proofs": [<ref> | {ref, quote?, scope?}]}]}
  --outline <outline.yaml>  outline の proof_scope（誰を・何件・いつ・どう測ったか）を Jev に見せ、claim set の scope にする
  --spans <spans.json>    URL の本文を渡す（{"<url>": "<本文>"}）。URL は取りに行かない
  --dispositions <file>   理由つきの記録。既定は入力と同じフォルダの jev-dispositions.json（下に形）
  --execute               台帳に無い判定を Jev に問う（従量課金）。付けなければ、問わずに「走っていない」で止まる
  --usage-ledger <file>   使用量の台帳。既定は skills の外の、この machine 専用の置き場（XDG_STATE_HOME（無ければ ~/.local/state）の下の own-design-author/jev-usage.json。環境変数 JEV_USAGE_LEDGER で変える）。上限は暦月（UTC）ごとの判定件数で、execution-policy.json の jev_usage が決める。越えるなら呼ぶ前に止まる（budget-exceeded は not-run・exit 2）
  --work <dir>            作業フォルダ（claim-set.json を残す）。既定は一時フォルダで、終わると消す
  --emit-set <file>       主張の一覧（claim set）を書くだけで止まる（Jev は呼ばない。終了コード 0）。収集の確認用
  --report <file>         結果の報告（jev-report.json）の置き場。既定は repo の build の置き場（layer の規則が決める）の下の jev-reports/（ページの隣には書かない: 配信するフォルダの中だと、報告が配信・commit される）。入力のフォルダの中は断る。走れなかったときも書く（古い報告を残さない）
  --help, -h              この説明

page の対象: 見える文。data-proof="<ref> <ref>…" のかたまりは 1 件で、引き先の中に数が 1 つでもあれば通る（丸めは、ページの桁で四捨五入）。
引き先 ref: repo のパス・パス#項目・repo:パス・positioning の proof id（prf-0003 など）・URL（--spans で本文を渡す）。

Jev の所見は、精度が証明されるまで参考（止めない）。止めるのは、機械の検査（数・引用・読めない引き先）の所見と、昇格した種類の所見だけ。
昇格は execution-policy.json の claim_gate.blocking_kinds（既定は空）。人が付けたラベルの答え合わせ表で precision 0.8 以上・正例 20 件以上の測定の記録が要る。
記録が無い・合わない種類を書くと設定の誤りで、終了コード 2。

終了コード:
  0  止める所見が無い（か、全部が理由つきで記録されている）。参考の所見（status advisory）は残っていてよい。出力の flags と stderr に載る
  1  止める所見（機械の検査か昇格した種類）が open。直す（直したら走らせ直す）か、jev-dispositions.json に理由つきで記録する
  2  走れなかった（鍵が無い・サービスが落ちている・対象 0 件・台帳に無い判定があるのに --execute が無い・入力が悪い・途中）。合格ではない。
     途中（partial: N of M judged）は、1 回の上限までを問い、台帳に残して 2 で止まる。--execute で走らせ直すと、残りだけを問う。
     全部の判定がそろうまで合格にならない。

jev-dispositions.json の形（accepted か deferred。直した所見は記録せず、直す）:
{
  "schema": 1,
  "dispositions": [
    {
      "id": "<出力の flags[].id>",
      "title": "<所見の文。全文でも一部でもよい>",
      "state": "accepted",
      "reason": "<残す理由。空だと所見は open のまま>",
      "bound_sha256": "<出力の flags[].bound_sha256。文か根拠が変わると記録は外れる>"
    }
  ]
}
形が悪いときは、直すところを全部まとめて返す。
`;

const sha8 = (s) => createHash("sha256").update(s).digest("hex").slice(0, 8);
const squash = (s) =>
  String(s ?? "")
    .replace(/\s+/g, " ")
    .trim();
// Text and a parallel run of flags, one per code point: true where the character sits inside a control (a button, a link, a role=button,
// an element the outline marks as an action). Whitespace is collapsed and the ends trimmed, the flags following the characters.
const squashFlagged = (text, ctl) => {
  const chars = Array.from(text);
  const out = [];
  const flags = [];
  let space = false;
  chars.forEach((ch, i) => {
    if (/\s/.test(ch)) {
      space = out.length > 0;
      return;
    }
    if (space) {
      out.push(" ");
      flags.push(true);
      space = false;
    }
    out.push(ch);
    flags.push(ctl[i] === true);
  });
  return { text: out.join(""), ctl: flags };
};
const MAX_MARK_CHARS = 800; // data-proof のかたまりがこれより長いときは、文に分けて、同じ引き先を付ける

export function gatePolicy() {
  const p = JSON.parse(readFileSync(EXEC_POLICY, "utf8")).claim_gate;
  if (!p || !(p.min_sentence_chars > 0))
    throw new InputError("execution-policy.json に claim_gate が無い");
  for (const k of ["interactive_tags", "interactive_roles", "interactive_attrs"])
    if (!Array.isArray(p[k]) || p[k].some((v) => typeof v !== "string"))
      throw new InputError(`execution-policy.json の claim_gate.${k} が文字列の配列でない`);
  return p;
}

// ------------------------------------------------------------------ the page's text

const ENTITIES = {
  nbsp: " ",
  lt: "<",
  gt: ">",
  quot: '"',
  apos: "'",
  amp: "&",
};
const decode = (t) =>
  t.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);/gi, (m, e) => {
    if (e[0] === "#") {
      const n =
        e[1].toLowerCase() === "x"
          ? parseInt(e.slice(2), 16)
          : parseInt(e.slice(1), 10);
      return Number.isFinite(n) && n > 0 && n < 0x110000
        ? String.fromCodePoint(n)
        : m;
    }
    return ENTITIES[e.toLowerCase()] ?? m;
  });
const VOID = new Set([
  "area",
  "base",
  "br",
  "col",
  "embed",
  "hr",
  "img",
  "input",
  "link",
  "meta",
  "source",
  "track",
  "wbr",
]);
const BLOCK = new Set([
  "p",
  "div",
  "section",
  "article",
  "aside",
  "header",
  "footer",
  "main",
  "nav",
  "ul",
  "ol",
  "li",
  "dl",
  "dt",
  "dd",
  "table",
  "thead",
  "tbody",
  "tr",
  "td",
  "th",
  "h1",
  "h2",
  "h3",
  "h4",
  "h5",
  "h6",
  "figure",
  "figcaption",
  "blockquote",
  "details",
  "summary",
  "form",
  "fieldset",
  "legend",
  "label",
  "button",
  "address",
  "pre",
  "br",
  "hr",
]);
const attrOf = (attrs, name) => {
  const m = new RegExp(
    `(?:^|\\s)${name}(?:\\s*=\\s*(?:"([^"]*)"|'([^']*)'|([^\\s>]+)))?(?=\\s|/|$)`,
    "i",
  ).exec(attrs);
  return m ? decode(m[1] ?? m[2] ?? m[3] ?? "") : null;
};

// ページの見える文を、かたまり（block）に分ける。-> [{ text, section, proof: <data-proof の要素の通し番号 or null>, refs, sample }]
export function pageBlocks(html, interactive = null) {
  const { interactive_tags: tags, interactive_roles: roles, interactive_attrs: attrNames = [] } = interactive ?? gatePolicy();
  const body = html
    .replace(/<!--[\s\S]*?-->/g, "")
    .replace(
      /<(script|style|noscript|template|svg|head)\b[\s\S]*?<\/\1\s*>/gi,
      " ",
    );
  const re = /<(\/?)([A-Za-z][\w-]*)([^>]*)>|([^<]+)/g;
  const stack = [],
    blocks = [];
  let cur = null,
    proofSeq = 0;
  const flush = () => {
    if (cur) {
      const sq = squashFlagged(cur.text, cur.ctl);
      if (sq.text) blocks.push({ ...cur, text: sq.text, ctl: sq.ctl });
    }
    cur = null;
  };
  const ctx = () => {
    const proofEl = [...stack].reverse().find((e) => e.proof !== null);
    const section =
      [...stack].reverse().find((e) => e.section !== null)?.section ?? null;
    return {
      section,
      proof: proofEl?.proof ?? null,
      refs: proofEl?.refs ?? [],
      sample: stack.some((e) => e.sample),
      interactive: stack.some((e) => e.interactive),
    };
  };
  for (let m; (m = re.exec(body));) {
    if (m[4] !== undefined) {
      if (stack.some((e) => e.hidden)) continue;
      const c = ctx();
      if (cur && cur.proof !== c.proof) flush();
      cur ??= { text: "", ctl: [], ...c };
      cur.interactive = cur.interactive && c.interactive; // a label is a block whose every word sits inside a control
      const piece = decode(m[4]);
      cur.text += piece;
      for (const _ of piece) cur.ctl.push(c.interactive); // per character: a control's words stay marked when it shares a block with other text
      continue;
    }
    const close = m[1] === "/",
      tag = m[2].toLowerCase(),
      attrs = m[3];
    if (BLOCK.has(tag)) flush();
    if (close) {
      const at = stack.map((e) => e.tag).lastIndexOf(tag);
      if (at >= 0) stack.length = at;
      continue;
    }
    if (VOID.has(tag) || /\/\s*$/.test(attrs)) continue;
    const proofAttr = attrOf(attrs, "data-proof");
    const refs = proofAttr ? proofRefs(proofAttr) : [];
    stack.push({
      tag,
      section: attrOf(attrs, "data-section"),
      proof: refs.length ? ++proofSeq : null,
      refs,
      sample: attrOf(attrs, "data-sample") !== null,
      interactive:
        tags.includes(tag) ||
        roles.includes((attrOf(attrs, "role") ?? "").toLowerCase()) ||
        attrNames.some((a) => attrOf(attrs, a) !== null),
      hidden:
        attrOf(attrs, "hidden") !== null ||
        attrOf(attrs, "aria-hidden") === "true",
    });
  }
  flush();
  return blocks;
}

// Splits squashed text after each sentence-ending mark, the flags following. -> [{ text, ctl }]
const sentencesFlagged = (text, ctl) => {
  const chars = Array.from(text);
  const out = [];
  let from = 0;
  const cut = (to) => {
    const part = squashFlagged(chars.slice(from, to).join(""), ctl.slice(from, to));
    if (part.text) out.push(part);
    from = to;
  };
  chars.forEach((ch, i) => {
    if (/[。！？!?]/.test(ch)) cut(i + 1);
  });
  cut(chars.length);
  return out;
};

// The words of a sentence that sit outside every control. A sentence with none is a label (a button's or a link's text).
const outsideControls = (text, ctl) =>
  squash(Array.from(text).filter((_, i) => ctl[i] !== true).join(""));

// -> claim set の items（kind: sentence）。引き先の中身は付けない（resolve が付ける）。
export function pageItems(html, minChars) {
  const blocks = pageBlocks(html);
  const sectionText = new Map();
  for (const b of blocks)
    sectionText.set(
      b.section,
      `${sectionText.get(b.section) ?? ""}${sectionText.has(b.section) ? "\n" : ""}${b.text}`,
    );
  const items = [],
    seen = new Set();
  const add = ({ text: t, ctl }, b, refs) => {
    if ([...t].length < minChars) return;
    const key = `${b.section}\u0000${t}\u0000${refs.join(" ")}`;
    if (seen.has(key)) return;
    seen.add(key);
    const outside = outsideControls(t, ctl);
    items.push({
      id: `${b.section ?? "page"}/s-${sha8(t + refs.join(" "))}`,
      kind: "sentence",
      text: t,
      section: b.section,
      section_text: sectionText.get(b.section) ?? "",
      marks: { proof: refs.length > 0, sample: b.sample },
      // A control's words are not what the offer / claim questions read. `interactive`: every word is inside a control (a label).
      // `text_outside_controls`: the words that are not, kept only when it differs from `text` (a link beside other text).
      interactive: outside === "",
      ...(outside !== t ? { text_outside_controls: outside } : {}),
      sources: refs.map((ref) => ({ ref })),
    });
  };
  const marked = new Map();
  for (const b of blocks) {
    if (b.proof === null) {
      for (const s of sentencesFlagged(b.text, b.ctl)) add(s, b, []);
      continue;
    }
    if (!marked.has(b.proof)) marked.set(b.proof, { ...b, parts: [], flags: [] });
    const m = marked.get(b.proof);
    m.parts.push(b.text);
    m.flags.push(b.ctl);
  }
  for (const m of marked.values()) {
    const joined = squashFlagged(m.parts.join(" "), m.flags.flatMap((f, n) => (n ? [true, ...f] : f)));
    if ([...joined.text].length <= MAX_MARK_CHARS) add(joined, m, m.refs);
    else for (const s of sentencesFlagged(joined.text, joined.ctl)) add(s, m, m.refs);
  }
  return items;
}

// ------------------------------------------------------------------ the sources

// 引き先の本文を読んで { text } か { text: null, unresolved } にする。URL は取りに行かない（--spans で本文を渡す）。
export function resolveSource(ref, repo, spans) {
  if (Object.hasOwn(spans, ref))
    return typeof spans[ref] === "string" && spans[ref].trim()
      ? { text: spans[ref] }
      : { text: null, unresolved: `--spans の ${ref} が空` };
  if (proofKind(ref) === "https")
    return {
      text: null,
      unresolved:
        'URL は取りに行かない。本文を --spans <spans.json>（{"<url>": "<本文>"}）で渡す',
    };
  try {
    return { text: readSource({ source: ref }, repo).text };
  } catch (e) {
    return {
      text: null,
      unresolved: String(e.message).replace(/^この引き先は読めない: /, ""),
    };
  }
}

function withSources(items, repo, spans, scopes = {}) {
  for (const it of items) {
    it.sources = (it.sources ?? []).map((s) => {
      const ref = typeof s === "string" ? s : s.ref;
      const out = { ref, ...resolveSource(ref, repo, spans) };
      if (typeof s === "object" && s.quote) out.quote = String(s.quote);
      const scope = (typeof s === "object" && s.scope) || scopes[ref];
      if (scope) out.scope = scope;
      return out;
    });
  }
  return items;
}

function readJsonFile(path, what) {
  try {
    return JSON.parse(readFileSync(path, "utf8"));
  } catch (e) {
    throw new InputError(
      `${what}を読めない: ${path.split("/").pop()}（${e.code ?? "JSON ではない"}）`,
    );
  }
}

// 段 0 の入力。{schema: 1, scope: <outline の id>, claims: [{id, text, proofs: [<ref> | {ref, quote?, scope?}]}]}
export function outlineItems(claims) {
  if (
    !claims ||
    claims.schema !== 1 ||
    !claims.scope ||
    !Array.isArray(claims.claims)
  )
    throw new InputError(
      'claims.json は {"schema": 1, "scope": "<outline の id>", "claims": [{"id", "text", "proofs": [...]}]} の形',
    );
  const ids = new Set();
  return claims.claims.map((c, n) => {
    if (
      !c ||
      typeof c.id !== "string" ||
      !c.id.trim() ||
      typeof c.text !== "string" ||
      !c.text.trim()
    )
      throw new InputError(`claims の ${n + 1} 番目に id と text が要る`);
    if (ids.has(c.id))
      throw new InputError(`claims の id ${c.id} が重なっている`);
    ids.add(c.id);
    if (c.proofs !== undefined && !Array.isArray(c.proofs))
      throw new InputError(`${c.id} の proofs は配列`);
    return {
      id: c.id,
      kind: "claim",
      text: squash(c.text),
      sources: c.proofs ?? [],
    };
  });
}

// outline の proof_scope（誰を・何件・いつ・どう測ったか）を、ref ごとの 1 行にする。母集団より広く言っていないかを Jev に見せる。
function scopesOf(outlinePath) {
  if (!outlinePath) return {};
  const o = loadOutline(outlinePath);
  return Object.fromEntries(
    (o.proofScope ?? []).map(({ ref, ...rest }) => [
      ref,
      Object.entries(rest)
        .filter(([, v]) => v)
        .map(([k, v]) => `${k}: ${v}`)
        .join(" / "),
    ]),
  );
}

// ------------------------------------------------------------------ run

function pythonPath() {
  if (process.env.CLAIM_GATE_PYTHON) return process.env.CLAIM_GATE_PYTHON;
  const r = spawnSync("sh", [DEP_PYTHON], { encoding: "utf8" });
  if (r.status !== 0 || !r.stdout.trim())
    throw new InputError(
      `Python が見つからない（${String(r.stderr).split("\n")[0] || "dependency-python が止まった"}）。DESIGN_AUTHOR_PYTHON に PyYAML・jsonschema のある interpreter を渡す。走っていない検査は未測定`,
    );
  return r.stdout.trim();
}

function parse(argv) {
  const pos = [],
    opt = {};
  const withValue = new Set([
    "--claims",
    "--repo",
    "--outline",
    "--spans",
    "--dispositions",
    "--usage-ledger",
    "--work",
    "--emit-set",
    "--report",
  ]);
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === "--execute") opt.execute = true;
    else if (withValue.has(a)) {
      if (i + 1 >= argv.length) throw new InputError(`${a} に値が要る`);
      opt[a.slice(2)] = argv[++i];
    } else if (a.startsWith("--"))
      throw new InputError(`知らないオプション ${a}（--help で使い方）`);
    else pos.push(a);
  }
  return { pos, opt };
}

export function buildSet(mode, pos, opt) {
  if (mode !== "outline" && mode !== "page")
    throw new InputError("使い方: claim_gate.mjs outline|page …（--help で全オプション）");
  const repo = opt.repo ? resolve(opt.repo) : null;
  if (!repo || !existsSync(repo))
    throw new InputError("--repo（repo の root）が要る（--help で使い方）");
  const spans = opt.spans ? readJsonFile(opt.spans, "--spans") : {};
  if (mode === "outline") {
    if (!opt.claims) throw new InputError("--claims <claims.json> が要る");
    const claims = readJsonFile(opt.claims, "claims.json");
    const items = withSources(
      outlineItems(claims),
      repo,
      spans,
      scopesOf(opt.outline),
    );
    return {
      set: { schema: 1, scope: claims.scope, mode: "outline", items },
      base: dirname(resolve(opt.claims)),
    };
  }
  if (mode === "page") {
    if (pos.length !== 1 || !existsSync(pos[0]))
      throw new InputError(
        "使い方: claim_gate.mjs page <index.html> --repo <repo>",
      );
    const html = readFileSync(pos[0], "utf8");
    const items = withSources(
      pageItems(html, gatePolicy().min_sentence_chars),
      repo,
      spans,
      scopesOf(opt.outline),
    );
    const scope = (opt.outline ? loadOutline(opt.outline).id : null) ?? "page";
    return {
      set: { schema: 1, scope, mode: "page", items },
      base: dirname(resolve(pos[0])),
      pageSha: createHash("sha256").update(readFileSync(pos[0])).digest("hex"),
    };
  }
}

// 結果の報告（jev-report.json）。judging_kit render が、描画したページと同じ内容のものだけを拾い、brief が審査員へ「見る場所」として渡す。
// 走れなかったときも書く（古い報告を、今のページの結果として残さない）。page_sha256 は、判定したページのファイルの sha256。
export function reportOf(out, { mode, pageSha = null }) {
  return {
    schema: 1,
    mode,
    scope: out.scope ?? null,
    page_sha256: pageSha,
    status: out.status,
    exit_code: out.exit_code,
    ...(out.reason ? { reason: out.reason } : {}),
    blocking_kinds: out.blocking_kinds ?? [],
    counts: out.counts ?? null,
    jev_skipped: out.jev_skipped ?? null,
    cleared_unresolved: out.cleared_unresolved ?? [],
    ledger: out.ledger ?? null,
    findings: (out.flags ?? []).map((f) => ({
      id: f.id,
      kind: f.kind,
      code: f.code,
      text: f.text,
      score: f.score ?? null,
      state: f.state,
      blocking: f.blocking === true,
      message: f.message,
    })),
  };
}

// 報告の置き場と、判定するページの sha256。入力が読める所まで来ていれば、走れなかったときにも書けるように、parse の直後に決める。
// 既定は repo の build の置き場の下（judging_lib.mjs の jevReportPath。ページの隣ではない）。--report で場所を変えられるが、入力（ページ・claims.json）の
// フォルダの中は断る（配信するフォルダの中に置くと、報告が配信・commit される）。
function reportTarget(mode, pos, opt) {
  const input = mode === "page" ? pos[0] : mode === "outline" ? opt.claims : null;
  let path = null,
    managed = false;
  if (opt.report) {
    path = resolve(opt.report);
    if (input) {
      const rel = relative(dirname(resolve(input)), path);
      if (rel !== "" && !rel.startsWith("..") && !isAbsolute(rel))
        throw new InputError(
          "--report が入力（ページ・claims.json）のフォルダの中。報告は文の抜粋を持つので、配信・commit されうる所には置かない（--report を外すと repo の build の置き場の下に書く）",
        );
    }
  } else if (input && opt.repo && existsSync(opt.repo)) {
    try {
      path = jevReportPath(opt.repo, mode, input);
    } catch (e) {
      throw new InputError(`報告の置き場を決められない: ${String(e.message).slice(0, 160)}`);
    }
    managed = true;
  }
  let pageSha = null;
  if (mode === "page" && pos[0] && existsSync(pos[0]))
    pageSha = createHash("sha256").update(readFileSync(pos[0])).digest("hex");
  return { path, pageSha, managed };
}

const skippedLine = (sk) => {
  if (!sk) return null;
  const parts = [];
  if (sk.code_source?.length)
    parts.push(
      `コードの引き先の主張 ${sk.code_source.length} 件（機械の検査だけで確かめた）: ${sk.code_source.map((c) => `${c.id}［${c.refs.join(", ")}］`).join(" / ")}`,
    );
  if (sk.interactive_label)
    parts.push(`押す部品の文字 ${sk.interactive_label} 件（条件の欠け・断定の問いは対象外）`);
  if (sk.no_offer_or_claim)
    parts.push(`数も申し出の語も無い文 ${sk.no_offer_or_claim} 件（条件の欠け・断定の問いは対象外）`);
  return parts.length ? `Jev に送らなかった: ${parts.join("／")}` : null;
};

export function main(argv) {
  if (argv.includes("--help") || argv.includes("-h")) {
    process.stdout.write(HELP);
    return 0;
  }
  const [mode, ...rest] = argv;
  const say = (s) => process.stderr.write(s + "\n");
  let work = null,
    own = false,
    target = { path: null, pageSha: null };
  const report = (out) => {
    if (!target.path) return;
    try {
      if (target.managed) {
        // 既定の置き場は、自分で作り、自分を git の対象から外す（中身は文の抜粋。commit しない）。
        mkdirSync(dirname(target.path), { recursive: true });
        const ignore = join(dirname(target.path), ".gitignore");
        if (!existsSync(ignore)) writeFileSync(ignore, "*\n");
      }
      writeFileSync(
        target.path,
        JSON.stringify(reportOf(out, { mode, pageSha: target.pageSha }), null, 2) + "\n",
      );
    } catch (e) {
      say(`報告を書けなかった: ${target.path.split("/").pop()}（${e.code ?? e.message}）`);
    }
  };
  const notRun = (reason) => {
    report({ status: "not-run", exit_code: 2, reason, flags: [] });
    return 2;
  };
  try {
    const { pos, opt } = parse(rest);
    target = reportTarget(mode, pos, opt);
    const { set, base } = buildSet(mode, pos, opt);
    if (opt["emit-set"]) {
      writeFileSync(opt["emit-set"], JSON.stringify(set, null, 2) + "\n");
      say(`claim set を書いた: ${set.items.length} 件`);
      return 0;
    }
    if (opt.work) {
      work = resolve(opt.work);
      mkdirSync(work, { recursive: true });
    } else {
      work = mkdtempSync(join(tmpdir(), "claim-gate-"));
      own = true;
    }
    const setPath = join(work, "claim-set.json");
    writeFileSync(setPath, JSON.stringify(set, null, 2));
    const dispositions =
      opt.dispositions ?? join(base, "jev-dispositions.json");
    const args = [JUDGE, "--repo", resolve(opt.repo), "--set", setPath];
    if (existsSync(dispositions)) args.push("--dispositions", dispositions);
    if (opt.execute) args.push("--execute");
    if (opt["usage-ledger"])
      args.push("--usage-ledger", resolve(opt["usage-ledger"]));
    const r = spawnSync(pythonPath(), args, {
      encoding: "utf8",
      maxBuffer: 64 * 1024 * 1024,
    });
    if (r.error || r.status === null) {
      const why = `Jev の段を走らせられなかった: ${r.error?.message ?? "シグナルで終わった"}`;
      say(why);
      return notRun(why);
    }
    let out;
    try {
      out = JSON.parse(r.stdout);
    } catch {
      const why = `Jev の段の出力が JSON でない（走れなかった扱い）: ${String(r.stderr || r.stdout).slice(0, 300)}`;
      say(why);
      return notRun(why);
    }
    process.stdout.write(JSON.stringify(out, null, 2) + "\n");
    report(out);
    // 判定台帳はコミットするので、本文を持つ行が残っていれば黙らない。残っていれば、止める門（design・infoarch の ship）が止める前に、ここで言う。
    // required_runs.mjs record が付ける REQUIRED_RUNS_NOTE_FILE があれば、受け取り証にも同じ 1 行が残る。
    const L = out.ledger;
    if (L?.rows_with_text > 0) {
      const line = `ledger has ${L.rows_with_text} rows with stored text（コミットする台帳に本文が残っている。judgment_ledger.py redact --repo <repo> --write を 1 度流す。判定と score は変わらない）`;
      say(line);
      if (process.env.REQUIRED_RUNS_NOTE_FILE) {
        try { appendFileSync(process.env.REQUIRED_RUNS_NOTE_FILE, line + "\n"); } catch { /* 受け取り証に残せなくても、上の 1 行は出た */ }
      }
    } else if (L?.redacted_rows > 0) {
      say(`${L.redacted_rows} rows rewritten without stored text（--execute が台帳から本文を落とした。判定と score は変わらない）`);
    }
    const open = (out.flags ?? []).filter((f) => f.state === "open");
    const blocking = open.filter((f) => f.blocking);
    const advisory = open.filter((f) => !f.blocking);
    if (out.status === "not-run")
      say(`Jev の段は走っていない（未測定。Jev 未実行として報告される）: ${out.reason}`);
    else {
      for (const f of blocking)
        say(
          `  - ${f.id} [${f.kind}] 「${f.text}」 ${f.message}（bound_sha256: ${f.bound_sha256}）${f.why && f.why !== "記録が無い" ? ` ［記録はあるが外れている: ${f.why}］` : ""}`,
        );
      if (advisory.length) {
        say(
          `Jev の参考所見 ${advisory.length} 件（止めない。Jev の精度は証明されていないので、審査員へは「見る場所」として渡る。所見として扱わない）:`,
        );
        for (const f of advisory)
          say(`  - 参考 [${f.code}] 「${f.text}」 score ${f.score ?? "-"}`);
      }
    }
    const skipped = skippedLine(out.jev_skipped);
    if (skipped) say(skipped);
    for (const c of out.cleared_unresolved ?? [])
      say(
        `引き先を読めない URL を所見にしなかった（同じ主張の ${c.by.join(", ")} が主張を解決している）: ${c.refs.join(", ")}（${c.id}）`,
      );
    if (out.status === "open-flags")
      say(
        `止める所見が ${out.open} 件。直す（直したら走らせ直す）か、${dispositions.split("/").pop()} に {id, title, state: accepted|deferred, reason, bound_sha256} で理由つきで記録する`,
      );
    return r.status;
  } catch (e) {
    if (e instanceof InputError) {
      say(`入力が悪い（走れなかった）: ${e.message}`);
      return notRun(e.message);
    }
    throw e;
  } finally {
    if (own && work) rmSync(work, { recursive: true, force: true });
  }
}

const startedDirectly = (() => {
  try {
    return (
      !!process.argv[1] &&
      realpathSync(process.argv[1]) ===
        realpathSync(fileURLToPath(import.meta.url))
    );
  } catch {
    return false;
  }
})();
if (startedDirectly) process.exitCode = main(process.argv.slice(2));

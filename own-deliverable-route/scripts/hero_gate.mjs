// hero_gate.mjs — 最初の画面（hero）の項目の判定。ブラウザを使わない所だけをここに置く。
//   heroDecision   outline の hero（authority・offer・cta_microcopy・ad_keywords）と ad_traffic・trust_strip が、型の求めどおりにそろっているか
//   keywordMatch   広告のキーワードが、最初の画面の見える文に出ているか（正規化して、語ごとに探す）
//   keywordMatchAcrossWidths   宣言したキーワードの全部が、2 つの幅の両方で出ているか（欠けたキーワードと幅を 1 つずつ返す）
//   heroMarkProblems   権威・特典の行に印（data-hero-authority・data-hero-offer）があり、見えて、その要素自身が宣言した根拠を引いているか
// 求めるかどうかは型ファイルの `<!-- outline_check: hero=required -->`（references/types/lp.md）が決める。ここに型の名前を書かない。
// 値は、根拠の id（outline の message.proofs か facts）か「対象外：理由」。文案は outline に書かない（文の正はページ）。
import { factCheck, proofRefs } from "./gate_lib.mjs";

const PLACEHOLDER = /^<.*>$/;
const MARK_OPEN = /^提案[：:]/;
const MARK_NONE = /^(?:対象外|none)(?:[：:]\s*([\s\S]*))?$/i;
const norm = (s) => String(s ?? "").trim();

// -> { state: 'missing' | 'open' | 'none' | 'none-no-reason' | 'list' | 'ref', ... }
function readValue(raw) {
  if (raw === undefined || raw === null) return { state: "missing" };
  if (Array.isArray(raw)) {
    const items = raw.map(norm).filter((x) => x !== "");
    return items.length ? { state: "list", items } : { state: "missing" };
  }
  if (typeof raw !== "string") return { state: "invalid" };
  const v = raw.trim();
  if (v === "" || PLACEHOLDER.test(v)) return { state: "missing" };
  if (MARK_OPEN.test(v)) return { state: "open" };
  const none = MARK_NONE.exec(v);
  if (none)
    return (none[1] ?? "").trim() === ""
      ? { state: "none-no-reason" }
      : { state: "none", reason: none[1].trim() };
  return { state: "ref", ref: v };
}

const NONE_FORM = "「対象外：理由」（理由を 1 行。none だけ・理由なしは不可）";

export function heroDecision(outline, type, opts = {}) {
  const required = !!type?.heroRequired;
  const out = {
    required,
    problems: [],
    groups: { fields: [], trust_strip: [] },
    warnings: [],
    authority: null,
    offer: null,
    cta_microcopy: null,
    ad_traffic: null,
    ad_keywords: [],
    trust_strip: { state: "not-declared" },
  };
  if (!required) return out;
  const fieldProblem = (p) => {
    out.groups.fields.push(p);
    out.problems.push(p);
  };

  // outline が持つ根拠：message.proofs（positioning の id・repo のパス・URL）と、根拠のある facts（id と、その値）
  const facts = outline.facts ?? {};
  const groundedFacts = Object.fromEntries(
    Object.entries(facts)
      .filter(
        ([, v]) => factCheck(v, { repoDir: opts.repoDir }).state === "grounded",
      )
      .map(([k, v]) => [k, norm(v)]),
  );
  const proofs = new Set((outline.message?.proofs ?? []).map(norm));
  const resolve = (ref) => {
    if (Object.hasOwn(groundedFacts, ref))
      return { ok: true, canonical: groundedFacts[ref], via: "fact" };
    if (proofs.has(ref)) return { ok: true, canonical: ref, via: "proof" };
    if (Object.values(groundedFacts).includes(ref))
      return { ok: true, canonical: ref, via: "fact-ref" };
    if (Object.hasOwn(facts, ref))
      return {
        ok: false,
        why: `事実 ${ref} に根拠が無い（「提案：」か「対象外：」か未記入。根拠のある事実だけが裏づけになる）`,
      };
    return {
      ok: false,
      why: `「${ref}」が outline の message.proofs にも、根拠のある facts にも無い（証拠の id を message.proofs に足すか、facts に根拠を書く）`,
    };
  };

  const hero = outline.hero;
  if (
    hero === null ||
    hero === undefined ||
    typeof hero !== "object" ||
    Array.isArray(hero)
  ) {
    fieldProblem(
      "outline に hero が無い（hero: {authority: …, offer: …, cta_microcopy: […], ad_keywords: […]}。最初の画面の項目を型が求める）",
    );
  }
  const h =
    hero && typeof hero === "object" && !Array.isArray(hero) ? hero : {};
  for (const k of Object.keys(h))
    if (!["authority", "offer", "cta_microcopy", "ad_keywords"].includes(k))
      out.warnings.push(`outline の hero の知らないキー: ${k}`);

  // authority / offer：根拠の id 1 つ、または「対象外：理由」
  const single = (name, hint) => {
    const v = readValue(h[name]);
    const at = `hero.${name}`;
    if (v.state === "missing") {
      fieldProblem(
        `${at} が無い（${hint}の根拠の id を 1 つ、または ${NONE_FORM}）`,
      );
      return { state: "missing" };
    }
    if (v.state === "open") {
      fieldProblem(
        `${at} が「提案：」のまま（オーナーへの質問は facts に置く。${name} が無いなら ${NONE_FORM}）`,
      );
      return { state: "open" };
    }
    if (v.state === "none-no-reason") {
      fieldProblem(`${at} の「対象外」に理由が無い（${NONE_FORM}）`);
      return { state: "none-no-reason" };
    }
    if (v.state === "none") return { state: "none", reason: v.reason };
    if (v.state === "list") {
      fieldProblem(
        `${at} は 1 つだけ（${v.items.length} 個書いてある: ${v.items.join(", ")}）。hero に置く${hint}は 1 つに絞り、ほかは trust-strip などに回す`,
      );
      return { state: "list" };
    }
    if (v.state === "invalid") {
      fieldProblem(`${at} は文字列でなければならない`);
      return { state: "invalid" };
    }
    const r = resolve(v.ref);
    if (!r.ok) {
      fieldProblem(`${at}: ${r.why}`);
      return { state: "unresolved", ref: v.ref };
    }
    return { state: "ref", ref: v.ref, canonical: r.canonical };
  };
  out.authority = single(
    "authority",
    "権威（数字・実績・掲載・受賞のうち 1 つ）",
  );
  out.offer = single(
    "offer",
    "特典（無料体験・初期費用の免除・期間限定の割引など。無ければ対象外）",
  );

  // cta_microcopy：ボタンの隣の 1 行が頼る事実の id（費用・所要・押した後に起きること）。根拠のある id だけ。または「対象外：理由」
  {
    const v = readValue(h.cta_microcopy);
    const ids = v.state === "list" ? v.items : v.state === "ref" ? [v.ref] : [];
    if (v.state === "missing") {
      fieldProblem(
        `hero.cta_microcopy が無い（ボタンの隣の 1 行が頼る事実の id を [duration, action-destination] のように、または ${NONE_FORM}）`,
      );
      out.cta_microcopy = { state: "missing" };
    } else if (v.state === "open") {
      fieldProblem(
        `hero.cta_microcopy が「提案：」のまま（${NONE_FORM}か、根拠のある事実の id）`,
      );
      out.cta_microcopy = { state: "open" };
    } else if (v.state === "none-no-reason") {
      fieldProblem(
        `hero.cta_microcopy の「対象外」に理由が無い（${NONE_FORM}）`,
      );
      out.cta_microcopy = { state: "none-no-reason" };
    } else if (v.state === "none")
      out.cta_microcopy = { state: "none", reason: v.reason };
    else if (v.state === "invalid") {
      fieldProblem("hero.cta_microcopy は id の並びでなければならない");
      out.cta_microcopy = { state: "invalid" };
    } else {
      const refs = [];
      for (const id of ids) {
        const r = resolve(id);
        if (!r.ok)
          fieldProblem(
            `hero.cta_microcopy: ${r.why}（言い切れない約束を、ボタンの隣に書かない）`,
          );
        else refs.push(r.canonical);
      }
      out.cta_microcopy = { state: "ids", ids, refs };
    }
  }

  // ad_traffic：有料の流入（広告）を使うか。使うなら種類（listing など）、使わないなら「対象外：理由」。黙って未宣言にしない
  {
    const v = readValue(outline.adTraffic);
    if (v.state === "missing") {
      fieldProblem(
        `outline に ad_traffic が無い（有料の広告で人を呼ぶなら listing などの種類、呼ばないなら ${NONE_FORM}。広告のキーワードを求めるか決まる）`,
      );
      out.ad_traffic = { state: "missing" };
    } else if (v.state === "none-no-reason") {
      fieldProblem(`ad_traffic の「対象外」に理由が無い（${NONE_FORM}）`);
      out.ad_traffic = { state: "none-no-reason" };
    } else if (v.state === "none")
      out.ad_traffic = { state: "none", reason: v.reason };
    else if (
      v.state === "ref" &&
      /^[a-z][a-z0-9-]*$/.test(v.ref) &&
      v.ref !== "none"
    )
      out.ad_traffic = { state: "paid", kind: v.ref };
    else {
      fieldProblem(
        `ad_traffic の値「${typeof outline.adTraffic === "string" ? outline.adTraffic.slice(0, 30) : ""}」が読めない（広告の種類を小文字の語で〔listing・display・social など〕、使わないなら ${NONE_FORM}）`,
      );
      out.ad_traffic = { state: "invalid" };
    }
  }

  // ad_keywords：広告のキーワード。有料の流入があるなら 1 つ以上要る
  {
    const raw = h.ad_keywords;
    const list =
      raw === undefined || raw === null ? [] : Array.isArray(raw) ? raw : null;
    if (list === null)
      fieldProblem(
        "hero.ad_keywords はリストでなければならない（[介護 シフト, 自動作成] のように、1 つのキーワードは語を空白で区切る）",
      );
    else {
      const kws = list
        .map(norm)
        .filter((x) => x !== "" && !PLACEHOLDER.test(x));
      out.ad_keywords = kws;
      if (out.ad_traffic?.state === "paid" && kws.length === 0)
        fieldProblem(
          `hero.ad_keywords が空（ad_traffic が ${out.ad_traffic.kind}＝有料の流入なので、広告のキーワードを 1 つ以上書く。最初の画面の文と合っているかを検査する）`,
        );
    }
  }

  // trust_strip：trust-strip の手がかり。hero の authority と同じものを置かない（1 つの手がかりは 1 か所）
  {
    const t = outline.trustStrip;
    if (t !== null && t !== undefined) {
      const cue = readValue(
        typeof t === "object" && !Array.isArray(t) ? t.cue : undefined,
      );
      const bad = (p) => {
        out.groups.trust_strip.push(p);
        out.problems.push(p);
      };
      if (
        cue.state === "missing" ||
        cue.state === "open" ||
        cue.state === "list" ||
        cue.state === "invalid"
      ) {
        bad(
          "trust_strip.cue が無い（trust-strip にだけ置く手がかりの根拠の id を 1 つ、置く物が無ければ「対象外：理由」）",
        );
        out.trust_strip = { state: "invalid" };
      } else if (cue.state === "none-no-reason") {
        bad(`trust_strip.cue の「対象外」に理由が無い（${NONE_FORM}）`);
        out.trust_strip = { state: "invalid" };
      } else if (cue.state === "none")
        out.trust_strip = { state: "none", reason: cue.reason };
      else {
        const r = resolve(cue.ref);
        if (!r.ok) {
          bad(`trust_strip.cue: ${r.why}`);
          out.trust_strip = { state: "unresolved", ref: cue.ref };
        } else {
          out.trust_strip = {
            state: "ref",
            ref: cue.ref,
            canonical: r.canonical,
          };
          if (
            out.authority?.state === "ref" &&
            out.authority.canonical === r.canonical
          )
            bad(
              `hero.authority と trust_strip.cue が同じ手がかり（${r.canonical}）。1 つの手がかりは 1 か所だけ：hero に権威を 1 つ置き、trust-strip には別の手がかりを置く（無ければ trust_strip.cue を「対象外：理由」にする）`,
            );
        }
      }
    } else if (opts.trustStripExpected) {
      out.warnings.push(
        "outline に trust_strip が無い：trust-strip 節があるのに、その手がかりを書いていないので、hero の authority との重複を機械では見られない（trust_strip: {cue: <根拠の id>}）",
      );
    }
  }
  return out;
}

// 広告のキーワードの正規化：NFKC・小文字・文字と数字以外（空白・記号・改行）を除く。語（空白区切り）ごとに探す。
// 見出しの途中の改行や、全角半角・大文字小文字の違いで落とさない（落とすと、直すべきでない所を直す）。
export const normaliseText = (s) =>
  String(s ?? "")
    .normalize("NFKC")
    .toLowerCase()
    .replace(/[^\p{L}\p{N}\p{M}]/gu, "");

// 1 つのキーワードは、空白で区切った語がすべて（順は問わず）最初の画面の文にあるとき一致。
// 宣言したキーワードの扱い（全部が要る）は keywordMatchAcrossWidths が決める。
export function keywordMatch(keywords, text) {
  const hay = normaliseText(text);
  const matched = [],
    missing = [];
  for (const kw of keywords ?? []) {
    const words = String(kw)
      .normalize("NFKC")
      .split(/\s+/)
      .map(normaliseText)
      .filter(Boolean);
    (words.length > 0 && words.every((w) => hay.includes(w))
      ? matched
      : missing
    ).push(kw);
  }
  return { matched, missing };
}

// 宣言した広告のキーワードの全部が、2 つの幅の両方で hero の見える文に出ているか。1 つでも欠ければ ok でない。
// 広告が約束した言葉を見に来た人が、その言葉を見つけられなければ、ほかのキーワードが一致していても意味が無い。
// 別の LP のためのキーワードは、この項目に書かない（書くと、この LP では永遠に欠ける）。
// widths は [広い幅, 狭い幅]（px。報告が幅を名指すために使う）。
export function keywordMatchAcrossWidths(keywords, wideText, narrowText, widths = [1280, 375]) {
  const w = keywordMatch(keywords, wideText);
  const n = keywordMatch(keywords, narrowText);
  const list = [...(keywords ?? [])];
  const missing = list
    .map((keyword) => ({
      keyword,
      widths: [
        ...(w.matched.includes(keyword) ? [] : [widths[0]]),
        ...(n.matched.includes(keyword) ? [] : [widths[1]]),
      ],
    }))
    .filter((m) => m.widths.length > 0);
  return {
    ok: missing.length === 0,
    keywords: list,
    matched: list.filter((k) => w.matched.includes(k) && n.matched.includes(k)),
    matched_wide: w.matched,
    matched_narrow: n.matched,
    missing,
    missing_wide: w.missing,
    missing_narrow: n.missing,
  };
}

// hero の権威・特典の行の印。ページの検査（outline_check）が DOM から集める属性名は、ここの 1 つだけ。
export const HERO_MARKS = { authority: "data-hero-authority", offer: "data-hero-offer" };
const HERO_LABELS = { authority: "権威", offer: "特典" };

// 宣言した根拠（declared.canonical）を、その行そのものが言っているか。
// 同じ ref を引く別の行・祖先の data-proof・印の無い行では満たさない（根拠のファイルが多くの事実を持つとき、
// 「ref を引く行が hero のどこかにある」は「この行が権威・特典だ」を意味しない）。
// wide / narrow: その幅で hero の中の印の要素 [{text, visible, proof}]（proof はその要素自身の data-proof）。
// -> 問題の文の配列（空なら合格）
export function heroMarkProblems({ name, attr, declared, wide, narrow, widths }) {
  const id = declared.canonical;
  const label = HERO_LABELS[name] ?? name;
  const at = `hero.${name}（${declared.ref}）`;
  const fix = `hero 節の中で${label}を言う行そのものに ${attr} を付け、その要素自身に data-proof="${id}" を付ける（置かないなら outline の hero.${name} を「対象外：理由」にする）`;
  if (wide.length + narrow.length === 0)
    return [`${at} が頼る ${id} を言う行に印が無い：hero 節に ${attr} の付いた要素が無い。${fix}`];
  const perWidth = [
    [widths.wide, wide],
    [widths.narrow, narrow],
  ].map(([width, marks]) => ({
    width,
    shown: marks.filter((m) => m.visible && String(m.text ?? "").trim() !== ""),
  }));
  const problems = [];
  const hidden = perWidth.filter((x) => x.shown.length === 0).map((x) => x.width);
  if (hidden.length)
    problems.push(
      `${at}: ${hidden.map((w) => `${w}px`).join("・")} の hero に、見える ${attr} の行が無い（印はあるが、その幅で隠れているか文が空）。${fix}`,
    );
  const unproven = perWidth.filter((x) => x.shown.length > 0 && !x.shown.some((m) => proofRefs(m.proof).includes(id)));
  if (unproven.length) {
    const cited = [...new Set(unproven.flatMap((x) => x.shown.flatMap((m) => proofRefs(m.proof))))];
    problems.push(
      `${at}: ${unproven.map((x) => `${x.width}px`).join("・")} で見える ${attr} の行の data-proof に ${id} が無い（その要素自身の data-proof は ${cited.length ? cited.join(" ") : "無い。祖先の data-proof は数えない"}）。${fix}`,
    );
  }
  return problems;
}

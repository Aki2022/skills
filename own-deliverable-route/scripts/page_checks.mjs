// page_checks.mjs — ブラウザが集めた材料（節ごとの文・行動・折り返し）を判定する、ブラウザを使わない部品。
//   repeatedFacts     同じ数＋単位が 3 節以上に出ていないか
//   faqDuplication    faq の文が、ほかの節の文とほぼ同じになっていないか
//   deadPromises      送り先を約束する文の隣の行動が、同じページ内の印か空の href になっていないか
// 判定の値（何節まで・どれだけ似たら）はここの定数。変えるときは references/outline-check.md の表も直す。
export const MAX_SECTIONS_PER_FACT = 2;       // 同じ数＋単位を、これを超える数の節に置かない
export const FAQ_MIN_SENTENCE_CHARS = 15;     // これより短い文は重複を見ない
export const FAQ_SIMILAR = 0.7;               // 文の 3 文字組の、この割合以上が別の 1 節に入っていれば「ほぼ同じ」
export const FAQ_DUP_MIN_COUNT = 2;           // faq の中で、ほぼ同じ文がこの数以上
export const FAQ_DUP_MIN_RATIO = 0.34;        // かつ faq の文のこの割合以上

const squash = (s) => (s ?? '').replace(/\s+/g, ' ').trim();

// ------------------------------------------------------------------ 数字の事実（同じ数＋単位）

// 事実らしい数だけ：数のすぐ後ろに単位（円・人・件・日・分・%・か月 など）が付き、かつ 2 桁以上・小数・% のもの。
// 1 桁の「3 つ」「2 段」や、単位の無い数（番号・年の並び）は数えない（どの節にも出る数え方なので）。
const FACT_RE = /(\d[\d,]*(?:\.\d+)?)\s*(%|％|か月|ヶ月|ヵ月|カ月|[円人件日分秒時年月週回倍枚問社校名点個冊本万億割歳]|[A-Za-z]{1,8}(?![A-Za-z]))/g;

export function numericFacts(text) {
  const out = new Set();
  for (const m of squash(text).matchAll(FACT_RE)) {
    const digits = m[1].replace(/,/g, '');
    const unit = m[2] === '％' ? '%' : m[2];
    const factLike = unit === '%' || digits.includes('.') || digits.length >= 2;
    if (!factLike) continue;
    // 「3,000円」と「3000円」は同じ数。前ゼロや小数の末尾の 0 は直さない（別の書き方は別の数として扱う）。
    out.add(`${digits}${unit}`);
  }
  return out;
}

export function repeatedFacts(sections, max = MAX_SECTIONS_PER_FACT) {
  const where = new Map();
  for (const s of sections) {
    for (const f of numericFacts(s.text)) {
      if (!where.has(f)) where.set(f, []);
      where.get(f).push(s.id);
    }
  }
  return [...where.entries()]
    .map(([fact, ids]) => ({ fact, sections: [...new Set(ids)] }))
    .filter((r) => r.sections.length > max)
    .sort((a, b) => b.sections.length - a.sections.length || a.fact.localeCompare(b.fact));
}

// ------------------------------------------------------------------ faq の重複

const sentences = (t) => squash(t).split(/[。！？!?\n]|\.\s/).map((s) => s.replace(/\s+/g, '')).filter((s) => s.length >= FAQ_MIN_SENTENCE_CHARS);
const grams = (s) => { const g = new Set(); for (let i = 0; i + 3 <= s.length; i++) g.add(s.slice(i, i + 3)); return g; };

export function faqDuplication(sections, faqId = 'faq') {
  const faq = sections.find((s) => s.id === faqId);
  if (!faq) return null;
  const others = sections.filter((s) => s.id !== faqId).map((s) => ({ id: s.id, g: grams(sentences(s.text).join('')) }));
  const own = sentences(faq.text);
  const dup = [];
  for (const s of own) {
    const g = grams(s);
    if (g.size === 0) continue;
    for (const o of others) {
      let hit = 0;
      for (const x of g) if (o.g.has(x)) hit++;
      if (hit / g.size >= FAQ_SIMILAR) { dup.push({ text: s.slice(0, 30), section: o.id }); break; }
    }
  }
  return { sentences: own.length, duplicated: dup.length, ratio: own.length ? dup.length / own.length : 0, samples: dup.slice(0, 3) };
}

export const faqIsDuplicative = (r) => r !== null && r.duplicated >= FAQ_DUP_MIN_COUNT && r.ratio >= FAQ_DUP_MIN_RATIO;

// ------------------------------------------------------------------ 送り先の約束と、行動の実際の送り先

// 「押すと〜に進みます」「申し込みフォームが開きます」のように、行動の先で起きることを約束する言い方。
export const PROMISE_RE = new RegExp([
  '(?:申込み?|申し込み|購入|予約|問い合わせ|お問合せ|相談|資料請求|登録)(?:の)?(?:フォーム|画面|ページ)',
  '(?:画面|ページ|フォーム)(?:が|を)開(?:く|き)',
  '(?:画面|ページ|フォーム)(?:に|へ)(?:進|移)',
  '(?:に|へ)進(?:む|み)',
  '(?:フォーム|入力欄)(?:に|へ)',
  'opens? (?:a |the )?(?:form|page|checkout)',
  'goes? to (?:the )?(?:form|page|checkout|purchase)',
].join('|'), 'i');

// 行動が実際にどこへも行かない形か。a の href が空・無い・'#'・同じページの印で、その先に入力欄が無い。
// button は JS の受け口を見られないので判定しない（誤って止めない）。
export function isDeadAnchor(a) {
  if (a.tag !== 'a') return false;
  const href = (a.href ?? '').trim();
  if (/^javascript:/i.test(href)) return true;
  if (href === '' || href === '#') return true;
  if (href.startsWith('#')) return a.targetHasForm !== true;
  return false;
}

export function deadPromises(actions) {
  return actions
    .filter((a) => a.section !== null && isDeadAnchor(a) && PROMISE_RE.test(`${a.label} ${a.context}`))
    .map((a) => ({ section: a.section, label: squash(a.label).slice(0, 30), href: a.href ?? null, promise: (squash(`${a.label} ${a.context}`).match(PROMISE_RE) ?? [''])[0] }));
}

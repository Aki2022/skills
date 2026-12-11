// dispositions_shape.mjs — 理由つきの記録ファイル（*-dispositions.json）の形の不備を、1 件ずつ学ばせず、1 度に全部見せる。
// 各 loader は、自分の項目の検査を problems に集めて、problemsMessage で「直すところ全部＋期待する形（例つき）」の文にする。
// 記録の中身（理由が空なら所見は open のまま、など）の意味は、各 loader が持つ。ここは形だけ。

// 最上位の形（{schema: 1, dispositions: [...]}）の不備。-> { problems, entries }（entries は配列のときだけ）
export function topLevelProblems(doc, { requireSchema = true } = {}) {
  if (Array.isArray(doc)) return { problems: ['配列だけが書かれている。{"schema": 1, "dispositions": [...]} で包む'], entries: null };
  if (!doc || typeof doc !== 'object') return { problems: ['最上位が object ではない。{"schema": 1, "dispositions": [...]} の形'], entries: null };
  const problems = [];
  if (requireSchema && doc.schema !== 1) problems.push(`schema が ${JSON.stringify(doc.schema ?? null)}。1 を書く`);
  if (!Array.isArray(doc.dispositions)) { problems.push('dispositions が配列ではない（無いか、別の型）'); return { problems, entries: null }; }
  return { problems, entries: doc.dispositions };
}

export const nameOf = (d, i, field = 'id') => `${i + 1} 件目${d && typeof d[field] === 'string' && d[field].trim() ? `（${d[field]}）` : ''}`;

export const problemsMessage = (file, problems, shape) => `${file} に直すところが ${problems.length} 件ある:\n  - ${problems.join('\n  - ')}\n${shape}`;

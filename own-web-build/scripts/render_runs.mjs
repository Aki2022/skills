// Which rendered runs are measurements. With a fixed render environment, measure_render.mjs renders every
// (scheme, viewport) pair twice: the second render (repeat 1) exists only to prove the first is reproducible
// (compareRepeats fails the run as non-deterministic-render when the two differ, and ship_contract requires both in
// `runs`). Judging, counting and logging read the first render only, so each pair is judged and reported once.

export const judgedRuns = (runs) => runs.filter((r) => (r.repeat ?? 0) === 0);

export const measuredCounts = (runs) => {
  const judged = judgedRuns(runs);
  return {runs: judged.length, targets: judged.reduce((n, r) => n + (r.design?.targetCount || 0), 0)};
};

export const measuredLine = (report) => {
  const pairs = judgedRuns(report.runs).map((r) => `${r.scheme}/${r.width}`).join(", ");
  if (!report.runs.some((r) => r.repeat === 1)) return `  計測: ${pairs}`;
  const equal = report.environment?.repeat_equal;
  return `  計測: ${pairs}（固定環境: 各組をもう 1 回描いて再現を確認${equal === true ? "＝一致" : equal === false ? "＝不一致" : ""}）`;
};

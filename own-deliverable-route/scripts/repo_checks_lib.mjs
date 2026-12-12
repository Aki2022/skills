// repo_checks_lib.mjs — repo 自身の必須 check を、commit する木のクリーンな checkout で流すための部品（git・宣言の読み・CI の手がかり）。
//   treeState          今 commit する木（index の木＝HEAD に add 済みの変更を足したもの）のハッシュと、add されていない編集・追跡されていないファイル
//   parseDeclaration   宣言（layer-paths の repo_checks）を読む。コマンドは argv の配列だけ（shell の文字列にしない）。none は理由つきだけ
//   readDeclaration    index（＝commit する木）にある宣言を読む。作業ツリーにだけある宣言は宣言ではない（CI から見えない）
//   discoverWorkflows  .github/workflows の job と run の行（宣言の手がかり。権威ではない）
//   requiredContexts   gh で branch protection・ruleset の必須 status check を読む（読めなければ読めないと言う。空の一覧を作らない）
//   contextsFromJson   --contexts のファイル（文字列の配列／{contexts}／{checks:[{context}]}）を名前の配列にする
//   outputInTreeWarning deploy 出力が作業ツリーの中にあり、git に載っていないファイルを含むときの警告
// コマンドは repo の宣言から来る。道具名・CSS のパス・パッケージマネージャーを、ここに書かない。
import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import { existsSync, readFileSync, readdirSync, realpathSync } from "node:fs";
import { join, relative, resolve, sep } from "node:path";
import { layerRel } from "../../own-design-author/scripts/layer_paths.mjs";

export const DECLARATION_REL = layerRel("repo_checks");
export const DEFAULT_TIMEOUT_SECONDS = 1800;

export function git(cwd, args, opts = {}) {
  const r = spawnSync("git", ["-C", cwd, ...args], {
    encoding: "utf8",
    maxBuffer: 64 * 1024 * 1024,
    ...opts,
  });
  return {
    code: r.error ? 127 : (r.status ?? 1),
    out: r.stdout ?? "",
    err: (r.stderr ?? "") + (r.error ? String(r.error.message) : ""),
  };
}
const lines = (s) => s.split("\0").filter(Boolean);
export const sha256Text = (t) => createHash("sha256").update(t).digest("hex");

// -> { tree, head, unstaged, untracked } か { tree: null, why }。tree は `git commit` が記録する木（index）。repo の root だけを受ける。
export function treeState(repoDir) {
  const dir = resolve(repoDir);
  if (!existsSync(dir))
    return { tree: null, why: `repo のフォルダが無い: ${repoDir}` };
  const top = git(dir, ["rev-parse", "--show-toplevel"]);
  if (top.code !== 0)
    return {
      tree: null,
      why: "git の作業ツリーではない（commit する木が無い）",
    };
  if (realpathSync(top.out.trim()) !== realpathSync(dir))
    return {
      tree: null,
      why: `--repo が repo の root ではない（root は ${relative(dir, top.out.trim()) || "."} の先）`,
    };
  const head = git(dir, ["rev-parse", "--verify", "-q", "HEAD"]);
  if (head.code !== 0)
    return {
      tree: null,
      why: "commit がまだ無い（HEAD が無い）。最初の commit を作ってから流す",
    };
  const tree = git(dir, ["write-tree"]);
  if (tree.code !== 0)
    return {
      tree: null,
      why: `index から木を作れない（未解決の merge など）: ${tree.err.trim().split("\n")[0]}`,
    };
  const unstaged = lines(
    git(dir, ["diff", "--name-only", "--no-renames", "-z"]).out,
  );
  const untracked = lines(
    git(dir, ["ls-files", "--others", "--exclude-standard", "-z"]).out,
  );
  return { tree: tree.out.trim(), head: head.out.trim(), unstaged, untracked };
}

// ---------------------------------------------------------------- 宣言

export const DECLARATION_EXAMPLE = {
  schema: 1,
  checks: [
    {
      id: "generated-files-fresh",
      ci: "build / generated-files-fresh",
      setup: [
        ["sh", "-c", "<CI が最初に走らせる準備のコマンド（依存の取得など）>"],
      ],
      run: ["sh", "-c", "<CI が必須にしている check のコマンド>"],
      timeout_seconds: 1800,
    },
  ],
  uncovered: [
    {
      context: "<ローカルでは走らせられない必須 status check の名前>",
      reason: "<走らせられない理由>",
    },
  ],
};
export const DECLARATION_SHAPE = JSON.stringify(DECLARATION_EXAMPLE, null, 2);

const ID_RE = /^[a-z][a-z0-9-]*$/;
const TOP_KEYS = ["schema", "checks", "none", "uncovered"];
const CHECK_KEYS = ["id", "ci", "setup", "run", "timeout_seconds"];
const isArgv = (a) =>
  Array.isArray(a) &&
  a.length > 0 &&
  a.every((x) => typeof x === "string" && x !== "");
const nonBlank = (v) => typeof v === "string" && v.trim() !== "";

// -> { problems, mode: 'checks'|'none'|null, none_reason, checks, uncovered }
export function parseDeclaration(text) {
  const bad = (problems) => ({
    problems,
    mode: null,
    none_reason: null,
    checks: [],
    uncovered: [],
  });
  let doc;
  try {
    doc = JSON.parse(text);
  } catch (e) {
    return bad([`JSON として読めない: ${String(e.message).split("\n")[0]}`]);
  }
  if (!doc || typeof doc !== "object" || Array.isArray(doc))
    return bad(["宣言は JSON の object で書く"]);
  const problems = [];
  if (doc.schema !== 1) problems.push("schema: 1 が要る");
  for (const k of Object.keys(doc))
    if (!TOP_KEYS.includes(k)) problems.push(`知らないキー: ${k}`);
  const hasChecks = doc.checks !== undefined,
    hasNone = doc.none !== undefined;
  if (hasChecks && hasNone)
    problems.push(
      "checks と none は同時に書かない（必須 check があるか、無いと理由つきで宣言するか、どちらか）",
    );
  if (!hasChecks && !hasNone)
    problems.push(
      "checks か none が要る（必須 check を並べるか、持たないなら none に理由を書く。何も書かない宣言は通さない）",
    );
  let mode = null,
    noneReason = null;
  const checks = [];
  if (hasNone) {
    if (!nonBlank(doc.none))
      problems.push("none には理由（空でない文字列）が要る");
    else {
      mode = "none";
      noneReason = doc.none.trim();
    }
  }
  if (hasChecks) {
    mode = "checks";
    if (!Array.isArray(doc.checks) || !doc.checks.length)
      problems.push("checks は 1 件以上の配列");
    else {
      const seen = new Set();
      doc.checks.forEach((c, i) => {
        const at = `checks[${i}]`;
        if (!c || typeof c !== "object" || Array.isArray(c)) {
          problems.push(`${at} が object ではない`);
          return;
        }
        for (const k of Object.keys(c))
          if (!CHECK_KEYS.includes(k))
            problems.push(`${at} の知らないキー: ${k}`);
        if (typeof c.id !== "string" || !ID_RE.test(c.id))
          problems.push(`${at}.id は小文字・数字・- の名前`);
        else if (seen.has(c.id))
          problems.push(`${at}.id「${c.id}」が重なっている`);
        else seen.add(c.id);
        if (!isArgv(c.run))
          problems.push(
            `${at}.run は空でない文字列の配列（argv。shell の文字列ではない。shell が要るなら ["sh", "-c", "…"]）`,
          );
        if (
          c.setup !== undefined &&
          !(Array.isArray(c.setup) && c.setup.every(isArgv))
        )
          problems.push(`${at}.setup は argv の配列の配列`);
        if (
          c.timeout_seconds !== undefined &&
          !(Number.isInteger(c.timeout_seconds) && c.timeout_seconds > 0)
        )
          problems.push(
            `${at}.timeout_seconds は正の整数（秒。既定 ${DEFAULT_TIMEOUT_SECONDS}）`,
          );
        if (
          c.ci !== undefined &&
          !(
            nonBlank(c.ci) ||
            (Array.isArray(c.ci) && c.ci.length && c.ci.every(nonBlank))
          )
        )
          problems.push(
            `${at}.ci は、この check が写す CI の check 名（文字列か文字列の配列）`,
          );
        checks.push({
          id: c.id,
          run: c.run,
          setup: c.setup ?? [],
          timeout_seconds: c.timeout_seconds ?? DEFAULT_TIMEOUT_SECONDS,
          ci:
            c.ci === undefined
              ? []
              : [c.ci].flat().map((x) => String(x).trim()),
        });
      });
    }
  }
  const uncovered = [];
  if (doc.uncovered !== undefined) {
    if (!Array.isArray(doc.uncovered))
      problems.push("uncovered は {context, reason} の配列");
    else
      doc.uncovered.forEach((u, i) => {
        if (!u || typeof u !== "object" || !nonBlank(u.context))
          problems.push(
            `uncovered[${i}].context が要る（必須 status check の名前）`,
          );
        else if (!nonBlank(u.reason))
          problems.push(
            `uncovered[${i}].reason が要る（走らせられない理由。理由の無い除外は通さない）`,
          );
        else
          uncovered.push({
            context: u.context.trim(),
            reason: u.reason.trim(),
          });
      });
  }
  return {
    problems,
    mode: problems.length ? null : mode,
    none_reason: noneReason,
    checks: problems.length ? [] : checks,
    uncovered: problems.length ? [] : uncovered,
  };
}

// 宣言を index（commit する木）から読む。-> { state: 'ok', text, sha256 } | { state: 'absent' | 'worktree-only' }
export function readDeclaration(repoDir) {
  const shown = git(repoDir, ["show", `:${DECLARATION_REL}`]);
  if (shown.code === 0)
    return { state: "ok", text: shown.out, sha256: sha256Text(shown.out) };
  return {
    state: existsSync(join(repoDir, DECLARATION_REL))
      ? "worktree-only"
      : "absent",
  };
}

// ---------------------------------------------------------------- CI の手がかり

// .github/workflows の job と、その run の行。行ごとの走り書き（YAML の全部は読まない）。宣言の手がかりで、権威ではない。
export function discoverWorkflows(repoDir) {
  const dir = join(repoDir, ".github", "workflows");
  if (!existsSync(dir)) return [];
  const out = [];
  for (const file of readdirSync(dir)
    .filter((f) => /\.ya?ml$/i.test(f))
    .sort()) {
    const jobs = [];
    let inJobs = false,
      job = null;
    const rows = readFileSync(join(dir, file), "utf8").split("\n");
    for (let i = 0; i < rows.length; i++) {
      const raw = rows[i];
      if (/^jobs:\s*(#.*)?$/.test(raw)) {
        inJobs = true;
        continue;
      }
      if (/^\S/.test(raw) && inJobs) {
        inJobs = false;
        job = null;
      }
      if (!inJobs) continue;
      let m = raw.match(/^ {2}([A-Za-z0-9_-]+):\s*(#.*)?$/);
      if (m) {
        job = { id: m[1], name: null, runs: [] };
        jobs.push(job);
        continue;
      }
      if (!job) continue;
      m = raw.match(/^ {4}name:\s*(.+?)\s*$/);
      if (m) {
        job.name = m[1].replace(/^["']|["']$/g, "");
        continue;
      }
      m = raw.match(/^(\s*)(?:-\s+)?run:\s*(.*?)\s*$/);
      if (!m) continue;
      const keyCol = raw.indexOf("run:");
      if (/^[|>][+-]?\d*$/.test(m[2])) {
        for (let j = i + 1; j < rows.length; j++) {
          const l = rows[j];
          if (l.trim() === "") continue;
          if (l.length - l.trimStart().length <= keyCol) break;
          job.runs.push(l.trim());
          i = j;
        }
      } else if (m[2]) job.runs.push(m[2].replace(/^["']|["']$/g, ""));
    }
    out.push({ file: `.github/workflows/${file}`, jobs });
  }
  return out;
}

function gh(repoDir, args) {
  const r = spawnSync("gh", args, {
    cwd: repoDir,
    encoding: "utf8",
    timeout: 60_000,
  });
  if (r.error)
    return {
      ok: false,
      why:
        r.error.code === "ENOENT"
          ? "gh が無い"
          : String(r.error.message).split("\n")[0],
    };
  if (r.status !== 0)
    return {
      ok: false,
      why: (r.stderr || r.stdout || `終了コード ${r.status}`)
        .trim()
        .split("\n")[0],
    };
  return { ok: true, out: r.stdout.trim() };
}

// 名前の配列にする。-> string[]（重複なし）。形が違えば null。
export function contextsFromJson(data) {
  if (Array.isArray(data) && data.every((x) => typeof x === "string"))
    return [...new Set(data.map((x) => x.trim()).filter(Boolean))];
  if (data && typeof data === "object" && !Array.isArray(data)) {
    const names = [];
    if (Array.isArray(data.contexts)) names.push(...data.contexts);
    if (Array.isArray(data.checks))
      names.push(...data.checks.map((c) => c?.context));
    if (Array.isArray(data.required_status_checks))
      names.push(...data.required_status_checks.map((c) => c?.context));
    if (
      Array.isArray(data.contexts) ||
      Array.isArray(data.checks) ||
      Array.isArray(data.required_status_checks)
    )
      return [
        ...new Set(
          names
            .filter((x) => typeof x === "string")
            .map((x) => x.trim())
            .filter(Boolean),
        ),
      ];
  }
  return null;
}

// branch protection（classic）か ruleset の必須 status check。-> { state: 'read'|'unreadable', contexts, why? }
export function requiredContexts(repoDir) {
  const view = gh(repoDir, [
    "repo",
    "view",
    "--json",
    "nameWithOwner,defaultBranchRef",
    "--jq",
    '.nameWithOwner + " " + .defaultBranchRef.name',
  ]);
  if (!view.ok)
    return {
      state: "unreadable",
      contexts: [],
      why: `repo の名前とデフォルトブランチを読めない（${view.why}）`,
    };
  const [slug, branch] = view.out.split(/\s+/);
  if (!slug || !branch)
    return {
      state: "unreadable",
      contexts: [],
      why: `gh の答えを読めない（${view.out.slice(0, 60)}）`,
    };
  const classic = gh(repoDir, [
    "api",
    `repos/${slug}/branches/${branch}/protection/required_status_checks`,
  ]);
  const found = [];
  let any = false;
  const tried = [];
  if (classic.ok) {
    try {
      const c = contextsFromJson(JSON.parse(classic.out));
      if (c) {
        found.push(...c);
        any = true;
      }
    } catch {
      /* 読めなければ ruleset へ */
    }
  } else tried.push(`branch protection: ${classic.why}`);
  const rules = gh(repoDir, ["api", `repos/${slug}/rules/branches/${branch}`]);
  if (rules.ok) {
    try {
      const arr = JSON.parse(rules.out);
      if (Array.isArray(arr)) {
        any = true;
        for (const r of arr)
          if (r?.type === "required_status_checks")
            found.push(
              ...(r.parameters?.required_status_checks ?? []).map(
                (c) => c?.context,
              ),
            );
      }
    } catch {
      /* 読めなかった */
    }
  } else tried.push(`ruleset: ${rules.why}`);
  if (!any)
    return {
      state: "unreadable",
      contexts: [],
      why: `必須 status check を読めない（${tried.join(" ／ ") || "答えの形が違う"}）。権限（管理者）か gh の認証を確かめる`,
    };
  return {
    state: "read",
    contexts: [...new Set(found.filter((x) => typeof x === "string" && x))],
    slug,
    branch,
  };
}

// ---------------------------------------------------------------- 配信出力が作業ツリーの中にあるとき

// 出力フォルダが git の作業ツリーの中（root そのものではない）にあり、git に載っていない（追跡されていない・無視されている）ファイルを含むとき、警告の文。無ければ null。
// 追跡済みだけなら CI の checkout にも同じ物があるので、ローカルと CI は合う（警告しない）。
export function outputInTreeWarning(outDir) {
  const dir = resolve(outDir);
  const top = git(dir, ["rev-parse", "--show-toplevel"]);
  if (top.code !== 0) return null;
  let root, here;
  try {
    root = realpathSync(top.out.trim());
    here = realpathSync(dir);
  } catch {
    return null;
  }
  if (here === root || !here.startsWith(root + sep)) return null;
  const loose = lines(git(dir, ["ls-files", "--others", "-z", "--", "."]).out);
  if (!loose.length) return null;
  const rel = relative(root, here).split(sep).join("/");
  return (
    `output-in-tree: 配信ビルドの出力 ${rel}/ が repo の作業ツリーの中にあり、git に載っていないファイル（追跡されていない・無視されている）を ${loose.length} 件含む。` +
    ".gitignore は「走査されない」ではない：ツリーを走査するローカルの道具（生成器の content glob・リンタなど）はこの出力を拾い、クリーンな checkout（CI）には無いので、" +
    "手元でビルドし直した結果が CI と違って見えることがある。出力はツリーの外にビルドするか、repo の必須 check は repo_checks.mjs（クリーンな checkout）で流す（手元のツリーで流した結果を根拠にしない）"
  );
}

#!/usr/bin/env node
// repo_checks.mjs — repo 自身の必須 check（CI が必須にしているもの）を、commit する木のクリーンな checkout で流し、受け取り証を残す。
//
//   node repo_checks.mjs run --repo <repo の root> --receipts <receipts.json> [--logs <dir>] [--contexts <json>] [--keep]
//   node repo_checks.mjs discover --repo <repo の root> [--gh]
//   node repo_checks.mjs --help
//
// 経緯と決め方は references/outline-check.md の「repo 自身の必須 check」。ここでは仕様だけ。
import {
  mkdirSync,
  mkdtempSync,
  openSync,
  closeSync,
  appendFileSync,
  readFileSync,
  rmSync,
  existsSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { constants as osConstants } from "node:os";
import { dirname, join, relative, resolve, isAbsolute } from "node:path";
import { spawn } from "node:child_process";
import {
  writeReceipt,
  REPO_CHECKS,
  REPO_CHECKS_TOOL,
} from "./required_runs.mjs";
import {
  DECLARATION_REL,
  DECLARATION_SHAPE,
  DEFAULT_TIMEOUT_SECONDS,
  git,
  treeState,
  parseDeclaration,
  readDeclaration,
  discoverWorkflows,
  requiredContexts,
  contextsFromJson,
} from "./repo_checks_lib.mjs";

const say = (s = "") => process.stderr.write(s + "\n");

// 進捗（標準エラーだけ。標準出力・受け取り証・check の log には入れない）。長い check が黙っていると固まって見え、止められる。
const DEFAULT_HEARTBEAT_SECONDS = 60;
const fmtElapsed = (ms) => {
  const s = Math.floor(ms / 1000);
  return s >= 60 ? `${Math.floor(s / 60)}分${s % 60}秒` : `${s}秒`;
};
const fmtSeconds = (ms) => `${(ms / 1000).toFixed(1)} 秒`;

const HELP = `repo_checks.mjs — repo 自身の必須 check を、commit する木のクリーンな checkout で流し、受け取り証（--receipts の repo-checks）を残す。

使い方:
  node repo_checks.mjs run --repo <repo の root> --receipts <receipts.json> [--logs <dir>] [--contexts <json>] [--heartbeat <秒>] [--keep]
  node repo_checks.mjs discover --repo <repo の root> [--gh]
  node repo_checks.mjs --help | -h

run: 今 \`git commit\` が記録する木（HEAD に add 済みの変更を足したもの）を、一時フォルダの checkout に取り出し、宣言したコマンドをそこで流す。
  追跡されていない・無視されているファイル（手元のビルド出力など）は checkout に無い。CI の checkout と同じ形で測るため。
  受け取り証は木のハッシュに結ばれ、各 check の終了コードと log のパスを持つ。木が変わる（ページ・outline・生成物を直す）と古くなり、出荷は止まる。
  宣言を読むのも、その木の中のもの：作業ツリーにだけある宣言は宣言ではない（git add する）。
  コマンドは CI=true で流す。依存の取得などのネットワークは、宣言が setup に書いたものだけが行う（ここでは何も入れない）。
  進捗は標準エラーに出す：check ごとに「開始」の行（log のパスつき）と「終了」の行（終了コードと経過秒）、走っている間は --heartbeat 秒ごとに「実行中」の行。
  check 自身の出力は log に書くだけで、端末には流さない（log を tail -f で見られる）。標準出力と受け取り証には進捗を入れない。

宣言（repo の ${DECLARATION_REL}。repo が自分の CI の必須 check を写して書く。コマンドは推測しない）:
${DECLARATION_SHAPE}

  checks     必須 check の一覧（1 件以上）。run と setup は argv の配列（shell の文字列ではない。shell が要るなら ["sh", "-c", "…"]）。
             setup は run の前に同じ checkout で順に流す準備。timeout_seconds は 1 件あたりの上限（既定 ${DEFAULT_TIMEOUT_SECONDS}）。ci は、この check が写す CI の check 名。
  none       必須 check を持たない repo だけ。理由（空でない文字列）を書く。checks と同時には書けない。
  uncovered  --contexts の必須 status check のうち、ローカルでは走らせられないもの（理由つき）。

何も宣言されていなければ、止まって「宣言する」と言う（黙って通さない）。

--contexts <json>  branch protection・ruleset の必須 status check の名前（文字列の配列／{"contexts": […]}／{"checks": [{"context": …}]}。discover --gh が読む）。
                   全部が、どれかの check の ci か uncovered に入っていなければ赤（宣言が必須 check から外れても気づく）。渡さなければ「突き合わせ未実施」と受け取り証に残る。
--logs <dir>       log の置き場。既定は <receipts のフォルダ>/repo-checks-logs/<木の先頭 12 桁>
--heartbeat <秒>   長い check が走っている間、この秒数ごとに標準エラーへ「実行中」の行を出す（小数可。既定 ${DEFAULT_HEARTBEAT_SECONDS}。0 で出さない）
--keep             一時の checkout を消さない（失敗の調べ用）

discover: 宣言を書く手がかりを JSON で標準出力へ出す（.github/workflows の job と run の行。--gh を付けると、gh で必須 status check も読む）。
  手がかりで、宣言ではない。何も書き換えない。gh が読めなければ unreadable と理由を出し、空の一覧を作らない。

終了コード（run）:
  0  宣言した check がすべて緑（か、理由つきの none）で、受け取り証を書いた
  1  赤の check がある・必須 status check に対応する宣言が無い
  2  走れなかった（宣言が無い・壊れている・git の作業ツリーでない・commit が無い・checkout を作れない）。合格ではない
受け取り証は 2 のときも書く（前の緑を、走れなかった今の結果で置き換える）。
`;

function parseArgs(argv, flags, bools = []) {
  const opt = {},
    pos = [];
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (flags.includes(a)) {
      if (i + 1 >= argv.length) throw new Error(`${a} に値が要る`);
      opt[a.slice(2)] = argv[++i];
    } else if (bools.includes(a)) opt[a.slice(2)] = true;
    else if (a.startsWith("--"))
      throw new Error(`知らないオプション ${a}（--help で使い方）`);
    else pos.push(a);
  }
  return { opt, pos };
}

function discoverMessage(repo) {
  const wf = discoverWorkflows(repo);
  const rows = wf.flatMap((w) =>
    w.jobs.map(
      (j) =>
        `  ${w.file}: job ${j.id}${j.name ? `（${j.name}）` : ""}${j.runs.length ? ` — ${j.runs.slice(0, 4).join(" ／ ")}` : ""}`,
    ),
  );
  return rows.length
    ? `見つけた CI の手がかり（宣言ではない。走り書きで読んだ .github/workflows）:\n${rows.join("\n")}`
    : ".github/workflows に job は見つからなかった（CI が別の仕組みなら、その必須 check のコマンドを宣言する）";
}

const declareMessage = (repo) =>
  `repo の必須 check が宣言されていない：${DECLARATION_REL} が無い（commit する木の中に）。\n` +
  `この repo の CI が必須にしている check を、次の形で ${DECLARATION_REL} に宣言し、git add する。コマンドは CI が走らせるもの（ここでは推測しない）。必須 check を持たない repo は、none に理由を書いて宣言する。\n${DECLARATION_SHAPE}\n` +
  `${discoverMessage(repo)}\n必須 status check は node ${REPO_CHECKS_TOOL} discover --repo <repo> --gh で読める。宣言が無いままでは、出荷は止まる。`;

const relLog = (receiptsDir, p) => {
  const r = relative(receiptsDir, p);
  return r && !r.startsWith("..") && !isAbsolute(r) ? r : p;
};
const codeOfSignal = (sig) => 128 + (osConstants.signals[sig] ?? 0);

async function run(argv) {
  const { opt } = parseArgs(
    argv,
    ["--repo", "--receipts", "--logs", "--contexts", "--heartbeat"],
    ["--keep"],
  );
  if (!opt.repo || !opt.receipts) {
    say(
      "使い方: node repo_checks.mjs run --repo <repo の root> --receipts <receipts.json> [--logs <dir>] [--contexts <json>] [--heartbeat <秒>] [--keep]",
    );
    return 2;
  }
  const heartbeatSeconds =
    opt.heartbeat === undefined
      ? DEFAULT_HEARTBEAT_SECONDS
      : /^\d+(\.\d+)?$/.test(String(opt.heartbeat).trim())
        ? Number(opt.heartbeat)
        : NaN;
  if (!Number.isFinite(heartbeatSeconds) || heartbeatSeconds < 0) {
    say(
      `--heartbeat は 0 以上の秒数（小数可。0 で出さない）: ${JSON.stringify(opt.heartbeat)}`,
    );
    return 2;
  }
  const repo = resolve(opt.repo),
    receipts = resolve(opt.receipts),
    receiptsDir = dirname(receipts);
  const base = {
    command: `node ${REPO_CHECKS_TOOL} run`,
    at: new Date().toISOString(),
  };
  const stop = (message, extra = {}) => {
    say(message);
    writeReceipt(receipts, REPO_CHECKS, {
      exit_code: 2,
      ...base,
      error: message.split("\n")[0],
      ...extra,
    });
    return 2;
  };
  const st = treeState(repo);
  if (!st.tree) return stop(`repo の必須 check を流せない: ${st.why}`);
  const known = {
    tree: st.tree,
    head: st.head,
    worktree: { unstaged: st.unstaged, untracked: st.untracked },
  };
  const d = readDeclaration(repo);
  if (d.state === "absent") return stop(declareMessage(repo), known);
  if (d.state === "worktree-only")
    return stop(
      `${DECLARATION_REL} は作業ツリーにあるが、commit する木（index）に無い。CI から見えない宣言は宣言ではない：git add ${DECLARATION_REL} してから流す`,
      known,
    );
  const decl = parseDeclaration(d.text);
  if (decl.problems.length)
    return stop(
      `${DECLARATION_REL} の形が悪い:\n  - ${decl.problems.join("\n  - ")}\n期待する形:\n${DECLARATION_SHAPE}`,
      { ...known, declaration_sha256: d.sha256 },
    );
  let required = null;
  if (opt.contexts) {
    try {
      required = contextsFromJson(
        JSON.parse(readFileSync(opt.contexts, "utf8")),
      );
    } catch (e) {
      return stop(
        `--contexts を読めない: ${String(e.message).split("\n")[0]}`,
        { ...known, declaration_sha256: d.sha256 },
      );
    }
    if (!required)
      return stop(
        '--contexts の形が違う（文字列の配列／{"contexts": […]}／{"checks": [{"context": …}]}）',
        { ...known, declaration_sha256: d.sha256 },
      );
  }

  // クリーンな checkout：HEAD の worktree に、commit する木（index）を重ねる。追跡されていないファイルは持ち込まれない。
  const tmp = mkdtempSync(join(tmpdir(), "repo-checks-"));
  const co = join(tmp, "checkout");
  const logsDir = opt.logs
    ? resolve(opt.logs)
    : join(receiptsDir, "repo-checks-logs", st.tree.slice(0, 12));
  const checks = [];
  let made = false;
  try {
    const add = git(repo, ["worktree", "add", "--detach", co, "HEAD"]);
    if (add.code !== 0)
      return stop(
        `クリーンな checkout を作れない（git worktree add）: ${add.err.trim().split("\n")[0]}`,
        { ...known, declaration_sha256: d.sha256 },
      );
    made = true;
    const overlay = git(co, ["read-tree", "--reset", "-u", st.tree]);
    if (overlay.code !== 0)
      return stop(
        `checkout に木を重ねられない: ${overlay.err.trim().split("\n")[0]}`,
        { ...known, declaration_sha256: d.sha256 },
      );
    const sameTree = git(co, ["write-tree"]).out.trim() === st.tree;
    const loose = git(co, ["ls-files", "--others", "-z"])
      .out.split("\0")
      .filter(Boolean);
    if (!sameTree || loose.length)
      return stop(
        `checkout が木と同じでない（木の一致 ${sameTree}、追跡外のファイル ${loose.length} 件）。測らない`,
        { ...known, declaration_sha256: d.sha256 },
      );
    mkdirSync(logsDir, { recursive: true });
    const env = { ...process.env, CI: "true" };
    for (const c of decl.checks) {
      const logPath = join(logsDir, `${c.id}.log`);
      const fd = openSync(logPath, "w");
      const out = {
        id: c.id,
        ci: c.ci,
        stage: "run",
        exit_code: 0,
        timed_out: false,
        log: relLog(receiptsDir, logPath),
      };
      const startedAt = Date.now();
      say(`repo_checks: 開始 ${c.id}（log: ${logPath}）`);
      const beat =
        heartbeatSeconds > 0
          ? setInterval(
              () =>
                say(
                  `repo_checks: 実行中 ${c.id}（${out.stage}・${fmtElapsed(Date.now() - startedAt)}経過）`,
                ),
              heartbeatSeconds * 1000,
            )
          : null;
      const runArgv = (argv) =>
        new Promise((done) => {
          let timedOut = false,
            settled = false,
            timer = null;
          const finish = (r) => {
            if (settled) return;
            settled = true;
            clearTimeout(timer);
            done(r);
          };
          const cannotStart = (e) => {
            appendFileSync(
              logPath,
              `\n[repo_checks] 起動できない: ${String(e.message).split("\n")[0]}\n`,
            );
            finish({ code: 127, timedOut: false });
          };
          let child;
          try {
            child = spawn(argv[0], argv.slice(1), {
              cwd: co,
              env,
              stdio: ["ignore", fd, fd],
            });
          } catch (e) {
            return cannotStart(e);
          }
          // 上限を超えたら SIGKILL（spawnSync の timeout と同じ。止めた check は 124）
          timer = setTimeout(() => {
            timedOut = true;
            child.kill("SIGKILL");
          }, c.timeout_seconds * 1000);
          child.on("error", cannotStart);
          child.on("close", (status, signal) => {
            if (timedOut) {
              appendFileSync(
                logPath,
                `\n[repo_checks] ${c.timeout_seconds} 秒の上限で止めた\n`,
              );
              return finish({ code: 124, timedOut: true });
            }
            finish({ code: status ?? codeOfSignal(signal), timedOut: false });
          });
        });
      try {
        for (const s of c.setup) {
          const r = await runArgv(s);
          if (r.code !== 0) {
            out.stage = "setup";
            out.exit_code = r.code;
            out.timed_out = r.timedOut;
            break;
          }
        }
        if (out.stage === "run") {
          const r = await runArgv(c.run);
          out.exit_code = r.code;
          out.timed_out = r.timedOut;
        }
      } finally {
        if (beat) clearInterval(beat);
        closeSync(fd);
      }
      say(
        `repo_checks: 終了 ${c.id} ${out.stage === "setup" ? "setup が" : ""}終了コード ${out.exit_code}${out.timed_out ? "・時間切れ" : ""}（${fmtSeconds(Date.now() - startedAt)}）`,
      );
      checks.push(out);
    }
  } finally {
    if (made && !opt.keep) git(repo, ["worktree", "remove", "--force", co]);
    if (!opt.keep) rmSync(tmp, { recursive: true, force: true });
    git(repo, ["worktree", "prune"]);
  }
  if (opt.keep)
    say(
      `一時の checkout を残した: ${co}（調べたら git worktree remove --force で消す）`,
    );

  // 必須 status check との突き合わせ（--contexts があるとき）
  const named = new Set([
    ...decl.checks.flatMap((c) => c.ci),
    ...decl.uncovered.map((u) => u.context),
  ]);
  let contexts = { state: "not-checked" };
  if (required) {
    const missing = required.filter((n) => !named.has(n));
    contexts = missing.length
      ? { state: "uncovered", contexts: required, missing, excused: [] }
      : {
          state: "covered",
          contexts: required,
          excused: decl.uncovered
            .map((u) => u.context)
            .filter((n) => required.includes(n)),
        };
  }
  const redChecks = checks.filter((c) => c.exit_code !== 0);
  const exit = redChecks.length || contexts.state === "uncovered" ? 1 : 0;
  writeReceipt(receipts, REPO_CHECKS, {
    exit_code: exit,
    ...base,
    ...known,
    declaration_sha256: d.sha256,
    mode: decl.mode,
    ...(decl.mode === "none" ? { none_reason: decl.none_reason } : {}),
    checks,
    contexts,
    log_dir: relLog(receiptsDir, logsDir),
  });
  say(
    `repo_checks: 木 ${st.tree.slice(0, 12)}（HEAD ${st.head.slice(0, 12)}）のクリーンな checkout で流した。add されていない編集 ${st.unstaged.length} 件・追跡されていないファイル ${st.untracked.length} 件は含まない`,
  );
  if (decl.mode === "none") say(`宣言: 必須 check なし（${decl.none_reason}）`);
  for (const c of checks)
    say(
      `${c.exit_code === 0 ? "OK" : "NG"} ${c.id}${c.exit_code === 0 ? "" : `（${c.stage === "setup" ? "setup が" : ""}終了コード ${c.exit_code}${c.timed_out ? "・時間切れ" : ""}）`} log: ${c.log}`,
    );
  if (contexts.state === "uncovered")
    say(
      `NG 必須 status check に対応する宣言が無い: ${contexts.missing.join("、")}（check の ci に書くか、走らせられない理由を uncovered に書く）`,
    );
  else if (contexts.state === "not-checked")
    say(
      "必須 status check との突き合わせは未実施（--contexts を渡すと、宣言のずれを見る）",
    );
  say(
    exit === 0
      ? "結果: 合格（この木の受け取り証を書いた）"
      : "結果: 不合格（赤の check を直して、同じ木か、直した木で流し直す）",
  );
  return exit;
}

function discover(argv) {
  const { opt } = parseArgs(argv, ["--repo"], ["--gh"]);
  if (!opt.repo) {
    say("使い方: node repo_checks.mjs discover --repo <repo の root> [--gh]");
    return 2;
  }
  const repo = resolve(opt.repo);
  if (!existsSync(repo)) {
    say(`repo が無い: ${opt.repo}`);
    return 2;
  }
  const declared = readDeclaration(repo);
  const result = {
    declaration: { path: DECLARATION_REL, state: declared.state },
    workflows: discoverWorkflows(repo),
    required_contexts: opt.gh
      ? requiredContexts(repo)
      : {
          state: "skipped",
          contexts: [],
          why: "--gh を付けていない（gh で branch protection・ruleset を読む）",
        },
    note: "手がかりで、宣言ではない。コマンドは repo の CI が走らせるものを人が確かめて宣言する",
  };
  process.stdout.write(JSON.stringify(result, null, 2) + "\n");
  return 0;
}

const [sub, ...rest] = process.argv.slice(2);
try {
  if (
    !sub ||
    sub === "--help" ||
    sub === "-h" ||
    rest.includes("--help") ||
    rest.includes("-h")
  ) {
    process.stdout.write(HELP);
    process.exitCode = sub ? 0 : 2;
  } else if (sub === "run") process.exitCode = await run(rest);
  else if (sub === "discover") process.exitCode = discover(rest);
  else {
    say(`知らないサブコマンド ${sub}（run か discover。--help で使い方）`);
    process.exitCode = 2;
  }
} catch (e) {
  say(`入力エラー: ${e.message}`);
  process.exitCode = 2;
}

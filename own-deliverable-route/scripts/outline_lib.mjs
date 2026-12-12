// outline_lib.mjs — outline_check.mjs の部品。ブラウザを使わない所だけをここに置く。
//   parseYaml / loadOutline   outline（assets/outline.template.yaml が使う YAML の小さな部分集合）を読む
//   loadTypeSections          references/types/ の型の表から、節の id と順を読む
//   expectedSections          outline の omit / move / add を当てて、ページにあるべき節の並びを出す
//   scanColours               色の書き方の検査（色は名前で参照する）
//   diffLedgers               変種の比較
// 読めないもの・決められないものは、黙って推測せず InputError を投げる（CLI では exit 2）。
import { readFileSync, existsSync, readdirSync } from 'node:fs';
import { dirname, join, resolve, basename } from 'node:path';
import { fileURLToPath } from 'node:url';
import { factCheck } from './gate_lib.mjs';

export class InputError extends Error {}
const fail = (msg) => { throw new InputError(msg); };

export const DEFAULT_TYPES_DIR = resolve(dirname(fileURLToPath(import.meta.url)), '..', 'references', 'types');
const DEFAULT_MIN_ACTIONS = 3;

// ------------------------------------------------------------------ YAML の部分集合
// 読めるもの：`key: value`、2 スペース以上の字下げの入れ子、`- 項目`（値か `key: value` 1 つ）、
// `[a, b]` と `{k: v}`（1 行で閉じる）、"…" と '…'、行末の ` # コメント`。値は文字列・null・true/false だけ（数も文字列）。
// 読めないもの（anchor・alias・tag・複数行の文字列・タブの字下げ・複数行の項目・重複キー・プレーンな値の中の ": "）は InputError。

function stripComment(line) {
  let quote = null, prev = '';
  for (let i = 0; i < line.length; i++) {
    const c = line[i];
    if (quote) {
      if (quote === '"' && c === '\\') { i++; continue; }
      if (c === quote) {
        if (quote === "'" && line[i + 1] === "'") { i++; continue; }
        quote = null;
      }
    } else if ((c === '"' || c === "'") && (prev === '' || /[:\[{,-]/.test(prev))) {
      quote = c;
    } else if (c === '#' && (i === 0 || /\s/.test(line[i - 1]))) {
      return line.slice(0, i);
    }
    if (!/\s/.test(c)) prev = c;
  }
  return line;
}

function typed(raw) {
  if (raw === '' || raw === '~' || raw === 'null') return null;
  if (raw === 'true') return true;
  if (raw === 'false') return false;
  return raw;
}

function quoted(s, at, lineNo) {
  const q = s[at];
  let out = '', i = at + 1;
  for (; i < s.length; i++) {
    const c = s[i];
    if (q === '"' && c === '\\') {
      const n = s[++i];
      const map = { n: '\n', t: '\t', '"': '"', '\\': '\\', '/': '/' };
      if (!(n in map)) fail(`行 ${lineNo}: 解釈できないエスケープ \\${n}`);
      out += map[n];
    } else if (c === q) {
      if (q === "'" && s[i + 1] === "'") { out += "'"; i++; continue; }
      return [out, i + 1];
    } else out += c;
  }
  return fail(`行 ${lineNo}: 引用符が閉じていない`);
}

function parseFlow(s, lineNo) {
  let i = 0;
  const ws = () => { while (i < s.length && /\s/.test(s[i])) i++; };
  function value(inMap) {
    ws();
    if (s[i] === '[') return list();
    if (s[i] === '{') return map();
    if (s[i] === '"' || s[i] === "'") { const [v, n] = quoted(s, i, lineNo); i = n; return v; }
    const start = i;
    while (i < s.length && !(',]}'.includes(s[i]) || (inMap && s[i] === ':' && /[\s]|$/.test(s[i + 1] ?? ' ')))) i++;
    const raw = s.slice(start, i).trim();
    if (/[:]\s/.test(raw)) fail(`行 ${lineNo}: 値に ": " が入っている。引用符で囲む`);
    if (/^[&*!|>@`%]/.test(raw)) fail(`行 ${lineNo}: 使えない書き方 '${raw[0]}'`);
    return typed(raw);
  }
  function list() {
    const out = []; i++;
    for (;;) {
      ws();
      if (s[i] === ']') { i++; return out; }
      if (i >= s.length) fail(`行 ${lineNo}: [ が閉じていない`);
      out.push(value(false)); ws();
      if (s[i] === ',') i++;
      else if (s[i] !== ']') fail(`行 ${lineNo}: [ ] の中が読めない`);
    }
  }
  function map() {
    const out = {}; i++;
    for (;;) {
      ws();
      if (s[i] === '}') { i++; return out; }
      if (i >= s.length) fail(`行 ${lineNo}: { が閉じていない`);
      let key;
      if (s[i] === '"' || s[i] === "'") { const [v, n] = quoted(s, i, lineNo); key = v; i = n; }
      else { const st = i; while (i < s.length && s[i] !== ':' && !',}'.includes(s[i])) i++; key = s.slice(st, i).trim(); }
      ws();
      if (s[i] !== ':') fail(`行 ${lineNo}: { } の中は key: value の形だけ`);
      i++;
      if (Object.hasOwn(out, key)) fail(`行 ${lineNo}: キー ${key} が重複`);
      out[key] = value(true); ws();
      if (s[i] === ',') i++;
      else if (s[i] !== '}') fail(`行 ${lineNo}: { } の中が読めない`);
    }
  }
  const v = value(false); ws();
  if (i < s.length) fail(`行 ${lineNo}: 値の後ろに読めない文字がある`);
  return v;
}

function parseScalar(rest, lineNo) {
  const t = rest.trim();
  if (t === '') return null;
  if (t[0] === '[' || t[0] === '{') return parseFlow(t, lineNo);
  if (t[0] === '"' || t[0] === "'") {
    const [v, n] = quoted(t, 0, lineNo);
    if (t.slice(n).trim() !== '') fail(`行 ${lineNo}: 引用符の後ろに文字がある`);
    return v;
  }
  if (/^[&*!|>@`%]/.test(t)) fail(`行 ${lineNo}: 使えない書き方 '${t[0]}'（anchor・alias・tag・複数行の文字列は読めない）`);
  if (/:(\s|$)/.test(t)) fail(`行 ${lineNo}: 値に ": " が入っている。引用符で囲む`);
  return typed(t);
}

export function parseYaml(text) {
  const entries = [];
  text.replace(/\r\n?/g, '\n').split('\n').forEach((raw, idx) => {
    const lineNo = idx + 1;
    if (/^\s*\t|^ *\t/.test(raw)) fail(`行 ${lineNo}: タブの字下げは使えない`);
    const body = stripComment(raw).replace(/\s+$/, '');
    if (body.trim() === '') return;
    if (/^(---|\.\.\.)\s*$/.test(body)) fail(`行 ${lineNo}: --- / ... は使えない`);
    entries.push({ indent: body.match(/^ */)[0].length, content: body.trim(), lineNo });
  });
  if (entries.length === 0) return fail('outline が空');
  let pos = 0;

  const KEY = /^([A-Za-z_][A-Za-z0-9_.-]*):(?:\s+(.*))?$/;
  const isItem = (c) => c === '-' || c.startsWith('- ');

  function block(indent) {
    const e = entries[pos];
    if (e.indent !== indent) fail(`行 ${e.lineNo}: 字下げが合わない`);
    return isItem(e.content) ? blockList(indent) : blockMap(indent);
  }

  function valueAfter(rest, indent, lineNo) {
    // key: の後ろ。空なら入れ子（または null）。
    if (rest === undefined || rest.trim() === '') {
      const nx = entries[pos];
      if (nx && nx.indent > indent) return block(nx.indent);
      if (nx && nx.indent === indent && isItem(nx.content)) return blockList(indent);
      return null;
    }
    const v = parseScalar(rest, lineNo);
    const nx = entries[pos];
    if (nx && nx.indent > indent) fail(`行 ${nx.lineNo}: 値の続きの行は読めない（1 行で書く）`);
    return v;
  }

  function blockMap(indent) {
    const out = {};
    while (pos < entries.length && entries[pos].indent === indent) {
      const e = entries[pos];
      if (isItem(e.content)) break;
      const m = KEY.exec(e.content);
      if (!m) fail(`行 ${e.lineNo}: 解釈できない行「${e.content.slice(0, 30)}」`);
      if (Object.hasOwn(out, m[1])) fail(`行 ${e.lineNo}: キー ${m[1]} が重複`);
      pos++;
      out[m[1]] = valueAfter(m[2], indent, e.lineNo);
    }
    if (pos < entries.length && entries[pos].indent > indent) fail(`行 ${entries[pos].lineNo}: 字下げが合わない`);
    return out;
  }

  function blockList(indent) {
    const out = [];
    while (pos < entries.length && entries[pos].indent === indent && isItem(entries[pos].content)) {
      const e = entries[pos];
      const rest = e.content === '-' ? '' : e.content.slice(2).trim();
      pos++;
      const km = KEY.exec(rest);
      if (rest !== '' && km && !/^["'\[{]/.test(rest)) {
        const item = { [km[1]]: parseScalar(km[2] ?? '', e.lineNo) };
        const nx = entries[pos];
        if (nx && nx.indent > indent) fail(`行 ${nx.lineNo}: リスト項目は 1 行で書く（key: value を 1 つだけ）`);
        out.push(item);
      } else if (rest === '') {
        const nx = entries[pos];
        if (nx && nx.indent > indent) fail(`行 ${nx.lineNo}: リスト項目は 1 行で書く`);
        out.push(null);
      } else {
        out.push(parseScalar(rest, e.lineNo));
        const nx = entries[pos];
        if (nx && nx.indent > indent) fail(`行 ${nx.lineNo}: リスト項目は 1 行で書く`);
      }
    }
    return out;
  }

  const top = block(entries[0].indent);
  if (pos < entries.length) fail(`行 ${entries[pos].lineNo}: 字下げが合わない`);
  if (top === null || Array.isArray(top) || typeof top !== 'object') fail('outline は key: value の並びでなければならない');
  return top;
}

// ------------------------------------------------------------------ outline

const PLACEHOLDER = /^<.*>$/;
const KNOWN_TOP = new Set(['id', 'type', 'brand', 'target', 'action', 'message', 'tone', 'sections', 'variant', 'facts', 'proof_scope', 'regulated', 'raw_contact', 'measurement', 'hero', 'ad_traffic', 'trust_strip']);

export function loadOutline(path) {
  let text;
  try { text = readFileSync(path, 'utf8'); } catch (e) { return fail(`outline を読めない: ${basename(path)}（${e.code ?? e.message}）`); }
  let y;
  try { y = parseYaml(text); } catch (e) { if (e instanceof InputError) throw new InputError(`outline ${basename(path)}: ${e.message}`); throw e; }
  const warnings = [];
  const str = (v, name, required = true) => {
    if (v === null || v === undefined || v === '') { if (required) fail(`outline に ${name} が無い`); return null; }
    if (typeof v !== 'string') fail(`outline の ${name} は文字列でなければならない`);
    if (PLACEHOLDER.test(v.trim())) {
      if (required) fail(`outline の ${name} がテンプレートの <…> のまま`);
      warnings.push(`outline の ${name} がテンプレートの <…> のまま`);
    }
    return v;
  };
  const obj = (v, name) => { if (v === null || typeof v !== 'object' || Array.isArray(v)) fail(`outline に ${name} が無い（key: value の入れ子が要る）`); return v; };
  const arr = (v, name) => { if (v === null || v === undefined) return []; if (!Array.isArray(v)) fail(`outline の ${name} はリストでなければならない`); return v.map(String); };

  const id = str(y.id, 'id');
  const type = str(y.type, 'type');
  const action = obj(y.action, 'action');
  const message = obj(y.message, 'message');
  const out = {
    id, type,
    brand: str(y.brand, 'brand', false),
    target: str(y.target, 'target', false),
    tone: str(y.tone, 'tone', false),
    action: { id: str(action.id, 'action.id'), label: str(action.label, 'action.label') },
    message: {
      id: str(message.id, 'message.id'),
      value: str(message.value, 'message.value', false),
      proofs: arr(message.proofs, 'message.proofs'),
      compares: arr(message.compares, 'message.compares'),
    },
    sections: [],
    variant: { base: null, changes: [] },
    facts: null,
    proofScope: [],
    // regulated: 規制のある分野の決定（{field, why}）。形と一覧の照合は gate_lib の regulatedDecision（名前つきの検査で落とす）
    regulated: y.regulated === undefined ? null : y.regulated,
    // raw_contact: ページに生のメールアドレスを書いてよい理由（repo のガードが許している根拠）。{allowed: <理由>}。空・テンプレートのままは「記録なし」
    rawContact: null,
    // measurement: 計測タグが呼ぶホストの宣言（{hosts, reason, consent}）。形と中身の照合は gate_lib の measurementDecision。キーだけで中身が無い（`measurement:`）は {} ＝ 中身の無い宣言として落とす
    measurement: y.measurement === undefined ? null : (y.measurement === null ? {} : y.measurement),
    // hero: 最初の画面の項目（{authority, offer, cta_microcopy, ad_keywords}）。ad_traffic: 有料の流入の種類か「対象外：理由」。
    // trust_strip: trust-strip の手がかり（{cue}）。形と中身の照合は hero_gate.mjs の heroDecision（名前つきの検査で落とす）。キーだけで中身が無い（`hero:`）は {}
    hero: y.hero === undefined ? null : (y.hero === null ? {} : y.hero),
    adTraffic: y.ad_traffic === undefined ? null : y.ad_traffic,
    trustStrip: y.trust_strip === undefined ? null : (y.trust_strip === null ? {} : y.trust_strip),
    warnings,
  };
  if (y.raw_contact !== null && y.raw_contact !== undefined) {
    const rc = obj(y.raw_contact, 'raw_contact');
    if (rc.allowed !== null && rc.allowed !== undefined && typeof rc.allowed !== 'string') fail('outline の raw_contact.allowed は文字列（理由）でなければならない');
    const reason = (rc.allowed ?? '').trim();
    out.rawContact = { allowed: reason && !PLACEHOLDER.test(reason) ? reason : null };
  }
  // facts: 型が決める事実（types/<型>.md の `facts=`）ごとに、根拠の場所・「提案：質問」・「対象外：理由」のどれか 1 つ。
  if (y.facts !== null && y.facts !== undefined) {
    const f = obj(y.facts, 'facts');
    out.facts = {};
    for (const [k, v] of Object.entries(f)) {
      if (v !== null && typeof v !== 'string') fail(`outline の facts.${k} は文字列でなければならない`);
      out.facts[k] = v === null ? '' : v.trim();
    }
  }
  // proof_scope: 証拠（message.proofs）ごとの、元の母集団と条件。- {ref: <証拠>, who: …, n: …, when: …, how: …}（URL の ref は引用符で囲む）
  if (y.proof_scope !== null && y.proof_scope !== undefined) {
    if (!Array.isArray(y.proof_scope)) fail('outline の proof_scope はリストでなければならない（- {ref: …, who: …, n: …, when: …, how: …}）');
    out.proofScope = y.proof_scope.map((e, n) => {
      if (e === null || typeof e !== 'object' || Array.isArray(e)) fail(`proof_scope の ${n + 1} 番目は {ref: …, who: …, n: …, when: …, how: …} でなければならない`);
      const r = {};
      for (const [k, v] of Object.entries(e)) { if (v !== null && typeof v !== 'string') fail(`proof_scope の ${n + 1} 番目の ${k} は文字列でなければならない`); r[k] = v === null ? '' : v.trim(); }
      if (!r.ref) fail(`proof_scope の ${n + 1} 番目に ref が無い`);
      return r;
    });
  }
  if (out.brand === null) warnings.push('outline に brand: が無い（古い outline。ブランドを決めて書く）');
  if (y.sections !== null && y.sections !== undefined) {
    if (!Array.isArray(y.sections)) fail('outline の sections はリストでなければならない');
    out.sections = y.sections.map((s, n) => {
      if (s === null || typeof s !== 'object' || Array.isArray(s) || Object.keys(s).length !== 1) fail(`sections の ${n + 1} 番目は「- omit: id」「- move: {…}」「- add: {…}」のどれか 1 つ`);
      return s;
    });
  }
  if (y.variant !== null && y.variant !== undefined) {
    const v = obj(y.variant, 'variant');
    out.variant = { base: v.base === null || v.base === undefined ? null : String(v.base), changes: arr(v.changes, 'variant.changes') };
  }
  for (const k of Object.keys(y)) if (!KNOWN_TOP.has(k)) warnings.push(`outline の知らないキー: ${k}（検査は見ない）`);
  return out;
}

// ------------------------------------------------------------------ 型の表

function tableAfter(lines, from, stopAtHeading) {
  // from 行より後の最初の表。stopAtHeading のときは、次の見出し（#）に当たったら無し。
  let i = from;
  while (i < lines.length && !lines[i].trimStart().startsWith('|')) {
    if (stopAtHeading && /^#{1,6}\s/.test(lines[i])) return null;
    i++;
  }
  if (i >= lines.length) return null;
  const rows = [];
  while (i < lines.length && lines[i].trimStart().startsWith('|')) { rows.push(lines[i]); i++; }
  return rows;
}

const cells = (row) => row.trim().replace(/^\|/, '').replace(/\|$/, '').split('|').map((c) => c.trim());

function sectionsFromTable(rows, where) {
  if (!rows || rows.length < 3) fail(`型 ${where}: 節の表（id 列つき）が無い`);
  const head = cells(rows[0]);
  const idCol = head.findIndex((h) => h.toLowerCase() === 'id');
  if (idCol < 0) fail(`型 ${where}: 表に id 列が無い`);
  const omitCol = head.findIndex((h) => h.includes('省けるか'));
  const out = [], seen = new Set();
  for (const row of rows.slice(2)) {
    const c = cells(row);
    const id = (c[idCol] ?? '').replace(/`/g, '').trim();
    if (!/^[a-z][a-z0-9-]*$/.test(id)) fail(`型 ${where}: id「${id}」が読めない`);
    if (seen.has(id)) fail(`型 ${where}: id ${id} が重複`);
    seen.add(id);
    out.push({ id, omittable: omitCol >= 0 && !(c[omitCol] ?? '').startsWith('省けない') });
  }
  return out;
}

export function loadTypeSections(type, typesDir = DEFAULT_TYPES_DIR) {
  if (!/^[a-z][a-z0-9-]*$/.test(type)) fail(`型の名前「${type}」が不正（小文字・数字・- だけ）`);
  if (!existsSync(typesDir)) fail(`型のディレクトリが無い: ${typesDir}`);
  const files = readdirSync(typesDir).filter((f) => f.endsWith('.md')).sort();
  const tick = '`' + type + '`';
  const metaOf = (text) => {
    const m = /<!--\s*outline_check:\s*min_actions\s*=\s*(\d+)\s*-->/.exec(text);
    return m ? Number(m[1]) : DEFAULT_MIN_ACTIONS;
  };
  const listOf = (text, key) => {
    const m = new RegExp(`<!--\\s*outline_check:\\s*${key}\\s*=\\s*([a-z0-9,\\s-]+?)\\s*-->`).exec(text);
    return m ? m[1].split(',').map((x) => x.trim()).filter(Boolean) : [];
  };
  const factsOf = (text) => listOf(text, 'facts');
  // 型が決める線（lp.md）：節を省ける条件・draft の線・先に聞く事実・証拠の範囲の項目
  const gateOf = (text) => {
    const omitNeeds = {};
    for (const m of text.matchAll(/<!--\s*outline_check:\s*omit_needs\s*=\s*([a-z0-9-]+):([a-z0-9,\s-]+?)\s*-->/g)) omitNeeds[m[1]] = m[2].split(',').map((x) => x.trim()).filter(Boolean);
    const total = /<!--\s*outline_check:\s*draft_open_total\s*=\s*(\d+)\s*-->/.exec(text);
    return { omitNeeds, draftOpen: listOf(text, 'draft_when_open'), draftTotal: total ? Number(total[1]) : null, askFirst: listOf(text, 'ask_first'), proofScope: listOf(text, 'proof_scope'), proofScopeDecision: listOf(text, 'proof_scope_decision'),
      regulatedRequired: /<!--\s*outline_check:\s*regulated\s*=\s*required\s*-->/.test(text),
      heroRequired: /<!--\s*outline_check:\s*hero\s*=\s*required\s*-->/.test(text) };
  };
  // 1) 見出し（##）に `type` を書いている表
  for (const f of files) {
    const text = readFileSync(join(typesDir, f), 'utf8');
    const lines = text.split('\n');
    for (let i = 0; i < lines.length; i++) {
      if (/^##\s/.test(lines[i]) && lines[i].includes(tick)) {
        const rows = tableAfter(lines, i + 1, true);
        if (rows) return { type, file: f, minActions: metaOf(text), facts: factsOf(text), ...gateOf(text), sections: sectionsFromTable(rows, `${f}（${type}）`) };
      }
    }
  }
  // 2) <type>.md の最初の表
  const own = `${type}.md`;
  if (!files.includes(own)) fail(`知らない型「${type}」（${typesDir} に ${own} も、見出しに ${tick} を書いた表も無い）`);
  const text = readFileSync(join(typesDir, own), 'utf8');
  const rows = tableAfter(text.split('\n'), 0, false);
  return { type, file: own, minActions: metaOf(text), facts: factsOf(text), ...gateOf(text), sections: sectionsFromTable(rows, own) };
}

// ------------------------------------------------------------------ 節の並びを決める

export function expectedSections(typeSections, ops) {
  const list = typeSections.sections.map((s) => s.id);
  const omittable = new Map(typeSections.sections.map((s) => [s.id, s.omittable]));
  const warnings = [];
  const place = (id, spec, label) => {
    const { after, before } = spec;
    if ((after === undefined) === (before === undefined)) fail(`${label}: after か before のどちらか 1 つが要る（${id}）`);
    const anchor = after ?? before;
    const k = list.indexOf(anchor);
    if (k < 0) fail(`${label}: 位置の基準 ${anchor} が今の並びに無い（${id}）`);
    list.splice(after !== undefined ? k + 1 : k, 0, id);
  };
  for (const op of ops) {
    const [name] = Object.keys(op);
    const arg = op[name];
    if (name === 'omit') {
      if (typeof arg !== 'string') fail('omit は節の id 1 つ');
      const k = list.indexOf(arg);
      if (k < 0) fail(`omit: ${arg} は今の並びに無い`);
      if (omittable.get(arg) === false) warnings.push(`型は ${arg} を「省けない」としている（omit の理由を確かめる）`);
      list.splice(k, 1);
    } else if (name === 'move') {
      if (!arg || typeof arg !== 'object' || typeof arg.id !== 'string') fail('move は {id, after か before}');
      const k = list.indexOf(arg.id);
      if (k < 0) fail(`move: ${arg.id} は今の並びに無い`);
      list.splice(k, 1);
      place(arg.id, arg, 'move');
    } else if (name === 'add') {
      if (!arg || typeof arg !== 'object' || typeof arg.id !== 'string') fail('add は {id, after か before, role}');
      if (list.includes(arg.id)) fail(`add: ${arg.id} は今の並びに既にある`);
      place(arg.id, arg, 'add');
    } else fail(`sections の操作「${name}」は読めない（omit・move・add だけ）`);
  }
  return { ids: list, warnings };
}

// ------------------------------------------------------------------ 色の書き方

const NAMED = new Set(('aliceblue antiquewhite aqua aquamarine azure beige bisque black blanchedalmond blue blueviolet brown burlywood cadetblue chartreuse chocolate coral cornflowerblue cornsilk crimson cyan '
  + 'darkblue darkcyan darkgoldenrod darkgray darkgreen darkgrey darkkhaki darkmagenta darkolivegreen darkorange darkorchid darkred darksalmon darkseagreen darkslateblue darkslategray darkslategrey darkturquoise darkviolet '
  + 'deeppink deepskyblue dimgray dimgrey dodgerblue firebrick floralwhite forestgreen fuchsia gainsboro ghostwhite gold goldenrod gray green greenyellow grey honeydew hotpink indianred indigo ivory khaki lavender lavenderblush '
  + 'lawngreen lemonchiffon lightblue lightcoral lightcyan lightgoldenrodyellow lightgray lightgreen lightgrey lightpink lightsalmon lightseagreen lightskyblue lightslategray lightslategrey lightsteelblue lightyellow lime limegreen '
  + 'linen magenta maroon mediumaquamarine mediumblue mediumorchid mediumpurple mediumseagreen mediumslateblue mediumspringgreen mediumturquoise mediumvioletred midnightblue mintcream mistyrose moccasin navajowhite navy oldlace '
  + 'olive olivedrab orange orangered orchid palegoldenrod palegreen paleturquoise palevioletred papayawhip peachpuff peru pink plum powderblue purple rebeccapurple red rosybrown royalblue saddlebrown salmon sandybrown seagreen '
  + 'seashell sienna silver skyblue slateblue slategray slategrey snow springgreen steelblue tan teal thistle tomato turquoise violet wheat white whitesmoke yellow yellowgreen').split(' '));
const HEX = /#(?:[0-9a-fA-F]{8}|[0-9a-fA-F]{6}|[0-9a-fA-F]{3,4})(?![0-9a-zA-Z_-])/g;
const COLOUR_FN = /(?<![A-Za-z0-9_-])(?:rgba?|hsla?|hwb|lab|lch|oklab|oklch|color|device-cmyk)\(/gi;
// 名前つきの色（red など）を数える property。他の property の値（solid・center など）は見ない。
const COLOUR_PROP = /(?:color|^(?:background|border[a-z-]*|outline[a-z-]*|fill|stroke|box-shadow|text-shadow|text-decoration|column-rule|text-emphasis|filter|-webkit-text-stroke))$/;
const COLOUR_ATTRS = ['fill', 'stroke', 'stop-color', 'flood-color', 'lighting-color', 'color', 'bgcolor'];

const blank = (m) => m.replace(/[^\n]/g, ' ');
// 引用符で囲んだ文字列の中身を空白にする（色の関数の括弧や var() を数えるとき、文字列の中を見ない）。
export const blankQuoted = (v) => v.replace(/"(?:[^"\\]|\\.)*"|'(?:[^'\\]|\\.)*'/g, blank);
const lineAt = (text, offset) => text.slice(0, offset).split('\n').length;

function literalsIn(value, prop) {
  const found = [];
  const v = value.replace(/"(?:[^"\\]|\\.)*"|'(?:[^'\\]|\\.)*'/g, (m) => blank(m));
  for (const m of v.matchAll(HEX)) found.push({ literal: m[0], at: m.index });
  for (const m of v.matchAll(COLOUR_FN)) found.push({ literal: m[0], at: m.index });
  if (COLOUR_PROP.test(prop)) {
    for (const m of v.matchAll(/[A-Za-z][A-Za-z-]*/g)) {
      const w = m[0].toLowerCase();
      if (NAMED.has(w) && v[m.index - 1] !== '-' && v[m.index + m[0].length] !== '(') found.push({ literal: m[0], at: m.index });
    }
  }
  return found.sort((a, b) => a.at - b.at);
}

// url(...) を取り出して値から外す。data:image/svg+xml は中身を返す（中の色も見る）。
function splitUrls(value) {
  const urls = [];
  let out = '', i = 0;
  while (i < value.length) {
    const m = /url\(/i.exec(value.slice(i));
    if (!m) { out += value.slice(i); break; }
    out += value.slice(i, i + m.index);
    let j = i + m.index + 4, depth = 1, q = null;
    for (; j < value.length && depth > 0; j++) {
      const c = value[j];
      if (q) { if (c === q) q = null; } else if (c === '"' || c === "'") q = c; else if (c === '(') depth++; else if (c === ')') depth--;
    }
    urls.push(value.slice(i + m.index + 4, j - 1).trim().replace(/^["']|["']$/g, ''));
    out += ' '.repeat(j - (i + m.index));
    i = j;
  }
  return { rest: out, urls };
}

function decodeDataSvg(u) {
  const m = /^data:image\/svg\+xml(;[^,]*)?,([\s\S]*)$/i.exec(u);
  if (!m) return null;
  try { return /;base64/i.test(m[1] ?? '') ? Buffer.from(m[2], 'base64').toString('utf8') : decodeURIComponent(m[2]); } catch { return null; }
}

function* declarations(css) {
  const text = css.replace(/\/\*[\s\S]*?\*\//g, blank);
  let start = 0, depth = 0, q = null;
  for (let i = 0; i <= text.length; i++) {
    const c = text[i];
    if (q) { if (c === '\\') i++; else if (c === q) q = null; continue; }
    if (c === '"' || c === "'") { q = c; continue; }
    if (c === '(') { depth++; continue; }
    if (c === ')') { depth = Math.max(0, depth - 1); continue; }
    if (depth > 0) continue;
    if (c === '{') { start = i + 1; continue; }
    if (c === ';' || c === '}' || c === undefined) {
      const seg = text.slice(start, i);
      if (seg.trim() !== '') yield { seg, offset: start };
      start = i + 1;
    }
  }
}

// definitions: true のときは違反ではなく、custom property の定義（`--name: 値`）の一覧 {file, line, prop, value} を返す
// （どの色を名前にしているかを、token と突き合わせるため）。
export function scanColours(html, baseDir, label = 'page.html', { definitions = false } = {}) {
  const offenders = [];
  const seenCss = new Set();
  const add = (file, line, prop, literal) => { if (!definitions) offenders.push({ file, line, prop, literal }); };

  function scanCss(css, file, baseLine, inline, dir, depth) {
    for (const { seg, offset } of declarations(css)) {
      const line = baseLine + lineAt(css, offset + (seg.length - seg.trimStart().length)) - 1;
      const imp = /^\s*@import\s+(?:url\(\s*)?["']?([^"')\s;]+)/i.exec(seg);
      if (imp) { followCss(imp[1], file, line, dir, depth); continue; }
      const m = /^\s*(-{0,2}[A-Za-z_][\w-]*)\s*:([\s\S]*)$/.exec(seg);
      if (!m) continue;
      const prop = m[1].toLowerCase();
      if (!inline && prop.startsWith('--')) {                // 色を定義してよいのは custom property だけ
        if (definitions) offenders.push({ file, line, prop, value: m[2].trim() });
        continue;
      }
      const { rest, urls } = splitUrls(m[2]);
      for (const u of urls) { const svg = decodeDataSvg(u); if (svg && depth < 3) scanMarkup(svg, file, line, dir, depth + 1); }
      for (const f of literalsIn(rest, prop)) add(file, line, prop, f.literal);
    }
  }

  function followCss(href, fromFile, line, dir, depth) {
    if (/^(?:[a-z][a-z0-9+.-]*:|\/\/)/i.test(href)) return;  // 外のネットワークは別の検査が見る
    if (!dir) return;
    const clean = href.split(/[?#]/)[0];
    const p = resolve(dir, clean);
    if (seenCss.has(p) || depth > 4) return;
    seenCss.add(p);
    let css;
    try { css = readFileSync(p, 'utf8'); } catch { add(clean, 1, '(stylesheet)', 'CSS を読めない'); return; }
    scanCss(css, basename(p), 1, false, dirname(p), depth + 1);
  }

  function scanMarkup(markup, file, baseLine, dir, depth) {
    const src = markup.replace(/<!--[\s\S]*?-->/g, blank);
    for (const m of src.matchAll(/<style\b[^>]*>([\s\S]*?)<\/style>/gi)) {
      scanCss(m[1], file, baseLine + lineAt(src, m.index + m[0].indexOf('>') + 1) - 1, false, dir, depth);
    }
    const noStyle = src.replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, blank).replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, blank);
    for (const t of noStyle.matchAll(/<([a-zA-Z][\w:-]*)\b((?:[^>"']|"[^"]*"|'[^']*')*)>/g)) {
      const line = baseLine + lineAt(src, t.index) - 1;
      const attrs = {};
      for (const a of t[2].matchAll(/([^\s=/>"']+)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+)))?/g)) attrs[a[1].toLowerCase()] = a[2] ?? a[3] ?? a[4] ?? '';
      if (t[1].toLowerCase() === 'link' && /stylesheet/i.test(attrs.rel ?? '') && attrs.href) followCss(attrs.href, file, line, dir, depth);
      for (const name of COLOUR_ATTRS) if (name in attrs) for (const f of literalsIn(attrs[name], name)) add(file, line, name, f.literal);
      if (attrs.style) scanCss(attrs.style, file, line, true, dir, depth);
      for (const key of ['src', 'href', 'data']) {
        const svg = attrs[key] && depth < 3 ? decodeDataSvg(attrs[key]) : null;
        if (svg) scanMarkup(svg, file, line, dir, depth + 1);
      }
    }
  }

  scanMarkup(html, label, 1, baseDir ?? null, 0);
  return offenders;
}

// ------------------------------------------------------------------ 変種の比較

const AXIS_KEYS = {
  message: ['message', 'message.value', 'message.id'],
  'sections.order': ['sections', 'sections.order'],
  'sections.presence': ['sections', 'sections.presence'],
  'action.label': ['action', 'action.label'],
};
const KNOWN_CHANGES = new Set(Object.values(AXIS_KEYS).flat());
const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
const pageLabels = (l) => [...new Set((l.actions ?? []).filter((a) => a.id === l.action?.id).map((a) => a.label))].sort();

export function diffLedgers(a, b) {
  const warnings = [];
  const aIds = (a.sections ?? []).map((s) => s.id), bIds = (b.sections ?? []).map((s) => s.id);
  const common = (xs, ys) => xs.filter((x) => ys.includes(x));
  const axes = {
    message: !same({ m: a.message, p: a.proof_sources ?? [] }, { m: b.message, p: b.proof_sources ?? [] }),
    'sections.order': !same(common(aIds, bIds), common(bIds, aIds)),
    'sections.presence': !same([...aIds].sort(), [...bIds].sort()),
    'action.label': a.action?.label !== b.action?.label || !same(pageLabels(a), pageLabels(b)),
  };
  const declared = b.variant?.changes ?? [];
  for (const d of declared) if (!KNOWN_CHANGES.has(d)) warnings.push(`variant.changes の「${d}」は比べる軸ではない（message・sections・action.label だけ）`);
  if (b.variant?.base && b.variant.base !== a.id) warnings.push(`B の variant.base は ${b.variant.base}。A の id は ${a.id}（もとが違う版どうしを比べている）`);
  const isDeclared = (axis) => AXIS_KEYS[axis].some((k) => declared.includes(k));
  const undeclared = Object.keys(axes).filter((k) => axes[k] && !isDeclared(k));
  for (const f of ['type', 'brand', 'target', 'tone']) if (!same(a[f] ?? null, b[f] ?? null)) undeclared.push(f);
  if (a.action?.id !== b.action?.id) undeclared.push('action.id');
  const unseen = declared.filter((d) => KNOWN_CHANGES.has(d)).filter((d) => !Object.keys(axes).some((k) => AXIS_KEYS[k].includes(d) && axes[k]));
  for (const d of unseen) warnings.push(`宣言したが違いが見えない: ${d}`);
  return { axes, declared, undeclared, warnings };
}

// ------------------------------------------------------------------ 型が決める事実

const MARK_OPEN = /^提案[：:]\s*(.*)$/s;
const MARK_NA = /^対象外[：:]\s*(.*)$/s;

// 型が決めると言う事実（lp の費用・期間・やめ方など）が、outline にそろっているか。
// 各事実の値は、根拠の場所（grounded）・「提案：オーナーへの質問」（open）・「対象外：理由」（na）のどれか。
export function checkFacts(required, facts, opts = {}) {
  const missing = [], open = [], na = [], grounded = [], unresolved = [], problems = [];
  for (const id of required) {
    const raw = facts?.[id];
    if (raw === undefined || raw === null || raw === '' || PLACEHOLDER.test(raw)) { missing.push(id); continue; }
    const o = MARK_OPEN.exec(raw), n = MARK_NA.exec(raw);
    if (o) { if (o[1].trim() === '') problems.push(`${id}: 「提案：」の後ろに質問が無い`); open.push(id); }
    else if (n) { if (n[1].trim() === '') problems.push(`${id}: 「対象外：」の後ろに理由が無い`); na.push(id); }
    else {
      // --repo があるとき、根拠として書いた場所が実在しなければ落とす（空でない文字列を「根拠あり」にしない）
      const c = factCheck(raw, opts);
      if (c.state === 'unresolved') { unresolved.push(id); problems.push(`${id}: 根拠の指す先が無い（${c.why}）`); }
      else grounded.push(id);
    }
  }
  const unknown = Object.keys(facts ?? {}).filter((k) => !required.includes(k));
  return { required: required.length, missing, open, na, grounded, unresolved, problems, unknown };
}

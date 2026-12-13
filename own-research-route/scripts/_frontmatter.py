"""調査報告書の front matter を読む・直す最小の部品（YAML の一部だけ: `key: 値`・`[a, b]`・`- a` の並び）。標準ライブラリだけ。"""

from __future__ import annotations

import re

_KEY = re.compile(r"^([A-Za-z_][\w-]*)\s*:\s*(.*)$")
_ITEM = re.compile(r"^\s*-\s+(.*)$")


def leading_block(text: str):
    """先頭が `---` の行なら、次の `---` の行までの行（閉じていなければ最後まで）と closed の真偽を返す。先頭が `---` でなければ None。"""
    lines = text.split("\n")
    if not lines or lines[0].rstrip("\r") != "---":
        return None
    block: list[str] = []
    for line in lines[1:]:
        if line.rstrip("\r") == "---":
            return block, True
        block.append(line)
    return block, False


def _unquote(value: str) -> str:
    value = value.strip()
    if len(value) >= 2 and value[0] == value[-1] and value[0] in "\"'":
        return value[1:-1]
    return re.sub(r"\s+#.*$", "", value).strip()


def parse(block: list[str]) -> dict:
    """{key: 文字列 | 文字列のリスト}。読めない行は無視する（必須の欄の検査は呼び手が行う）。"""
    out: dict = {}
    i = 0
    while i < len(block):
        m = _KEY.match(block[i].rstrip("\r"))
        i += 1
        if not m:
            continue
        key, raw = m.group(1), m.group(2).strip()
        if raw.startswith("[") and raw.endswith("]"):
            inner = raw[1:-1].strip()
            out[key] = [_unquote(x) for x in inner.split(",") if x.strip()] if inner else []
        elif raw == "":
            items = []
            while i < len(block) and (_ITEM.match(block[i]) or not block[i].strip()):
                mi = _ITEM.match(block[i])
                if mi:
                    items.append(_unquote(mi.group(1)))
                i += 1
            out[key] = items if items else ""
        else:
            out[key] = _unquote(raw)
    return out


def add_to_list(text: str, key: str, value: str) -> tuple[str, bool]:
    """front matter の list の欄に value を足す。(新しい本文, 変えたか)。欄が無い・front matter が閉じていないときは ValueError。"""
    lead = leading_block(text)
    if lead is None or not lead[1]:
        raise ValueError("front matter が無いか閉じていない")
    block, _ = lead
    lines = text.split("\n")
    for idx, line in enumerate(block):
        m = _KEY.match(line.rstrip("\r"))
        if not m or m.group(1) != key:
            continue
        raw = m.group(2).strip()
        pos = idx + 1  # lines[0] は先頭の ---
        if raw.startswith("[") and raw.endswith("]"):
            items = parse([line])[key]
            if value in items:
                return text, False
            lines[pos] = f"{key}: [{', '.join(items + [value])}]"
        elif raw == "":
            items_end = idx
            existing = []
            j = idx + 1
            while j < len(block) and (_ITEM.match(block[j]) or not block[j].strip()):
                mi = _ITEM.match(block[j])
                if mi:
                    existing.append(_unquote(mi.group(1)))
                    items_end = j
                j += 1
            if value in existing:
                return text, False
            if existing:
                lines.insert(items_end + 2, f"  - {value}")
            else:
                lines[pos] = f"{key}: [{value}]"
        else:
            raise ValueError(f"{key} が list でない")
        return "\n".join(lines), True
    raise ValueError(f"front matter に {key} が無い")

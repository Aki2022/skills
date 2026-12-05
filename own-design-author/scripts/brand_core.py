"""The brand core: the one-page record of a repository's brand (`brand_core` in references/layer-paths.json).

`evaluate` is what `design-author check` runs. It reads the record and says, as errors with a code each:
the shape (references/brand-core.schema.json), the counts (3-5 personality words, exactly one action role and one
body-text role, at least one wide-surface colour besides plain white), that every colour and typeface is a token that
exists with the right type (never a literal), and the contrast the record promises, computed by contrast_kit.mjs
(the action colour against its on-colour; the text colour against each wide surface). The threshold is the skill's
`text_contrast` minimum, or the stricter one the repository's profile sets; nothing is invented here.

What it does NOT judge: whether a built page uses the roles as intended, and whether a picture has the tone the record
says. People judge those. A repository without a record is not failed here (the caller warns and counts).

The approval is one key, `ds:web:brand-core:<brand id>`; its hash binds the record, the resolved value of every token
it points at, and the logo's bytes. No existing approval hash is touched.
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import subprocess
from pathlib import Path

import layer_paths
from dtcg import value_hash

SKILL = Path(__file__).resolve().parents[1]
SCHEMA = SKILL / 'references' / 'brand-core.schema.json'
KEY_PREFIX = 'ds:web:brand-core:'
WHITE = '#ffffff'
HEX = re.compile(r'(?<!\w)#[0-9a-fA-F]{3,8}\b')
FUNCTIONAL = re.compile(r'(?<![A-Za-z0-9-])(?:rgba?|hsla?|hwb|lab|lch|oklab|oklch|color|color-mix)\s*\(', re.I)


BRAND_ID = re.compile(r'[a-z][a-z0-9-]*')


def read_id(root, read):
    """The brand id of the repository's record, read for a caller outside `check` (the information-architecture check
    holds an outline's `brand` to it). -> ('absent', None) | ('ok', id) | ('unreadable', why). It reads the id only: the
    rest of the record is judged by `evaluate` (design-author check), once."""
    path = layer_paths.path(root, 'brand_core')
    if not (path.exists() or path.is_symlink()):
        return 'absent', None
    if path.is_symlink() or not path.is_file():
        return 'unreadable', 'ファイルでない（symlink やディレクトリは読まない）'
    try:
        record = read(path)
    except ValueError as exc:
        return 'unreadable', f'読めない: {exc}'
    brand = record.get('brand') if isinstance(record, dict) else None
    if not isinstance(brand, str) or not BRAND_ID.fullmatch(brand):
        return 'unreadable', 'brand（小文字の kebab-case の id）が無い'
    return 'ok', brand


def key(brand):
    return KEY_PREFIX + brand


def contrast_ratios(pairs):
    """[(fg hex, bg hex)] -> [ratio]: asked of contrast_kit.mjs (the one place the formula is written) through node."""
    payload = json.dumps([{'fg': fg, 'bg': bg} for fg, bg in pairs])
    run = subprocess.run([os.environ.get('DESIGN_AUTHOR_NODE', 'node'), str(SKILL / 'scripts' / 'contrast_pairs.mjs')],
                         input=payload, text=True, capture_output=True, timeout=30, check=False)
    if run.returncode:
        raise ValueError('contrast computation failed: ' + (run.stderr.strip().splitlines() or ['no output'])[-1])
    ratios = json.loads(run.stdout)
    if not isinstance(ratios, list) or len(ratios) != len(pairs):
        raise ValueError('invalid contrast runtime result')
    return ratios


def _strings(value, where=''):
    """Every string in the record with where it is."""
    if isinstance(value, str):
        yield where, value
    elif isinstance(value, dict):
        for k, v in value.items():
            yield from _strings(v, f'{where}.{k}' if where else str(k))
    elif isinstance(value, list):
        for i, v in enumerate(value):
            yield from _strings(v, f'{where}[{i}]')


def _raw_colors(record):
    found = []
    for where, text in _strings(record):
        for match in (*HEX.findall(text), *[m.group(0) for m in FUNCTIONAL.finditer(text)]):
            found.append(f'DS_BRAND_CORE_RAW_COLOR: {where} に色の値 {match.strip()} を直接書いている。色は token の id で指す（値は tokens/ に置く）')
    return found


def _placeholders(record):
    return [f'DS_BRAND_CORE_SCHEMA: {where} にテンプレートの <…> が残っている: {text[:40]}'
            for where, text in _strings(record) if re.search(r'<[^<>]+>', text)]


def _schema_errors(record):
    try:
        from jsonschema import Draft7Validator
    except ImportError as exc:
        raise ValueError('brand core schema validation requires an existing Python environment with jsonschema') from exc
    validator = Draft7Validator(json.loads(SCHEMA.read_text()))
    out = []
    for error in sorted(validator.iter_errors(record), key=lambda e: [str(p) for p in e.absolute_path]):
        where = '.'.join(str(p) for p in error.absolute_path) or '(root)'
        if list(error.absolute_path) == ['personality'] and error.validator in ('minItems', 'maxItems'):
            count = len(error.instance) if isinstance(error.instance, list) else 0
            out.append(f'DS_BRAND_CORE_PERSONALITY_COUNT: personality は 3〜5 語（今は {count} 語）')
        else:
            out.append(f'DS_BRAND_CORE_SCHEMA: {where}: {error.message[:160]}')
    roles = [c['role'] for c in record.get('colors', []) if isinstance(c, dict) and isinstance(c.get('role'), str)]
    for role in sorted({r for r in roles if roles.count(r) > 1}):
        out.append(f"DS_BRAND_CORE_SCHEMA: colors.role の '{role}' が重複している（役の名前は 1 つに 1 つ）")
    return out


def _hex_of(tokens, ref):
    return tokens[ref]['value']['hex'].lower()


def _refs(record):
    """[(where, token id, expected type)] of every token the record points at."""
    out = []
    for i, c in enumerate(record['colors']):
        out.append((f'colors[{i}].token', c['token'], 'color'))
        if 'text_token' in c:
            out.append((f'colors[{i}].on', c['text_token'], 'color'))
    for name, ref in record['typeface'].items():
        out.append((f'typeface.{name}', ref, 'fontFamily'))
    return out


def evaluate(root, tokens, *, minimum, read):
    """-> {'present', 'errors', 'key', 'hash', 'manifest'}. `tokens` is dtcg.resolve_tokens' result, `minimum` the
    text_contrast the check must meet, `read` the design layer's data reader (JSON or YAML, duplicate keys refused)."""
    path = layer_paths.path(root, 'brand_core')
    rel = layer_paths.rel('brand_core')
    result = {'present': path.exists() or path.is_symlink(), 'errors': [], 'key': None, 'hash': None, 'manifest': None}
    errors = result['errors']
    if not result['present']:
        return result
    if path.is_symlink() or not path.is_file():
        errors.append(f'DS_BRAND_CORE_SCHEMA: {rel} は通常のファイルでなければならない（symlink やディレクトリは読まない）')
        return result
    try:
        record = read(path)
    except ValueError as exc:
        errors.append(f'DS_BRAND_CORE_SCHEMA: {rel} が読めない: {exc}')
        return result
    if not isinstance(record, dict):
        errors.append(f'DS_BRAND_CORE_SCHEMA: {rel} は 1 つのマップでなければならない')
        return result
    errors.extend(_raw_colors(record))
    errors.extend(_placeholders(record))
    errors.extend(_schema_errors(record))
    if errors:
        return result
    kinds = {k: [c for c in record['colors'] if c['kind'] == k] for k in ('surface', 'text', 'action', 'accent')}
    if len(kinds['action']) != 1:
        errors.append(f"DS_BRAND_CORE_ACTION_COUNT: 主の行動の役（kind: action）が {len(kinds['action'])} 個ある（ちょうど 1 個）")
    if len(kinds['text']) != 1:
        errors.append(f"DS_BRAND_CORE_TEXT_COUNT: 本文の文字の役（kind: text）が {len(kinds['text'])} 個ある（ちょうど 1 個）")
    roles = {c['role'] for c in record['colors']}
    for ghost in sorted(set(record['imagery']['palette']) - roles):
        errors.append(f"DS_BRAND_CORE_PALETTE_ROLE: imagery.palette の '{ghost}' は colors の役にない")
    resolved = {}
    for where, ref, want in _refs(record):
        token = tokens.get(ref)
        if token is None:
            errors.append(f'DS_BRAND_CORE_TOKEN_UNRESOLVED: {where} の {ref} という token が tokens/ にない')
        elif token['type'] != want:
            errors.append(f"DS_BRAND_CORE_TOKEN_TYPE: {where} の {ref} は {token['type']} の token（ここは {want}）")
        elif want == 'color' and token['value'].get('alpha', 1) != 1:
            errors.append(f'DS_BRAND_CORE_COLOR_ALPHA: {where} の {ref} は透明度を持つ。コントラストを確かめられないので、不透明の色にする')
        elif want == 'color':
            resolved[ref] = token  # colours only: a font token is a valid typeface and never a colour
    logo_sha = None
    logo = record['logo']
    if 'asset' in logo:
        design = layer_paths.path(root, 'design_dir')
        assets = layer_paths.path(root, 'assets').resolve()
        target = (design / logo['asset']).resolve()
        if not target.is_relative_to(assets) or not target.is_file():
            errors.append(f"DS_BRAND_CORE_LOGO_MISSING: logo.asset の {logo['asset']} が assets/ の中に無い")
        else:
            logo_sha = hashlib.sha256(target.read_bytes()).hexdigest()
    if not any(c['wide_surface'] and c['token'] in resolved and _hex_of(resolved, c['token']) != WHITE
               for c in record['colors']) and all(c['token'] in resolved for c in record['colors'] if c['wide_surface']):
        errors.append('DS_BRAND_CORE_NO_WIDE_SURFACE: 広い面に使える色（wide_surface: true）が、白のほかに 1 つも無い')
    pairs, names = [], []
    action = kinds['action'][0] if len(kinds['action']) == 1 else None
    if action and action['token'] in resolved and action['text_token'] in resolved:
        pairs.append((_hex_of(resolved, action['text_token']), _hex_of(resolved, action['token'])))
        names.append(('DS_BRAND_CORE_CONTRAST_ACTION', f"主の行動 {action['role']}（{action['token']}）とその上の色 {action['text_token']}"))
    body = kinds['text'][0] if len(kinds['text']) == 1 else None
    for c in record['colors']:
        if not c['wide_surface'] or c['token'] not in resolved:
            continue
        text = c.get('text_token') or (body['token'] if body else None)
        if text in resolved:
            pairs.append((_hex_of(resolved, text), _hex_of(resolved, c['token'])))
            names.append(('DS_BRAND_CORE_CONTRAST_SURFACE', f"広い面 {c['role']}（{c['token']}）とその上の文字 {text}"))
    ratios = contrast_ratios(pairs) if pairs else []
    contrast = []
    for (code, label), ratio in zip(names, ratios):
        contrast.append({'check': code, 'what': label, 'ratio': round(ratio, 2), 'minimum': minimum})
        if ratio < minimum:
            errors.append(f'{code}: {label} の比が {ratio:.2f}:1 で、最低 {minimum}:1 に届かない')
    if errors:
        return result
    refs = sorted({ref for _, ref, _ in _refs(record)})
    result['key'] = key(record['brand'])
    result['hash'] = value_hash({'record': record, 'logo_sha256': logo_sha,
                                 'tokens': {ref: {'type': tokens[ref]['type'], 'value': tokens[ref]['value']} for ref in refs}})
    result['manifest'] = {
        'brand': record['brand'], 'path': rel, 'value_hash': result['hash'], 'personality': record['personality'],
        'colors': [{**c, 'hex': _hex_of(tokens, c['token']), 'css_var': tokens[c['token']]['css_name'],
                    **({'text_hex': _hex_of(tokens, c['text_token']), 'text_css_var': tokens[c['text_token']]['css_name']} if 'text_token' in c else {})}
                   for c in record['colors']],
        'typeface': {name: {'token': ref, 'css_var': tokens[ref]['css_name'], 'css': tokens[ref]['css']}
                     for name, ref in record['typeface'].items()},
        'imagery': record['imagery'], 'logo': record['logo'], 'contrast': contrast}
    return result

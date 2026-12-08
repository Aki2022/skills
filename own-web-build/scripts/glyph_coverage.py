"""Characters of a page that its self-hosted web fonts cannot draw (L1, before rendering).

A character no self-hosted @font-face covers is drawn by a system font, which the fixed render environment fails as
font-fallback after the page is built, without naming the character (2026-12-08: an `α` in an LP). This reads the
page's text and its @font-face rules (inline <style> and local linked stylesheets, urls resolved against the
stylesheet) and names the characters no face covers.

A face covers its unicode-range (all of Unicode when absent) intersected with its cmap. The cmap is read from
TTF/OTF and WOFF (zlib) with the standard library. WOFF2 needs Brotli, which the standard library lacks and this skill
does not install, so a WOFF2 face's declared unicode-range is taken as its coverage and reported as not read. A face
whose file cannot be read (remote, server-rooted `/path`, missing, WOFF2 without unicode-range) may cover anything in
its range: characters only such a face could cover are reported as unverified, never failed and never passed.

Not covered: which element uses which family (the cascade). Any self-hosted face counts for every character, so a
character covered only by a family the element does not use passes here and is still caught by the rendered
measurement. Text drawn by CSS `content`, the document title and attribute text other than placeholders and button
values are not read.
"""
import base64
from html.parser import HTMLParser
import os
import re
import struct
import unicodedata
from urllib.parse import unquote
import zlib

ALL = ((0, 0x10FFFF),)
SKIP = {'head', 'script', 'style', 'template', 'noscript'}


class PageText(HTMLParser):
    def __init__(self):
        super().__init__()
        self.skip = 0
        self.parts = []

    def handle_starttag(self, tag, attrs):
        if tag in SKIP:
            self.skip += 1
            return
        if self.skip:
            return
        attrs = dict(attrs)
        if attrs.get('placeholder'):
            self.parts.append(attrs['placeholder'])
        if tag == 'input' and (attrs.get('type') or '').lower() in ('submit', 'button', 'reset') and attrs.get('value'):
            self.parts.append(attrs['value'])

    def handle_endtag(self, tag):
        if tag in SKIP and self.skip:
            self.skip -= 1

    def handle_data(self, data):
        if not self.skip:
            self.parts.append(data)


def drawn_characters(html):
    parser = PageText()
    parser.feed(html)
    parser.close()
    chars = set()
    for ch in ''.join(parser.parts):
        cp = ord(ch)
        if ch.isspace() or unicodedata.category(ch) in ('Cc', 'Cf', 'Cs') or 0xFE00 <= cp <= 0xFE0F or 0xE0100 <= cp <= 0xE01EF:
            continue
        chars.add(cp)
    return chars


# ---------- @font-face ----------
def parse_unicode_range(value):
    ranges = []
    for part in value.split(','):
        part = part.strip().upper()
        if not part.startswith('U+'):
            continue
        body = part[2:]
        if '?' in body:
            ranges.append((int(body.replace('?', '0'), 16), int(body.replace('?', 'F'), 16)))
        elif '-' in body:
            start, end = body.split('-', 1)
            ranges.append((int(start, 16), int(end, 16)))
        else:
            ranges.append((int(body, 16), int(body, 16)))
    return tuple(ranges)


def in_ranges(cp, ranges):
    return any(a <= cp <= b for a, b in ranges)


def font_faces(sheets):
    """sheets: [(css text, directory its urls are relative to)] -> [{family, source, path|data|None, ranges, declared}]"""
    faces = []
    for css, base in sheets:
        css = re.sub(r'/\*.*?\*/', '', css, flags=re.S)
        for block in re.findall(r'@font-face\s*\{([^}]*)\}', css, re.I):
            family = re.search(r'font-family\s*:\s*([^;]+)', block, re.I)
            src = re.search(r'\bsrc\s*:\s*([^;]+)', block, re.I)
            if not family or not src:
                continue
            urls = re.findall(r'url\(\s*([\'"]?)(.*?)\1\s*\)', src.group(1), re.I)
            if not urls:
                continue  # local() only: a system font, not a self-hosted file
            rng = re.search(r'unicode-range\s*:\s*([^;]+)', block, re.I)
            url = urls[0][1].strip()
            face = {'family': family.group(1).strip().strip('\'"'), 'source': url, 'path': None, 'data': None,
                    'ranges': parse_unicode_range(rng.group(1)) if rng else ALL, 'declared': bool(rng)}
            if url.lower().startswith('data:'):
                head, _, payload = url.partition(',')
                if head.lower().endswith(';base64'):
                    try:
                        face['data'] = base64.b64decode(payload)
                    except ValueError:
                        pass
            elif not re.match(r'([a-z][a-z0-9+.-]*:|//|/)', url, re.I):
                face['path'] = os.path.normpath(os.path.join(base, unquote(url.split('?', 1)[0].split('#', 1)[0])))
            faces.append(face)
    return faces


# ---------- cmap ----------
def _tables_sfnt(data):
    count = struct.unpack_from('>H', data, 4)[0]
    for i in range(count):
        tag, _, offset, length = struct.unpack_from('>4sIII', data, 12 + 16 * i)
        yield tag, lambda o=offset, n=length: data[o:o + n]


def _tables_woff(data):
    count = struct.unpack_from('>H', data, 12)[0]
    for i in range(count):
        tag, offset, comp, orig, _ = struct.unpack_from('>4sIIII', data, 44 + 20 * i)
        yield tag, lambda o=offset, c=comp, n=orig: zlib.decompress(data[o:o + c]) if c < n else data[o:o + n]


def _format4(t, at):
    seg2 = struct.unpack_from('>H', t, at + 6)[0]
    ends, starts, deltas, ro = at + 14, at + 16 + seg2, at + 16 + 2 * seg2, at + 16 + 3 * seg2
    codes = set()
    for i in range(seg2 // 2):
        end, start = struct.unpack_from('>H', t, ends + 2 * i)[0], struct.unpack_from('>H', t, starts + 2 * i)[0]
        delta, offset = struct.unpack_from('>h', t, deltas + 2 * i)[0], struct.unpack_from('>H', t, ro + 2 * i)[0]
        for c in range(start, min(end, 0xFFFE) + 1):
            if offset:
                gid = struct.unpack_from('>H', t, ro + 2 * i + offset + 2 * (c - start))[0]
                gid = (gid + delta) & 0xFFFF if gid else 0
            else:
                gid = (c + delta) & 0xFFFF
            if gid:
                codes.add(c)
    return codes


def _format12(t, at):
    groups = struct.unpack_from('>I', t, at + 12)[0]
    codes = set()
    for i in range(groups):
        start, end, glyph = struct.unpack_from('>III', t, at + 16 + 12 * i)
        codes.update(range(start + (1 if glyph == 0 else 0), end + 1))
    return codes


def read_cmap(data):
    """Code points the font maps to a glyph, or None when this reader cannot tell (WOFF2, collections, other formats)."""
    try:
        sig = data[:4]
        if sig in (b'\x00\x01\x00\x00', b'OTTO', b'true'):
            tables = _tables_sfnt(data)
        elif sig == b'wOFF':
            tables = _tables_woff(data)
        else:
            return None
        cmap = next((read() for tag, read in tables if tag == b'cmap'), None)
        if cmap is None:
            return None
        codes, read_any = set(), False
        for i in range(struct.unpack_from('>H', cmap, 2)[0]):
            platform, encoding, offset = struct.unpack_from('>HHI', cmap, 4 + 8 * i)
            if not (platform == 0 or (platform == 3 and encoding in (1, 10))):
                continue
            fmt = struct.unpack_from('>H', cmap, offset)[0]
            if fmt == 4:
                codes |= _format4(cmap, offset)
            elif fmt == 12:
                codes |= _format12(cmap, offset)
            else:
                continue
            read_any = True
        return codes if read_any else None
    except (struct.error, zlib.error, IndexError):
        return None


def _load(path, cache):
    if path not in cache:
        try:
            with open(path, 'rb') as fh:
                data = fh.read()
        except OSError:
            data = None
        cache[path] = (data, read_cmap(data) if data is not None else None)
    return cache[path]


def coverage(html, sheets):
    """None when the page declares no @font-face with a url; else {faces, missing, unverified, trusted, unknown}.
    missing: characters no face can draw (definite). unverified: characters only an unreadable face might draw."""
    faces = font_faces(sheets)
    if not faces:
        return None
    cache = {}
    known, unknown, trusted = [], [], []
    for face in faces:
        if face['path']:
            data, cmap = _load(face['path'], cache)
        else:
            data = face['data']
            cmap = read_cmap(data) if data is not None else None
        if cmap is not None:
            known.append((face, cmap))
        elif data is not None and data[:4] == b'wOF2' and face['declared']:
            known.append((face, None))  # the declared range is the coverage: the browser never uses it outside
            trusted.append(face)
        else:
            unknown.append(face)
    missing, unverified = [], []
    for cp in sorted(drawn_characters(html)):
        if any(in_ranges(cp, f['ranges']) and (cmap is None or cp in cmap) for f, cmap in known):
            continue
        (unverified if any(in_ranges(cp, f['ranges']) for f in unknown) else missing).append(cp)
    return {'faces': faces, 'missing': missing, 'unverified': unverified, 'trusted': trusted, 'unknown': unknown}


def describe(cps, limit=20):
    shown = ', '.join(f"'{chr(c)}' U+{c:04X}" for c in cps[:limit])
    return shown + (f' ほか {len(cps) - limit} 字' if len(cps) > limit else '')


def families(faces, base):
    by_family = {}
    for f in faces:
        where = os.path.relpath(f['path'], base) if f['path'] else ('data:' if f['data'] is not None else f['source'])
        by_family.setdefault(f['family'], []).append(where)
    return ', '.join(f"{fam}（{files[0]}{f' ほか {len(files) - 1} ファイル' if len(files) > 1 else ''}）"
                     for fam, files in by_family.items())


def report(html, sheets, base):
    """-> (results [(ok, label)], uncovered notes [str]) in audit_html's shapes."""
    result = coverage(html, sheets)
    if result is None:
        return [], ['字形: url を持つ @font-face が無いので、本文の文字を照らしていない。描画後の実測が判定する']
    notes = []
    if result['unverified']:
        notes.append('字形: 読めないフォント（' + families(result['unknown'], base) + '）だけが持ちうる文字 '
                     + describe(result['unverified']) + '。描画後の実測が判定する')
    if result['trusted']:
        notes.append(f"字形: woff2 の cmap は読めない（標準ライブラリに Brotli が無い）。{len(result['trusted'])} ファイルは"
                     " unicode-range の宣言で照らした（宣言の中で字が欠けていても、ここでは見えない）")
    if result['missing']:
        label = (f"自前のフォントに無い文字 {len(result['missing'])} 字: {describe(result['missing'])}"
                 f" — 照らしたフォント: {families(result['faces'], base)}。システムのフォントで描かれ、"
                 "描画後の実測で font-fallback になる (font-glyph-coverage)")
        return [(False, label)], notes
    return [(True, '本文の文字を自前のフォントが持つ (font-glyph-coverage)')], notes

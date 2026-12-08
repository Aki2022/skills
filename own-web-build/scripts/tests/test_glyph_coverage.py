"""L1 names the characters of a page that its self-hosted web fonts cannot draw (2026-12-08: an `α` in an LP surfaced
only after the build, as a font-fallback failure of the rendered measurement, without naming the character).

The fonts are built here from bytes (a font with only a cmap table is enough for coverage), so the tests read real
font files through the same path audit_html.audit() takes for every page."""
import re
import struct
import sys
import zlib
from pathlib import Path

SKILLS = Path(__file__).resolve().parents[3]
sys.path.insert(0, str(SKILLS / 'own-web-build/scripts'))
import audit_html  # noqa: E402

MANIFEST = {'coverage': {'uncovered': []}}
LATIN = [ord(c) for c in 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789.,!?']


def cmap_format4(codes):
    codes = sorted(c for c in codes if c < 0xFFFF)
    segs = [(c, c, (i + 1 - c) & 0xFFFF) for i, c in enumerate(codes)] + [(0xFFFF, 0xFFFF, 1)]
    n = len(segs)
    body = struct.pack('>HHHH', 2 * n, 0, 0, 0)
    body += b''.join(struct.pack('>H', e) for _, e, _ in segs) + b'\0\0'
    body += b''.join(struct.pack('>H', s) for s, _, _ in segs)
    body += b''.join(struct.pack('>H', d) for _, _, d in segs)
    body += b''.join(struct.pack('>H', 0) for _ in segs)
    return struct.pack('>HHH', 4, 6 + len(body), 0) + body


def cmap_format12(codes):
    groups = b''.join(struct.pack('>III', c, c, i + 1) for i, c in enumerate(sorted(codes)))
    return struct.pack('>HHIII', 12, 0, 16 + len(groups), 0, len(groups) // 12) + groups


def cmap_table(codes):
    sub4, sub12 = cmap_format4(codes), cmap_format12(codes)
    head = struct.pack('>HH', 0, 2) + struct.pack('>HHI', 3, 1, 20) + struct.pack('>HHI', 3, 10, 20 + len(sub4))
    return head + sub4 + sub12


def sfnt(codes):
    table = cmap_table(codes)
    return struct.pack('>IHHHH', 0x00010000, 1, 16, 0, 0) + struct.pack('>4sIII', b'cmap', 0, 28, len(table)) + table


def woff1(codes):
    table = cmap_table(codes)
    packed = zlib.compress(table)
    header = struct.pack('>4sIIHHIHHIIIII', b'wOFF', 0x00010000, 44 + 20 + len(packed), 1, 0, 12 + 16 + len(table),
                         1, 0, 0, 0, 0, 0, 0)
    return header + struct.pack('>4sIIII', b'cmap', 64, len(packed), len(table), 0) + packed


def page(tmp_path, body, css, name='index.html', head=''):
    path = tmp_path / name
    path.write_text('<!doctype html><html lang="ja"><head><meta name="viewport" content="width=device-width">'
                    '<title>題 Ω</title><style>:focus-visible{outline:2px solid #000}@media(min-width:1px){main{margin:0}}'
                    + css + '</style>' + head + '</head><body><main><h1>Title</h1>' + body + '</main></body></html>',
                    encoding='utf-8')
    return path


def audit(path, capsys):
    ok = audit_html.audit(str(path), MANIFEST)
    return ok, capsys.readouterr().out


def glyph_line(out):
    return [line for line in out.splitlines() if 'font-glyph-coverage' in line]


def test_a_character_the_self_hosted_font_lacks_fails_naming_the_character_and_the_font(tmp_path, capsys):
    (tmp_path / 'brand.ttf').write_bytes(sfnt(LATIN))
    path = page(tmp_path, '<p>Score α 2026</p>', '@font-face{font-family:"Brand Sans";src:url(brand.ttf)}body{font-family:"Brand Sans"}')
    ok, out = audit(path, capsys)
    lines = glyph_line(out)
    assert ok is False and len(lines) == 1 and lines[0].lstrip().startswith('[FAIL]'), out
    assert 'α' in lines[0] and 'U+03B1' in lines[0] and 'Brand Sans' in lines[0], out


def test_a_page_the_font_fully_covers_passes(tmp_path, capsys):
    (tmp_path / 'brand.ttf').write_bytes(sfnt(LATIN))
    path = page(tmp_path, '<p>Score 2026!</p><script>var x = "α";</script><style>p::after{content:"β"}</style>',
                '@font-face{font-family:Brand;src:url(brand.ttf)}')
    ok, out = audit(path, capsys)
    lines = glyph_line(out)
    assert ok is True and len(lines) == 1 and lines[0].lstrip().startswith('[PASS]'), out


def test_the_head_title_is_not_drawn_text(tmp_path, capsys):
    # The <title> above holds 題 and Ω; the browser tab draws it, not the page's web font.
    (tmp_path / 'brand.ttf').write_bytes(sfnt(LATIN))
    ok, out = audit(page(tmp_path, '<p>Score</p>', '@font-face{font-family:Brand;src:url(brand.ttf)}'), capsys)
    assert ok is True, out


def test_woff1_and_supplementary_plane_characters_are_read(tmp_path, capsys):
    rare = 0x20B9F  # 𠮟, outside the BMP: only the format-12 subtable holds it
    (tmp_path / 'brand.woff').write_bytes(woff1(LATIN + [rare]))
    path = page(tmp_path, '<p>Score ' + chr(rare) + '</p>', '@font-face{font-family:Brand;src:url(brand.woff) format("woff")}')
    ok, out = audit(path, capsys)
    assert ok is True, out
    path = page(tmp_path, '<p>Score ' + chr(rare) + ' 叱</p>', '@font-face{font-family:Brand;src:url(brand.woff)}', name='b.html')
    ok, out = audit(path, capsys)
    assert ok is False and 'U+53F1' in glyph_line(out)[0] and 'U+20B9F' not in glyph_line(out)[0], out


def test_unicode_range_subsets_in_a_linked_stylesheet_resolve_against_the_stylesheet(tmp_path, capsys):
    # The trial page's shape: fonts/fonts.css declares woff2 subsets by unicode-range with urls relative to itself.
    # woff2 needs Brotli (not in the standard library), so its cmap is not read: the declared range is the coverage,
    # and a character outside every range is never drawn by that font.
    fonts = tmp_path / 'fonts'
    (fonts / 'jp').mkdir(parents=True)
    (fonts / 'latin.woff2').write_bytes(b'wOF2' + b'\0' * 60)
    (fonts / 'jp' / 'chunk-0.woff2').write_bytes(b'wOF2' + b'\0' * 60)
    (fonts / 'fonts.css').write_text(
        "@font-face{font-family:'Inter';src:url('../fonts/latin.woff2') format('woff2');unicode-range:U+0000-00FF}\n"
        "@font-face{font-family:'Noto Sans JP';src:url(jp/chunk-0.woff2) format('woff2');unicode-range:U+3000-30FF, U+4E??}")
    path = page(tmp_path, '<p>Score スコア 一 α</p>', '', head='<link rel="stylesheet" href="fonts/fonts.css">')
    ok, out = audit(path, capsys)
    lines = glyph_line(out)
    assert ok is False and lines[0].lstrip().startswith('[FAIL]'), out
    assert 'U+03B1' in lines[0] and 'U+30B9' not in lines[0] and 'U+4E00' not in lines[0], out
    assert 'Inter' in lines[0] and 'Noto Sans JP' in lines[0], out
    assert re.search(r'未カバー[^\n]*woff2', out), 'a range taken on trust must be reported as not read:\n' + out


def test_a_font_that_cannot_be_read_never_turns_into_a_pass_or_a_guess(tmp_path, capsys):
    # A woff2 without unicode-range could hold anything: the character is reported as unverified, not failed, not passed.
    (tmp_path / 'brand.woff2').write_bytes(b'wOF2' + b'\0' * 60)
    path = page(tmp_path, '<p>Score α</p>', '@font-face{font-family:Brand;src:url(brand.woff2)}')
    ok, out = audit(path, capsys)
    assert ok is True and not any('[FAIL]' in line for line in glyph_line(out)), out
    assert re.search(r'未カバー[^\n]*U\+03B1', out), out


def test_remote_or_server_rooted_fonts_are_reported_unverified(tmp_path, capsys):
    path = page(tmp_path, '<p>Score α</p>',
                '@font-face{font-family:A;src:url(https://fonts.example/a.woff2)}@font-face{font-family:B;src:url(/b.woff2)}')
    ok, out = audit(path, capsys)
    assert ok is True and not any('[FAIL]' in line for line in glyph_line(out)), out
    assert re.search(r'未カバー[^\n]*U\+03B1', out), out


def test_a_page_without_self_hosted_fonts_is_not_judged_and_says_so(tmp_path, capsys):
    ok, out = audit(page(tmp_path, '<p>Score α</p>', 'body{font-family:sans-serif}'), capsys)
    assert ok is True and not glyph_line(out), out
    assert re.search(r'未カバー[^\n]*字形', out), out

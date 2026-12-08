#!/usr/bin/env python3
"""own-web-build — HTML [自動] Validator.

media/html の type: constraint を機械検証する。LLMの自己申告に頼らず、
生成したHTMLファイルを実際に解析してPASS/FAILを出す。手順10で必ず実行する。

使い方:
    python3 scripts/audit_html.py <file.html> --manifest ux/design/.resolved/web.json [--tailwind tailwind.config.cjs]

終了コード: 全PASSなら0、FAILが1つでもあれば1。
純標準ライブラリのみ（外部依存なし・system python3で動く）。

検証範囲:
  - 完全に機械判定できる構造制約（lang / viewport / landmark / svg-label / focus / img-alt）
  - 本文の文字を自前の web フォント（url を持つ @font-face）が持つか（font-glyph-coverage。glyph_coverage.py）。
    持たない文字は描画後の実測で必ず font-fallback になるので、ここで文字とフォントの名前を挙げて FAIL にする
外部 <link rel="stylesheet"> のローカルCSSも読み、@media/focus を評価する
（実サイトのように CSS を別ファイルに分けても誤検出しない）。
コントラストはここでは判定しない。描画後の実測（own-web-build の measure_render.mjs）だけが持ち、
計算は own-design-author の contrast_kit.mjs の 1 か所にある。以前はここで CSS の文字列から静的に
も測っていて、同じ式が 2 か所にあった（静的な判定は、リテラルの色の組しか読めず、描画後の結果と食い違えた）。
出力には「コントラストは未カバー」と必ず書く。
"""
import argparse
import json
from pathlib import Path
from html.parser import HTMLParser
import os
import re
import sys


sys.path.insert(0, str(Path(__file__).resolve().parents[2] / 'own-design-author/scripts'))
from resolved_contract import load_manifest, check_tailwind, check_asset_exports
import layer_paths
sys.path.insert(0, str(Path(__file__).resolve().parent))
import glyph_coverage


class Targets(HTMLParser):
    def __init__(self):
        super().__init__()
        self.count = 0

    def handle_starttag(self, tag, attrs):
        if tag not in ('html', 'head', 'body', 'meta', 'link', 'title', 'script', 'style'):
            self.count += 1


def _font_faces_only(path):
    """ローカルの CSS が @font-face（と @charset・コメント）だけなら True。読めない・それ以外の規則があれば False。"""
    try:
        css = Path(path).read_text(encoding='utf-8')
    except (OSError, UnicodeDecodeError):
        return False
    css = re.sub(r"/\*.*?\*/", "", css, flags=re.S)
    css = re.sub(r"@charset\s+[^;]*;", "", css, flags=re.I)
    css = re.sub(r"@font-face\s*\{[^{}]*\}", "", css, flags=re.I)
    return not css.strip()


def uses_external_styles(html, base_dir):
    """ページが外のスタイルを読み込むか：<link rel="stylesheet"> か、src に tailwind を含む <script>。
    どちらも無いページは、CSS をページの中にだけ書いていて、Tailwind のビルドを使えない。
    link 先がローカルで、中身が @font-face だけ（自前配信のフォント）なら、外のスタイルに数えない。
    外の URL・読めないファイル・ほかの規則を含むファイルは、Tailwind の出力でありうるので数える。"""
    for tag in re.findall(r"<link\b[^>]*>", html, re.I):
        if not re.search(r'rel\s*=\s*["\']?stylesheet', tag, re.I):
            continue
        m = re.search(r'href\s*=\s*["\']([^"\']+)["\']', tag, re.I)
        href = m.group(1).strip() if m else ''
        if not href or re.match(r"(https?:)?//", href):
            return True
        if not _font_faces_only(os.path.normpath(os.path.join(base_dir, href.split("?", 1)[0].split("#", 1)[0]))):
            return True
    return any(re.search(r'src\s*=\s*["\'][^"\']*tailwind', tag, re.I) for tag in re.findall(r"<script\b[^>]*>", html, re.I))


def load_linked_css(html, base_dir):
    """<link rel="stylesheet" href="..."> のローカルCSSを読み、結合テキストを返す。
    http(s):// や // で始まる外部URLはスキップ（読めないため誤検出しない）。"""
    return "\n".join(css for css, _ in linked_stylesheets(html, base_dir))


def linked_stylesheets(html, base_dir):
    """読めたローカルの stylesheet を (CSS, そのファイルの dir) で返す。CSS の url() はファイルの dir から解く。"""
    sheets = []
    for tag in re.findall(r"<link\b[^>]*>", html, re.I):
        if not re.search(r'rel\s*=\s*["\']?stylesheet', tag, re.I):
            continue
        m = re.search(r'href\s*=\s*["\']([^"\']+)["\']', tag, re.I)
        if not m:
            continue
        href = m.group(1).strip()
        if re.match(r"(https?:)?//", href):
            continue  # 外部CSSは対象外
        href = href.split("?", 1)[0].split("#", 1)[0]
        path = os.path.normpath(os.path.join(base_dir, href))
        try:
            with open(path, encoding="utf-8") as f:
                sheets.append((f.read(), os.path.dirname(path)))
        except (OSError, UnicodeDecodeError):
            continue  # 読めないCSSは黙ってスキップ（[自己点検]に委ねる）
    return sheets


# ---------- structural constraints ----------
def check_structure(html, linked_css=""):
    # html+linkedCSS を結合して評価するもの（focus / @media は外部CSSにあってもOK）
    styles = html + "\n" + linked_css
    res = []
    res.append((bool(re.search(r"<html[^>]*\blang\s*=", html, re.I)),
                "html lang属性 (html-lang)"))
    res.append((bool(re.search(r'<meta[^>]*name\s*=\s*["\']viewport["\']', html, re.I)),
                "viewport meta (html-viewport)"))
    res.append(("<main" in html.lower(), "main ランドマーク (html-semantic)"))
    res.append((bool(re.search(r"<h1[\s>]", html, re.I)), "h1 見出し (html-semantic)"))
    res.append((":focus-visible" in styles or ":focus" in styles,
                "focus 可視化 (html-keyboard)"))

    # img alt
    imgs = re.findall(r"<img\b[^>]*>", html, re.I)
    img_ok = all(re.search(r"\balt\s*=", t, re.I) for t in imgs)
    res.append((img_ok, f"img に alt ({len(imgs)}件) (html-alt)"))

    # svg accessible name: role=img+aria-label OR aria-hidden
    svgs = re.findall(r"<svg\b[^>]*>", html, re.I)
    def svg_ok(t):
        has_label = re.search(r'role\s*=\s*["\']img["\']', t, re.I) and re.search(r"aria-label\s*=", t, re.I)
        hidden = re.search(r'aria-hidden\s*=\s*["\']true["\']', t, re.I)
        return bool(has_label or hidden)
    svg_all = all(svg_ok(t) for t in svgs)
    res.append((svg_all, f"svg にアクセシブル名/aria-hidden ({len(svgs)}件) (html-svg-label)"))

    # responsive hint: at least one media query（外部CSSにあってもOK）
    res.append((bool(re.search(r"@media", styles)), "レスポンシブ @media (html-responsive)"))

    # 情報設計の印（outline がある成果物だけが持つ。D2）は属性だけで、見た目を変えない。CSS が印を選ぶと、
    # 印を付けたり外したりで見た目が変わり、印の付け替えが見た目の差分になる。
    if re.search(r"\bdata-(ia-(section|copy)|dict)\s*=", html):
        css = "\n".join(re.findall(r"<style\b[^>]*>(.*?)</style>", html, re.I | re.S)) + "\n" + linked_css
        styled = sorted(set(re.findall(r"\[\s*(data-(?:ia-[a-z-]+|dict))", css)))
        res.append((not styled, f"情報設計の印にスタイルを当てない{(' ' + str(styled)) if styled else ''} (ia-marks-inert)"))
    return res


def audit(path, manifest):
    with open(path, encoding="utf-8") as f:
        html = f.read()
    base_dir = os.path.dirname(os.path.abspath(path))
    sheets = linked_stylesheets(html, base_dir)
    linked_css = "\n".join(css for css, _ in sheets)
    results = check_structure(html, linked_css)
    inline = [(css, base_dir) for css in re.findall(r"<style\b[^>]*>(.*?)</style>", html, re.I | re.S)]
    glyph_results, glyph_notes = glyph_coverage.report(html, inline + sheets, base_dir)
    results.extend(glyph_results)
    targets = Targets()
    targets.feed(html)
    results.append((targets.count > 0, f"HTML targets: {targets.count}"))

    print(f"\n=== audit: {Path(path).name} ===")
    failed = 0
    for ok, label in results:
        print(f"  [{'PASS' if ok else 'FAIL'}] {label}")
        if not ok:
            failed += 1
    print("  [未カバー] コントラスト: 描画後の実測（measure_render.mjs）だけが判定する。L1 の合格は文字の読みやすさを保証しない")
    print("  [未カバー] computed palette / axe / dynamic themes: L2 required")
    for note in glyph_notes:
        print(f"  [未カバー] {note}")
    for ident in manifest.get("coverage", {}).get("uncovered", []):
        print(f"  [未カバー] {ident}: no executed rule runner")
    print(f"  -> {len(results) - failed}/{len(results)} passed, {failed} failed")
    return failed == 0


def main(argv):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('files', nargs='+')
    parser.add_argument('--manifest', required=True, type=Path)
    parser.add_argument('--tailwind', action='append', type=Path, default=[])
    args = parser.parse_args(argv[1:])
    try:
        # Where the repository is comes from the manifest path text alone, before any file is opened: a repository
        # that moved to a layout this version does not read stops here, even when the manifest is missing.
        repo = layer_paths.repo_from_resolved(args.manifest)
        manifest = load_manifest(args.manifest)
        check_asset_exports(repo, manifest)
        configs = [repo / row['target'] for row in (manifest.get('tailwind_templates') or {}).get('configs', [])]
        configs.extend(args.tailwind)
        if not configs:
            # No project contract is declared: read the configs a build of each audited page can use (its directory
            # and every directory above it up to the repository root), not every config in the repository. A stale
            # config of an unrelated app is that app's drift, not this page's.
            root = repo.resolve()
            seen = set()
            outside = [page for page in args.files if not Path(page).resolve().is_relative_to(root)]
            if outside:
                # Nothing above such a page tells which config its build uses; reading none would pass unchecked.
                print(json.dumps({'exit_code': 2, 'errors': [
                    'page is outside the repository: declare tailwind_templates or pass --tailwind'
                ]}, ensure_ascii=False))
                return 2
            for page in args.files:
                # A page that loads no stylesheet and no Tailwind script cannot use a Tailwind build: a config on its
                # path is not this page's contract. Name it as not checked instead of stopping on another page's drift.
                loads_styles = uses_external_styles(Path(page).read_text(encoding='utf-8'), os.path.dirname(os.path.abspath(page)))
                directory = Path(page).resolve().parent
                while directory.is_relative_to(root):
                    for config in sorted(directory.glob('tailwind.config.*')):
                        if not loads_styles:
                            print(f"[未照合] tailwind config not checked: {config.relative_to(root)} "
                                  f"({Path(page).name} loads no stylesheet other than font faces and no Tailwind script)")
                        elif config.is_file() and config not in seen:
                            seen.add(config)
                            configs.append(config)
                    if directory == root:
                        break
                    directory = directory.parent
        for config in configs:
            check_tailwind(config, manifest, repo=repo)
        all_ok = all([audit(p, manifest) for p in args.files])
    except layer_paths.LayerLayoutError as exc:
        print(json.dumps({'exit_code': 2, 'errors': [str(exc)]}, ensure_ascii=False))
        return 2
    except (OSError, ValueError, KeyError, TypeError) as exc:
        print(json.dumps({'exit_code': 2, 'errors': [type(exc).__name__ + ': invalid or unavailable input']}, ensure_ascii=False))
        return 2
    print("RESULT:", "L1 PASS (L2 required)" if all_ok else "FAIL")
    return 0 if all_ok else 1


if __name__ == '__main__':
    sys.exit(main(sys.argv))

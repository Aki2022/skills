"""Declared measurement hosts: the host rule for Python readers (measurement_hosts.mjs holds the same rule for the renderers).

A page that carries an analytics / tag-manager tag declares the hosts it loads from. One entry is one lowercase bare hostname: no scheme,
path, port, wildcard, IP address or single label. A test keeps this pattern equal to the .mjs one and to own-infoarch-author's direction
schema, so the three never disagree about what a host is.
"""
import re

HOST_PATTERN = '^(?=.{3,253}$)(?:[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\\.)+[a-z](?:[a-z0-9-]{0,61}[a-z0-9])$'
_HOST = re.compile(HOST_PATTERN)


def is_bare_host(value):
    return isinstance(value, str) and _HOST.fullmatch(value) is not None


def host_problem(value):
    """Why a value is not a declarable host, or None. The wording matches measurement_hosts.mjs `hostProblem`."""
    if not isinstance(value, str):return '文字列でない'
    if value == '':return '空'
    if value != value.strip():return '前後に空白がある'
    if re.match(r'^[A-Za-z][A-Za-z0-9+.-]*://', value):return 'スキーム（https:// など）は書かない。ホスト名だけ'
    if re.search(r'[/?#]', value):return 'パス・クエリは書かない。ホスト名だけ'
    if '*' in value:return 'ワイルドカードは使えない。呼ぶホストを 1 つずつ書く'
    if re.search(r':\d*$', value):return 'ポートは書かない。ホスト名だけ'
    if value != value.lower():return '小文字で書く'
    if value.endswith('.'):return '末尾の . は書かない'
    if '.' not in value:return '. を含む完全なホスト名が要る（localhost など 1 語は不可）'
    if re.fullmatch(r'[0-9.]+', value):return 'IP アドレスは宣言できない（ホスト名だけ）'
    if not is_bare_host(value):return 'ホスト名として読めない（小文字の英数字とハイフンの語を . で区切る。日本語ドメインは punycode）'
    return None


def parse_host_list(hosts):
    """A list of hosts (a validation row's `measurement_hosts`) -> the same list. Anything unreadable, empty or repeated is an error that names the entry."""
    if not isinstance(hosts, list) or not hosts:raise ValueError('measurement hosts: the list is empty or not a list')
    for host in hosts:
        problem = host_problem(host)
        if problem:raise ValueError('measurement hosts: ' + (str(host)[:60] or '(empty entry)') + ': ' + problem)
    if len(set(hosts)) != len(hosts):raise ValueError('measurement hosts: a host is repeated (重複)')
    return list(hosts)


def parse_hosts(text):
    """A comma list (`--measurement-hosts a,b`) -> the hosts."""
    if not isinstance(text, str) or not text:raise ValueError('measurement hosts: the list is empty')
    return parse_host_list(text.split(','))

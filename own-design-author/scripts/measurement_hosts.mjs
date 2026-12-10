/** Measurement hosts: the one place that says what a declared measurement host is and how a render answers a request to it.
 *
 * A page that carries an analytics / tag-manager tag declares the hosts it loads from (outline `measurement.hosts`, mirrored into a
 * validation URL row's `measurement_hosts` for the pre-push render). Every rendering path (outline_check's network check, the fixed
 * render's request routing) reads this module, so "what is a host", "what is remote" and "what a declared host is answered with" are
 * one rule. measurement_hosts.py holds the same host rule for the Python readers; a test keeps the two equal.
 *
 * A declared host is exact: one lowercase bare hostname per entry (no scheme, path, port, wildcard, IP address or single label). A
 * wildcard would let any subdomain through; the owner lists each host the tag really calls.
 */

// Lowercase labels of letters, digits and hyphens, at least one dot, the last label starts with a letter (so an IPv4 address and a numeric
// TLD never match). IDN hosts are written in punycode.
export const HOST_PATTERN = '^(?=.{3,253}$)(?:[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\\.)+[a-z](?:[a-z0-9-]{0,61}[a-z0-9])$';
const HOST_RE = new RegExp(HOST_PATTERN);

export const isBareHost = (value) => typeof value === 'string' && HOST_RE.test(value);

/** Why a value is not a declarable host, or null. */
export function hostProblem(value) {
  if (typeof value !== 'string') return '文字列でない';
  if (value === '') return '空';
  if (value !== value.trim()) return '前後に空白がある';
  if (/^[a-z][a-z0-9+.-]*:\/\//i.test(value)) return 'スキーム（https:// など）は書かない。ホスト名だけ';
  if (/[/?#]/.test(value)) return 'パス・クエリは書かない。ホスト名だけ';
  if (value.includes('*')) return 'ワイルドカードは使えない。呼ぶホストを 1 つずつ書く';
  if (/:\d*$/.test(value)) return 'ポートは書かない。ホスト名だけ';
  if (value !== value.toLowerCase()) return '小文字で書く';
  if (value.endsWith('.')) return '末尾の . は書かない';
  if (!value.includes('.')) return '. を含む完全なホスト名が要る（localhost など 1 語は不可）';
  if (/^[0-9.]+$/.test(value)) return 'IP アドレスは宣言できない（ホスト名だけ）';
  if (!isBareHost(value)) return 'ホスト名として読めない（小文字の英数字とハイフンの語を . で区切る。日本語ドメインは punycode）';
  return null;
}

/** The hostname of a remote (http, https, ws, wss) URL, or null for file:, data:, blob:, about: and anything unreadable. */
export function remoteHost(url) {
  try {
    const u = new URL(url);
    return /^(https?|wss?):$/.test(u.protocol) ? u.hostname.toLowerCase() : null;
  } catch { return null; }
}

// A 1x1 transparent GIF: a tracking pixel answered with an empty body would fail the page's images check for a reason that is not the page's.
const PIXEL_GIF = Buffer.from('R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7', 'base64');

/** What a declared host is answered with (never the network): an empty, well-typed body by resource type. `fulfill` options for Playwright. */
export function stubFor(resourceType) {
  const headers = { 'access-control-allow-origin': '*', 'cache-control': 'no-store' };
  const empty = (contentType) => ({ status: 200, headers, contentType, body: '' });
  switch (resourceType) {
    case 'script': return empty('application/javascript');
    case 'document': return empty('text/html');
    case 'stylesheet': return empty('text/css');
    case 'image': return { status: 200, headers, contentType: 'image/gif', body: PIXEL_GIF };
    default: return empty('text/plain');
  }
}

/**
 * One request router for pages that may call declared measurement hosts. `declared` is a Set of hostnames.
 * Returns what to do with `url`: {kind: 'local'} (not remote: leave it to the caller), {kind: 'declared', host} (answer with stubFor and
 * count it), or {kind: 'undeclared', host} (a remote host nobody declared).
 */
export function classify(url, declared) {
  const host = remoteHost(url);
  if (host === null) return { kind: 'local' };
  return declared.has(host) ? { kind: 'declared', host } : { kind: 'undeclared', host };
}

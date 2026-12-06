/** A build folder as a web origin, without a server (`measure_render.mjs --folder <dir> <page>`).
 *
 * The measurement answers every request to FOLDER_ORIGIN from the folder through request interception: no socket is opened,
 * so no port can collide with another site. A `file:` page cannot be measured in the fixed environment, because fonts are
 * matched by origin and URL path; here a font file is accepted by its content instead: its SHA-256 must be one the fixed
 * environment pins (a repository font, or a file a pinned CDN URL names). Its URL decides nothing, so a different file under
 * a pinned URL is rejected, and a copy of a pinned file under any URL is accepted.
 */
import {realpathSync, statSync} from 'node:fs';
import {resolve, relative, isAbsolute, extname, sep} from 'node:path';
import {createHash} from 'node:crypto';

// `.invalid` never resolves (RFC 2606); every request to it is answered before any network lookup.
export const FOLDER_ORIGIN = 'https://build.invalid';

const TYPES = {'.html': 'text/html; charset=utf-8', '.htm': 'text/html; charset=utf-8', '.css': 'text/css; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8', '.mjs': 'text/javascript; charset=utf-8', '.json': 'application/json',
  '.svg': 'image/svg+xml', '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.gif': 'image/gif',
  '.webp': 'image/webp', '.avif': 'image/avif', '.ico': 'image/x-icon', '.txt': 'text/plain; charset=utf-8',
  '.woff2': 'font/woff2', '.woff': 'font/woff', '.ttf': 'font/ttf', '.otf': 'font/otf'};
export const FONT_EXTENSIONS = new Set(['.woff2', '.woff', '.ttf', '.otf']);
export const contentTypeOf = file => TYPES[extname(file).toLowerCase()] || 'application/octet-stream';

export function openFolder(dir) {
  const root = realpathSync(resolve(dir));
  if (!statSync(root).isDirectory()) throw Error('not a folder');
  return root;
}

const inside = (root, file) => { const rel = relative(root, file); return rel !== '..' && !rel.startsWith('..' + sep) && !isAbsolute(rel); };

// The real path of the file a request path names inside the folder, or null: outside the folder (.. and encoded forms,
// symlinks that leave it), missing, or not a regular file. `/` and any path ending in `/` read as index.html.
export function folderFile(root, pathname) {
  let rel;
  try { rel = decodeURIComponent(pathname); } catch { return null; }
  if (rel.includes('\0')) return null;
  if (rel.endsWith('/')) rel += 'index.html';
  const file = resolve(root, '.' + (rel.startsWith('/') ? rel : '/' + rel));
  if (!inside(root, file)) return null;
  try {
    const real = realpathSync(file);
    return inside(root, real) && statSync(real).isFile() ? real : null;
  } catch { return null; }
}

// The pinned SHA-256 these bytes have (a repository font of the environment, or a file a pinned CDN URL names), else null.
export function pinnedDigest(environment, bytes) {
  const digest = createHash('sha256').update(bytes).digest('hex');
  const pinned = new Set([...(environment.fonts || []).map(f => f.sha256), ...Object.values((environment.remote && environment.remote.files) || {})]);
  return pinned.has(digest) ? digest : null;
}

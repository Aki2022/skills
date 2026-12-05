// pw_loader.mjs — Playwright の探し方は 1 つ：own-design-author の playwright_runtime.mjs（sibling の skill と同じ）。
// `auto` を渡すとそれが探す。dir を渡したときはその dir だけを見る。どちらも自動では入れない。
// outline_check.mjs と judging_kit.mjs が使う（同じ探し方・同じ固定環境で描く）。
import { createRequire } from 'node:module';
import { join, resolve } from 'node:path';
import { InputError } from './outline_lib.mjs';
import { layerPath } from '../../own-design-author/scripts/layer_paths.mjs';

export const PW_HELP = '探す順は OWN_PLAYWRIGHT_DIR → project（INFOARCH_PLAYWRIGHT_DIR か実行 dir とその祖先）→ 端末の共通置き場（~/.cache/own-playwright/<版>）。'
  + '入れるのは人が 1 度だけ（own-design-author の playwright_runtime.mjs が、見つからないときに入れるコマンドを出す）。自動では入れない。第 1 引数に auto を渡すとこの順で探す';

export async function loadChromium(pwDir, repoDir) {
  if (pwDir === 'auto') {
    let rt;
    try { rt = await import('../../own-design-author/scripts/playwright_runtime.mjs'); }
    catch (e) { throw new InputError(`playwright_runtime.mjs を読めない（own-design-author が隣に無い）: ${String(e.message).split('\n')[0]}`); }
    const root = process.env.INFOARCH_PLAYWRIGHT_DIR || process.cwd();
    const envFile = layerPath(repoDir ?? root, 'render_environment');
    let found;
    try { found = rt.locatePlaywright({ cwd: root, version: rt.pinnedVersion(envFile) }); }
    catch (e) { throw new InputError(`playwright を見つけられない。${e.message}`); }
    return createRequire(join(found.dir, 'node_modules', '/'))('playwright').chromium;
  }
  try {
    const req = createRequire(join(resolve(pwDir), 'node_modules', '/'));
    return req('playwright').chromium;
  } catch (e) { throw new InputError(`playwright を読めない（${pwDir}/node_modules/playwright）: ${String(e.message).split('\n')[0]}。${PW_HELP}`); }
}

/** Fixed Chromium environment. Uses existing runtime and repo fonts; installs nothing. */
import {readFileSync, realpathSync, writeFileSync, mkdirSync} from 'node:fs';
import {resolve, relative, sep} from 'node:path';
import {createHash} from 'node:crypto';
import os from 'node:os';
import {layerPath,layerRel} from './layer_paths.mjs';
import {FOLDER_ORIGIN,FONT_EXTENSIONS,contentTypeOf,folderFile,pinnedDigest} from './folder_origin.mjs';
import {extname} from 'node:path';
import {classify,stubFor} from './measurement_hosts.mjs';

export const sha = data => createHash('sha256').update(data).digest('hex');
const canonical = value => Array.isArray(value) ? value.map(canonical) :
  value && typeof value === 'object' ? Object.fromEntries(Object.keys(value).sort().map(k=>[k,canonical(value[k])])) : value;
export const digest = value => sha(JSON.stringify(canonical(value)));
const exact = (value,keys) => value && typeof value==='object' && !Array.isArray(value) &&
  Object.keys(value).sort().join(',')===keys.split(',').sort().join(',');

function fingerprint(chromium,playwrightVersion,browser) {
  return {browser_version:browser.version(),browser_sha256:sha(readFileSync(chromium.executablePath())),
    playwright_version:playwrightVersion,node_version:process.version,
    platform:process.platform,arch:process.arch,os_release:os.release(),
    // The raster mode changes pixels, so a pin made under another mode must not match.
    launch_args:FIXED_LAUNCH_ARGS.join(' ')};
}

// GPU raster tiles differ by one level between identical full-page captures on some
// hosts; software raster keeps repeated captures byte-identical. Probe and
// measurement launch the same renderer through this one function.
export const FIXED_LAUNCH_ARGS=Object.freeze(['--disable-gpu-rasterization']);

// Reports and gate errors persist only fixed codes and allow-listed details. Raw
// error text can carry URLs with tokens or local paths that no pattern reliably masks.
const FAILURE_STAGES={navigate:'navigation',assets:'asset-decode',collect:'collect',axe:'axe',
  contrast:'contrast-sampling',images:'image-sampling',evidence:'render-evidence',recheck:'fixed-inputs-changed',
  state:'state-unreachable'};
const FAILURE_DETAILS=[
  [/render did not stabilize within three captures/,'render did not stabilize within three captures','render-unstable'],
  [/visible assets did not become ready/,'visible assets did not become ready within 10 seconds',null],
  [/EncodingError|cannot be decoded/,'a visible image could not be decoded',null],
  [/environment changed/,'fixed rendering environment changed during measurement',null],
  [/fixed runtime mismatch/,'fixed runtime changed during measurement',null],
  [/fonts did not settle/,'a font kept loading past the settle limit (20 seconds)','font-unsettled'],
  [/^state step/,'a declared state step matched no unique element or could not run','state-unreachable'],
];
export function describeRenderFailure(error,stage) {
  const text=String(error&&error.message||error||'');
  const known=FAILURE_DETAILS.find(([pattern])=>pattern.test(text));
  return {code:(known&&known[2])||FAILURE_STAGES[stage]||'render-'+String(stage).replace(/[^a-z-]/g,''),
    message:known?known[1]:'unlisted error; rerun the measurement locally to read it'};
}
// Interaction states: declarative steps only (click/focus/fill/submit on one CSS selector). No code runs from
// the declaration. Each step must match exactly one element; otherwise the state is unreachable, never skipped.
const STATE_ACTIONS=['click','focus','fill','submit'];
export function parseState(text) {
  if(text==null)return null;
  const state=JSON.parse(text);
  const valid=step=>{
    if(!step||typeof step!=='object'||Array.isArray(step))return false;
    const actions=STATE_ACTIONS.filter(a=>a in step);
    if(actions.length!==1||typeof step[actions[0]]!=='string'||!step[actions[0]].trim())return false;
    const keys=Object.keys(step).sort().join(',');
    return actions[0]==='fill'?keys==='fill,value'&&typeof step.value==='string':keys===actions[0];
  };
  if(!exact(state,'name,steps')||typeof state.name!=='string'||!/^[a-z0-9][a-z0-9-]{0,39}$/.test(state.name)||
    !Array.isArray(state.steps)||!state.steps.length||state.steps.length>20||!state.steps.every(valid))throw Error('invalid state');
  return state;
}

export async function applyState(page,state) {
  for(const [index,step] of state.steps.entries()){
    const action=STATE_ACTIONS.find(a=>a in step);
    const unreachable=()=>Object.assign(Error('state step '+(index+1)+' cannot run'),{stateStep:index+1});
    let target,count;
    try{target=page.locator(step[action]);count=await target.count();}catch{throw unreachable();}
    if(count!==1)throw unreachable();
    try{
      if(action==='click')await target.click({timeout:5000});
      else if(action==='focus')await target.focus({timeout:5000});
      else if(action==='fill')await target.fill(step.value,{timeout:5000});
      else {
        const submitted=await target.evaluate(el=>{
          const form=el instanceof HTMLFormElement?el:el.form;
          if(!form)return false;
          const submitter=el!==form&&el.type==='submit'?el:undefined;
          form.requestSubmit(submitter);return true;
        });
        if(!submitted)throw Error('no form');
      }
      await page.waitForLoadState('domcontentloaded');
    }catch{throw unreachable();}
  }
}

export function fixedLaunchOptions(chromium) {
  return {executablePath:chromium.executablePath(),args:[...FIXED_LAUNCH_ARGS]};
}

export async function probe(chromium, playwrightVersion) {
  const browser=await chromium.launch(fixedLaunchOptions(chromium));
  try { return fingerprint(chromium,playwrightVersion,browser); }
  finally { await browser.close(); }
}

// Each way the fixed environment can stop a measurement has its own code and a one-line message (a stopped measurement's
// launcher shows only the last stderr line). The viewports and schemes the caller gives only have to name the same set as the
// environment: every (scheme, viewport) pair is rendered in its own fresh context and judged on its own, so the order changes
// no result, and the run follows the environment's own order (see measure_render.mjs).
export class EnvironmentError extends Error {
  constructor(code,message){super('render-environment '+code+': '+message);this.code=code;}
}
const stop=(code,message)=>{throw new EnvironmentError(code,message);};
const list=values=>values.join(',');

export function loadEnvironment(path,root,widths,schemes) {
  path=resolve(path);root=realpathSync(root);
  const here=layerRel('render_environment');
  // A repository that moved to a layout this version does not read stops here with the layout message, unchanged.
  if(path!==resolve(layerPath(root,'render_environment')))stop('environment-location','the file is not the repository\'s pinned environment ('+here+')');
  let bytes,config;
  try{
    if(realpathSync(path)!==path)stop('environment-location','the environment file is reached through a link; use the file itself ('+here+')');
    bytes=readFileSync(path);config=JSON.parse(bytes);
  }catch(error){
    if(error instanceof EnvironmentError)throw error;
    stop('environment-unreadable','cannot read '+here+' as JSON ('+(error&&error.code?error.code:'not JSON')+')');
  }
  const keys='schema_version,runtime,clock,locale,timezone,device_scale_factor,reduced_motion,viewports,schemes,fonts';
  let remote=null;
  try{remote=config&&config.remote_fonts!==undefined?remoteFonts(config.remote_fonts):null;}
  catch(error){stop('environment-schema','remote_fonts is not a valid pin ('+error.message+')');}
  if(!(exact(config,keys)||(remote&&exact(config,keys+',remote_fonts'))) ||
    config.schema_version!==1 || !exact(config.runtime,'browser_version,browser_sha256,playwright_version,node_version,platform,arch,os_release,launch_args') ||
    Object.values(config.runtime).some(v=>typeof v!=='string'||!v) || !/^[a-f0-9]{64}$/.test(config.runtime.browser_sha256) ||
    typeof config.clock!=='string' || new Date(config.clock).toISOString()!==config.clock ||
    typeof config.locale!=='string'||!config.locale || typeof config.timezone!=='string'||!config.timezone ||
    !Number.isFinite(config.device_scale_factor)||config.device_scale_factor<=0||config.device_scale_factor>4 ||
    config.reduced_motion!=='reduce'|| !Array.isArray(config.viewports)||!config.viewports.length ||
    config.viewports.some(v=>!exact(v,'width,height') || !Number.isInteger(v.width)||v.width<=0||!Number.isInteger(v.height)||v.height<=0)||
    new Set(config.viewports.map(v=>v.width)).size!==config.viewports.length ||
    !Array.isArray(config.schemes)||!config.schemes.length||config.schemes.some(s=>!['light','dark'].includes(s))||new Set(config.schemes).size!==config.schemes.length ||
    !Array.isArray(config.fonts))stop('environment-schema',here+' does not have the pinned shape (schema_version 1: runtime, clock, locale, timezone, device_scale_factor, reduced_motion, viewports, schemes, fonts)');
  const pinned=config.viewports.map(v=>v.width);
  const same=(a,b)=>a.length===b.length&&[...a].sort().every((v,i)=>v===[...b].sort()[i]);
  if(!same(pinned,widths))stop('viewports-mismatch','the environment pins '+list(pinned)+' but --viewports given '+list(widths)+' (the same widths are required, in any order)');
  if(!same(config.schemes,schemes))stop('schemes-mismatch','the environment pins '+list(config.schemes)+' but --schemes given '+list(schemes)+' (the same schemes are required, in any order)');
  if(!(config.fonts.length||remote))stop('fonts-missing',here+' pins no font (fonts is empty and there is no remote_fonts)');
  const fonts=config.fonts.map(font=>{
    if(!exact(font,'path,url_path,family,sha256') || typeof font.path!=='string'||!font.path ||
      font.path.startsWith('/')||font.path.split('/').some(p=>!p||p==='.'||p==='..') ||
      typeof font.url_path!=='string'||!/^\/[A-Za-z0-9_./-]+$/.test(font.url_path) ||
      typeof font.family!=='string'||!font.family || !/^[a-f0-9]{64}$/.test(font.sha256))stop('environment-schema','a fonts entry does not have the pinned shape (path, url_path, family, sha256)');
    try{
      const file=resolve(root,font.path),rel=relative(root,file);
      if(rel.startsWith('..'+sep)||rel==='..'||realpathSync(file)!==file || !/\.(woff2?|ttf|otf)$/.test(file))throw Error('location');
      const bytes=readFileSync(file);
      if(!bytes.length||sha(bytes)!==font.sha256)throw Error('hash');
    }catch{stop('fonts-mismatch','the pinned font '+font.path+' is missing, outside the repository, or its SHA-256 differs from the pin');}
    return {...font,bytes:readFileSync(resolve(root,font.path))};
  });
  if(new Set(fonts.map(f=>f.url_path)).size!==fonts.length)stop('environment-schema','two fonts entries share one url_path');
  return {config,fonts,remote,config_sha256:sha(bytes),root,path};
}

// Fonts a CDN serves (e.g. Google Fonts) are pinned by exact URL and SHA-256, fetched at render time and
// accepted only when the bytes match. Families name the platform font families those files may draw.
function remoteFonts(value) {
  const origin=/^https?:\/\/[^/?#\s]+$/;
  if(!exact(value,'origins,families,files')||!Array.isArray(value.origins)||!value.origins.length||
    value.origins.some(o=>typeof o!=='string'||!origin.test(o))||new Set(value.origins).size!==value.origins.length||
    !Array.isArray(value.families)||!value.families.length||value.families.some(f=>typeof f!=='string'||!f)||
    !value.files||typeof value.files!=='object'||Array.isArray(value.files)||!Object.keys(value.files).length)throw Error('invalid remote fonts');
  for(const [url,digest] of Object.entries(value.files)){
    let parsed;try{parsed=new URL(url);}catch{throw Error('invalid remote font URL');}
    if(!value.origins.includes(parsed.origin)||parsed.href!==url||!/^[a-f0-9]{64}$/.test(digest))throw Error('invalid remote font pin');
  }
  return {origins:value.origins,families:value.families,files:value.files};
}

// One printable line for a fingerprint value: a hash is cut to 12 characters, control characters and line breaks
// become spaces, and a value is cut to 40 characters, so a pin file cannot split or flood the line.
const shown=(key,value)=>{
  const text=value===undefined?'(none)':String(value).replace(/[\u0000-\u001f\u007f]+/g,' ').trim();
  return (key.endsWith('_sha256')?text.slice(0,12):text.slice(0,40))||'(empty)';
};

// Every key whose pinned value differs from the measured one, in fingerprint order. The line names them all, because
// fixing the first one only to meet the next is the slow way to learn what differs.
export function runtimeMismatch(actual,pinned) {
  const keys=[...Object.keys(actual),...Object.keys(pinned||{}).filter(k=>!(k in actual))];
  const different=keys.filter(k=>actual[k]!==(pinned||{})[k]);
  if(!different.length)return null;
  const parts=different.map(k=>k+' expected '+shown(k,(pinned||{})[k])+' actual '+shown(k,actual[k]));
  // The Node that runs this file is the caller's choice (DESIGN_AUDIT_NODE, else the first node on PATH); say which one is needed.
  if(different.includes('node_version'))
    parts.push('to use Node '+shown('node_version',pinned.node_version)+' set DESIGN_AUDIT_NODE to that Node binary');
  return 'fixed runtime mismatch: '+parts.join('; ');
}

export async function verifyRuntime(environment,chromium,playwrightVersion,browser) {
  const actual=fingerprint(chromium,playwrightVersion,browser);
  const mismatch=runtimeMismatch(actual,environment.config.runtime);
  if(mismatch)throw Object.assign(Error(mismatch),{code:'runtime-mismatch'});
  return {runtime:actual,config_sha256:environment.config_sha256,
    fonts:environment.config.fonts,clock:environment.config.clock,
    viewports:environment.config.viewports,schemes:environment.config.schemes,
    device_scale_factor:environment.config.device_scale_factor,reduced_motion:'reduce',
    locale:environment.config.locale,timezone:environment.config.timezone,repeat_equal:null};
}

// Bytes of a pinned remote file that already matched its pin, per URL, for the whole process. Every render of one
// measurement then draws the same verified file, and a CDN that drops one request no longer makes one of the two
// fixed renders fall back to a system font (render-repeat-mismatch at random on pages using Google Fonts).
const verifiedRemote=new Map();
const REMOTE_ATTEMPTS=3;

async function fetchPinned(route,pinned) {
  const known=verifiedRemote.get(route.request().url());
  if(known)return known;
  for(let attempt=0;attempt<REMOTE_ATTEMPTS;attempt++){
    let response,body;
    try{response=await route.fetch();body=await response.body();}catch{response=null;}
    if(response&&response.ok()){
      // A served file that differs from its pin is a change, not a transient failure: never retried into a pass.
      if(sha(body)!==pinned)return null;
      const entry={status:response.status(),headers:response.headers(),body};
      verifiedRemote.set(route.request().url(),entry);
      return entry;
    }
  }
  return null;
}

// measurementHosts (optional): the bare hostnames a page's measurement tag declares (measurement_hosts.mjs). Given, the fixed render keeps the
// network out of the measurement: a declared host is answered with an empty typed stub and counted; any other remote host is aborted and counted
// (the caller fails the run on it). Absent, every remote request behaves exactly as before.
export async function configureFonts(context,environment,url,folder=null,measurementHosts=undefined) {
  // With a folder, the synthetic origin is the page's origin and every request to it is answered from the folder; a font
  // there is accepted by the SHA-256 of its bytes (folder_origin.mjs), never by its URL.
  const origin=folder?FOLDER_ORIGIN:new URL(url).origin;const rejected=[];const used=new Set();const pinnedPaths=folder?new Map():null;
  const declared=measurementHosts?new Set(measurementHosts):null;
  const measurement=declared?{declared:{},undeclared:{}}:null;
  await context.route('**/*',async route=>{
    const request=route.request();const target=new URL(request.url());
    if(folder&&target.origin===origin){
      const file=folderFile(folder,target.pathname);
      if(!file){await route.fulfill({status:404,body:'not found',contentType:'text/plain'});return;}
      const body=readFileSync(file);
      if(request.resourceType()==='font'||FONT_EXTENSIONS.has(extname(file).toLowerCase())){
        const digest=pinnedDigest(environment,body);
        if(!digest){rejected.push({reason:'self-hosted font is not a pinned file'});await route.abort();return;}
        used.add(target.pathname);pinnedPaths.set(target.pathname,{sha256:digest});
      }
      await route.fulfill({status:200,body,contentType:contentTypeOf(file)});return;
    }
    const font=environment.fonts.find(f=>target.origin===origin&&target.pathname===f.url_path);
    const remote=environment.remote;
    if(font) {used.add(font.url_path);await route.fulfill({status:200,body:font.bytes,contentType:'font/'+(font.path.endsWith('woff2')?'woff2':'woff')});}
    else if(remote&&remote.origins.includes(target.origin)){
      // Everything from a pinned font origin must match its pin; nothing from it reaches the page unverified.
      const pinned=remote.files[request.url()];
      const verified=pinned?await fetchPinned(route,pinned):null;
      if(verified){used.add(request.url());await route.fulfill(verified);}
      // A declared CDN origin serves public files, so its URL is kept to find what to re-pin; nothing else is.
      else{rejected.push({reason:pinned?'remote font changed or unavailable':'remote font not pinned',url:request.url()});await route.abort();}
    }
    else if(declared&&classify(request.url(),declared).kind==='declared'){
      const host=target.hostname;measurement.declared[host]=(measurement.declared[host]||0)+1;
      await route.fulfill(stubFor(request.resourceType()));
    }
    else if(request.resourceType()==='font'){rejected.push({reason:'unlisted font request'});await route.abort();}
    else if(declared&&classify(request.url(),declared).kind==='undeclared'&&target.origin!==origin){
      const host=target.hostname;measurement.undeclared[host]=(measurement.undeclared[host]||0)+1;
      await route.abort();
    }
    else await route.continue();
  });
  return {rejected,used,origin,loaded_fonts:[],pinnedPaths,measurement};
}

export async function trackFonts(page,context,requests) {
  const client=await context.newCDPSession(page);requests.client=client;
  client.on('CSS.fontsUpdated',({font})=>{if(font)requests.loaded_fonts.push(font);});
  await client.send('DOM.enable');await client.send('CSS.enable');
}

// Scroll/hit-area measurement can leave Chromium's raster tiles awaiting paint.
// Require two consecutive identical captures in each independent render; never
// choose between the outer repeat runs or tolerate a changing pixel.
// Region captures (image lightness) follow the same rule: a full-page clip resizes the viewport and
// can catch images mid-raster, which made one region's pixels differ between two renders of one page.
export async function stableCapture(page, options={}) {
  let previous;
  for (let sample=0;sample<3;sample++) {
    await page.evaluate(() => new Promise(done => requestAnimationFrame(() => requestAnimationFrame(done))));
    const current=await page.screenshot({animations:'disabled',caret:'hide',...options});
    if(previous && sha(previous)===sha(current))return current;
    previous=current;
  }
  // The code lets callers fail on it instead of folding it into an ordinary unmeasured warning.
  throw Object.assign(Error('render did not stabilize within three captures'),{code:'render-unstable'});
}

async function stableScreenshot(page) {
  return stableCapture(page, {fullPage:true});
}

// document.fonts.ready resolves for the faces loading at that moment; a face that starts later (text laid out
// later, a narrow viewport's reflow) can still be loading when glyphs are read, and font-display:swap text is
// then drawn in a system font in some renders only. Wait until no face is loading, twice in a row.
export async function settleFonts(page) {
  const settled=await page.evaluate(async()=>{
    const idle=()=>document.fonts.status==='loaded'&&[...document.fonts].every(f=>f.status!=='loading');
    const pause=ms=>new Promise(r=>setTimeout(r,ms));
    let quiet=0;
    for(let i=0;i<100;i++){
      await Promise.race([document.fonts.ready,pause(100)]);
      await new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)));
      await pause(100);
      if(idle()){if(++quiet>=2)return true;}else quiet=0;
    }
    return false;
  });
  if(!settled)throw Error('fonts did not settle within 20 seconds');
}

export async function renderEvidence(page,context,environment,requests) {
  await settleFonts(page);
  const client=requests.client;
  let glyphs=0;const fallback=new Set();const used=new Set();
  try {
    const {root}=await client.send('DOM.getDocument');
    const {nodeIds}=await client.send('DOM.querySelectorAll',{nodeId:root.nodeId,selector:'body,body *'});
    for(const nodeId of nodeIds){
      const {computedStyle}=await client.send('CSS.getComputedStyleForNode',{nodeId});
      const style=Object.fromEntries(computedStyle.map(p=>[p.name,p.value]));
      if(style.display==='none'||style.visibility==='hidden'||style.opacity==='0')continue;
      try{const {model}=await client.send('DOM.getBoxModel',{nodeId});if(model.width<=0||model.height<=0)continue;}catch{continue;}
      const {fonts}=await client.send('CSS.getPlatformFontsForNode',{nodeId});
      for(const font of fonts){
        if(font.glyphCount<=0)continue;
        glyphs+=font.glyphCount;used.add(font.familyName);
        if(!font.isCustomFont || !(environment.fonts.some(f=>f.family===font.familyName)||
          (environment.remote&&environment.remote.families.includes(font.familyName))))fallback.add(font.familyName);
      }
    }
  } finally {await client.detach();}
  const actual=await page.evaluate(()=>({clock:new Date().toISOString(),dpr:devicePixelRatio,
    reduced_motion:matchMedia('(prefers-reduced-motion: reduce)').matches,
    viewport:{width:innerWidth,height:innerHeight},locale:navigator.language,
    timezone:Intl.DateTimeFormat().resolvedOptions().timeZone}));
  const sources=[];
  for(const family of used){
    const loaded=requests.loaded_fonts.filter(f=>f.platformFontFamily===family);
    let bound=false;
    for(const font of loaded){
      const src=typeof font.src==='string'?font.src:'';
      const urls=/^https?:\/\/[^\s]+$/.test(src)?[src]:[...src.matchAll(/url\(\s*(['"]?)(.*?)\1\s*\)/g)].map(m=>m[2]);
      const registered=urls.map(u=>{try{
        const url=new URL(u,requests.origin);
        const pinned=environment.remote&&environment.remote.files[url.href];
        // A folder's fonts are bound by the digest recorded when the file was served; a URL path names nothing there.
        if(requests.pinnedPaths)return url.origin===requests.origin&&requests.pinnedPaths.get(url.pathname)||null;
        return environment.fonts.find(f=>url.origin===requests.origin&&url.pathname===f.url_path)||(pinned?{sha256:pinned}:null);
      }catch{return null;}});
      if(urls.length&&!/local\(/i.test(font.src)&&registered.every(Boolean)){
        bound=true;sources.push({family,sha256s:[...new Set(registered.map(f=>f.sha256))].sort()});
      }else fallback.add('unbound custom font: '+family);
    }
    if(!bound)fallback.add('unbound custom font: '+family);
  }
  if(!glyphs||!requests.used.size)fallback.add('no pinned font glyphs');
  return {font_glyphs:glyphs,fonts:[...used].sort(),font_sources:[...new Map(sources.map(s=>[digest(s),s])).values()].sort((a,b)=>digest(a).localeCompare(digest(b))),fallbacks:[...fallback].sort(),
    rejected_font_requests:requests.rejected.length,
    rejected_fonts:[...new Map(requests.rejected.map(r=>[JSON.stringify(r),r])).values()].sort((a,b)=>JSON.stringify(a).localeCompare(JSON.stringify(b))),...actual,
    stable_capture:true,screenshot_sha256:keepScreenshot(await stableScreenshot(page))};
}

// The AFM stage judges the same stable capture L2 measured; it is stored by content hash only.
function keepScreenshot(png) {
  const digest=sha(png);const dir=process.env.DESIGN_SCREENSHOT_DIR;
  if(dir){mkdirSync(dir,{recursive:true});writeFileSync(resolve(dir,digest+'.png'),png);}
  return digest;
}

// What differed between the two renders of a pair, kept small and free of page text: a path is the key path of a
// differing leaf (a key is cut to 40 characters and loses control characters), a leaf value is shown only as a
// 12-character digest, and only a screenshot hash (already a hash) is shown as it is. Up to 20 paths per pair and 20
// pairs are listed; the rest are counted. A random red leaves this behind because the per-target report is deleted
// before the next run.
const DIFF_PATHS=20,DIFF_PAIRS=20,SEGMENT_LIMIT=40;
const SHOT_PATH='render_evidence.screenshot_sha256',HEX64=/^[a-f0-9]{64}$/;
const plain = value => value!==null&&typeof value==='object'&&!Array.isArray(value);
const same = (a,b) => digest({v:a})===digest({v:b});
const shownValue = value => value===undefined?'(absent)':digest({v:value}).slice(0,12);
const segment = key => String(key).replace(/[^\x21-\x7e]+/g,'').slice(0,SEGMENT_LIMIT)||'(empty)';

// Every differing leaf path of two values, in key order. A key present in one render only, a different array length
// and a different type are paths too; equal subtrees are skipped whole.
function differingPaths(a,b,path,found) {
  if(same(a,b))return;
  if(plain(a)&&plain(b)){
    for(const key of [...new Set([...Object.keys(a),...Object.keys(b)])].sort())
      differingPaths(a[key],b[key],path?path+'.'+segment(key):segment(key),found);
  }else if(Array.isArray(a)&&Array.isArray(b)){
    if(a.length!==b.length)found.push({path:path+'.length',first:shownValue(a.length),second:shownValue(b.length)});
    for(let i=0;i<Math.min(a.length,b.length);i++)differingPaths(a[i],b[i],path+'['+i+']',found);
  }else{
    const shot=path===SHOT_PATH&&HEX64.test(a)&&HEX64.test(b);
    found.push({path,first:shot?a:shownValue(a),second:shot?b:shownValue(b)});
  }
}

// Rows are paired by position, as the equality check always did. `rows` is set when the two renders did not produce the
// same number of rows (or none), which no per-pair diff can show.
export function repeatDiff(first,second) {
  const normalized = row => {const {repeat,...rest}=row;return rest;};
  const pairs=[];
  for(let i=0;i<Math.min(first.length,second.length);i++){
    const a=normalized(first[i]),b=normalized(second[i]);
    if(same(a,b))continue;
    const found=[];differingPaths(a,b,'',found);
    const shots=[a.render_evidence?.screenshot_sha256,b.render_evidence?.screenshot_sha256];
    pairs.push({scheme:segment(first[i].scheme),width:Number.isInteger(first[i].width)?first[i].width:segment(first[i].width),
      paths:found.slice(0,DIFF_PATHS),more:Math.max(0,found.length-DIFF_PATHS),
      ...(shots.every(s=>HEX64.test(s))?{screenshots:shots}:{})});
  }
  return {pairs:pairs.slice(0,DIFF_PAIRS),more_pairs:Math.max(0,pairs.length-DIFF_PAIRS),
    rows:first.length>0&&first.length===second.length?null:{first:first.length,second:second.length}};
}

export function compareRepeats(report) {
  const first=report.runs.filter(r=>r.repeat===0),second=report.runs.filter(r=>r.repeat===1);
  const diff=repeatDiff(first,second);
  const equal=first.length>0&&first.length===second.length&&!diff.pairs.length;
  report.environment.repeat_equal=equal;
  if(!equal){
    report.uncovered.push('render-repeat-mismatch');
    report.failures.push({id:'non-deterministic-render',pairs:diff.pairs,...(diff.more_pairs?{more_pairs:diff.more_pairs}:{}),
      ...(diff.rows?{rows:diff.rows}:{})});
  }
  return equal;
}

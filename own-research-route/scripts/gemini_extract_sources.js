() => {
  const btns = [...document.querySelectorAll('button')];
  const lab = x => (x.getAttribute('aria-label') || '') + ' ' + (x.innerText || '');
  const b1 = btns.find(x => lab(x).includes('レポートに使用されているソース'));
  const b2 = btns.find(x => lab(x).includes('参照されたものの使用されなかったソース'));
  if (!b1) return JSON.stringify({error: 'used-sources button not found'});
  let box = b1.parentElement; let hops = 0;
  while (box && !(box.querySelector('a[href]') && (!b2 || box.contains(b2))) && hops < 6) { box = box.parentElement; hops++; }
  const after = (a, b) => !!(a.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_FOLLOWING);
  const links = [...box.querySelectorAll('a[href]')].filter(a => after(b1, a));
  const row = a => ({url: a.href, text: (a.innerText || a.textContent).replace(/\s*\n\s*/g, ' | ').replace(/ \| 新しいウィンドウで開く$/, '').trim(), visible: a.offsetParent !== null});
  const used = links.filter(a => !b2 || after(a, b2)).map(row);
  const unused = b2 ? links.filter(a => after(b2, a)).map(row) : [];
  return JSON.stringify({url: location.href, hops, usedExpanded: b1.getAttribute('aria-expanded'), unusedExpanded: b2 ? b2.getAttribute('aria-expanded') : null, used, unused});
}

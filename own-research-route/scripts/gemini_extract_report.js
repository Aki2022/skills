() => {
  // Gemini Deep Research のレポートのパネルから本文を Markdown にして返す（2026-12-13 の画面で確かめた形）。
  // playwright-cli eval "$(cat gemini_extract_report.js)" で使う。画面が変わって読めなければ error を返す。
  const title = [...document.querySelectorAll('h1')].filter(h => h.innerText.trim() !== 'Gemini との会話')[0];
  if (!title) return JSON.stringify({error: 'no report h1'});
  const body = title.parentElement;
  const cell = c => c.innerText.replace(/\s*\n\s*/g, ' ').replace(/\|/g, '\\|').trim();
  const out = [];
  const walk = el => {
    for (const n of el.children) {
      const t = n.tagName;
      if (/^H[1-6]$/.test(t)) out.push('#'.repeat(+t[1]) + ' ' + n.innerText.trim());
      else if (t === 'P') out.push(n.innerText.trim());
      else if (t === 'UL' || t === 'OL') { [...n.querySelectorAll(':scope > li')].forEach((li, i) => out.push((t === 'OL' ? (i + 1) + '. ' : '- ') + li.innerText.trim())); }
      else if (t === 'TABLE') { const rows = [...n.querySelectorAll('tr')]; rows.forEach((r, i) => { const cs = [...r.children].map(cell); out.push('| ' + cs.join(' | ') + ' |'); if (i === 0) out.push('|' + cs.map(() => ' --- ').join('|') + '|'); }); }
      else if (t === 'PRE') out.push('```\n' + n.innerText + '\n```');
      else if (n.querySelector('h1,h2,h3,h4,p,table,ul,ol,pre')) walk(n);
      else if (n.innerText && n.innerText.trim()) out.push(n.innerText.trim());
    }
  };
  walk(body);
  return JSON.stringify({url: location.href, md: out.join('\n\n')});
}

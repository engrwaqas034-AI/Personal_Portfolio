const { chromium } = require('playwright');
(async () => {
  const b = await chromium.launch(); const p = await b.newPage({ viewport: { width: 1280, height: 720 } });
  const errs = []; p.on('pageerror', e => errs.push(e.message)); p.on('requestfailed', r => errs.push('FAIL ' + r.url()));
  await p.goto('file://' + __dirname + '/bim.html', { waitUntil: 'networkidle' });
  await p.evaluate(() => document.fonts.ready);
  const fonts = await p.evaluate(() => ['Cinzel', 'Instrument Serif', 'Inter'].map(f => f + ':' + document.fonts.check(`16px "${f}"`)));
  const n = await p.$$eval('.slide', s => s.length);
  // overflow check: any element extending beyond its slide or text overflowing cards
  const issues = await p.evaluate(() => { const out = []; document.querySelectorAll('.slide').forEach((s, i) => { const r = s.getBoundingClientRect(); s.querySelectorAll('*').forEach(e => { const q = e.getBoundingClientRect(); if (q.width && (q.bottom > r.bottom + 1 || q.right > r.right + 1) && !e.classList.contains('halo') && !e.classList.contains('me')) out.push(`slide ${i + 1}: <${e.tagName.toLowerCase()} class="${e.className}"> bottom ${Math.round(q.bottom - r.top)} right ${Math.round(q.right - r.left)}`); }); const c = s.querySelector('.content'); if (c && c.scrollHeight > c.clientHeight + 2) out.push(`slide ${i + 1}: content overflows by ${c.scrollHeight - c.clientHeight}px`); s.querySelectorAll('.card, .fr, .sk, .content > div').forEach(e => { if (e.scrollHeight > e.clientHeight + 2) out.push(`slide ${i + 1}: ${e.className || e.tagName} inner overflow ${e.scrollHeight - e.clientHeight}`); }); }); return out; });
  console.log('slides', n, fonts, 'errors', errs); console.log(issues.slice(0, 40).join('\n'));
  for (let i = 0; i < n; i++) { const s = (await p.$$('.slide'))[i]; await s.screenshot({ path: `shot-${String(i + 1).padStart(2, '0')}.png` }); }
  await p.pdf({ path: 'Engr_Muhammad_Waqas_BIM_Portfolio.pdf', width: '1280px', height: '720px', printBackground: true, preferCSSPageSize: true });
  await b.close();
})();

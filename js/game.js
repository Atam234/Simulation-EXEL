/* Ang laro: kuwento, mga gawain, bituin, tindahan, pag-save at pag-download. */
{
  const $ = id => document.getElementById(id), KEY = 'tindahan-excel-v1';
  const LV = [[0, 'Baguhan'], [6, 'Katulong sa tindahan'], [15, 'Tagatala'], [24, 'Tagakuwenta'], [33, 'Tagasuri'], [39, 'Boss ng tindahan']];
  let G = { stars: {}, cur: 0, work: null, free: null }, done = [], hint = 0, used = 0, note = '';
  const M = () => MISSIONS[G.cur];

  /* `B2` → pindutang cell; `=...` → code; lahat ay text, hindi HTML */
  function rich(el, s) {
    s.split('`').forEach((p, i) => {
      if (!(i % 2)) return el.append(p);
      const cell = /^[A-L]\d+(:[A-L]\d+)?$/.test(p), x = document.createElement(cell ? 'button' : 'code');
      x.textContent = p; if (cell) { x.type = 'button'; x.className = 'cell'; x.onpointerdown = e => e.preventDefault(); x.onclick = () => { Sheet.select(p); Sheet.focus(); $('xl').scrollIntoView({ block: 'nearest' }); }; } el.append(x);
    }); return el;
  }
  const mk = (tag, cls, txt) => { const e = document.createElement(tag); if (cls) e.className = cls; if (txt) rich(e, txt); return e; };
  const btn = (txt, fn, go) => { const b = mk('button', 'btn' + (go ? ' go' : ''), txt); b.type = 'button'; b.onclick = fn; return b; };
  const save = () => { try { localStorage.setItem(KEY, JSON.stringify(G)); } catch {} };
  const total = () => Object.values(G.stars).reduce((a, b) => a + b, 0);

  function open(i, keep) {
    G.cur = i; hint = 0; note = '';
    const w = keep && G.work?.id === i ? G.work : null; done = w ? w.done : []; used = w ? w.used : 0;
    $('book').textContent = i < 0 ? 'Malayang papel.xlsx' : `Tindahan - ${M().skill}.xlsx`; Sheet.tab('home');
    Sheet.load(i < 0 ? G.free || { cells: {} } : w ? w.S : M().sheet);
    if (i >= 0) G.work = { id: i, S: Sheet.state(), done, used }; else G.free = Sheet.state();
    save(); draw();
  }
  let last = '';
  function changed() {
    if (G.cur < 0) { G.free = Sheet.state(); return save(); }
    const ts = M().tasks, before = done.length; let msg = '';
    ts.forEach((t, i) => {
      if (done.includes(i)) return;
      const first = ts.findIndex((_, k) => !done.includes(k)) === i;
      let r = false; try { r = t.c(Sheet.g); } catch (e) { console.error(e); }
      if (r === true) { done.push(i); } else if (first && r?.msg) msg = r.msg;
    });
    G.work = { id: G.cur, S: Sheet.state(), done, used };
    if (done.length !== before) { hint = 0; if (done.length === ts.length) G.stars[G.cur] = Math.max(G.stars[G.cur] || 0, Math.max(1, 3 - used)); }
    note = msg; save(); const sig = done.join() + '|' + msg; if (sig !== last || done.length !== before) { last = sig; draw(done.length === ts.length && done.length !== before); }
  }
  function glow(cmd) {
    document.querySelectorAll('.glow').forEach(b => b.classList.remove('glow')); if (!cmd) return;
    const b = document.querySelector(`[data-cmd=${cmd}]`); Sheet.tab(b.closest('[data-pane]').dataset.pane); b.classList.add('glow'); b.scrollIntoView({ block: 'nearest', inline: 'center' });
  }
  const NEXT = () => MISSIONS.findIndex((_, i) => i > G.cur && !G.stars[i]) + 1 || G.cur + 2;
  function draw(win) {
    drawTop(); const el = $('mission'); el.innerHTML = ''; glow();
    if (G.cur < 0) {
      el.append(mk('p', 'skill', 'Walang misyon'), mk('h2', '', 'Malayang papel'), mk('p', '', 'Gumawa ng sarili mong sheet. Subukan ang budget ng pamilya, grades, o listahan ng gastos. Kusa itong nase-save sa browser na ito.'));
      const u = mk('ol'); ['Isulat ang mga pangalan sa column A at mga halaga sa column B.', 'Kunin ang kabuuan gamit ang AutoSum.', 'Gumawa ng chart sa Insert tab.', 'I-download ang file at buksan sa totoong Excel.'].forEach(t => { const l = mk('li', 'now'); l.append(mk('span', '', '•'), mk('span', '', t)); u.append(l); }); el.append(u);
      const r = mk('div', 'row'); r.append(btn('Burahin ang laman', () => { G.free = null; open(-1); })); el.append(r); return;
    }
    const m = M(), all = done.length === m.tasks.length;
    el.append(mk('p', 'skill', (G.cur === 12 ? 'Huling hamon: ' : `Araw ${G.cur + 1}: `) + m.skill), mk('h2', '', m.t));
    if (all) {
      const s = Math.max(1, 3 - used); el.append(mk('p', 'big', '★'.repeat(s) + '☆'.repeat(3 - s)), mk('p', '', m.wakas(Sheet.g)));
      const w = mk('div', 'why'), a = mk('p'), b = mk('p'); a.append(mk('b', '', 'Saan mo ito magagamit'), m.trabaho); b.append(mk('b', '', 'Shortcut na tandaan'), mk('code', '', m.key[0]), ' ' + m.key[1]); w.append(a, b); el.append(w);
      if (s < 3) el.append(mk('p', 'hint', 'Ulitin nang hindi tinitingnan ang sagot para makuha ang tatlong bituin.'));
      const r = mk('div', 'row'), n = NEXT(); r.append(n <= MISSIONS.length ? btn('Susunod na araw', () => { open(n - 1); el.scrollIntoView({ block: 'nearest' }); }, true) : btn('Malayang papel', () => open(-1), true), btn('Ulitin', () => open(G.cur))); el.append(r);
      if (win) el.scrollIntoView({ block: 'nearest' }); return;
    }
    el.append(mk('p', '', m.kwento));
    const w = mk('div', 'why'), a = mk('p'), b = mk('p'); a.append(mk('b', '', 'Para saan ito')); rich(a, m.para); b.append(mk('b', '', 'Bakit ito ang gagamitin')); rich(b, m.bakit); w.append(a, b); el.append(w);
    if (m.note) { const n = mk('div', 'note'); m.note.forEach(x => n.append(mk('span', '', x))); el.append(n); }
    const now = m.tasks.findIndex((_, i) => !done.includes(i)), ol = mk('ol');
    m.tasks.forEach((t, i) => {
      const ok = done.includes(i), li = mk('li', ok ? 'ok' : i === now ? 'now' : ''), d = mk('div', '', t.t), k = mk('span', 'tick', ok ? '✓' : ''); li.append(k, d); ol.append(li);
      if (i !== now) return;
      if (note) d.append(mk('p', 'msg', note));
      if (hint > 0) d.append(mk('p', 'hint', t.h)); if (hint > 1) { const p = mk('p', 'hint', 'Sagot: '); p.append(mk('code', '', t.a)); d.append(p); }
      if (hint > 0) glow(t.glow);
      const r = mk('div', 'row'); if (hint < 1) r.append(btn('Pahiwatig', () => { hint = 1; draw(); }));
      if (hint === 1) r.append(btn('Ipakita ang sagot (bawas 1 bituin)', () => { hint = 2; used++; G.work.used = used; save(); draw(); })); r.append(btn('Ulitin ang araw', () => open(G.cur))); d.append(r);
    });
    el.append(ol);
  }
  function drawTop() {
    const n = total(), lv = LV.filter(x => n >= x[0]).at(-1); $('level').textContent = lv[1]; $('stars').textContent = `${n} sa ${MISSIONS.length * 3} bituin`;
    const nav = $('days'), x = nav.scrollLeft; nav.innerHTML = '';
    [...MISSIONS.keys(), -1].forEach(i => { const b = document.createElement('button'); b.type = 'button'; b.textContent = i < 0 ? 'Malayang papel' : `${i === 12 ? 'Pista' : 'Araw ' + (i + 1)} `; if (G.stars[i]) { const s = document.createElement('small'); s.textContent = '★'.repeat(G.stars[i]); b.append(s); } if (i >= 0) b.title = MISSIONS[i].skill; b.setAttribute('aria-current', i === G.cur); b.onclick = () => i !== G.cur && open(i, true); nav.append(b); });
    nav.scrollLeft = x; const c = nav.querySelector('[aria-current=true]'); if (c.offsetLeft - nav.offsetLeft < nav.scrollLeft || c.offsetLeft - nav.offsetLeft + c.offsetWidth > nav.scrollLeft + nav.clientWidth) nav.scrollLeft = c.offsetLeft - nav.offsetLeft - 60;
    store(Object.keys(G.stars).length);
  }
  /* Tindahan: may bagong paninda sa bawat natapos na misyon */
  function store(n) {
    const can = (x, y, c) => `<path d="M${x} ${y - 24}h17v24h-17z" fill="${c}"/><path d="M${x + 11} ${y - 24}h6v24h-6z" fill="#000" opacity=".16"/><path d="M${x} ${y - 16}h17v8h-17z" fill="#fff" opacity=".85"/>`;
    const bot = (x, y, c) => `<path d="M${x + 4} ${y - 34}h6v9q4 3 4 8v17h-14v-17q0-5 4-8z" fill="${c}"/><path d="M${x + 9} ${y - 25}q5 3 5 8v17h-5z" fill="#000" opacity=".18"/><path d="M${x + 3.500} ${y - 37}h7v4h-7z" fill="#ffd02e"/>`;
    const egg = (x, y) => [0, 11, 22].map(d => `<ellipse cx="${x + 6 + d}" cy="${y - 8}" rx="5.500" ry="7" fill="#fbe3c4"/>`).join('') + `<path d="M${x - 1} ${y - 7}h36l-3 7h-30z" fill="#8c7a93"/>`;
    const box = (x, y, c) => `<path d="M${x} ${y - 28}h22v28h-22z" fill="${c}"/><path d="M${x + 16} ${y - 28}h6v28h-6z" fill="#000" opacity=".15"/><circle cx="${x + 9}" cy="${y - 14}" r="6" fill="#fff"/>`;
    const goods = [egg(196, 100), can(236, 100, '#e4572e') + can(255, 100, '#e4572e'), can(274, 100, '#2f6fed') + can(293, 100, '#2f6fed'), bot(316, 100, '#6b3514') + bot(333, 100, '#6b3514'), bot(352, 100, '#1b9aaa') + bot(369, 100, '#1b9aaa'), box(196, 148, '#8a3ffc'), box(221, 148, '#00a37a'), box(246, 148, '#e4572e'),
      `<path d="M440 74q-13 22 2 36q3-16 8-34zM448 74q0 26 13 34q1-18-5-36z" fill="#ffb800"/><path d="M444 60h8v16h-10z" fill="#6b7a1a"/>`,
      Array.from({ length: 5 }, (_, i) => `<path d="M${150} ${66 + i * 15}h20v13h-20z" fill="${i % 2 ? '#fff' : '#ff7a59'}"/>`).join(''), Array.from({ length: 5 }, (_, i) => `<path d="M${404} ${66 + i * 15}h20v13h-20z" fill="${i % 2 ? '#fff' : '#35c4b5'}"/>`).join(''),
      `<path d="M70 118h44l-5 58h-34z" fill="#a9743c"/><path d="M70 118q22-20 44 0z" fill="#fff"/><path d="M98 118h16l-5 58h-13z" fill="#000" opacity=".15"/>`,
      Array.from({ length: 14 }, (_, i) => `<path d="M${i * 40} ${3 + Math.sin(i / 13 * Math.PI) * 9}h26l-13 20z" fill="${['#e4572e', '#2f6fed', '#fff', '#00a37a'][i % 4]}"/>`).join('')];
    const s = Array.from({ length: 8 }, (_, i) => `<path d="M${136 + i * 38} 28h38l${(i - 3.5) * 2.4 + 1} 28q-20 14-40 0z" fill="${i % 2 ? '#fff' : '#d3222f'}"/>`).join('');
    $('store').innerHTML = `<path d="M0 190V96q60-26 130-10h330q50-20 100 4v100z" fill="var(--teal)" opacity=".28"/><path d="M0 176h560v14H0z" fill="var(--red)"/>
      <path d="M140 40h300v136H140z" fill="#0c8595"/><path d="M400 40h40v136h-40z" fill="#000" opacity=".14"/><path d="M182 58h212v92H182z" fill="#3b1c4a"/><path d="M182 100h212v4H182z" fill="#c98b4a"/>
      ${goods.slice(0, 5).join('').length && goods.slice(0, Math.min(n, 5)).join('')}
      <g><path d="M322 150q0-26 28-26t28 26z" fill="#ff5d8f"/><path d="M344 116h12v12h-12z" fill="#b9754a"/><circle cx="350" cy="94" r="0"/></g>
      <g transform="translate(0 6)"><circle cx="350" cy="106" r="15" fill="#c98658"/><path d="M334 106q0-19 16-19t16 19q-5-10-16-10t-16 10z" fill="#33203c"/><circle cx="350" cy="85" r="6" fill="#33203c"/><path d="M344 111q6 6 12 0" fill="none" stroke="#5a2b1c" stroke-width="2" stroke-linecap="round"/><circle cx="345" cy="105" r="1.600" fill="#2a1420"/><circle cx="355" cy="105" r="1.600" fill="#2a1420"/></g>
      ${goods.slice(5, Math.min(n, 8)).join('')}
      <path d="M172 148h232v10H172z" fill="#e0a45c"/><path d="M172 158h232v4H172z" fill="#000" opacity=".25"/>${goods.slice(8, Math.max(8, Math.min(n, 12))).join('')}${s}
      ${n > 12 ? goods[12] : ''}<path d="M196 6h188v26H196z" fill="#fff"/><text x="290" y="26" text-anchor="middle" font-family="Lilita One,sans-serif" font-size="19" fill="#0c6472">Aling Nena Store</text>`;
  }
  /* Ribbon: kapareho ng mga tab ng Excel ang kinalalagyan ng mga pindutan */
  const ic = d => `<svg viewBox="0 0 20 20"><path d="${d}"/></svg>`;
  const RB = {
    home: ['Home', ['undo', ic('M7 4L3 8l4 4M3 8h9a4 4 0 010 8H8'), 'Undo'], ['redo', ic('M13 4l4 4-4 4M17 8H8a4 4 0 000 8h4'), 'Redo'], 0, ['cut', ic('M5 3l9 11M15 3L6 14M5 14a2 2 0 100 4 2 2 0 000-4M15 14a2 2 0 100 4 2 2 0 000-4'), 'Cut'], ['copy', ic('M7 7h10v10H7zM13 7V3H3v10h4'), 'Copy'], ['paste', ic('M5 4h10v14H5zM8 2h4v4H8z'), 'Paste'], 0, ['bold', '<b>B</b>', 'Bold'], ['italic', '<i>I</i>', 'Italic'], ['fill', ic('M9 3l7 7-6 6-6-6zM17 13q2 3 0 4-2-1 0-4'), 'Fill Color'], 0, ['cur', '₱', 'Currency'], ['pct', '%', 'Percent'], 0, ['cf', ic('M3 3h14v14H3zM3 8h14M3 12h14M8 3v14'), 'Conditional Formatting'], ['sum', 'Σ', 'AutoSum'], ['filldown', ic('M4 3h12M10 6v11M6 13l4 4 4-4'), 'Fill Down'], 0, ['left', ic('M3 4h14M3 8h8M3 12h14M3 16h8'), 'Left'], ['center', ic('M3 4h14M6 8h8M3 12h14M6 16h8'), 'Center'], ['right', ic('M3 4h14M9 8h8M3 12h14M9 16h8'), 'Right'], ['comma', ',', 'Comma'], ['decup', '.00', 'More dec.'], ['decdn', '.0', 'Less dec.'], ['general', '123', 'General']],
    insert: ['Insert', ['bar', ic('M3 17h14M5 17V9M10 17V4M15 17v-6'), 'Column'], ['line', ic('M3 15l5-6 4 3 5-8'), 'Line'], ['pie', ic('M10 3a7 7 0 107 7h-7zM13 2v5h5a6 6 0 00-5-5'), 'Pie']],
    formulas: ['Formulas', ['fx', '<i>fx</i>', 'Insert Function'], ['sum', 'Σ', 'AutoSum'], ['dollar', '$', 'Lock (F4)']],
    data: ['Data', ['asc', 'A↓Z', 'Sort A→Z'], ['desc', 'Z↓A', 'Sort Z→A'], ['filter', ic('M3 4h14l-5 6v6l-4-2v-4z'), 'Filter']]
  };
  $('ribbon').innerHTML = '<div class="tabs" role="tablist">' + Object.entries(RB).map(([k, v]) => `<button type="button" role="tab" data-tab="${k}">${v[0]}</button>`).join('') + '</div>'
    + Object.entries(RB).map(([k, v]) => `<div class="pane" data-pane="${k}">` + v.slice(1).map(b => b ? `<button type="button" data-cmd="${b[0]}"><span>${b[1]}</span>${b[2]}</button>` : '<i class="sep"></i>').join('') + '</div>').join('');

  /* Kodigo */
  const dl = (id, a) => { $(id).innerHTML = ''; a.forEach(([t, d, e]) => { const v = mk('div'), x = mk('dd'); x.append(d); if (e) x.append(document.createElement('br'), mk('code', '', e)); v.append(mk('dt', '', t), x); $(id).append(v); }); };
  const fl = () => dl('fl', FUNCS.filter(f => (f.n + f.d).toLowerCase().includes($('fq').value.toLowerCase())).map(f => [f.n, f.d, f.e])); $('fq').oninput = fl; fl();
  dl('el', Object.entries(Sheet.ERR).filter(([k]) => k !== '#CYCLE!'));
  dl('kl', [['F2', 'I-edit ang cell'], ['F4', 'Lagyan ng $ ang reference habang nag-e-edit'], ['Alt+=', 'AutoSum'], ['Ctrl+D', 'Fill Down'], ['Ctrl+C / Ctrl+V', 'Copy at Paste'], ['Ctrl+Z / Ctrl+Y', 'Undo at Redo'], ['Ctrl+B', 'Bold'], ['Ctrl+Shift+4', 'Currency format'], ['Ctrl+Shift+5', 'Percent format'], ['Ctrl+Shift+L', 'Filter'], ['Ctrl+arrow', 'Tumalon sa dulo ng data']]);

  /* Totoong .xlsx gamit ang ExcelJS */
  async function xlsx() {
    if (typeof ExcelJS === 'undefined') await new Promise((ok, no) => { const s = document.createElement('script'); s.src = 'https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js'; s.onload = ok; s.onerror = no; document.head.append(s); });
    const S = Sheet.state(), wb = new ExcelJS.Workbook(), ws = wb.addWorksheet('Sheet1'), FC = { y: 'FFFFF2A8', g: 'FFC9EBD4', b: 'FFC9DEF9', o: 'FFFFD8B8' }, dec = d => d ? '.' + '0'.repeat(d) : '';
    for (let c = 0; c < Sheet.COLS; c++) ws.getColumn(c + 1).width = (S.w[Sheet.L(c)] || 92) / 7.2;
    for (const a of new Set([...Object.keys(S.cells), ...Object.keys(S.fmt)])) {
      const x = ws.getCell(a), raw = S.cells[a], v = Sheet.g.val(a), f = S.fmt[a] || {};
      if (raw != null) x.value = raw[0] === '=' ? { formula: raw.slice(1).replace(/"[^"]*"|\b(XLOOKUP|IFS)\(/g, (m, n) => n ? '_xlfn.' + m : m), result: Sheet.g.isErr(v) ? undefined : v } : v;
      const nf = f.nf || (typeof v === 'number' && /₱|\$/.test(raw) && raw[0] !== '=' ? 'cur' : typeof v === 'number' && /%$/.test(raw) ? 'pct' : '');
      if (nf) x.numFmt = nf === 'cur' ? '"₱"#,##0' + dec(f.d ?? 2) : nf === 'pct' ? '0' + dec(f.d ?? 0) + '%' : '#,##0' + dec(f.d ?? 2); else if (f.d != null) x.numFmt = '0' + dec(f.d);
      if (f.b || f.i) x.font = { name: 'Calibri', size: 11, bold: !!f.b, italic: !!f.i }; if (f.fill) x.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: FC[f.fill] } }; if (f.al) x.alignment = { horizontal: { l: 'left', c: 'center', r: 'right' }[f.al] };
    }
    const ref = R => Sheet.L(R.c0) + (R.r0 + 1) + ':' + Sheet.L(R.c1) + (R.r1 + 1);
    S.cf.forEach((k, i) => ws.addConditionalFormatting({ ref: ref(k), rules: [{ type: 'cellIs', operator: k.op === 'lt' ? 'lessThan' : 'greaterThan', formulae: [k.v], priority: i + 1, style: { font: { color: { argb: 'FF9C0006' } }, fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFC7CE' } } } }] }));
    if (S.filter) { ws.autoFilter = ref(S.filter); for (let r = S.filter.r0 + 2; r <= S.filter.r1 + 1; r++) if (Sheet.g.hidden(r)) ws.getRow(r).hidden = true; }
    return new Blob([await wb.xlsx.writeBuffer()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }
  $('save').onclick = async () => {
    const filename = $('book').textContent.replace(/[(),$]/g, '').replace(/\s+\.xlsx/, '.xlsx');
    try {
      Sheet.toast('Ginagawa ang Excel file...'); const data = await xlsx();
      if (window.claude?.use) { const d = await window.claude.use('downloads'); if (!d) return Sheet.toast('Hindi puwedeng mag-download sa view na ito.'); await d.save({ filename, data }); }
      else { const a = document.createElement('a'); a.href = URL.createObjectURL(data); a.download = filename; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 5000); }
      Sheet.toast('Handa na ang ' + filename + (Sheet.state().chart ? '. Hindi kasama ang chart sa file.' : '. Buksan ito sa Excel at tingnan ang mga formula.'));
    } catch (e) { console.error(e); Sheet.toast('Hindi natuloy ang download. Subukan ulit.'); }
  };

  function start(d) {
    if (typeof HyperFormula === 'undefined') { $('boot').textContent = 'Hindi na-load ang spreadsheet engine. Tingnan ang internet connection at i-refresh ang page.'; return; }
    let s = d?.stars ? d : null; if (!s) try { s = JSON.parse(localStorage.getItem(KEY)); } catch {}
    if (s?.stars) G = { ...G, ...s }; if (!(G.cur >= -1 && G.cur < MISSIONS.length)) G.cur = 0;
    Sheet.init(changed); open(G.cur, true); window.claude?.hot?.snapshot?.(() => G);
  }
  const hot = window.claude?.hot; hot?.ready ? hot.ready(start) : start(hot?.data ?? {});
}

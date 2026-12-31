/* Ang spreadsheet: grid, formula bar, ribbon at mga keyboard shortcut na gaya ng sa Excel.
   HyperFormula ang nagkukuwenta ng lahat ng formula. Gumagawa ang file na ito ng isang global: Sheet. */
const Sheet = (() => {
  const ROWS = 24, COLS = 12, DEFW = 92;
  const $ = id => document.getElementById(id);
  const hfOpts = { licenseKey: 'gpl-v3', currencySymbol: ['₱', '$'], dateFormats: ['MM/DD/YYYY', 'YYYY-MM-DD'] };
  const CLR = ['#2f6fed', '#d1344b', '#8a3ffc', '#0f8a5f', '#c2570c'];
  const REF = /("[^"]*")|(\$?)([A-Z]{1,2})(\$?)(\d{1,3})(?![\d(A-Z])/gi;

  let hf, S, undo = [], redo = [], onChange = () => {};
  let act = { r: 0, c: 0 }, anc = { r: 0, c: 0 }, end = { r: 0, c: 0 };
  let edit = null, pt = null, clip = null, tds = [], chart = null, tabCol = null, drag = null, acIdx = 0, acList = [];

  /* ---------- mga pantulong ---------- */
  const L = c => String.fromCharCode(65 + c);
  const A = (r, c) => L(c) + (r + 1);
  const P = a => { const m = a.replace(/\$/g, '').match(/^([A-Z])(\d+)$/i); return m ? { r: m[2] - 1, c: m[1].toUpperCase().charCodeAt(0) - 65 } : null; };
  const rng = s => { const [a, b] = s.split(':').map(P); if (!a) return null; const e = b || a; return { r0: Math.min(a.r, e.r), c0: Math.min(a.c, e.c), r1: Math.max(a.r, e.r), c1: Math.max(a.c, e.c) }; };
  const inside = p => p && p.r >= 0 && p.c >= 0 && p.r < ROWS && p.c < COLS;
  const sel = () => ({ r0: Math.min(anc.r, end.r), c0: Math.min(anc.c, end.c), r1: Math.max(anc.r, end.r), c1: Math.max(anc.c, end.c) });
  const each = (R, f) => { for (let r = R.r0; r <= R.r1; r++) for (let c = R.c0; c <= R.c1; c++) f(r, c); };
  const name = R => A(R.r0, R.c0) + (R.r0 === R.r1 && R.c0 === R.c1 ? '' : ':' + A(R.r1, R.c1));
  const raw = (r, c) => S.cells[A(r, c)] ?? '';
  const put = (r, c, v) => { if (v === '' || v == null) delete S.cells[A(r, c)]; else S.cells[A(r, c)] = String(v); };
  const val = (r, c) => hf.getCellValue({ sheet: 0, row: r, col: c });
  const isErr = v => v !== null && typeof v === 'object';
  const matrix = cells => Array.from({ length: ROWS }, (_, r) => Array.from({ length: COLS }, (_, c) => cells[A(r, c)] ?? null));
  const shift = (f, dr, dc) => f.replace(REF, (m, q, d1, col, d2, row) => {
    if (q) return q;
    const c = P(col + '1')?.c, nc = d1 ? c : c + dc, nr = d2 ? +row : +row + dr;
    return c == null || nc < 0 || nr < 1 ? '#REF!' : d1 + L(nc) + d2 + nr;
  });
  const upper = f => f.replace(/"[^"]*"|[^"]+/g, m => m[0] === '"' ? m : m.toUpperCase());

  function fmtNum(v, f = {}) {
    const n = (d, x = v) => Math.abs(x).toLocaleString('en-PH', { minimumFractionDigits: d, maximumFractionDigits: d });
    const neg = v < 0 ? '-' : '';
    if (f.nf === 'cur') return neg + '₱' + n(f.d ?? 2);
    if (f.nf === 'num') return neg + n(f.d ?? 2);
    if (f.nf === 'pct') return neg + n(f.d ?? 0, v * 100) + '%';
    if (f.d != null) return neg + n(f.d).replace(/,/g, '');
    return String(+v.toPrecision(10));
  }
  function show(r, c) {
    const v = val(r, c), f = S.fmt[A(r, c)] || {};
    if (v === null || v === undefined || v === '') return '';
    if (isErr(v)) return v.type === 'CYCLE' ? '0' : v.value;
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (typeof v !== 'number') return v;
    if (!f.nf) {
      const t = hf.getCellValueDetailedType({ sheet: 0, row: r, col: c });
      if (t === 'NUMBER_DATE') { const d = hf.numberToDate(v); return `${d.month}/${d.day}/${d.year}`; }
      if (t === 'NUMBER_CURRENCY') return fmtNum(v, { nf: 'cur', d: f.d });
      if (t === 'NUMBER_PERCENT') return fmtNum(v, { nf: 'pct', d: f.d ?? (Number.isInteger(+(v * 100).toFixed(6)) ? 0 : 2) });
    }
    return fmtNum(v, f);
  }

  /* ---------- state at undo ---------- */
  const blank = () => ({ cells: {}, fmt: {}, cf: [], chart: null, filter: null, w: {} });
  const calc = () => hf.setSheetContent(0, matrix(S.cells));
  function change(fn) {
    undo.push(JSON.stringify(S)); if (undo.length > 100) undo.shift();
    redo = []; fn(); calc(); render(); onChange();
  }
  function step(from, to) {
    if (!from.length) return;
    to.push(JSON.stringify(S)); S = JSON.parse(from.pop()); calc(); render(); onChange();
  }
  function load(data) {
    S = Object.assign(blank(), JSON.parse(JSON.stringify(data)));
    undo = []; redo = []; clip = null; edit = null; closePop(); $('toast').hidden = true;
    if (!hf) hf = HyperFormula.buildFromArray([[null]], hfOpts);
    calc(); $('ed').hidden = true; select(0, 0); $('gridwrap').scrollTo(0, 0); render();
  }

  /* ---------- pagguhit ---------- */
  function build() {
    const t = $('grid');
    let h = '<colgroup><col class="rh">' + Array.from({ length: COLS }, () => '<col>').join('') + '</colgroup><thead><tr><th class="corner"></th>'
      + Array.from({ length: COLS }, (_, c) => `<th data-c="${c}" scope="col">${L(c)}<i data-rs="${c}"></i></th>`).join('') + '</tr></thead><tbody>';
    for (let r = 0; r < ROWS; r++) h += `<tr><th data-r="${r}" scope="row">${r + 1}</th>` + Array.from({ length: COLS }, (_, c) => `<td data-r="${r}" data-c="${c}"><span></span></td>`).join('') + '</tr>';
    t.innerHTML = h + '</tbody>';
    tds = [...t.tBodies[0].rows].map(tr => [...tr.cells].slice(1));
  }
  const hiddenRow = r => {
    const F = S.filter; if (!F || r <= F.r0 || r > F.r1) return false;
    return Object.entries(F.hide).some(([c, list]) => list.includes(show(r, +c)));
  };
  function render() {
    const cols = $('grid').querySelectorAll('col');
    let total = 42;
    for (let c = 0; c < COLS; c++) { const w = S.w[L(c)] || DEFW; cols[c + 1].style.width = w + 'px'; total += w; }
    $('grid').style.width = total + 'px';
    for (let r = 0; r < ROWS; r++) {
      tds[r][0].parentNode.hidden = hiddenRow(r);
      for (let c = 0; c < COLS; c++) {
        const td = tds[r][c], v = val(r, c), f = S.fmt[A(r, c)] || {}, s = show(r, c);
        td.firstChild.textContent = s;
        td.className = (typeof v === 'number' ? 'n' : isErr(v) ? 'e' : typeof v === 'boolean' ? 'm' : '')
          + (f.b ? ' b' : '') + (f.i ? ' it' : '') + (f.fill ? ' f' + f.fill : '') + (f.al ? ' a' + f.al : '')
          + (typeof v === 'string' && s && c + 1 < COLS && !raw(r, c + 1) ? ' over' : '');
        for (const k of S.cf) if (typeof v === 'number' && r >= k.r0 && r <= k.r1 && c >= k.c0 && c <= k.c1 && (k.op === 'lt' ? v < k.v : v > k.v)) td.className += ' cf';
        td.querySelector('button')?.remove();
        if (S.filter && r === S.filter.r0 && c >= S.filter.c0 && c <= S.filter.c1) {
          const b = document.createElement('button');
          b.type = 'button'; b.className = 'fbtn' + (S.filter.hide[c]?.length ? ' on' : ''); b.dataset.f = c; b.setAttribute('aria-label', 'Filter sa column ' + L(c));
          b.innerHTML = '<svg viewBox="0 0 10 10"><path d="M1 3h8L5 8z"/></svg>'; td.append(b);
        }
      }
    }
    drawSel(); drawChart();
  }
  function box(el, R) {
    let r1 = R.r1, r0 = R.r0;
    while (r0 < r1 && tds[r0][0].parentNode.hidden) r0++;
    while (r1 > r0 && tds[r1][0].parentNode.hidden) r1--;
    const a = tds[r0][R.c0], b = tds[r1][R.c1];
    Object.assign(el.style, { left: a.offsetLeft + 'px', top: a.offsetTop + 'px', width: b.offsetLeft + b.offsetWidth - a.offsetLeft + 'px', height: b.offsetTop + b.offsetHeight - a.offsetTop + 'px' });
  }
  function drawSel() {
    const R = sel(), multi = R.r0 !== R.r1 || R.c0 !== R.c1;
    box($('selbox'), R); box($('actbox'), { r0: act.r, c0: act.c, r1: act.r, c1: act.c });
    $('selbox').classList.toggle('multi', multi);
    $('grid').querySelectorAll('th').forEach(t => t.classList.toggle('hot', t.dataset.c !== undefined ? +t.dataset.c >= R.c0 && +t.dataset.c <= R.c1 : t.dataset.r !== undefined && +t.dataset.r >= R.r0 && +t.dataset.r <= R.r1));
    if (document.activeElement !== $('namebox')) $('namebox').value = A(act.r, act.c);
    if (!edit) $('fx').value = raw(act.r, act.c);
    const f = S.fmt[A(act.r, act.c)] || {};
    document.querySelector('[data-cmd=bold]').setAttribute('aria-pressed', !!f.b);
    document.querySelector('[data-cmd=italic]').setAttribute('aria-pressed', !!f.i);
    document.querySelector('[data-cmd=filter]').setAttribute('aria-pressed', !!S.filter);
    const nums = []; let count = 0;
    each(R, (r, c) => { if (hiddenRow(r)) return; const v = val(r, c); if (v !== null && v !== '') count++; if (typeof v === 'number') nums.push(v); });
    const sum = nums.reduce((a, b) => a + b, 0), g = x => (+x.toFixed(2)).toLocaleString('en-PH');
    $('status').textContent = multi && count ? (nums.length ? `Average: ${g(sum / nums.length)}   Count: ${count}   Sum: ${g(sum)}` : `Count: ${count}`) : '';
    $('mode').textContent = edit ? (pt ? 'Point' : edit.mode === 'enter' ? 'Enter' : 'Edit') : 'Ready';
    $('live').textContent = A(act.r, act.c) + ' ' + show(act.r, act.c);
    const e = val(act.r, act.c); errTip(!edit && isErr(e) ? e : null);
    if (clip) { box($('clipbox'), clip.R); $('clipbox').hidden = false; } else $('clipbox').hidden = true;
  }
  const ERR = {
    '#DIV/0!': 'Nag-divide ka sa zero o sa blankong cell.',
    '#VALUE!': 'May text na isinama sa kuwenta. Halimbawa, na-times mo ang pangalan ng produkto.',
    '#NAME?': 'Hindi kilala ng Excel ang function name, o may text na walang quotation marks (" ").',
    '#REF!': 'Itinuturo ng formula ang cell na wala na o nasa labas ng sheet.',
    '#N/A': 'Walang nahanap na katugma ang lookup. Tingnan ang spelling at ang range.',
    '#NUM!': 'Hindi kayang kuwentahin ang number na ito.', '#CYCLE!': 'Circular reference: ginagamit ng formula ang sarili nitong cell, kaya 0 ang lumalabas.'
  };
  function errTip(e) {
    const t = $('errtip'); t.hidden = !e; if (!e) return;
    t.innerHTML = ''; const b = document.createElement('b'); b.textContent = e.type === 'CYCLE' ? 'Circular reference' : e.value; t.append(b, ' ' + (e.type === 'CYCLE' ? ERR['#CYCLE!'] : ERR[e.value] || 'May mali sa formula.'));
    const td = tds[act.r][act.c]; t.style.left = Math.min(td.offsetLeft, $('grid').offsetWidth - 260) + 'px'; t.style.top = td.offsetTop + td.offsetHeight + 8 + 'px';
  }
  function select(r, c, ext) {
    r = Math.max(0, Math.min(ROWS - 1, r)); c = Math.max(0, Math.min(COLS - 1, c));
    if (ext) end = { r, c }; else { act = { r, c }; anc = { r, c }; end = { r, c }; }
    if (tds.length) { drawSel(); reveal(r, c); }
  }
  function selectRange(s) {
    const R = rng(s); if (!R || !inside({ r: R.r1, c: R.c1 })) return false;
    act = { r: R.r0, c: R.c0 }; anc = act; end = { r: R.r1, c: R.c1 }; drawSel(); reveal(act.r, act.c); onChange(); return true;
  }
  function reveal(r, c) {
    const w = $('gridwrap'), t = tds[r][c], hh = $('grid').tHead.offsetHeight;
    if (t.offsetLeft < w.scrollLeft + 42) w.scrollLeft = t.offsetLeft - 42; else if (t.offsetLeft + t.offsetWidth > w.scrollLeft + w.clientWidth) w.scrollLeft = t.offsetLeft + t.offsetWidth - w.clientWidth;
    if (t.offsetTop < w.scrollTop + hh) w.scrollTop = t.offsetTop - hh; else if (t.offsetTop + t.offsetHeight > w.scrollTop + w.clientHeight) w.scrollTop = t.offsetTop + t.offsetHeight - w.clientHeight;
  }
  const focusGrid = () => $('gridwrap').focus({ preventScroll: true });
  function toast(m) { const t = $('toast'); t.textContent = m; t.hidden = false; clearTimeout(toast.t); toast.t = setTimeout(() => t.hidden = true, 5500); }

  /* ---------- pag-edit ng cell ---------- */
  function begin(text, mode, from) {
    if (edit) return; closePop();
    edit = { r: act.r, c: act.c, mode, inp: from || $('ed') }; pt = null; anc = end = act;
    const ed = $('ed'), td = tds[act.r][act.c]; ed.hidden = false;
    Object.assign(ed.style, { left: td.offsetLeft + 'px', top: td.offsetTop + 'px', height: td.offsetHeight + 'px' });
    ed.value = text; $('fx').value = text;
    if (!from) { ed.focus({ preventScroll: true }); ed.setSelectionRange(text.length, text.length); }
    typed();
  }
  function setText(t, caret) {
    const i = edit.inp; $('ed').value = t; $('fx').value = t; i.focus({ preventScroll: true }); i.setSelectionRange(caret, caret); typed(true);
  }
  function typed(keepPt) {
    if (!edit) return; if (!keepPt) pt = null;
    const t = edit.inp.value; $('ed').value !== t && ($('ed').value = t); $('fx').value !== t && ($('fx').value = t);
    $('ed').style.width = Math.max(tds[edit.r][edit.c].offsetWidth, t.length * 8.2 + 22) + 'px';
    $('gridwrap').classList.toggle('pt', t[0] === '=');
    refs(t); assist(); drawSel();
  }
  function refs(t) {
    const o = $('refs'); o.innerHTML = ''; if (t[0] !== '=') return;
    let m, k = 0; const re = /"[^"]*"|\$?[A-Z]\$?\d{1,3}(?::\$?[A-Z]\$?\d{1,3})?(?![\d(A-Z])/gi;
    while (m = re.exec(t)) {
      if (m[0][0] === '"') continue; const R = rng(m[0]); if (!R || !inside({ r: R.r1, c: R.c1 }) || R.r0 < 0) continue;
      const d = document.createElement('div'); d.style.setProperty('--c', CLR[k++ % 5]); o.append(d); box(d, R);
    }
  }
  function stop() { edit = null; pt = null; $('ed').hidden = true; $('refs').innerHTML = ''; $('assist').hidden = true; $('gridwrap').classList.remove('pt'); }
  function cancel() { stop(); drawSel(); focusGrid(); }
  function commit(dr = 0, dc = 0) {
    if (!edit) return true;
    let t = edit.inp.value; const { r, c } = edit;
    if (/^=./.test(t)) {
      const open = (t.replace(/"[^"]*"/g, '').match(/\(/g) || []).length - (t.replace(/"[^"]*"/g, '').match(/\)/g) || []).length;
      t = upper(t.trim()) + ')'.repeat(Math.max(0, open));
      if (!hf.validateFormula(t)) { toast('May problema sa formula. Tingnan kung kulang ang quotation mark, comma o operator. Pindutin ang Esc para kanselahin.'); edit.inp.focus(); return false; }
    }
    stop(); $('toast').hidden = true;
    if (t !== raw(r, c)) change(() => put(r, c, t));
    const v = val(r, c); if (isErr(v) && v.type === 'CYCLE') toast('Circular reference: huwag isama sa formula ang mismong cell na kinalalagyan nito.');
    if (dc && tabCol === null) tabCol = c;
    const back = dr && tabCol !== null ? tabCol : c + dc; if (dr) tabCol = null;
    let nr = r + dr; while (dr && nr < ROWS - 1 && nr > 0 && hiddenRow(nr)) nr += dr;
    select(nr, back); focusGrid(); onChange(); return true;
  }
  /* point mode: i-click ang cell habang nagta-type ng formula */
  function canPoint() {
    if (!edit) return false; const t = edit.inp.value, p = edit.inp.selectionStart;
    return t[0] === '=' && (pt || /[=+\-*/^(,<>&:]\s*$/.test(t.slice(0, p)));
  }
  function point(a, b) {
    const i = edit.inp, t = i.value, s = pt ? pt.s : i.selectionStart, e = pt ? pt.e : i.selectionEnd;
    const n = name({ r0: Math.min(a.r, b.r), c0: Math.min(a.c, b.c), r1: Math.max(a.r, b.r), c1: Math.max(a.c, b.c) });
    pt = { s, e: s + n.length, a, b }; setText(t.slice(0, s) + n + t.slice(e), s + n.length); reveal(b.r, b.c);
  }
  function dollar() {
    if (!edit) { if (raw(act.r, act.c)[0] !== '=') return toast('Pumili muna ng cell na may formula, saka ilagay ang cursor sa isang reference gaya ng B2.'); begin(raw(act.r, act.c), 'edit'); }
    const i = edit.inp, t = i.value, p = i.selectionStart; let m; REF.lastIndex = 0;
    while (m = REF.exec(t)) if (!m[1] && p >= m.index && p <= m.index + m[0].length) {
      const [, , a, col, b, row] = m, n = a && b ? col + '$' + row : b ? '$' + col + row : a ? col + row : '$' + col + '$' + row;
      pt = null; setText(t.slice(0, m.index) + n + t.slice(m.index + m[0].length), m.index + n.length); REF.lastIndex = 0; return;
    }
    toast('Itapat ang cursor sa isang cell reference, gaya ng B2, saka pindutin ang F4.');
  }
  /* autocomplete ng function at gabay sa mga argument */
  function assist() {
    const box = $('assist'), i = edit.inp, t = i.value.slice(0, i.selectionStart); acList = [];
    if (t[0] !== '=') { box.hidden = true; return; }
    const w = t.match(/(?:^=|[+\-*/^(,<>&=\s])([A-Z]{1,12})$/i);
    if (w) acList = FUNCS.filter(f => f.n.startsWith(w[1].toUpperCase())).slice(0, 6);
    acIdx = 0; box.innerHTML = '';
    if (acList.length) {
      box.innerHTML = acList.map((f, k) => `<button type="button" data-ac="${k}"${k ? '' : ' class="on"'}><b>${f.n}</b> ${f.d}</button>`).join('') + '<small>Tab o i-tap para piliin</small>';
    } else {
      const st = []; let q = false;
      for (let k = 0; k < t.length; k++) { const ch = t[k]; if (ch === '"') q = !q; if (q) continue; if (ch === '(') st.push({ f: t.slice(0, k).match(/[A-Z]+$/i)?.[0]?.toUpperCase(), n: 0 }); else if (ch === ')') st.pop(); else if (ch === ',' && st.length) st.at(-1).n++; }
      const top = st.reverse().find(x => x.f), f = top && FUNCS.find(x => x.n === top.f);
      if (f) box.innerHTML = `<p><b>${f.n}</b>(${f.a.map((a, k) => k === Math.min(top.n, f.a.length - 1) ? `<mark>${a}</mark>` : a).join(', ')})</p>`;
    }
    box.hidden = !box.innerHTML; if (box.hidden) return;
    const a = i.getBoundingClientRect(), x = $('xl').getBoundingClientRect();
    box.style.left = Math.max(6, Math.min(a.left - x.left, x.width - box.offsetWidth - 8)) + 'px'; box.style.top = a.bottom - x.top + 4 + 'px';
  }
  function accept(k) {
    const f = acList[k]; if (!f) return; const i = edit.inp, p = i.selectionStart, s = i.value.slice(0, p).replace(/[A-Z]+$/i, '') + f.n + '(';
    pt = null; setText(s + i.value.slice(p), s.length);
  }

  /* ---------- mga utos ---------- */
  function region() {
    const R = sel(); if (R.r1 > R.r0 && R.c1 > R.c0) return R;
    const X = { r0: act.r, c0: act.c, r1: act.r, c1: act.c }, any = (r0, c0, r1, c1) => { for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) if (inside({ r, c }) && raw(r, c)) return true; return false; };
    for (let go = true; go;) {
      go = false;
      if (X.r0 > 0 && any(X.r0 - 1, X.c0, X.r0 - 1, X.c1)) { X.r0--; go = true; } if (X.r1 < ROWS - 1 && any(X.r1 + 1, X.c0, X.r1 + 1, X.c1)) { X.r1++; go = true; }
      if (X.c0 > 0 && any(X.r0, X.c0 - 1, X.r1, X.c0 - 1)) { X.c0--; go = true; } if (X.c1 < COLS - 1 && any(X.r0, X.c1 + 1, X.r1, X.c1 + 1)) { X.c1++; go = true; }
    }
    return X;
  }
  const headed = R => { let txt = true, num = false; for (let c = R.c0; c <= R.c1; c++) { if (typeof val(R.r0, c) === 'number') txt = false; if (R.r1 > R.r0 && typeof val(R.r0 + 1, c) === 'number') num = true; } return txt && num; };
  function format(fn) { change(() => each(sel(), (r, c) => { const f = S.fmt[A(r, c)] = { ...S.fmt[A(r, c)] }; fn(f); })); }
  const LISTS = ['Mon,Tue,Wed,Thu,Fri,Sat,Sun', 'Monday,Tuesday,Wednesday,Thursday,Friday,Saturday,Sunday', 'Jan,Feb,Mar,Apr,May,Jun,Jul,Aug,Sep,Oct,Nov,Dec', 'January,February,March,April,May,June,July,August,September,October,November,December'].map(s => s.split(','));
  function fill(Q, T) {
    change(() => {
      const vert = T.c0 === Q.c0 && T.c1 === Q.c1, n = vert ? Q.r1 - Q.r0 + 1 : Q.c1 - Q.c0 + 1, src = JSON.parse(JSON.stringify(S));
      const at = (l, k) => vert ? [Q.r0 + k, l] : [l, Q.c0 + k];
      for (let l = vert ? Q.c0 : Q.r0; l <= (vert ? Q.c1 : Q.r1); l++) {
        const vals = Array.from({ length: n }, (_, k) => src.cells[A(...at(l, k))] ?? ''), nums = vals.map(Number);
        const linear = n > 1 && vals.every(v => v !== '' && !isNaN(v)) && nums.every((v, k) => !k || Math.abs(v - nums[k - 1] - nums[1] + nums[0]) < 1e-9);
        const list = n === 1 && LISTS.find(a => a.includes(vals[0]));
        for (let k = vert ? T.r0 - Q.r0 : T.c0 - Q.c0; k <= (vert ? T.r1 - Q.r0 : T.c1 - Q.c0); k++) {
          if (k >= 0 && k < n) continue;
          const j = ((k % n) + n) % n, [r, c] = at(l, k), v = vals[j], num = n === 1 && v.match(/^(\D+ )(\d+)$/);
          put(r, c, v[0] === '=' ? shift(v, vert ? k - j : 0, vert ? 0 : k - j) : linear ? +(nums[0] + (nums[1] - nums[0]) * k).toFixed(9) : list ? list[((list.indexOf(v) + k) % list.length + list.length) % list.length] : num ? num[1] + Math.abs(+num[2] + k) : v);
          const f = src.fmt[A(...at(l, j))]; if (f) S.fmt[A(r, c)] = { ...f }; else delete S.fmt[A(r, c)];
        }
      }
    });
    anc = { r: T.r0, c: T.c0 }; end = { r: T.r1, c: T.c1 }; act = { r: Q.r0, c: Q.c0 }; drawSel();
  }
  function copy(cut) {
    const R = sel(); clip = { R, cut, d: [] };
    for (let r = R.r0; r <= R.r1; r++) clip.d.push(Array.from({ length: R.c1 - R.c0 + 1 }, (_, i) => ({ v: raw(r, R.c0 + i), f: S.fmt[A(r, R.c0 + i)] })));
    clip.txt = clip.d.map((row, i) => row.map((_, j) => show(R.r0 + i, R.c0 + j)).join('\t')).join('\n'); drawSel(); return clip.txt;
  }
  function paste(txt) {
    if (txt != null && (!clip || txt.replace(/\r/g, '').trimEnd() !== clip.txt.trimEnd())) {
      const rows = txt.replace(/\r/g, '').replace(/\n$/, '').split('\n').map(x => x.split('\t'));
      change(() => rows.forEach((x, i) => x.forEach((v, j) => inside({ r: act.r + i, c: act.c + j }) && put(act.r + i, act.c + j, v)))); return;
    }
    if (!clip) return toast('Wala pang nakopya. Pumili ng cell at pindutin ang Copy (Ctrl+C).');
    const R = sel(), h = clip.d.length, w = clip.d[0].length, k = clip;
    const H = (R.r1 - R.r0 + 1) % h ? h : R.r1 - R.r0 + 1, W = (R.c1 - R.c0 + 1) % w ? w : R.c1 - R.c0 + 1;
    change(() => {
      if (k.cut) each(k.R, (r, c) => { put(r, c, ''); delete S.fmt[A(r, c)]; });
      for (let i = 0; i < H; i++) for (let j = 0; j < W; j++) {
        const r = R.r0 + i, c = R.c0 + j, x = k.d[i % h][j % w]; if (!inside({ r, c })) continue;
        put(r, c, x.v[0] === '=' && !k.cut ? shift(x.v, r - k.R.r0 - i % h, c - k.R.c0 - j % w) : x.v);
        if (x.f) S.fmt[A(r, c)] = { ...x.f }; else delete S.fmt[A(r, c)];
      }
      if (k.cut) clip = null;
    });
    select(R.r0, R.c0); select(R.r0 + H - 1, R.c0 + W - 1, true); onChange();
  }
  function sort(dir) {
    const R = region(), key = act.c; if (R.r0 === R.r1) return toast('I-click muna ang isang cell sa loob ng table, sa column na gusto mong ayusin.');
    const h = headed(R) || S.filter?.r0 === R.r0 ? 1 : 0;
    change(() => {
      const rows = []; for (let r = R.r0 + h; r <= R.r1; r++) rows.push({ r, k: val(r, key), d: Array.from({ length: R.c1 - R.c0 + 1 }, (_, i) => [raw(r, R.c0 + i), S.fmt[A(r, R.c0 + i)]]) });
      rows.sort((a, b) => { const x = a.k, y = b.k, ex = x === null || x === '', ey = y === null || y === ''; if (ex || ey) return ex - ey; if (typeof x !== typeof y) return (typeof x === 'number' ? -1 : 1) * dir; return (typeof x === 'number' ? x - y : String(x).localeCompare(String(y))) * dir; });
      rows.forEach((o, i) => o.d.forEach(([v, f], j) => { const r = R.r0 + h + i, c = R.c0 + j; put(r, c, v[0] === '=' ? shift(v, r - o.r, 0) : v); if (f) S.fmt[A(r, c)] = f; else delete S.fmt[A(r, c)]; }));
    });
  }
  function addChart(type) {
    let R = sel(); if (R.r0 === R.r1 && R.c0 === R.c1) R = region();
    let any = false; each(R, (r, c) => { if (typeof val(r, c) === 'number') any = true; });
    if (!any) return toast('Pumili muna ng data na may numbers, kasama ang headers, bago maglagay ng chart.');
    change(() => {
      const right = R.c1 + 1 < COLS - 3, a = right ? tds[Math.max(0, R.r0)][R.c1 + 1] : tds[Math.min(ROWS - 1, R.r1 + 2)][0];
      S.chart = { ...R, type, x: a.offsetLeft + 12, y: a.offsetTop + 6 };
    });
    const w = $('gridwrap'); w.scrollTo({ left: Math.max(0, S.chart.x + 340 - w.clientWidth), top: Math.max(0, S.chart.y - 40), behavior: matchMedia('(prefers-reduced-motion:reduce)').matches ? 'auto' : 'smooth' });
  }
  function drawChart() {
    const b = $('chartbox'), C = S.chart; chart?.destroy(); chart = null; b.hidden = !C; if (!C) return;
    b.style.left = C.x + 'px'; b.style.top = C.y + 'px';
    if (typeof Chart === 'undefined') { $('charttitle').textContent = 'Hindi na-load ang chart'; return; }
    const hd = headed(C) ? 1 : 0, lab = C.c1 > C.c0 && typeof val(C.r0 + hd, C.c0) !== 'number' ? 1 : 0, rows = [];
    for (let r = C.r0 + hd; r <= C.r1; r++) if (!hiddenRow(r)) rows.push(r);
    const css = getComputedStyle(b), ink = css.color, pal = ['#107c41', '#e4572e', '#2f6fed', '#f2a900', '#8a3ffc', '#00a3a3', '#c2185b', '#7a6a53'], ds = [];
    for (let c = C.c0 + lab; c <= C.c1; c++) { if (!rows.some(r => typeof val(r, c) === 'number')) continue; const k = ds.length; ds.push({ label: hd ? show(C.r0, c) : 'Series ' + (k + 1), data: rows.map(r => typeof val(r, c) === 'number' ? val(r, c) : null), backgroundColor: C.type === 'pie' ? pal : pal[k % 8], borderColor: C.type === 'line' ? pal[k % 8] : css.backgroundColor, borderWidth: C.type === 'line' ? 2.5 : C.type === 'pie' ? 1.5 : 0, tension: 0 }); }
    $('charttitle').textContent = ds.length === 1 ? ds[0].label : 'Chart Title';
    const ax = { ticks: { color: ink }, grid: { color: 'rgba(128,128,128,.22)' } };
    chart = new Chart($('chart'), { type: C.type, data: { labels: rows.map((r, i) => lab ? show(r, C.c0) : i + 1), datasets: ds }, options: { animation: false, maintainAspectRatio: false, plugins: { legend: { display: C.type === 'pie' || ds.length > 1, labels: { color: ink, boxWidth: 12 } } }, scales: C.type === 'pie' ? {} : { x: { ...ax, grid: { display: false } }, y: { ...ax, beginAtZero: true } } } });
  }
  function autosum() {
    const R = sel(), isN = (r, c) => inside({ r, c }) && typeof val(r, c) === 'number';
    if (R.r1 > R.r0) { change(() => { for (let c = R.c0; c <= R.c1; c++) { const last = raw(R.r1, c) === ''; const t = last ? R.r1 : R.r1 + 1; if (t < ROWS) put(t, c, `=SUM(${A(R.r0, c)}:${A(t - 1, c)})`); } }); return; }
    let r = act.r - 1, c = act.c - 1, n;
    if (isN(r, act.c)) { while (isN(r, act.c)) r--; n = `${A(r + 1, act.c)}:${A(act.r - 1, act.c)}`; }
    else if (isN(act.r, c)) { while (isN(act.r, c)) c--; n = `${A(act.r, c + 1)}:${A(act.r, act.c - 1)}`; }
    begin(`=SUM(${n || ''})`, 'edit'); if (!n) setText('=SUM()', 5); else toast('Tama ba ang range na may kulay? Pindutin ang Enter o ang ✓ kung oo.');
  }
  function pop(btn, html) {
    const p = $('pop'); p.innerHTML = html; p.hidden = false; const a = btn.getBoundingClientRect(), x = $('xl').getBoundingClientRect();
    p.style.left = Math.max(8, Math.min(a.left - x.left, x.width - p.offsetWidth - 8)) + 'px'; p.style.top = a.bottom - x.top + 4 + 'px'; return p;
  }
  function closePop() { $('pop').hidden = true; }
  const CMD = {
    undo: () => step(undo, redo), redo: () => step(redo, undo), copy: () => { const t = copy(); navigator.clipboard?.writeText(t).catch(() => {}); }, cut: () => copy(true), paste: () => paste(),
    bold: () => { const on = !S.fmt[A(act.r, act.c)]?.b; format(f => f.b = on); }, italic: () => { const on = !S.fmt[A(act.r, act.c)]?.i; format(f => f.i = on); },
    left: () => format(f => f.al = 'l'), center: () => format(f => f.al = 'c'), right: () => format(f => f.al = 'r'),
    cur: () => format(f => { f.nf = 'cur'; f.d = 2; }), pct: () => format(f => { f.nf = 'pct'; f.d = 0; }), comma: () => format(f => { f.nf = 'num'; f.d = 2; }), general: () => format(f => { delete f.nf; delete f.d; }),
    decup: () => format(f => f.d = Math.min(6, (f.d ?? (f.nf === 'cur' || f.nf === 'num' ? 2 : 0)) + 1)), decdn: () => format(f => f.d = Math.max(0, (f.d ?? (f.nf === 'cur' || f.nf === 'num' ? 2 : 0)) - 1)),
    fill: b => { pop(b, '<div class="sw">' + ['y', 'g', 'b', 'o', ''].map(k => `<button type="button" class="f${k}" data-fill="${k}" aria-label="${{ y: 'Dilaw', g: 'Berde', b: 'Asul', o: 'Kahel', '': 'Walang kulay' }[k]}">${k ? '' : 'Wala'}</button>`).join('') + '</div>'); },
    filldown: () => { const R = sel(); if (R.r0 === R.r1) return toast('Piliin ang cell na may formula pati ang mga cell sa ilalim nito, saka pindutin ang Fill Down (Ctrl+D).'); fill({ ...R, r1: R.r0 }, R); },
    cf: b => { pop(b, '<form id="cfform"><b>Highlight Cells Rules</b><label>Kulayan kapag <select id="cfop"><option value="lt">Less than (mas mababa sa)</option><option value="gt">Greater than (mas mataas sa)</option></select></label><label>Number <input id="cfval" type="number" step="any" required></label><button class="go">OK</button><button type="button" data-cfclear>Clear Rules</button></form>'); $('cfval').focus(); },
    sum: autosum, dollar, bar: () => addChart('bar'), line: () => addChart('line'), pie: () => addChart('pie'), asc: () => sort(1), desc: () => sort(-1),
    filter: () => { if (S.filter) return change(() => S.filter = null); const R = region(); if (R.r0 === R.r1) return toast('I-click muna ang isang cell sa loob ng table bago i-on ang Filter.'); change(() => S.filter = { ...R, hide: {} }); },
    fx: b => {
      pop(b, '<b>Insert Function</b><input id="fxq" type="search" placeholder="Hanapin, hal. total" aria-label="Hanapin ang function"><div id="fxl"></div>');
      const d = () => $('fxl').innerHTML = FUNCS.filter(f => (f.n + f.d).toLowerCase().includes($('fxq').value.toLowerCase())).map(f => `<button type="button" data-fn="${f.n}"><b>${f.n}</b> ${f.d}</button>`).join('') || '<p>Walang tugma.</p>'; $('fxq').oninput = d; d();
    }
  };
  function run(cmd, btn) {
    if (cmd === 'dollar') return dollar();
    if (edit && !commit()) return;
    closePop(); CMD[cmd]?.(btn); if ($('pop').hidden && !edit) focusGrid();
  }

  /* ---------- mga event ---------- */
  function key(e) {
    const k = e.key, ctrl = e.ctrlKey || e.metaKey, arrows = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[k];
    const done = () => e.preventDefault();
    if (edit) {
      if (e.isComposing) return;
      if (k === 'Escape') { done(); if (!$('assist').hidden && acList.length) { $('assist').hidden = true; acList = []; } else cancel(); }
      else if (acList.length && (k === 'Tab')) { done(); accept(acIdx); }
      else if (acList.length && (k === 'ArrowDown' || k === 'ArrowUp')) { done(); acIdx = (acIdx + (k === 'ArrowDown' ? 1 : -1) + acList.length) % acList.length; $('assist').querySelectorAll('button').forEach((b, i) => b.classList.toggle('on', i === acIdx)); }
      else if (k === 'Enter') { done(); commit(e.shiftKey ? -1 : 1, 0); } else if (k === 'Tab') { done(); commit(0, e.shiftKey ? -1 : 1); }
      else if (k === 'F4') { done(); dollar(); } else if (k === 'F2') { done(); edit.mode = edit.mode === 'enter' ? 'edit' : 'enter'; drawSel(); }
      else if (arrows && edit.mode === 'enter' && edit.inp === $('ed')) {
        if (canPoint()) { done(); const o = pt ? pt.b : edit, n = { r: Math.max(0, Math.min(ROWS - 1, o.r + arrows[0])), c: Math.max(0, Math.min(COLS - 1, o.c + arrows[1])) }; point(e.shiftKey && pt ? pt.a : n, n); }
        else if (edit.inp.value[0] !== '=') { done(); commit(...arrows); }
      }
      return;
    }
    if (arrows) {
      done(); tabCol = null; const o = e.shiftKey ? end : act; let r = o.r + arrows[0], c = o.c + arrows[1];
      while (arrows[0] && inside({ r, c }) && hiddenRow(r)) r += arrows[0];
      if (ctrl) { const start = inside({ r, c }) && raw(r, c) !== '' && raw(o.r, o.c) !== ''; while (inside({ r: r + arrows[0], c: c + arrows[1] }) && (start ? raw(r + arrows[0], c + arrows[1]) !== '' : inside({ r, c }) && raw(r, c) === '')) { r += arrows[0]; c += arrows[1]; } }
      if (inside({ r, c })) { select(r, c, e.shiftKey); onChange(); } return;
    }
    if (e.altKey && k === '=') { done(); run('sum'); return; }
    if (ctrl) {
      const lk = k.toLowerCase(), code = e.code;
      if (e.shiftKey && lk === 'l') { done(); run('filter'); } else if (e.shiftKey && code === 'Digit4') { done(); run('cur'); } else if (e.shiftKey && code === 'Digit5') { done(); run('pct'); }
      else if (lk === 'z') { done(); run(e.shiftKey ? 'redo' : 'undo'); } else if (lk === 'y') { done(); run('redo'); } else if (lk === 'b') { done(); run('bold'); } else if (lk === 'i') { done(); run('italic'); } else if (lk === 'd') { done(); run('filldown'); }
      else if (lk === 'a') { done(); const R = region(); anc = { r: R.r0, c: R.c0 }; end = { r: R.r1, c: R.c1 }; drawSel(); } else if (k === 'Home') { done(); select(0, 0); }
      return;
    }
    if (k === 'Enter') { done(); select(act.r + (e.shiftKey ? -1 : 1), act.c); onChange(); } else if (k === 'Tab' && !e.shiftKey && act.c < COLS - 1) { done(); select(act.r, act.c + 1); onChange(); } else if (k === 'Tab' && e.shiftKey && act.c) { done(); select(act.r, act.c - 1); onChange(); }
    else if (k === 'Home') { done(); select(act.r, 0); } else if (k === 'F2') { done(); begin(raw(act.r, act.c), 'edit'); } else if (k === 'Delete' || k === 'Backspace') { done(); change(() => each(sel(), (r, c) => put(r, c, ''))); }
    else if (k === 'Escape') { clip = null; closePop(); drawSel(); } else if (k.length === 1 && !e.altKey) begin('', 'enter');
  }
  const cellAt = e => { const t = document.elementFromPoint(e.clientX, e.clientY)?.closest?.('#grid td'); return t && { r: +t.dataset.r, c: +t.dataset.c }; };
  function fillTarget(p) {
    const Q = drag.Q, dv = p.r > Q.r1 ? p.r - Q.r1 : p.r < Q.r0 ? p.r - Q.r0 : 0, dh = p.c > Q.c1 ? p.c - Q.c1 : p.c < Q.c0 ? p.c - Q.c0 : 0;
    return Math.abs(dv) >= Math.abs(dh) ? { ...Q, r0: Math.min(Q.r0, Q.r0 + dv), r1: Math.max(Q.r1, Q.r1 + dv) } : { ...Q, c0: Math.min(Q.c0, Q.c0 + dh), c1: Math.max(Q.c1, Q.c1 + dh) };
  }
  function init(cb) {
    onChange = cb; build(); const w = $('gridwrap');
    w.addEventListener('keydown', e => { if (e.target === w || e.target === $('ed')) key(e); });
    $('fx').addEventListener('keydown', key);
    for (const i of [$('ed'), $('fx')]) { i.addEventListener('input', () => { if (!edit) begin(i.value, 'edit', i); else { edit.inp = i; typed(); } }); i.addEventListener('focus', () => { if (edit) edit.inp = i; }); i.addEventListener('click', () => { if (edit) { pt = null; assist(); } }); }
    $('fx').addEventListener('focus', () => { if (!edit) begin(raw(act.r, act.c), 'edit', $('fx')); });
    w.addEventListener('pointerdown', e => {
      if (e.button || e.target === $('ed')) return;
      const t = e.target, touch = e.pointerType !== 'mouse';
      if (t.closest('.fbtn')) { e.preventDefault(); return; }
      if (t.dataset.rs) { e.preventDefault(); drag = { k: 'col', c: L(+t.dataset.rs), x: e.clientX, w: S.w[L(+t.dataset.rs)] || DEFW }; return; }
      if (t.closest('#charthead') && !t.closest('button')) { e.preventDefault(); drag = { k: 'chart', x: e.clientX - S.chart.x, y: e.clientY - S.chart.y }; return; }
      if (t.id === 'handle') { e.preventDefault(); if (edit && !commit()) return; drag = { k: 'fill', Q: sel() }; return; }
      const th = t.closest('#grid th');
      if (th) { if (edit && !commit()) return; if (th.dataset.c !== undefined) { act = anc = { r: 0, c: +th.dataset.c }; end = { r: ROWS - 1, c: +th.dataset.c }; } else if (th.dataset.r !== undefined) { act = anc = { r: +th.dataset.r, c: 0 }; end = { r: +th.dataset.r, c: COLS - 1 }; } drawSel(); onChange(); return; }
      const p = cellAt(e); if (!p) return;
      if (canPoint()) { e.preventDefault(); point(p, p); drag = { k: 'point', a: p }; return; }
      if (edit) { e.preventDefault(); if (!commit()) return; }
      tabCol = null; closePop();
      if (touch && !w.classList.contains('range')) { drag = { k: 'tap', p, x: e.clientX, y: e.clientY }; return; }
      select(p.r, p.c, e.shiftKey); drag = { k: 'sel' };
    });
    addEventListener('pointermove', e => {
      if (!drag) return;
      if (drag.k === 'col') { S.w[drag.c] = Math.max(36, drag.w + e.clientX - drag.x); return render(); }
      if (drag.k === 'chart') { S.chart.x = Math.max(44, e.clientX - drag.x); S.chart.y = Math.max(26, e.clientY - drag.y); $('chartbox').style.left = S.chart.x + 'px'; $('chartbox').style.top = S.chart.y + 'px'; return; }
      if (drag.k === 'tap') { if (Math.hypot(e.clientX - drag.x, e.clientY - drag.y) > 8) drag = null; return; }
      const p = cellAt(e); if (!p) return;
      if (drag.k === 'sel') select(p.r, p.c, true); else if (drag.k === 'point' && (p.r !== pt?.b.r || p.c !== pt?.b.c)) point(drag.a, p);
      else if (drag.k === 'fill') { drag.T = fillTarget(p); $('fillbox').hidden = false; box($('fillbox'), drag.T); }
    });
    addEventListener('pointerup', () => {
      const d = drag; drag = null; $('fillbox').hidden = true; if (!d) return;
      if (d.k === 'tap') select(d.p.r, d.p.c);
      if (d.k === 'fill' && d.T && name(d.T) !== name(d.Q)) fill(d.Q, d.T);
      if (d.k !== 'point') { focusGrid(); onChange(); }
    });
    addEventListener('pointercancel', () => { drag = null; $('fillbox').hidden = true; });
    w.addEventListener('dblclick', e => {
      if (e.target.id === 'handle') { const Q = sel(); let r = Q.r1; const c = Q.c0 ? Q.c0 - 1 : Q.c1 + 1; while (r + 1 < ROWS && raw(r + 1, c) !== '') r++; if (r > Q.r1) fill(Q, { ...Q, r1: r }); return; }
      if (e.target.closest('#grid td') && !edit) begin(raw(act.r, act.c), 'edit');
    });
    w.addEventListener('click', e => {
      const b = e.target.closest('.fbtn'); if (!b) return; if (edit && !commit()) return; const c = +b.dataset.f, F = S.filter, set = new Set(); for (let r = F.r0 + 1; r <= F.r1; r++) set.add(show(r, c)); const hid = F.hide[c] || [], vals = [...set];
      const p = pop(b, `<form id="ff"><b>Filter: ${L(c)}</b><label><input type="checkbox" id="ffall"${hid.length ? '' : ' checked'}> (Select All)</label><div>${vals.map((_, i) => `<label><input type="checkbox" data-i="${i}"${hid.includes(vals[i]) ? '' : ' checked'}> <span></span></label>`).join('')}</div><button class="go">OK</button></form>`);
      p.querySelectorAll('span').forEach((s, i) => s.textContent = vals[i] || '(Blanks)');
      const cb = [...p.querySelectorAll('[data-i]')]; $('ffall').onchange = () => cb.forEach(x => x.checked = $('ffall').checked); cb.forEach(x => x.onchange = () => $('ffall').checked = cb.every(y => y.checked));
      $('ff').onsubmit = ev => { ev.preventDefault(); if (!cb.some(x => x.checked)) return toast('Pumili ng kahit isa.'); closePop(); change(() => F.hide[c] = vals.filter((_, i) => !cb[i].checked)); focusGrid(); };
    });
    document.addEventListener('copy', e => { if (document.activeElement === w) { e.preventDefault(); e.clipboardData.setData('text/plain', copy()); } });
    document.addEventListener('cut', e => { if (document.activeElement === w) { e.preventDefault(); e.clipboardData.setData('text/plain', copy(true)); } });
    document.addEventListener('paste', e => { if (document.activeElement === w) { e.preventDefault(); paste(e.clipboardData.getData('text/plain')); } });
    const keep = e => { if (!e.target.closest('input,select')) e.preventDefault(); };
    for (const id of ['ribbon', 'fbar', 'assist', 'pop']) $(id).addEventListener('pointerdown', keep);
    $('ribbon').addEventListener('click', e => {
      const t = e.target.closest('[data-tab]'); if (t) return tab(t.dataset.tab);
      const b = e.target.closest('[data-cmd]'); if (b) run(b.dataset.cmd, b);
    });
    $('fbar').addEventListener('click', e => { const b = e.target.closest('button'); if (!b) return; if (b.id === 'ok') edit && commit(1, 0); else if (b.id === 'no') edit && cancel(); else if (b.id === 'rangebtn') { const on = w.classList.toggle('range'); b.setAttribute('aria-pressed', on); if (on) toast('Naka-on ang pagpili ng range: i-drag ang daliri sa mga cell.'); } else if (b.id === 'insfx') { if (edit) { const i = edit.inp; if (i.value === '') setText('=', 1); toast('I-type ang unang mga letra ng function, hal. SU para sa SUM.'); } else CMD.fx(b); } });
    $('assist').addEventListener('click', e => { const b = e.target.closest('[data-ac]'); if (b) accept(+b.dataset.ac); });
    $('pop').addEventListener('click', e => {
      const f = e.target.closest('[data-fill]'), n = e.target.closest('[data-fn]');
      if (f) { closePop(); format(x => { if (f.dataset.fill) x.fill = f.dataset.fill; else delete x.fill; }); focusGrid(); }
      if (n) { closePop(); begin('=' + n.dataset.fn + '(', 'enter'); }
      if (e.target.closest('[data-cfclear]')) { closePop(); change(() => S.cf = []); }
    });
    $('pop').addEventListener('submit', e => { if (e.target.id === 'cfform') { e.preventDefault(); const v = +$('cfval').value, op = $('cfop').value; closePop(); change(() => S.cf.push({ ...sel(), op, v })); focusGrid(); } });
    $('pop').addEventListener('keydown', e => { if (e.key === 'Escape') { closePop(); focusGrid(); } });
    $('namebox').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); if (!selectRange($('namebox').value.trim())) toast('Mag-type ng cell o range, gaya ng B2 o B2:B8.'); focusGrid(); drawSel(); } });
    $('namebox').addEventListener('focus', () => $('namebox').select());
    $('chartdel').addEventListener('click', () => change(() => S.chart = null));
    new MutationObserver(() => S && drawChart()).observe(document.documentElement, { attributes: true, attributeFilter: ['data-theme'] });
    matchMedia('(prefers-color-scheme:dark)').addEventListener('change', () => S && drawChart());
    document.fonts?.ready.then(() => S && drawSel()); addEventListener('resize', () => S && drawSel());
  }
  function tab(t) { document.querySelectorAll('[data-tab]').forEach(b => b.setAttribute('aria-selected', b.dataset.tab === t)); document.querySelectorAll('[data-pane]').forEach(p => p.hidden = p.dataset.pane !== t); }

  /* ---------- para sa laro ---------- */
  const g = {
    raw: a => { const p = P(a); return raw(p.r, p.c); }, val: a => { const p = P(a); return val(p.r, p.c); }, show: a => { const p = P(a); return show(p.r, p.c); }, fmt: a => S.fmt[a] || {},
    list: s => { const o = []; each(rng(s), (r, c) => o.push(A(r, c))); return o; }, hidden: r => hiddenRow(r - 1), sel: () => name(sel()), isErr, get S() { return S; },
    calc: f => { try { return hf.calculateFormula(f, 0); } catch { return null; } },
    /* "What-if": palitan ang ilang input sa kopya ng sheet at tingnan kung sumusunod ang mga formula */
    whatIf: (pokes, fn) => { const x = HyperFormula.buildFromArray(matrix({ ...S.cells, ...pokes }), hfOpts); const r = fn(a => { const p = P(a); return x.getCellValue({ sheet: 0, row: p.r, col: p.c }); }, f => x.calculateFormula(f, 0)); x.destroy(); return r; }
  };
  return { init, load, g, tab, toast, select: selectRange, focus: focusGrid, state: () => S, run, COLS, ROWS, L, P, ERR };
})();

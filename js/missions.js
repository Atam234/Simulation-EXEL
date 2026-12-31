/* Laman ng laro: mga function, mga misyon, at kung paano sinusuri ang sagot.
   Sa mga text, ang `B2` ay nagiging pindutang cell at ang `=SUM(...)` ay nagiging code. */
const FUNCS = [
  { n: 'SUM', a: ['number1', '[number2]', '...'], d: 'Kabuuan ng mga number', e: '=SUM(D2:D9)' },
  { n: 'AVERAGE', a: ['number1', '[number2]', '...'], d: 'Karaniwang halaga (average)', e: '=AVERAGE(B2:B15)' },
  { n: 'MAX', a: ['number1', '[number2]', '...'], d: 'Pinakamataas', e: '=MAX(B2:B15)' },
  { n: 'MIN', a: ['number1', '[number2]', '...'], d: 'Pinakamababa', e: '=MIN(B2:B15)' },
  { n: 'COUNT', a: ['value1', '[value2]', '...'], d: 'Ilan ang cell na may number', e: '=COUNT(B2:B15)' },
  { n: 'COUNTA', a: ['value1', '[value2]', '...'], d: 'Ilan ang cell na may laman', e: '=COUNTA(A2:A15)' },
  { n: 'IF', a: ['logical_test', 'value_if_true', '[value_if_false]'], d: 'Pumili ng sagot ayon sa kondisyon', e: '=IF(B2<=C2,"Bili na","Okay")' },
  { n: 'IFS', a: ['logical_test1', 'value_if_true1', '...'], d: 'Maraming kondisyon, sunod-sunod', e: '=IFS(B2>=90,"A",B2>=80,"B",TRUE,"C")' },
  { n: 'IFERROR', a: ['value', 'value_if_error'], d: 'Kapalit na sagot kapag may error', e: '=IFERROR(B2/C2,0)' },
  { n: 'AND', a: ['logical1', '[logical2]', '...'], d: 'TRUE kung totoo lahat', e: '=AND(B2>0,C2>0)' },
  { n: 'OR', a: ['logical1', '[logical2]', '...'], d: 'TRUE kung may kahit isang totoo', e: '=OR(B2=0,C2=0)' },
  { n: 'COUNTIF', a: ['range', 'criteria'], d: 'Ilan ang tumutugma sa kondisyon', e: '=COUNTIF(C2:C11,"Utang")' },
  { n: 'SUMIF', a: ['range', 'criteria', '[sum_range]'], d: 'Kabuuan ng tumutugma lang', e: '=SUMIF(C2:C11,"Utang",B2:B11)' },
  { n: 'SUMIFS', a: ['sum_range', 'criteria_range1', 'criteria1', '...'], d: 'Kabuuan na may maraming kondisyon', e: '=SUMIFS(B2:B11,A2:A11,"Berto",C2:C11,"Utang")' },
  { n: 'XLOOKUP', a: ['lookup_value', 'lookup_array', 'return_array', '[if_not_found]'], d: 'Hanapin sa listahan, kunin ang katapat', e: '=XLOOKUP(D2,$A$2:$A$9,$B$2:$B$9)' },
  { n: 'VLOOKUP', a: ['lookup_value', 'table_array', 'col_index_num', '[range_lookup]'], d: 'Lumang lookup, gumagana sa lahat ng bersyon', e: '=VLOOKUP(D2,$A$2:$B$9,2,FALSE)' },
  { n: 'ROUND', a: ['number', 'num_digits'], d: 'I-round sa ilang decimal', e: '=ROUND(B2*1.2,0)' },
  { n: 'CONCATENATE', a: ['text1', '[text2]', '...'], d: 'Pagdugtungin ang mga text', e: '=CONCATENATE(A2," ",B2)' },
  { n: 'LEN', a: ['text'], d: 'Bilang ng karakter ng text', e: '=LEN(A2)' },
  { n: 'TRIM', a: ['text'], d: 'Alisin ang sobrang space', e: '=TRIM(A2)' },
  { n: 'TODAY', a: [], d: 'Petsa ngayong araw', e: '=TODAY()' }
];

/* Gawing sheet ang mga hanay. T(['A','B'], ['x',1]) → {A1:'A', B1:'B', A2:'x', B2:1} */
const T = (...rows) => Object.fromEntries(rows.flatMap((row, r) => row.map((v, c) => [String.fromCharCode(65 + c) + (r + 1), v]).filter(x => x[1] !== null && x[1] !== '').map(([k, v]) => [k, String(v)])));
const same = (a, b) => typeof a === 'number' && typeof b === 'number' ? Math.abs(a - b) < 0.006 : typeof a === 'string' && typeof b === 'string' ? a.trim().toLowerCase() === b.trim().toLowerCase() : a === b;
const no = msg => ({ msg });

/* Suriin ang mga formula: tama ba ang sagot, formula ba talaga, at sumusunod ba kapag nagbago ang data? */
function F(range, expect, { poke = {}, must, mustMsg } = {}) {
  return g => {
    const cells = g.list(range), want = a => typeof expect === 'function' ? expect(+a.slice(1)) : expect;
    const filled = cells.filter(a => g.raw(a) !== ''); if (!filled.length) return false;
    for (const a of filled) {
      const v = g.val(a);
      if (g.isErr(v)) return no(`May error sa \`${a}\`. ${Sheet.ERR[v.type === 'CYCLE' ? '#CYCLE!' : v.value] || ''}`);
      if (!same(v, g.calc(want(a)))) return no(`Hindi pa tama ang \`${a}\`: ${g.show(a)} ang lumabas. ${g.raw(a)[0] === '=' ? 'Tingnan ulit kung tamang mga cell ang ginagamit ng formula.' : 'Dapat formula ito, na nagsisimula sa =.'}`);
      if (g.raw(a)[0] !== '=') return no(`Tama ang number sa \`${a}\`, pero tinipa mo lang ito. Kapag nagbago ang data, hindi ito susunod. Gawin itong formula.`);
      if (must && !must.test(g.raw(a))) return no(mustMsg);
    }
    if (filled.length < cells.length) return no(`${filled.length} sa ${cells.length} cell pa lang ang may laman. Ituloy hanggang \`${cells.at(-1)}\`.`);
    const bad = g.whatIf(poke, (val, calc) => cells.find(a => !same(val(a), calc(want(a)))));
    return bad ? no(`Tama ang sagot sa \`${bad}\` ngayon, pero hindi ito sumunod nang subukan naming baguhin ang data. Gumamit ng cell reference at hindi ng number na tinipa.`) : true;
  };
}
const has = (cell, want, msg) => g => { const v = g.val(cell); return v === null || v === '' ? false : same(v, want) || no(msg || `Hindi pa tama ang \`${cell}\`: ${g.show(cell)} ang nakasulat.`); };
const allFmt = (range, ok, msg) => g => { const l = g.list(range), n = l.filter(a => ok(g.fmt(a))).length; return n === l.length || (n ? no(msg || `${n} sa ${l.length} cell pa lang ang naka-format. Piliin ang buong range.`) : false); };
const peso = n => '₱' + n.toLocaleString('en-PH', { minimumFractionDigits: Number.isInteger(+n.toFixed(2)) ? 0 : 2, maximumFractionDigits: 2 });

const MISSIONS = [
  {
    t: 'Mula notebook papuntang Excel', skill: 'Cell, row at column',
    kwento: 'Unang araw mo sa tindahan. Nakasulat ang lahat sa lumang notebook, at may mga pahinang basa na ng suka.',
    para: 'Ang Excel ay malaking listahang may address ang bawat kahon. Ang tawag sa kahon ay cell. Ang `B3` ay column B, row 3.',
    bakit: 'Dahil may address ang bawat cell, puwede itong hanapin, ayusin at kuwentahin ng Excel. Hindi iyon kaya ng papel.',
    note: ['Itlog, ₱9, 30 piraso', 'Sardinas, ₱25 (hindi ₱52)'],
    sheet: { cells: T(['Produkto', 'Presyo', 'Dami'], ['Kape sachet', 12, 40], ['Sardinas', 52, 18], ['Noodles', 15, 36]), w: { A: 120 } },
    tasks: [
      { t: 'I-click ang cell `B3`. Tingnan ang Name Box sa kaliwa sa itaas: B3 ang nakasulat.', h: 'Hanapin ang letrang B sa itaas at ang number 3 sa kaliwa. Ang B3 ay kung saan sila nagtatagpo.', a: 'I-click ang kahong may 52.', c: g => g.sel() === 'B3' },
      { t: 'Mali ang presyo ng sardinas. Gawing 25 ang `B3`.', h: 'Piliin ang cell at mag-type agad. Mapapalitan ang luma. Pindutin ang Enter.', a: 'Sa B3, i-type ang 25 at pindutin ang Enter.', c: g => g.val('B3') === 25 },
      { t: 'Idagdag sa row 5 ang itlog mula sa notebook: pangalan sa `A5`, presyo sa `B5`, dami sa `C5`.', h: 'Pagkatapos mag-type, pindutin ang Tab para lumipat sa kanan. Number lang ang ilagay sa presyo at dami.', a: 'A5: Itlog   B5: 9   C5: 30', c: g => { for (const [k, v] of [['A5', 'Itlog'], ['B5', 9], ['C5', 30]]) { const r = has(k, v)(g); if (r !== true) return r; } return true; } }
    ],
    wakas: g => `Nasa Excel na ang ${g.calc('=COUNTA(A2:A5)')} produkto. Kung mabasa man ang notebook, may kopya ka na.`,
    trabaho: 'Data entry, inventory, listahan ng estudyante o customer. Dito nagsisimula ang halos lahat ng gawain sa Excel.', key: ['Tab', 'lipat sa kanan']
  },
  {
    t: 'Ang unang formula', skill: 'Formula at cell reference',
    kwento: 'Bumili ang karinderya sa kanto. Kailangang malaman kung magkano ang babayaran sa bawat produkto.',
    para: 'Ang formula ay kuwentang ginagawa ng Excel para sa iyo. Laging nagsisimula ito sa `=`.',
    bakit: 'Sa calculator, uulit ka sa simula kapag may nagbago. Sa formula na `=B2*C2`, address ang ginagamit, kaya kusang nagbabago ang sagot.',
    sheet: { cells: T(['Produkto', 'Presyo', 'Dami', 'Halaga'], ['Kape sachet', 12, 12]), w: { A: 120 } },
    tasks: [
      { t: 'Sa `D2`, gumawa ng formula na nagpaparami ng presyo sa dami.', h: 'I-type ang =, i-click ang B2, i-type ang * (ito ang times), i-click ang C2, saka Enter.', a: '=B2*C2', c: F('D2', '=B2*C2', { poke: { B2: '7', C2: '31' } }) },
      { t: 'Nagdagdag ng order ang karinderya. Gawing 20 ang `C2` at panoorin ang `D2`.', h: 'Huwag galawin ang D2. Ang C2 lang ang palitan.', a: 'Sa C2, i-type ang 20.', c: g => g.val('C2') === 20 && g.raw('D2')[0] === '=' }
    ],
    wakas: g => `Naging ${peso(g.val('D2'))} ang babayaran nang hindi mo ginalaw ang formula. Iyan ang pinakamahalagang ideya sa Excel.`,
    trabaho: 'Resibo, quotation, invoice, at kahit anong presyo × dami.', key: ['F2', 'buksan ang cell para i-edit']
  },
  {
    t: 'Isang formula, buong listahan', skill: 'AutoFill',
    kwento: 'Walong produkto na ang order. Ayaw mong i-type nang walong beses ang parehong formula.',
    para: 'Kinokopya ng AutoFill ang formula pababa. Kusang nagiging B3, B4, B5 ang B2 sa bawat row.',
    bakit: 'Walong row man o walong libo, isang hila lang. Mas mabilis ito at iwas pa sa maling type.',
    sheet: { cells: { ...T(['Produkto', 'Presyo', 'Dami', 'Halaga'], ['Kape sachet', 12, 20], ['Sardinas', 25, 6], ['Noodles', 15, 24], ['Itlog', 9, 30], ['Suka', 22, 4], ['Toyo', 24, 4], ['Asukal 1/4', 24, 8], ['Sabon bar', 32, 5]), D2: '=B2*C2' }, w: { A: 120 } },
    tasks: [
      { t: 'Kopyahin ang formula ng `D2` hanggang `D9`.', h: 'I-click ang D2. Hilahin pababa ang maliit na parisukat sa kanto nito (fill handle), o i-double-click ito.', a: 'Piliin ang D2:D9 (puwedeng i-type sa Name Box), saka pindutin ang Fill Down sa Home tab.', glow: 'filldown', c: g => g.raw('D3') === '' && g.raw('D9') === '' ? false : F('D2:D9', r => `=B${r}*C${r}`, { poke: { B5: '3', C9: '17' } })(g) },
      { t: 'I-click ang `D6` at basahin ang formula bar sa itaas. Row 6 na ang ginagamit nito.', h: 'I-click lang ang D6 pagkatapos mong mag-fill.', a: 'I-click ang D6. Makikita mo ang =B6*C6.', c: g => g.sel() === 'D6' && g.raw('D6')[0] === '=' }
    ],
    wakas: g => `Nakuwenta ang walong produkto sa isang hila. Pinakamalaki ang ${g.calc('=XLOOKUP(MAX(D2:D9),D2:D9,A2:A9)')} sa halagang ${peso(g.calc('=MAX(D2:D9)'))}.`,
    trabaho: 'Payroll ng maraming empleyado, grades ng buong klase, presyo ng buong katalogo.', key: ['Ctrl+D', 'fill down']
  },
  {
    t: 'Kumita ba tayo?', skill: 'SUM',
    kwento: 'Linggo ng gabi. Ang tanong ni Aling Nena: may natira ba sa benta pagkatapos ng gastos?',
    para: 'Pinagsasama ng SUM ang lahat ng number sa isang range. Ang `B2:B8` ay mula B2 hanggang B8.',
    bakit: 'Mahaba at madaling magkamali ang `=B2+B3+B4+...`. Sa SUM, isang range lang, at kasama agad ang bagong number kapag nagbago ang data.',
    sheet: { cells: T(['Araw', 'Benta', 'Gastos'], ['Lunes', 2150, 1480], ['Martes', 1890, 1320], ['Miyerkoles', 2040, 1610], ['Huwebes', 1760, 1250], ['Biyernes', 2980, 1900], ['Sabado', 3640, 2210], ['Linggo', 3120, 2450], ['Kabuuan'], [], ['Tubo']), w: { A: 110 } },
    tasks: [
      { t: 'Kunin ang kabuuang benta sa `B9` gamit ang SUM.', h: 'I-click ang B9 at pindutin ang AutoSum (Σ). Kusa nitong hinahanap ang mga number sa itaas. Enter para tanggapin.', a: '=SUM(B2:B8)', glow: 'sum', c: F('B9', '=SUM(B2:B8)', { poke: { B4: '9000' }, must: /SUM\(/, mustMsg: 'Tama ang kabuuan. Subukan naman gamit ang SUM para mas maikli.' }) },
      { t: 'Gawin din ito para sa gastos sa `C9`.', h: 'Puwede mong hilahin pakanan ang fill handle ng B9.', a: '=SUM(C2:C8)', glow: 'sum', c: F('C9', '=SUM(C2:C8)', { poke: { C4: '9000' }, must: /SUM\(/, mustMsg: 'Tama ang kabuuan. Subukan naman gamit ang SUM para mas maikli.' }) },
      { t: 'Kuwentahin ang tubo sa `B11`: kabuuang benta bawas kabuuang gastos.', h: 'Gamitin ang mga total na nagawa mo na. Minus sign (-) ang bawas.', a: '=B9-C9', c: F('B11', '=SUM(B2:B8)-SUM(C2:C8)', { poke: { B4: '9000', C3: '10' } }) }
    ],
    wakas: g => `${peso(g.val('B11'))} ang tubo ngayong linggo mula sa bentang ${peso(g.val('B9'))}. May sagot na si Aling Nena bago pa magsara.`,
    trabaho: 'Budget ng pamilya, expense report, financial statement.', key: ['Alt+=', 'AutoSum']
  },
  {
    t: 'Malakas ba ang araw na ito?', skill: 'AVERAGE, MAX at MIN',
    kwento: 'Kumita ng ₱2,900 kahapon. Malaki na ba iyon? Hindi mo masasabi kung wala kang pagkukumparahan.',
    para: 'Ibinibigay ng AVERAGE ang karaniwan, ng MAX ang pinakamataas, at ng MIN ang pinakamababa.',
    bakit: 'Kapag alam mo ang karaniwang benta, alam mo kung gaano karaming paninda ang dapat ihanda at kung kailan may problema.',
    sheet: { cells: { ...T(['Araw', 'Benta'], ...[2150, 1890, 2040, 1760, 2980, 3640, 3120, 2210, 1940, 2085, 1690, 3050, 3815, 2900].map((v, i) => ['Araw ' + (i + 1), v])), D2: 'Karaniwan', D3: 'Pinakamataas', D4: 'Pinakamababa' }, w: { D: 120 } },
    tasks: [
      { t: 'Sa `E2`, kunin ang karaniwang benta ng 14 na araw.', h: 'Average ang Ingles ng karaniwan. I-type ang =AV at piliin sa lumabas na listahan, saka i-drag ang B2 hanggang B15.', a: '=AVERAGE(B2:B15)', c: F('E2', '=AVERAGE(B2:B15)', { poke: { B7: '100' } }) },
      { t: 'Sa `E3`, kunin ang pinakamataas na benta.', h: 'Galing sa maximum ang pangalan ng function.', a: '=MAX(B2:B15)', c: F('E3', '=MAX(B2:B15)', { poke: { B7: '99999' } }) },
      { t: 'Sa `E4`, kunin ang pinakamababang benta.', h: 'Galing sa minimum ang pangalan ng function.', a: '=MIN(B2:B15)', c: F('E4', '=MIN(B2:B15)', { poke: { B7: '1' } }) }
    ],
    wakas: g => `${peso(Math.round(g.val('E2')))} ang karaniwang araw. Kaya ang ₱2,900 kahapon ay ${2900 > g.val('E2') ? 'mas malakas kaysa karaniwan' : 'mas mahina kaysa karaniwan'}.`,
    trabaho: 'Average ng grades, pinakamahabang oras ng delivery, pinakamababang presyo ng supplier.', key: ['Ctrl+Shift+↓', 'piliin hanggang dulo']
  },
  {
    t: 'Report na madaling basahin', skill: 'Formatting',
    kwento: 'Ipapakita ang listahan sa nagpapautang ng puhunan. Tama ang mga number, pero mahirap basahin.',
    para: 'Binabago ng format ang itsura at hindi ang halaga. Ang 0.25 at ang 25% ay iisang number.',
    bakit: 'Kapag may ₱ at %, hindi na kailangang manghula ng nagbabasa. At dahil number pa rin sila, puwede pa ring kuwentahin.',
    sheet: { cells: T(['Produkto', 'Puhunan', 'Presyo', 'Patong'], ['Kape sachet', 9.6, 12, 0.25], ['Sardinas', 20, 25, 0.25], ['Noodles', 12.5, 15, 0.2], ['Itlog', 7.5, 9, 0.2], ['Suka', 17.6, 22, 0.25]), w: { A: 120 } },
    tasks: [
      { t: 'Gawing makapal (Bold) ang header na `A1:D1`.', h: 'I-click ang A1 at i-drag hanggang D1. Saka pindutin ang B sa Home tab.', a: 'Piliin ang A1:D1, saka Ctrl+B.', glow: 'bold', c: allFmt('A1:D1', f => f.b) },
      { t: 'Lagyan ng peso format ang `B2:C6`.', h: 'Huwag i-type ang ₱ sa bawat cell. Piliin ang range at pindutin ang ₱ sa Home tab.', a: 'Piliin ang B2:C6, saka pindutin ang ₱ Currency.', glow: 'cur', c: allFmt('B2:C6', f => f.nf === 'cur') },
      { t: 'Gawing percent ang `D2:D6`.', h: 'Magiging 25% ang 0.25. Hanapin ang % sa Home tab.', a: 'Piliin ang D2:D6, saka pindutin ang % Percent.', glow: 'pct', c: allFmt('D2:D6', f => f.nf === 'pct') }
    ],
    wakas: g => `Malinaw na: ${g.show('B2')} ang puhunan sa kape at ${g.show('D2')} ang patong. Handa na itong ipakita sa iba.`,
    trabaho: 'Lahat ng report na babasahin ng boss, kliyente o guro.', key: ['Ctrl+B', 'bold']
  },
  {
    t: 'Nagtaas ang supplier', skill: 'Absolute reference ($)',
    kwento: 'Tumaas ang puhunan sa lahat ng produkto. Kailangan ng bagong presyo na may 20% patong, at baka magbago pa ang 20% na iyon.',
    para: 'Ikinakandado ng $ ang isang address. Hindi gumagalaw ang `$F$2` kahit saan mo kopyahin ang formula.',
    bakit: 'Isang cell lang ang may patong. Palitan mo iyon at sabay-sabay na magbabago ang lahat ng presyo.',
    sheet: { cells: { ...T(['Produkto', 'Puhunan', 'Bagong presyo'], ['Kape sachet', 10], ['Sardinas', 22], ['Noodles', 13], ['Itlog', 8], ['Suka', 18], ['Toyo', 20], ['Asukal 1/4', 21], ['Sabon bar', 28]), E2: 'Patong', F2: '20%' }, fmt: { E2: { b: 1 }, F2: { nf: 'pct', d: 0, fill: 'y' } }, w: { A: 120, C: 120 } },
    tasks: [
      { t: 'Sa `C2`, kuwentahin ang puhunan na may patong, gamit ang `F2` na nakakandado.', h: 'Puhunan × (1 + patong). Pagkatapos i-click ang F2 sa loob ng formula, pindutin ang F4 (o ang $ sa Formulas tab).', a: '=B2*(1+$F$2)', glow: 'dollar', c: g => { const r = F('C2', '=B2*(1+F2)', { poke: { F2: '0.5', B2: '77' } })(g); return r === true && !/F\$2/.test(g.raw('C2')) ? no('Tama ang sagot, pero hindi pa nakakandado ang F2. Ilagay ang cursor sa F2 sa loob ng formula at pindutin ang F4.') : r; } },
      { t: 'I-fill ang formula hanggang `C9`.', h: 'Gaya ng sa AutoFill: hilahin ang kanto ng C2 pababa.', a: 'Piliin ang C2:C9, saka Ctrl+D.', glow: 'filldown', c: g => g.raw('C3') === '' && g.raw('C9') === '' ? false : F('C2:C9', r => `=B${r}*(1+$F$2)`, { poke: { F2: '0.5' } })(g) },
      { t: 'Subukan ang ibang patong: gawing 25% ang `F2`.', h: 'I-type ang 25% kasama ang percent sign.', a: 'Sa F2, i-type ang 25%.', c: g => same(g.val('F2'), 0.25) || (same(g.val('F2'), 25) ? no('Naging 2500% ang patong. I-type ang 25% kasama ang percent sign.') : false) }
    ],
    wakas: g => `Walong presyo ang nagbago sa isang palit lang. ${peso(g.val('C3'))} na ang sardinas sa patong na ${g.show('F2')}.`,
    trabaho: 'Tax, discount, palitan ng dolyar, komisyon. Lahat ng rate na iisa para sa buong table.', key: ['F4', 'lagyan o alisan ng $']
  },
  {
    t: 'Ano ang dapat bilhin?', skill: 'IF',
    kwento: 'Naubusan ng itlog noong Sabado, ang pinakamalakas na araw. Hindi na dapat maulit.',
    para: 'Nagpapasya ang IF: kung totoo ang kondisyon, ito ang isulat; kung hindi, iyon ang isulat.',
    bakit: 'Ang Excel na ang nagbabantay ng stock. Hindi mo na kailangang isa-isahin ang bawat row araw-araw.',
    sheet: { cells: T(['Produkto', 'Natira', 'Minimum', 'Gagawin'], ['Kape sachet', 34, 20], ['Sardinas', 6, 10], ['Noodles', 12, 15], ['Itlog', 5, 30], ['Suka', 9, 5], ['Toyo', 5, 5], ['Asukal 1/4', 14, 8], ['Sabon bar', 3, 6]), w: { A: 120 } },
    tasks: [
      { t: 'Sa `D2`, isulat ang Bili na kung ang natira ay mas mababa o katumbas ng minimum. Kung hindi, Okay.', h: 'Tatlong bahagi: kondisyon, sagot kung totoo, sagot kung hindi. Ang <= ay "mas mababa o katumbas". May quotation marks ang text.', a: '=IF(B2<=C2,"Bili na","Okay")', c: F('D2', '=IF(B2<=C2,"Bili na","Okay")', { poke: { B2: '1' } }) },
      { t: 'I-fill hanggang `D9`.', h: 'Hilahin ang fill handle ng D2 pababa.', a: 'Piliin ang D2:D9, saka Ctrl+D.', glow: 'filldown', c: g => g.raw('D3') === '' && g.raw('D9') === '' ? false : F('D2:D9', r => `=IF(B${r}<=C${r},"Bili na","Okay")`, { poke: { B4: '15', B9: '80' } })(g) },
      { t: 'Dumating ang 60 itlog. Gawing 65 ang `B5` at tingnan ang `D5`.', h: 'B5 lang ang palitan. Kusang magbabago ang D5.', a: 'Sa B5, i-type ang 65.', c: g => g.val('B5') === 65 && g.raw('D5')[0] === '=' }
    ],
    wakas: g => `${g.calc('=COUNTIF(D2:D9,"Bili na")')} produkto pa ang kailangang bilhin. Okay na ang itlog bago mag-Sabado.`,
    trabaho: 'Pasado o bagsak, late o hindi, bayad o overdue, may bonus o wala.', key: ['Ctrl+D', 'fill down']
  },
  {
    t: 'Ang listahan ng utang', skill: 'COUNTIF at SUMIF',
    kwento: 'Sampung nakalista, may bayad na at may hindi pa. Magkano pa ba talaga ang nasa labas?',
    para: 'Binibilang ng COUNTIF ang mga tumutugma. Pinagsasama ng SUMIF ang halaga ng mga tumutugma lang.',
    bakit: 'Sasagutin nito ang "magkano ang utang ni Berto?" nang hindi mo pinipili ang mga row isa-isa.',
    sheet: { cells: { ...T(['Pangalan', 'Halaga', 'Status'], ['Berto', 120, 'Utang'], ['Luz', 85, 'Bayad'], ['Karding', 240, 'Utang'], ['Berto', 65, 'Utang'], ['Tess', 150, 'Bayad'], ['Luz', 40, 'Utang'], ['Karding', 95, 'Bayad'], ['Berto', 180, 'Bayad'], ['Tess', 75, 'Utang'], ['Karding', 110, 'Utang']), E2: 'Ilan ang utang', E3: 'Kabuuang utang', E4: 'Lahat ng lista ni Berto' }, w: { E: 160 } },
    tasks: [
      { t: 'Sa `F2`, bilangin kung ilang row ang may status na Utang.', h: 'COUNTIF(saan titingin, ano ang hahanapin). Column C ang titingnan.', a: '=COUNTIF(C2:C11,"Utang")', c: F('F2', '=COUNTIF(C2:C11,"Utang")', { poke: { C3: 'Utang' } }) },
      { t: 'Sa `F3`, kunin ang kabuuang halaga ng mga Utang.', h: 'SUMIF(saan titingin, ano ang hahanapin, ano ang pagsasamahin). Halaga sa column B ang huli.', a: '=SUMIF(C2:C11,"Utang",B2:B11)', c: F('F3', '=SUMIF(C2:C11,"Utang",B2:B11)', { poke: { C3: 'Utang', B4: '1' } }) },
      { t: 'Sa `F4`, kunin ang kabuuan ng lahat ng lista ni Berto, bayad man o hindi.', h: 'Sa column A naman hanapin ang "Berto".', a: '=SUMIF(A2:A11,"Berto",B2:B11)', c: F('F4', '=SUMIF(A2:A11,"Berto",B2:B11)', { poke: { B5: '9', A6: 'Berto' } }) }
    ],
    wakas: g => `${peso(g.val('F3'))} pa ang nasa labas mula sa ${g.val('F2')} lista. Alam mo na kung sino ang sisingilin nang maayos.`,
    trabaho: 'Gastos kada kategorya, benta kada branch, attendance kada empleyado.', key: ['Ctrl+Z', 'bawiin ang huling ginawa']
  },
  {
    t: 'Magkano nga ulit ito?', skill: 'XLOOKUP',
    kwento: 'Mahaba ang pila. Bawat order, hinahanap mo pa sa listahan ang presyo.',
    para: 'Hinahanap ng XLOOKUP ang isang bagay sa isang column at ibinabalik ang katapat nito sa ibang column.',
    bakit: 'Isang price list lang ang ina-update mo. Lahat ng order, doon kumukuha ng presyo, kaya walang luma at walang mali.',
    sheet: { cells: { ...T(['Produkto', 'Presyo', '', 'Order', 'Dami', 'Presyo', 'Halaga'], ['Kape sachet', 13, '', 'Itlog', 12], ['Sardinas', 28, '', 'Suka', 1], ['Noodles', 16, '', 'Kape sachet', 6], ['Itlog', 10, '', 'Sabon bar', 2], ['Suka', 23, '', 'Sardinas', 3], ['Toyo', 25], ['Asukal 1/4', 26], ['Sabon bar', 35]) }, fmt: Object.fromEntries('ABDEFG'.split('').map(c => [c + 1, { b: 1, fill: 'g' }])), w: { A: 110, C: 40, D: 110 } },
    tasks: [
      { t: 'Sa `F2`, hanapin ang presyo ng order na nasa `D2`. Ikandado ang mga range ng price list.', h: 'XLOOKUP(hinahanap, column ng pangalan, column ng presyo). Pindutin ang F4 pagkapili sa A2:A9 at sa B2:B9.', a: '=XLOOKUP(D2,$A$2:$A$9,$B$2:$B$9)', glow: 'dollar', c: F('F2', '=XLOOKUP(D2,$A$2:$A$9,$B$2:$B$9)', { poke: { B5: '11', D2: 'Toyo' } }) },
      { t: 'I-fill hanggang `F6`.', h: 'Kung may #N/A, malamang hindi nakakandado ng $ ang range at bumaba ito kasama ng formula.', a: 'Piliin ang F2:F6, saka Ctrl+D.', glow: 'filldown', c: g => { if (g.raw('F3') === '' && g.raw('F6') === '') return false; if (!/A\$2:\$?A\$9.*B\$2:\$?B\$9|A\$2:\$?B\$9|\$?A:\$?A|\$?A:\$?B/.test(g.raw('F2'))) return no('Hindi pa nakakandado ang mga range sa F2. Lagyan ng $, gaya ng `$A$2:$A$9`, saka mag-fill ulit.'); return F('F2:F6', r => `=XLOOKUP(D${r},$A$2:$A$9,$B$2:$B$9)`, { poke: { D3: 'Kape sachet', D6: 'Sabon bar', B9: '50' } })(g); } },
      { t: 'Kuwentahin ang halaga ng bawat order sa `G2:G6`.', h: 'Dami × Presyo, saka i-fill pababa.', a: 'Sa G2: =E2*F2, saka i-fill hanggang G6.', c: F('G2:G6', r => `=E${r}*F${r}`, { poke: { E3: '9' } }) }
    ],
    wakas: g => `${peso(g.calc('=SUM(G2:G6)'))} ang limang order, at hindi ka na tumingin sa listahan. Kung VLOOKUP ang nasa Excel mo (2019 pababa), pareho ang ideya.`,
    trabaho: 'Pangalan mula sa employee ID, presyo mula sa product code, grade mula sa student number.', key: ['F4', 'ikandado ang range']
  },
  {
    t: 'Ano ang pinakamabenta?', skill: 'Sort at Filter',
    kwento: 'Maliit lang ang estante sa harap. Mga pinakamabenta lang dapat ang nandoon.',
    para: 'Inaayos ng Sort ang pagkakasunod-sunod. Itinatago ng Filter ang mga hindi mo kailangan ngayon.',
    bakit: 'Mula sa magulong listahan, makikita mo agad ang nangunguna. Walang nabubura sa Filter; nakatago lang.',
    sheet: { cells: T(['Produkto', 'Kategorya', 'Nabenta'], ['Kape sachet', 'Inumin', 210], ['Sardinas', 'Pagkain', 64], ['Softdrinks', 'Inumin', 148], ['Noodles', 'Pagkain', 175], ['Sabon bar', 'Panlaba', 38], ['Itlog', 'Pagkain', 320], ['Juice pack', 'Inumin', 96], ['Powder soap', 'Panlaba', 112], ['Biskwit', 'Pagkain', 134]), w: { A: 120 } },
    tasks: [
      { t: 'Ayusin ang table ayon sa Nabenta, mula pinakamalaki hanggang pinakamaliit.', h: 'I-click ang isang cell sa column C (hindi kailangang piliin ang lahat). Sa Data tab, pindutin ang Z→A.', a: 'I-click ang C2, buksan ang Data tab, pindutin ang Sort Z→A.', glow: 'desc', c: g => { const v = g.list('C2:C10').map(g.val), up = v.every((x, i) => !i || v[i - 1] <= x); if (up) return no('Pinakamaliit ang nauna. Gamitin ang Z→A (Largest to Smallest).'); if (!v.every((x, i) => !i || v[i - 1] >= x)) return false; return g.val('A2') === 'Itlog' && g.val('A10') === 'Sabon bar' || no('Nahiwalay ang mga pangalan sa mga number. Pindutin ang Undo at mag-click ng isang cell lang bago mag-sort.'); } },
      { t: 'I-on ang Filter at ipakita lang ang Inumin.', h: 'Pindutin ang Filter sa Data tab. Lalabas ang arrow sa header. Sa Kategorya, alisin ang check sa Select All at i-check ang Inumin.', a: 'Data tab → Filter → arrow sa B1 → Inumin lang ang may check → OK.', glow: 'filter', c: g => { if (!g.S.filter) return false; const vis = g.list('B2:B10').filter(a => !g.hidden(+a.slice(1))); return vis.length < 9 && (vis.length === 3 && vis.every(a => g.val(a) === 'Inumin') || no('May ibang kategorya pang nakikita, o may Inumin na nakatago.')); } }
    ],
    wakas: () => 'Itlog ang nangunguna sa lahat, at kape sa mga inumin. Sila ang ilalagay sa estante sa harap.',
    trabaho: 'Top 10 na customer, mga order ngayong buwan, mga empleyado ng isang department.', key: ['Ctrl+Shift+L', 'i-on o i-off ang Filter']
  },
  {
    t: 'Isang tingin, alam na', skill: 'Conditional formatting at Chart',
    kwento: 'Uuwi ang anak ni Aling Nena galing abroad. Gusto niyang makita ang lagay ng tindahan sa isang tingin.',
    para: 'Kinukulayan ng Conditional Formatting ang mga cell na dapat mapansin. Ginagawang larawan ng Chart ang mga number.',
    bakit: 'Mas mabilis makita ng mata ang kulay at taas ng bar kaysa magbasa ng pitong row. Nagbabago rin sila kasabay ng data.',
    sheet: { cells: T(['Araw', 'Benta'], ['Lunes', 2150], ['Martes', 1890], ['Miyerkoles', 2040], ['Huwebes', 1760], ['Biyernes', 2980], ['Sabado', 3640], ['Linggo', 3120]), fmt: { A1: { b: 1 }, B1: { b: 1 } }, w: { A: 110 } },
    tasks: [
      { t: 'Sa `B2:B8`, kulayan ang mga bentang mas mababa sa 2000.', h: 'Piliin muna ang range. Sa Home tab, pindutin ang Conditional Formatting, piliin ang Less than, at ilagay ang 2000.', a: 'Piliin ang B2:B8 → Conditional Formatting → Less than → 2000 → OK.', glow: 'cf', c: g => { const k = g.S.cf; if (!k.length) return false; return k.some(x => x.op === 'lt' && x.v === 2000 && x.c0 <= 1 && x.c1 >= 1 && x.r0 <= 1 && x.r1 >= 7) || no('May rule na, pero dapat Less than 2000 ito para sa buong `B2:B8`. Puwede mong burahin ang luma gamit ang Clear Rules.'); } },
      { t: 'Gumawa ng Column chart mula sa `A1:B8`.', h: 'Piliin ang data kasama ang headers, buksan ang Insert tab, at pindutin ang Column.', a: 'Piliin ang A1:B8 → Insert tab → Column.', glow: 'bar', c: g => { const k = g.S.chart; if (!k) return false; return k.type === 'bar' && k.c0 === 0 && k.c1 === 1 && k.r0 <= 1 && k.r1 === 7 || no('May chart na, pero Column dapat ito at galing sa `A1:B8`. Burahin ang chart, piliin ang data, at subukan ulit.'); } }
    ],
    wakas: () => 'Kitang-kita: mahina ang Martes at Huwebes, at rurok ang Sabado. Doon dapat dagdagan ang paninda.',
    trabaho: 'Presentation sa meeting, sales dashboard, project report sa school.', key: ['Ctrl+A', 'piliin ang buong table']
  },
  {
    t: 'Pista ng barangay', skill: 'Lahat ng natutunan mo',
    kwento: 'Pinakamalaking araw ng taon. Sa iyo ipinagkatiwala ang buong sheet: presyo, kita, pasya at report.',
    para: 'Sa totoong trabaho, hindi hiwa-hiwalay ang mga tool. Sunod-sunod silang ginagamit para sagutin ang isang tanong.',
    bakit: 'Ito ang daloy ng halos lahat ng Excel file: data, kuwenta, pasya, buod, larawan.',
    sheet: { cells: { ...T(['Produkto', 'Kategorya', 'Puhunan', 'Nabenta', 'Presyo', 'Kita', 'Status'], ['Kape sachet', 'Inumin', 10, 260], ['Softdrinks', 'Inumin', 15, 310], ['Juice pack', 'Inumin', 9, 120], ['Noodles', 'Pagkain', 13, 140], ['Itlog', 'Pagkain', 8, 420], ['Biskwit', 'Pagkain', 8, 180], ['Sabon bar', 'Panlaba', 28, 22], ['Powder soap', 'Panlaba', 12, 75]), I1: 'Patong', J1: '25%', I2: 'Kabuuang kita', I5: 'Kategorya', J5: 'Kita', I6: 'Inumin', I7: 'Pagkain', I8: 'Panlaba' }, fmt: { ...Object.fromEntries('ABCDEFG'.split('').map(c => [c + 1, { b: 1, fill: 'g' }])), J1: { nf: 'pct', d: 0, fill: 'y' }, I5: { b: 1 }, J5: { b: 1 } }, w: { A: 110, C: 80, D: 80, E: 80, F: 90, G: 80, H: 30, I: 120 } },
    tasks: [
      { t: 'Presyo sa `E2:E9`: puhunan na may patong na nasa `J1`.', h: 'Gaya ng araw na nagtaas ang supplier. Ikandado ang J1.', a: 'E2: =C2*(1+$J$1), i-fill hanggang E9.', c: F('E2:E9', r => `=C${r}*(1+$J$1)`, { poke: { J1: '0.4' } }) },
      { t: 'Kita sa `F2:F9`: tubo sa isang piraso × nabenta.', h: 'Presyo bawas puhunan muna, kaya kailangan ng parentheses.', a: 'F2: =(E2-C2)*D2, i-fill hanggang F9.', c: F('F2:F9', r => `=(E${r}-C${r})*D${r}`, { poke: { J1: '0.4', D4: '9' } }) },
      { t: 'Status sa `G2:G9`: Sulit kung ang kita ay 500 pataas, Mahina kung hindi.', h: 'IF na may >=. May quotation marks ang text.', a: 'G2: =IF(F2>=500,"Sulit","Mahina"), i-fill hanggang G9.', c: F('G2:G9', r => `=IF(F${r}>=500,"Sulit","Mahina")`, { poke: { J1: '0.6' } }) },
      { t: 'Kabuuang kita sa `J2`.', h: 'Pagsamahin ang buong column F.', a: '=SUM(F2:F9)', c: F('J2', '=SUM(F2:F9)', { poke: { J1: '0.4' } }) },
      { t: 'Kita kada kategorya sa `J6:J8`. Isang formula lang, saka i-fill.', h: 'SUMIF. Ikandado ang mga range pero hayaang gumalaw ang I6.', a: 'J6: =SUMIF($B$2:$B$9,I6,$F$2:$F$9), i-fill hanggang J8.', c: F('J6:J8', r => `=SUMIF($B$2:$B$9,I${r},$F$2:$F$9)`, { poke: { J1: '0.4', B7: 'Inumin' } }) },
      { t: 'Gawing peso ang `J6:J8`, saka gumawa ng chart mula sa `I5:J8`.', h: 'Home tab para sa ₱, Insert tab para sa chart. Kahit anong uri ng chart.', a: 'Piliin ang J6:J8 → ₱. Piliin ang I5:J8 → Insert → Column.', glow: 'bar', c: g => { const f = allFmt('J6:J8', x => x.nf === 'cur')(g), k = g.S.chart, ok = k && k.c0 === 8 && k.c1 === 9 && k.r0 >= 4 && k.r0 <= 5 && k.r1 === 7; if (f === true && ok) return true; return f === true || ok ? no(ok ? 'May chart na. Kulang na lang ang peso format sa `J6:J8`.' : k ? 'Dapat galing sa `I5:J8` ang chart.' : 'May peso format na. Chart na lang ang kulang.') : false; } }
    ],
    wakas: g => `${peso(g.val('J2'))} ang kita sa pista, at ${g.calc('=XLOOKUP(MAX(J6:J8),J6:J8,I6:I8)')} ang nagdala. Kaya mo nang patakbuhin ang tindahan gamit ang Excel.`,
    trabaho: 'Ganito ang hitsura ng totoong sales report. Kaya mo nang gumawa ng sarili mo.', key: ['Ctrl+Z', 'huwag matakot magkamali']
  }
];

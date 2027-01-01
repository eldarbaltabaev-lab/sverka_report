/* Вымышленные файлы: наш Report за день и выгрузка с корпоративного сайта. Имена и компании придуманы. */
const XL = require('../lib/xlsx-0.20.3.full.min.js');
const book = (o) => {
  const wb = XL.utils.book_new();
  for (const k in o) XL.utils.book_append_sheet(wb, XL.utils.aoa_to_sheet(o[k]), k);
  return Buffer.from(XL.write(wb, { type: 'array', bookType: 'xlsx' }));
};
const mime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  X = (name, buffer) => ({ name, mimeType: mime, buffer });
/* имя, компания, департамент, кост-код, завтрак, обед, ужин */
const PEOPLE = [
  ['Aidar Testov', 'AO "PRIMER-KAZAKHSTAN"', 'OPERATIONS', '03-1-02-00001-25', '06:03:57', '12:53:39', '18:50:35'],
  ['Ivan Primerov', 'AO "PRIMER-KAZAKHSTAN"', 'OPERATIONS', '03-1-02-00001-25', '06:10:21', '', '19:40:10'],
  ['Petr Obrazcov', 'TOO OBRAZEC', 'COMMERCIAL', '03-1-02-00002-25', '05:44:47', '11:30:56', '17:06:49'],
  ['Saule Primerova', 'TOO OBRAZEC', 'COMMERCIAL', '03-1-02-00002-25', '', '11:34:48', '18:39:05'],
  ['Marat Vymyshlenov', 'TOO VYDUMKA', 'SECURITY', '03-1-02-00003-25', '06:41:19', '12:05:03', ''],
];
const p2 = (n) => String(n).padStart(2, '0'),
  day = (d) => Date.UTC(2026, 11, d) / 864e5 + 25569;
const sums = (L) => [4, 5, 6].map((j) => L.filter((r) => r[j]).length),
  nb = (r) => [4, 5, 6].filter((j) => r[j]).length;
const fmt = (buf) => buf;
/* наш файл: имя в первом столбце, после времени 1/0. num — вид с номером и без единиц; date — своя дата у строки; total — «Total» в шапке, обычно сумма приёмов, null — нет; side — лист Take Away */
const own = (d, L, { num, date = {}, side, total = sums(L).reduce((a, n) => a + n, 0) } = {}) => {
  const A = [[null, total == null ? null : 'Total: ' + total], num ? ['№ ', 'Full Name', 'Organization', 'Department', 'Cost Code', 'Date', 'Nb Meals', '1.Breakfast', null, '2.Lunch', null, '3.Dinner', null] : ['Full Name', 'Organization', 'Department', 'Cost Code', 'Date', 'Nb Meals', '1.Breakfast', null, '2.Lunch', null, '3.Dinner', null]];
  const one = (v) => [v || null, num ? null : v ? 1 : 0];
  L.forEach((r, i) => A.push([...(num ? [i + 1] : []), ...r.slice(0, 4), i in date ? date[i] : `${p2(d)}.12.2026`, nb(r), ...one(r[4]), ...one(r[5]), ...one(r[6])]));
  const s = sums(L),
    z = num ? [''] : [];
  A.push([...z, L[0][1], 'Total', '', '', `${p2(d)}.12.2026`, 1, 1, '', 1, '', 1, ''], [...z, null, 'Grand Total', '', '', `${p2(d)}.12.2026`, s[0] + s[1] + s[2], s[0], '', s[1], '', s[2], '']);
  return X(`Meals_report_by_company_${p2(d)}.12.2026.xlsx`, fmt(book({ 'Meals report by company (Securi': A, ...(Array.isArray(side) ? { 'Take Away': [['Take away'], ...side] } : side || {}) })));
};
/* восьмое значение у человека — время в столбце «Out of time»; столбец появляется, только если оно у кого-то есть.
   выгрузка: дни [[число, люди]]. byMan — по людям, имя только в первой из его строк */
const siteRows = (D, { from = D[0][0], to = D[D.length - 1][0], byMan, outName = '4.Out of time' } = {}) => {
  const A = [
    [null, null, null, null, 'Meals Report'],
    [null, null, null, null, `From 12/${from}/2026 to 12/${to}/2026`],
    [day(from), null, '', null, null, '', '', null, '', 'Total: 1'],
    ['№ ', 'Full Name', 'Personnel Number', '', '', 'Organization', 'Department', '', 'Cost Code', 'Date', 'Nb Meals', '1.Breakfast', '', '2.Lunch', '', '3.Dinner', '', ...(D.some(([, L]) => L.some((r) => r[7])) ? [outName, ''] : [])],
  ];
  const T = 'Tripod_1 Canteen',
    row = (n, r, d, blank) => [n, blank ? '' : r[0], '0', '', '', blank ? '' : r[1], r[2], '', r[3], new Date(2026, 11, d), nb(r), r[4], r[4] && T, r[5], r[5] && T, r[6], r[6] && T, ...(r[7] ? [r[7], T] : [])];
  let n = 0;
  if (byMan) D[0][1].forEach((r) => D.forEach(([d, L], i) => A.push(row(++n, L.find((x) => x[0] === r[0]), d, i > 0))));
  else
    D.forEach(([d, L]) => {
      L.forEach((r) => A.push(row(++n, r, d)));
      A.push(['', 'Sub Total', '', '', '', '', '', '', '', '', 1, 1, '', 1, '', 1, '']);
    });
  A.push(['', 'Total', '', '', '', '', '', '', '', new Date(2026, 11, from), 1, 1, '', 1, '', 1, '']);
  return A;
};
/* blocks — каждый день отдельным куском со своей шапкой, у чётных дней столбцы сдвинуты на один; noDate — в строках нет даты, она только в From … to … */
const site = (D, o = {}) => {
  let A = o.blocks ? D.flatMap((x) => siteRows([x], o).map((r) => (x[0] % 2 ? r : [null, ...r]))) : siteRows(D, o);
  if (o.noDate) A = A.map((r) => r.map((c) => (c instanceof Date ? null : c)));
  const ws = XL.utils.aoa_to_sheet(A, { cellDates: false }),
    wb = XL.utils.book_new();
  XL.utils.book_append_sheet(wb, ws, 'Meals report by company (Securi');
  return X('Meals_report_by_company_Security_Expert.xlsx', Buffer.from(XL.write(wb, { type: 'array', bookType: 'xlsx' })));
};
/* месяц целиком; gone: {число: [имена, которых нет в выгрузке]} */
const month = (n, gone) => {
  const all = Array.from({ length: n }, (_, i) => i + 1);
  return { ours: all.map((d) => own(d, PEOPLE, { num: d % 2 === 0 })), site: site(all.map((d) => [d, PEOPLE.filter((p) => !(gone[d] || []).includes(p[0]))])) };
};
const record = () => X('Meals_sheet_record_05.12.2026.xlsx', book({ Details: [['Person Name', 'Organization', 'Cost Code', 'Date', 'Nb Meals', '1 - BREAKFAST', '5 - BREAKFAST (TAKE AWAY)', '2 - LUNCH', '3 - DINNER', '9 - PACKED MEALS'], ['Aidar Testov', 'TOO', '1', '05.12.2026', 1, 1, 0, 0, 0, 0]] }));
/* удалить столбец приёма из первого листа; whole — вместе со столбцом 1/0 рядом, clear — столбец оставить, но пустым */
const cut = (f, re, { whole = true, clear } = {}) => {
  const wb = XL.read(f.buffer, { type: 'buffer' }),
    n = wb.SheetNames[0],
    A = XL.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: null }),
    h = A.findIndex((r) => r.some((c) => /cost code/i.test(c ?? ''))),
    j = A[h].findIndex((c) => re.test(c ?? ''));
  A.forEach((r, i) => (clear ? i > h && ((r[j] = null), (r[j + 1] = null)) : r.splice(j, whole ? 2 : 1)));
  wb.Sheets[n] = XL.utils.aoa_to_sheet(A);
  return { ...f, buffer: Buffer.from(XL.write(wb, { type: 'array', bookType: 'xlsx' })) };
};
/* правка готового файла: fn получает строки первого листа и номер шапки */
const edit = (f, fn) => {
  const wb = XL.read(f.buffer, { type: 'buffer' }),
    n = wb.SheetNames[0],
    A = XL.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: null });
  fn(A, A.findIndex((r) => r.some((c) => /cost code/i.test(c ?? ''))));
  wb.Sheets[n] = XL.utils.aoa_to_sheet(A);
  return { ...f, buffer: Buffer.from(XL.write(wb, { type: 'array', bookType: 'xlsx' })) };
};
/* другое название столбца */
const rename = (f, re, name) => edit(f, (A, h) => (A[h][A[h].findIndex((c) => re.test(c ?? ''))] = name));
/* Туран: «3.Night Dinner» стоит перед «3.Dinner». Третьего человека в выгрузке нет, у второго пропал ночной обед */
const turan = () => {
  const L = [
      ['Aidar Testov', '06:00:00', '12:10:00', '', '18:40:00'],
      ['Ivan Primerov', '06:10:00', '', '01:15:00', '19:00:00'],
      ['Petr Obrazcov', '', '', '00:40:10', ''],
      ['Saule Primerova', '', '12:20:00', '', '18:10:00'],
    ],
    H = ['1.Breakfast', '2.Lunch', '3.Night Dinner', '3.Dinner'],
    c = ['TOO OBRAZEC', '03-1-02-00002-25'],
    n = (r) => r.slice(1).filter(Boolean).length;
  const ours = [[null, 'Total: ' + L.reduce((a, r) => a + n(r), 0)], ['Full Name', 'Organization', 'Department', 'Cost Code', 'Date', 'Nb Meals', ...H.flatMap((h) => [h, null])], ...L.map((r) => [r[0], c[0], 'KITCHEN', c[1], '05.12.2026', n(r), ...r.slice(1).flatMap((v) => [v || null, v ? 1 : 0])])],
    theirs = [[null, 'From 12/5/2026 to 12/5/2026'], ['Full Name', 'Personnel Number', 'Organization', 'Cost Code', 'Date', 'Nb Meals', ...H.flatMap((h) => [h, ''])], ...L.filter((r, i) => i !== 2).map((r) => (r[0] === 'Ivan Primerov' ? [...r.slice(0, 3), '', r[4]] : r)).map((r) => [r[0], '0', c[0], c[1], '05.12.2026', n(r), ...r.slice(1).flatMap((v) => [v || null, v ? 'Turan Canteen Tripod 1' : ''])])];
  return { ours: X('Meals_report_by_company_05.12.2026.xlsx', book({ 'Meals report by company (Securi': ours })), site: X('Security_Expert.xlsx', book({ 'Meals report by company (Securi': theirs })) };
};
module.exports = {turan, edit, rename, PEOPLE, own, site, month, record, book, X, cut };

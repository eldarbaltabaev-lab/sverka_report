/* Поиск пропавших на вымышленных данных: node tests/core.test.js */
const C = require('../core.js'),
  XL = require('../lib/xlsx-0.20.3.full.min.js'),
  F = require('./fake.js');
let ok = 0,
  bad = 0;
const t = (n, c, x) => {
  c ? ok++ : bad++;
  console.log((c ? '✓ ' : '✗ ') + n + (c || x === undefined ? '' : ' → ' + JSON.stringify(x).slice(0, 500)));
};
const own = (f) => C.ours(C.read(f.buffer, f.name))[0],
  site = (f) => C.read(f.buffer, f.name);
const M = F.month(31, { 1: ['Aidar Testov', 'Ivan Primerov'], 2: ['Ivan Primerov'], 31: ['Petr Obrazcov'] });
const days = Object.fromEntries(M.ours.map(own).map((f) => [f.day, f]));
const exp = site(M.site);
t('месяц: прочитан 31 наш файл, день каждого верный', Object.keys(days).length === 31 && days['2026-12-31'].rows.length === F.PEOPLE.length, Object.keys(days));
t('выгрузка узнана, период из строки From … to …', exp.site && exp.from === '2026-12-01' && exp.to === '2026-12-31', [exp.site, exp.from, exp.to]);
t('наш файл не похож на выгрузку', !days['2026-12-01'].site);
let r = C.compare(days, [exp]);
const lost = (r, d) => r.days.find((x) => x.d === d).lost.map((p) => p.nm).join();
t('1 декабря: пропали ровно те двое', lost(r, '2026-12-01') === 'Aidar Testov,Ivan Primerov', lost(r, '2026-12-01'));
t('2 и 31 декабря: по одному', lost(r, '2026-12-02') === 'Ivan Primerov' && lost(r, '2026-12-31') === 'Petr Obrazcov');
t('в остальные дни никто не пропал', r.days.reduce((a, x) => a + x.lost.length, 0) === 4);
t('человек, которого нет только 2 декабря, не теряется из-за других дней', r.people.find((p) => p.nm === 'Ivan Primerov').days.join() === '2026-12-01,2026-12-02');
t('данные пропавшего из нашего файла: компания, департамент, кост-код, время', (() => {
  const p = r.days[0].lost[0],
    q = F.PEOPLE.find((x) => x[0] === p.nm);
  return p.o === q[1] && p.dep === q[2] && p.c === q[3] && /^\d\d:\d\d:\d\d$/.test(p.b);
})(), r.days[0].lost[0]);

const cmp = (ownRows, siteRows, o) => C.compare({ '2026-12-05': own(F.own(5, ownRows, o)) }, [site(F.site([[5, siteRows]]))]).days[0];
const [a, b, c] = F.PEOPLE;
t('регистр, лишние пробелы и запятая в имени не мешают', !cmp([a, b], [[' ' + a[0].toUpperCase().replace(' ', '  '), ...a.slice(1)], [b[0].replace(' ', ', '), ...b.slice(1)]]).lost.length);
t('ищем только по имени: другая компания и пустой кост-код не мешают', !cmp([a, b], [[a[0], 'DRUGAYA', a[2], '', ...a.slice(4)], b]).lost.length);
let x = cmp([a, b], [['Aydar Testof', ...a.slice(1)], b]);
t('имя отличается на 2 буквы, время то же: не пропавший, а отдельный список', !x.lost.length && !x.extra.length && !x.part.length && x.sum.n === 0 && x.twin.length === 1 && x.twin[0].nm === a[0] && x.twin[0].as === 'Aydar Testof', x);
x = cmp([a, b], [['Marat Drugoy', ...a.slice(1)], b]);
t('совсем другое имя в то же время: человек в пропавших, рядом подсказка', x.lost.length === 1 && x.lost[0].like === 'Marat Drugoy' && !x.twin.length && x.extra.length === 1, x);
x = cmp([a, b], [['Aydar Testof', ...a.slice(1, 4), '06:06:06', ...a.slice(5)], b]);
t('имя похоже, но время другое: это два человека', x.lost.length === 1 && !x.lost[0].like && !x.twin.length && x.extra.length === 1, x);
x = cmp([a, b], [['Aidar Testova', ...a.slice(1)], ['Aidar Testovb', ...a.slice(1)], b]);
t('подходят двое: не гадаем, человек остаётся в пропавших', x.lost.length === 1 && x.lost[0].like && !x.twin.length && x.extra.length === 2, x);
x = cmp([a, ['Aidar Testoff', ...a.slice(1)], b], [['Aidar Testof', ...a.slice(1)], b]);
t('на одну запись выгрузки двое наших: никого не списываем', x.lost.length === 2 && !x.twin.length && x.extra.length === 1, x);
x = cmp([a, ['Aydar Testof', ...a.slice(1, 4), '06:06:06', ...a.slice(5)], b], [['Aydar Testof', ...a.slice(1, 4), '06:06:06', ...a.slice(5)], b]);
t('похожий человек сам есть в нашем отчёте: пропавший остаётся пропавшим', x.lost.length === 1 && x.lost[0].nm === a[0] && !x.twin.length, x);
{
  const own2 = (d) => own(F.own(d, [a, b])),
    W = C.compare({ '2026-12-05': own2(5), '2026-12-06': own2(6), '2026-12-07': own2(7) }, [site(F.site([[5, [['Aydar Testov', ...a.slice(1)], b]], [6, [['Aydar Testov', ...a.slice(1)], b]], [7, [b]]]))]);
  t('по всем дням: имя в общем списке с днями, пропавшим считается только настоящий день', W.twins.length === 1 && W.twins[0].days.join() === '2026-12-05,2026-12-06' && W.people.length === 1 && W.people[0].days.join() === '2026-12-07' && W.firms[0].rec === 1, W);
}
x = cmp([a, b], [[...a.slice(0, 4), a[4], a[5], ''], b]);
t('пропал только ужин: человек найден, приём отмечен отдельно', !x.lost.length && x.part.length === 1 && !x.part[0].b && x.part[0].d === a[6], x);
x = cmp([a, b], [a, a, b, c]);
t('дубль и лишний человек в выгрузке не мешают', !x.lost.length && x.extra.length === 1 && x.dup === 1, x);
x = C.compare({ '2026-12-05': own(F.own(5, [a, b], { side: [[c[0]]] })) }, [site(F.site([[5, [a, b, c]]]))]).days[0];
t('человек только с листа «Take Away» — наш, в выгрузке он не лишний', !x.extra.length && x.a === 3, x.extra);
/* остальные листы: с номером и без, с шапкой и без, дата числом, повторы, заголовки */
const five = own(
  F.own(5, [a, b], {
    side: {
      'Ошибка выгрузки': [
        ['Зарегистрированы множество раз'],
        ['ФИО', 'КОМПАНИЯ', 'ДЕПАРТАМЕНТ', 'КОСТ-КОД', 'ДАТА', null, 'ЗАВТРАК', null, 'ОБЕД', null, 'УЖИН', null],
        [b[0], b[1], b[2], b[3], 46361, 1, null, 0, null, 0, '19:30:00', 1, 'Лишние приёмы удалены', b[0]],
        ['Сотрудники были переведены в другую компанию', null, null, null, null, null, null, null, null, null, null, null, 'Был удалён с отчёта'],
        ['Timur Listov', 'TOO LISTOK', 'SECURITY', '03-1-02-00009-25', 46361, 2, null, 0, '12:01:02', 1, '18:03:04', 1, null, 'Timur Listov'],
      ],
      'take away': [
        ['Сотрудники взяли завтрак с собой'],
        ['113', 'Timur Listov', 'TOO LISTOK', 'SECURITY', '03-1-02-00009-25', '05.12.2026', '1', '06:07:08'],
        [114, 'Lena Bokova', 'TOO BOKOVOY', 'COMMERCIAL', 820501, '05.12.2026', 1, '05:17:55', 1, 'пояснение', 'Lena Bokova'],
        [115, a[0], a[1], a[2], a[3], '05.12.2026', 1, '05:59:06', 1],
      ],
      Лист3: [['Marat Odinokov'], ['Просто заметка для себя']],
    },
  }),
);
const add = five.rows.filter((p) => p.src);
t('другие листы: взяты только те, кого нет на первом, без повторов', five.rows.length === 5 && add.map((p) => p.nm).join() === 'Timur Listov,Lena Bokova,Marat Odinokov', add);
t('данные с листа с шапкой, недостающий завтрак — с другого листа', JSON.stringify([add[0].o, add[0].dep, add[0].c, add[0].b, add[0].l, add[0].d, add[0].src]) === JSON.stringify(['TOO LISTOK', 'SECURITY', '03-1-02-00009-25', '06:07:08', '12:01:02', '18:03:04', 'Ошибка выгрузки']), add[0]);
t('лист без шапки и с номером впереди', JSON.stringify([add[1].o, add[1].c, add[1].b, add[1].l, add[1].src]) === JSON.stringify(['TOO BOKOVOY', '820501', '05:17:55', '', 'take away']), add[1]);
t('на листе одно имя: ищем и говорим, что времени нет', five.notes.length === 1 && /лист «Лист3»: нет ни одного времени/.test(five.notes[0].why), five.notes);
x = C.compare({ '2026-12-05': five }, [site(F.site([[5, [a, b, ['Lena Bokova', ...c.slice(1)]]]]))]).days[0];
t('пропавшие с других листов попадают в список, найденные — нет', x.lost.map((p) => p.nm + '/' + p.src).join() === 'Timur Listov/Ошибка выгрузки,Marat Odinokov/Лист3', x.lost);
const two = (k) => Object.fromEntries([5, 6, 7].map((d) => [`2026-12-0${d}`, own(F.own(d, [a, b]))]));
x = C.compare(two(), [site(F.site([[5, [a, b]], [7, [a, b]]], { from: 5, to: 7 }))]);
t('в выгрузке нет целого дня: пропали все, и об этом сказано', x.days[1].whole && x.days[1].lost.length === 2, x.days[1]);
x = C.compare(two(), [site(F.site([[5, [a, b]]]))]);
t('выгрузка за один день: остальные дни не сравниваются, а не «пропали все»', !x.days[0].skip && x.days[1].skip && x.days[2].skip, x.days);
x = C.compare({ '2026-12-05': own(F.own(5, [a, b])) }, [site(F.site([[5, [a]], [6, [a]]]))]);
t('нет нашего файла за день: назван', x.noFile.join() === '2026-12-06', x.noFile);
x = own(F.own(5, [a, b], { date: { 1: '05,12,2026' } }));
t('неверная дата у человека: он остаётся в дне файла, строка названа', x.day === '2026-12-05' && x.rows.length === 2 && x.notes.length === 1 && x.notes[0].nm === b[0] && /05,12,2026/.test(x.notes[0].why), x.notes);
x = own(F.own(5, [a, b], { num: true }));
t('наш файл с номером в первом столбце и без единиц читается так же', x.rows.length === 2 && x.rows[0].nm === a[0] && x.rows[0].b === a[4], x.rows[0]);
x = site(F.site([[5, [a, b]], [6, [a, b]]], { byMan: true, from: 5, to: 6 }));
t('выгрузка, где имя стоит один раз на несколько дней, читается', x.rows.length === 4 && x.rows.every((p) => p.nm && p.day), x.rows.map((p) => [p.nm, p.day]));
x = C.ours(site(F.site([[5, [a, b]], [6, [a]]])));
t('наш файл за несколько дней раскладывается по датам', x.length === 2 && x[0].rows.length === 2 && x[1].rows.length === 1, x.map((z) => [z.day, z.rows.length]));
const bt = C.batch([{ name: 'a', days: ['1', '2'] }, { name: 'b', days: ['2'] }, { name: 'c', days: ['3'] }]);
t('пачка: спорный день не принят, остальные приняты', bt.no.length === 1 && bt.no[0].day === '2' && bt.no[0].files.length === 2 && bt.ok.map((z) => z.f.name + z.days).join() === 'a1,c3', bt);
t('период выгрузки: все дни от From до to', C.cover({ from: '2026-12-30', to: '2027-01-02', days: ['2026-12-31'] }).join() === '2026-12-30,2026-12-31,2027-01-01,2027-01-02');
/* под списком на другом листе пишут сумму приёмов по-разному: это не человек */
{
  const L = ['Timur Listov', 'TOO LISTOK', 'SECURITY', '03-1-02-00009-25', '05.12.2026', 1, '06:07:08', 1, null, 0, null, 0],
    H = ['ФИО', 'КОМПАНИЯ', 'ДЕПАРТАМЕНТ', 'КОСТ-КОД', 'ДАТА', null, 'ЗАВТРАК', null, 'ОБЕД', null, 'УЖИН', null],
    o = null,
    V = [
      [o, o, o, o, o, 18],
      [o, o, o, o, o, 1],
      [o, o, o, o, o, 3, o, 1, o, 1, o, 1],
      [o, o, o, o, o, o, 18],
      ['18'],
      ['Total', o, o, o, o, 1, o, 1],
      [o, o, o, o, 'total', 18],
      [o, o, o, o, 'TOTAL', 1, o, 1],
      ['Total: 18'],
      ['Total meals', o, o, o, o, 1, o, 1],
      ['Итого приёмов пищи', o, o, o, o, 5, o, 1, o, 1],
      ['Общее количество', o, o, o, o, 5, o, 1],
      ['TOO LISTOK PLUS', o, o, o, 'total', 5, o, 1],
      [o, o, o, o, o, o, new Date(Date.UTC(1900, 0, 17))],
      [o, o, o, o, o, o, o, o, o, o, o, 1, 'Всего', 1],
      [o, o, o, o, '05.12.2026', 18],
    ],
    wrong = [];
  for (const h of [[], [H]])
    for (const v of V) {
      const z = own(F.own(5, [a, b], { side: { 'Ошибка выгрузки': [...h, L, v], 'Take Away': [L, o ?? [], v] } }));
      if (z.rows.filter((p) => p.src).map((p) => p.nm).join() !== 'Timur Listov' || z.bad.length || z.notes.length) wrong.push([h.length, v, z.rows.slice(2).map((p) => p.nm), z.bad, z.notes]);
    }
  t('сумма приёмов под списком: не человек и не предупреждение, ' + V.length * 2 + ' видов записи', !wrong.length, wrong);
  const z = own(F.own(5, [a, b], { side: { Лист1: [L, [o, 'TOO LISTOK', 'SECURITY', '03-1-02-00009-25', '05.12.2026', 1, '06:30:00', 1], ['Obshchiy Totalov', 'TOO LISTOK', 'SECURITY', '03-1-02-00009-25', '05.12.2026', 1, '06:31:00', 1, 'total', 1]] } }));
  t('а человек без имени по-прежнему назван, и «total» в его строке не мешает', z.bad.length === 1 && /нет имени/.test(z.bad[0].why) && z.rows.some((p) => p.nm === 'Obshchiy Totalov'), [z.bad, z.rows.slice(2)]);
}
/* в нашем отчёте удалён столбец приёма: этот приём из выгрузки не берём */
{
  const T = ['06:01:01', '12:01:01', '18:01:01'],
    wrong = [];
  [/breakfast/i, /lunch/i, /dinner/i].forEach((re, i) => {
    const only = ['Lena Tolkova', 'TOO TOLK', 'SECURITY', '03-1-02-00008-25', ...T.map((v, j) => (j === i ? v : ''))],
      also = ['Oleg Lishniy', 'TOO TOLK', 'SECURITY', '03-1-02-00008-25', ...T.map((v, j) => (j === i ? '' : v))];
    for (const o of [{}, { whole: false }, { clear: true }]) {
      const z = own(F.cut(F.own(5, F.PEOPLE), re, o)),
        r = C.compare({ '2026-12-05': z }, [site(F.site([[5, [...F.PEOPLE.slice(1), only, also]]]))]).days[0];
      if (z.off.join() !== 'bld'[i] || r.lost.map((p) => p.nm).join() !== a[0] || r.lost[0]['bld'[i]] || r.part.length || r.extra.map((p) => p.nm).join() !== 'Oleg Lishniy' || r.b !== 5 || r.hush !== 1) wrong.push([String(re), o, z.off, r]);
    }
  });
  t('удалён столбец завтрака, обеда или ужина: приём не сравнивается, лишних из-за него нет', !wrong.length, wrong);
  const z = own(F.cut(F.own(5, [a, b], { side: [['Timur Listov', 'TOO LISTOK', 'SECURITY', '03-1-02-00009-25', '05.12.2026', 1, '06:07:08', 1]] }), /breakfast/i)),
    r = C.compare({ '2026-12-05': z }, [site(F.site([[5, [a, b]]]))]).days[0];
  t('завтрак удалён, а человек с листа «Take Away» всё равно ищется', z.off.join() === 'b' && r.lost.map((p) => p.nm + p.b).join() === 'Timur Listov06:07:08', [z.off, r.lost]);
  t('столбцы на месте: сравниваются все три', !own(F.own(5, F.PEOPLE)).off.length);
}
/* человек на первом листе, а один его приём записан на «take away» */
{
  const P = (b, l, d) => ['Zavtrak Otdelno', 'TOO LISTOK', 'SECURITY', '03-1-02-00009-25', b, l, d],
    row = (t, date = '05.12.2026') => [...P().slice(0, 4), date, 1, t, 1],
    day = (o, f) => own(F.own(5, [a, b, P('', '12:10:10', '18:10:10')], { side: o, ...f })),
    go = (z, L) => C.compare({ '2026-12-05': z }, [site(F.site([[5, [a, b, ...L]]]))]).days[0];
  const z = day({ 'take away': [row('06:07:08')], 'Ошибка выгрузки': [row('06:09:09'), [...a.slice(0, 4), '05.12.2026', 1, '06:03:59', 1]] }),
    r1 = go(z, []),
    r2 = go(z, [P('06:07:08', '12:10:10', '18:10:10')]),
    r3 = go(z, [P('', '12:10:10', '18:10:10')]);
  t('приём с другого листа дописан человеку с первого листа, в сумме три приёма', r1.a === 3 && r1.lost.length === 1 && r1.lost[0].b === '06:07:08' && r1.lost[0].add.b === 'take away' && r1.sum.n === 3, r1.lost);
  t('повтор приёма, который уже есть на первом листе, не берём', z.rows.filter((p) => p.add).length === 1 && z.rows[0].b === a[4], z.rows);
  t('дописанный приём тоже ищем в выгрузке: есть — всё хорошо, нет — пропал приём', !r2.lost.length && !r2.part.length && !r3.lost.length && r3.part.length === 1 && r3.part[0].b === '06:07:08' && !r3.part[0].d, [r2, r3]);
  const w = day({ 'take away': [row('06:07:08', '04.12.2026')] });
  t('дата на другом листе чужая: приём не дописан, об этом сказано', !w.rows.some((p) => p.add) && w.notes.some((n) => /Приём не учтён/.test(n.why) && n.nm === 'Zavtrak Otdelno'), w.notes);
  const q = own(F.cut(F.own(5, [a, b, P('', '12:10:10', '18:10:10')], { side: { 'take away': [row('06:07:08')] } }), /breakfast/i));
  t('завтрак у нас удалён: с «take away» его человеку тоже не дописываем', q.off.join() === 'b' && !q.rows.some((p) => p.b), q.rows);
}
/* контроль: записи в нашем файле минус записи в выгрузке = пропало + повторы − появилось. «Total» в шапке не участвует */
{
  const n = (L) => L.reduce((x, r) => x + [4, 5, 6].filter((j) => r[j]).length, 0),
    full = n(F.PEOPLE),
    go = (o, L, D = F.PEOPLE, f = (x) => x) => C.compare({ '2026-12-05': own(f(F.own(5, D, o))) }, [site(F.site([[5, L]]))]).days[0].ctl,
    eq = (c, w) => Object.entries(w).every(([k, v]) => c[k] === v);
  let c1 = go({}, F.PEOPLE.slice(1));
  t('контроль сходится, когда пропал один человек', eq(c1, { was: full, now: full - 3, gone: 3, seen: 3, twice: 0, diff: 0 }), c1);
  c1 = go({}, [[...a.slice(0, 6), ''], ...F.PEOPLE.slice(1)]);
  t('и когда у найденного человека пропал один приём', eq(c1, { gone: 1, seen: 1, diff: 0 }), c1);
  c1 = go({ total: full + 2 }, F.PEOPLE.slice(1));
  t('число в шапке чужое: считаем по файлу, шапку называем', eq(c1, { was: full, gone: 3, seen: 3, diff: 0, head: full + 2 }), c1);
  c1 = go({}, [...F.PEOPLE.slice(1), ['Novyi Chelovek', ...b.slice(1, 4), '06:01:01', '', '']]);
  t('в выгрузке появился новый приём: он посчитан и назван', eq(c1, { gone: 2, seen: 3, diff: 0, head: null }) && c1.fresh.length === 1 && c1.fresh[0].nm === 'Novyi Chelovek' && c1.fresh[0].m === 'b', c1);
  c1 = go({ total: full + 1, side: { 'Ошибка выгрузки': [[...a.slice(0, 4), '05.12.2026', 1, '06:09:09', 1]] } }, F.PEOPLE.slice(1));
  t('повтор с листа «Ошибка выгрузки» учтён отдельно', eq(c1, { gone: 4, seen: 3, twice: 1, diff: 0 }), c1);
  c1 = go({ total: full + 1, side: { 'take away': [[...a.slice(0, 4), '05.12.2026', 1, '06:09:09', 1]] } }, [['Aidar Testov', ...a.slice(1)], ...F.PEOPLE.slice(1), ['Aidar Testov', ...a.slice(1, 4), '06:09:09', '', '']]);
  t('повтор есть и в отчёте, и в выгрузке: на контроль не влияет', eq(c1, { gone: 0, seen: 0, diff: 0 }), c1);
  const ot = (x) => [...a.slice(0, 4), '', a[5], a[6], x],
    early = [[...a.slice(0, 4), '04:45:10', a[5], a[6]], ...F.PEOPLE.slice(1)];
  c1 = go({}, [ot('04:45:10'), ...F.PEOPLE.slice(2)], early);
  t('приём из Out of time входит в счёт выгрузки', eq(c1, { now: full - n([b]), seen: n([b]), stray: 0, diff: 0 }), c1);
  c1 = go({}, [ot('11:07:10'), ...F.PEOPLE.slice(2)], early);
  t('время из Out of time не подошло ни к одному приёму: не сходится, причина известна', eq(c1, { stray: 1, diff: -1 }), c1);
  c1 = go({ total: null }, F.PEOPLE.slice(1));
  t('нет Total в шапке: контроль есть', eq(c1, { was: full, gone: 3, diff: 0, head: null }), c1);
  const noD = F.PEOPLE.filter((r) => r[6]).length;
  c1 = go({}, F.PEOPLE.slice(1), F.PEOPLE, (x) => F.cut(x, /dinner/i));
  t('ужин удалён: контроль по остальным приёмам', eq(c1, { was: full - noD, now: full - noD - 2, gone: 2, seen: 2, diff: 0, head: null }), c1);
  /* повтор исчез из выгрузки, а сам человек на месте */
  c1 = go({ side: { 'Ошибка выгрузки': [[...a.slice(0, 4), '05.12.2026', 1, '06:09:09', 1]] } }, F.PEOPLE);
  t('исчез только повтор: он посчитан', eq(c1, { was: full + 1, gone: 1, seen: 0, twice: 1, diff: 0 }), c1);
  /* один приём пропал, другой у того же человека появился: числа равны, но сайт говорит о обоих */
  c1 = go({}, [[...a.slice(0, 4), '', a[5], a[6]], [...b.slice(0, 5), '12:15:00', b[6]], ...F.PEOPLE.slice(2)]);
  t('приём пропал, другой появился: видно и то и другое', eq(c1, { gone: 0, seen: 1, diff: 0 }) && c1.fresh.length === 1 && c1.fresh[0].nm === b[0] && c1.fresh[0].t === '12:15:00', c1);
  /* тёзки: у нас двое, в выгрузке один */
  c1 = go({}, F.PEOPLE, [...F.PEOPLE, [a[0], 'TOO TEZKA', 'SECURITY', '03-1-02-00009-25', '06:30:00', '', '']]);
  t('тёзки: не сходится, причина названа', eq(c1, { gone: 1, seen: 0, twice: 0, diff: 1 }) && c1.same.length === 1 && c1.same[0].nm === a[0] && c1.same[0].a === 2 && c1.same[0].b === 1, c1);
  /* «Grand Total» внизу листа */
  const g = own(F.own(5, F.PEOPLE));
  t('Grand Total внизу прочитан и равен числу приёмов', g.grand === full && g.sum === full, [g.grand, g.sum]);
}
/* воскресный ужин: столбец называется стейком, написан с чужими буквами, стоит рядом с обычным ужином или назван незнакомо */
{
  const exp = site(F.site([[6, F.PEOPLE]])),
    cmp = (f) => {
      const z = own(f);
      return [z, C.compare({ '2026-12-06': z }, [exp]).days[0]];
    },
    base = cmp(F.own(6, F.PEOPLE))[1].sum.d,
    dinners = F.PEOPLE.filter((r) => r[6]).length,
    wrong = [];
  for (const name of ['STEAK', '3.Steak', 'Stake', 'Steyk', 'Стейк', 'СТЭЙК', 'Cтейк', 'STEАК', 'Dinnеr', '3.Diner', 'Supper', 'УЖИН'])
    for (const num of [false, true]) {
      const [z, r] = cmp(F.rename(F.own(6, F.PEOPLE, { num }), /dinner/i, name));
      if (z.off.length || z.odd.length || r.part.length || r.lost.length || r.extra.length || r.sum.d !== base || z.rows.filter((p) => p.d).length !== dinners) wrong.push([name, num, z.off, z.odd]);
    }
  t('ужин под названием Steak, «Стейк», с чужими буквами виден', !wrong.length, wrong);
  /* у одного ужин в «Dinner», у остальных в «Steak» */
  const [two, rt] = cmp(F.edit(F.own(6, F.PEOPLE), (A, h) => {
    const j = A[h].findIndex((c) => /dinner/i.test(c ?? ''));
    A.forEach((r, i) => r.splice(j + 2, 0, i === h ? 'STEAK' : null, null));
    A.slice(h + 2).forEach((r) => ([r[j], r[j + 1], r[j + 2], r[j + 3]] = [null, null, r[j], r[j + 1]]));
  }));
  t('есть и Dinner, и Steak: ужин собран из обоих', two.steak.join() === 'STEAK' && two.rows.filter((p) => p.d).length === dinners && !rt.part.length && !rt.lost.length, two.rows);
  const [x] = cmp(F.rename(F.own(6, F.PEOPLE), /dinner/i, 'Банкет'));
  t('незнакомый столбец со временем назван, ужин не сравнивается', x.off.join() === 'd' && x.odd.length === 1 && x.odd[0].col === '«Банкет»' && x.odd[0].n === dinners, x.odd);
  t('в обычном отчёте незнакомых столбцов нет', !own(F.own(6, F.PEOPLE)).odd.length && !own(F.own(6, F.PEOPLE, { num: true })).odd.length && !exp.odd.length, exp.odd);
}
/* удалены два столбца сразу, любые; удалены все три — файл не принимаем и другой лист за основной не берём */
{
  const re = [/breakfast/i, /lunch/i, /dinner/i],
    wrong = [],
    man = (n, i) => [n, 'TOO TOLK', 'SECURITY', '03-1-02-00008-25', ...[0, 1, 2].map((j) => (j === i ? '12:01:01' : ''))],
    exp = site(F.site([[5, [...F.PEOPLE.slice(1), man('Bb Zavtrak', 0), man('Ll Obed', 1), man('Dd Uzhin', 2)]]]));
  for (const keep of [0, 1, 2])
    for (const o of [{}, { whole: false }, { clear: true }])
      for (const num of [false, true]) {
        const z = own(re.reduce((f, x, i) => (i === keep ? f : F.cut(f, x, o)), F.own(5, F.PEOPLE, { num }))),
          r = C.compare({ '2026-12-05': z }, [exp]).days[0];
        if (z.off.join('') !== 'bld'.replace('bld'[keep], '') || r.lost.map((p) => p.nm).join() !== a[0] || r.sum.n !== 1 || r.part.length || r.extra.map((p) => p.nm).join() !== ['Bb Zavtrak', 'Ll Obed', 'Dd Uzhin'][keep]) wrong.push([keep, o, num, z.off, r]);
      }
  t('удалены любые два столбца приёмов: сравнивается только оставшийся', !wrong.length, wrong);
  const side = { 'Ошибка выгрузки': [['ФИО', 'КОМПАНИЯ', 'ДЕПАРТАМЕНТ', 'КОСТ-КОД', 'ДАТА', null, 'ЗАВТРАК', null, 'ОБЕД', null, 'УЖИН', null], [...b.slice(0, 4), '05.12.2026', 1, '06:00:00', 1]] };
  let msg = '';
  try {
    own(re.reduce((f, x) => F.cut(f, x), F.own(5, F.PEOPLE, { side })));
  } catch (e) {
    msg = e.message;
  }
  t('удалены все три: файл не принят, лист «Ошибка выгрузки» за основной не взят', /на листе «Meals report.*нет таблицы с приёмами/.test(msg), msg);
}
/* месячная выгрузка кусками: шапка на каждый день, столбцы в кусках стоят по-разному, «Out of time» есть не везде */
for (const noDate of [false, true]) {
  const early = [a[0], ...a.slice(1, 4), '', a[5], a[6], '04:40:00'],
    f = site(F.site([[5, [a, b]], [6, [early, c]], [7, [a]]], { blocks: true, noDate })),
    z = Object.fromEntries([5, 6, 7].map((d) => [`2026-12-0${d}`, own(F.own(d, [a, b]))])),
    r = C.compare(z, [f]);
  t('выгрузка кусками по дням' + (noDate ? ', дата только в From … to' : ''), f.rows.length === 5 && f.site && f.from === '2026-12-05' && f.to === '2026-12-07' && !f.rows.some((p) => /full name/i.test(p.nm)) && !r.noDate.length && !f.bad.length && r.days.map((x) => x.lost.map((p) => p.nm).join()).join('|') === `|${b[0]}|${b[0]}` && !r.days.some((x) => x.part.length) && f.rows[2].b === '04:40:00', [f, r.days, r.noDate]);
}
/* «Out of time» в выгрузке: раскладываем по приёмам */
{
  const P = (nm, b, l, d, ot) => [nm, 'TOO RANO', 'SECURITY', '03-1-02-00007-25', b, l, d, ...(ot ? [ot] : [])],
    full = ['Aa Bb', 'Cc Dd', 'Ee Ff', 'Gg Hh', 'Ii Jj', 'Kk Ll', 'Mm Nn'],
    mine = own(F.own(5, [P(full[0], '04:45:10', '12:00:01', ''), P(full[1], '06:00:00', '11:20:33', ''), P(full[2], '', '12:10:00', '16:58:00'), P(full[3], '04:00:00', '12:00:00', '17:00:00'), P(full[4], '06:00:00', '', '15:45:00'), P(full[5], '04:30:00', '', '16:30:00'), P(full[6], '05:10:00', '', '')]));
  const run = (o) =>
    C.compare({ '2026-12-05': mine }, [site(F.site([[5, [P(full[0], '', '12:00:01', '', '04:45:10'), P(full[1], '06:00:00', '', '', '11:20:33'), P(full[2], '', '12:10:00', '', '16:58:00'), P(full[3], '', '', '', '04:00:00, 12:00:00\n17:00:00'), P(full[4], '06:00:00', '', '', '15:45:00'), P(full[5], '', '', '', '4:30:00 AM / 4:30:00 PM'), P(full[6], '05:10:00', '', '', '04:50:00')]]], o))]).days[0];
  for (const outName of ['4.Out of time', 'Out of\nTime', 'OUT-OF-TIME']) {
    const r = run({ outName });
    t('Out of time разложен по завтраку, обеду и ужину: ' + JSON.stringify(outName), !r.lost.length && !r.extra.length && !r.part.length, r.part);
    t('время между приёмами, но у нас та же секунда: приём найден и назван', r.met.length === 1 && r.met[0].nm === full[4] && r.met[0].m === 'd' && r.met[0].t === '15:45:00' && !r.ctl.diff && !r.ctl.stray, [r.met, r.ctl]);
  }
  const f = site(F.site([[5, [P('Aa Bb', '06:00:00', '', '', '04:50:00'), P('Cc Dd', '', '', '', 4.5 / 24), P('Ee Ff', '', '', '', '23:05:00')]]]));
  t('приём из своего столбца главнее, время числом читается, время вне промежутков названо', f.rows[0].b === '06:00:00' && !f.rows[0].early.b && f.rows[1].b === '04:30:00' && f.rows[1].early.b === '04:30:00' && f.rows[2].stray.join() === '23:05:00' && !f.rows[2].b && !f.rows[2].l && !f.rows[2].d, f.rows);
  const noB = own(F.cut(F.own(5, F.PEOPLE), /breakfast/i));
  const r = C.compare({ '2026-12-05': noB }, [site(F.site([[5, [...F.PEOPLE, P('Lena Rano', '', '', '', '04:40:00')]]]))]).days[0];
  /* границы промежутков: каждая входит до конца своей минуты, время между ними ничьё */
  const edge = { '04:00:00': 'b', '11:00:59': 'b', '11:01:00': '', '11:14:59': '', '11:15:00': 'l', '15:30:59': 'l', '15:31:00': '', '15:59:59': '', '16:00:00': 'd', '23:00:59': 'd', '23:01:00': '', '23:09:59': '', '23:10:00': 'nl', '23:29:10': 'nl', '23:59:59': 'nl', '00:00:00': 'nl', '03:30:59': 'nl', '03:31:00': '', '03:59:59': '' },
    got = site(F.site([[5, Object.keys(edge).map((x, i) => P(`Aa ${String.fromCharCode(65 + i)}bb`, '', '', '', x))]])).rows;
  t('границы «Out of time»', got.map((p) => C.MEALS.map(([m]) => m).filter((m) => p[m]).join()).join('|') === Object.values(edge).join('|') && got.every((p, i) => !!p.stray.length === !Object.values(edge)[i]), got.map((p) => [p.stray, p.early]));
  t('завтрак у нас удалён: завтрак из Out of time тоже не считается', !r.extra.length && r.hush === 1, r.extra);
}
/* Туран: ночной обед отдельным столбцом, рядом с ним «3.Dinner» */
{
  const P = (nm, b, l, d, nl, ot) => ({ nm, b, l, d, nl, ot }),
    L = [P('Aa Bb', '06:00:00', '12:10:00', '18:40:00', ''), P('Cc Dd', '', '', '', '00:40:10'), P('Ee Ff', '06:10:00', '', '19:00:00', '01:15:00'), P('Gg Hh', '', '12:20:00', '18:10:00', '')],
    /* H — порядок и названия столбцов; k — какой приём в столбце */
    make = (H, people, { ours = true, total } = {}) => {
      const k = H.map((x) => x[1]),
        n = (r) => k.filter((m) => r[m]).length,
        A = ours
          ? [[null, 'Total: ' + (total ?? people.reduce((a, r) => a + n(r), 0))], ['Full Name', 'Organization', 'Department', 'Cost Code', 'Date', 'Nb Meals', ...H.flatMap((x) => [x[0], null])]]
          : [[null, 'From 12/5/2026 to 12/5/2026'], ['Full Name', 'Personnel Number', 'Organization', 'Cost Code', 'Date', 'Nb Meals', ...H.flatMap((x) => [x[0], ''])]];
      people.forEach((r) => A.push([r.nm, ours ? 'TOO NOCH' : '0', ours ? 'KITCHEN' : 'TOO NOCH', '03-1-02-00008-25', '05.12.2026', n(r), ...k.flatMap((m) => [r[m] || null, ours ? (r[m] ? 1 : 0) : r[m] ? 'Turan Canteen Tripod 1' : ''])]));
      return F.X(ours ? 'Meals_report_05.12.2026.xlsx' : 'Security.xlsx', F.book({ 'Meals report by company': A }));
    },
    day = (H, mine, theirs, o) => C.compare({ '2026-12-05': own(make(H, mine, o)) }, [site(make(o?.S || H, theirs, { ours: false }))]);
  const std = [['1.Breakfast', 'b'], ['2.Lunch', 'l']],
    names = (X) => X.map((p) => p.nm).join();
  for (const [name, H] of Object.entries({
    'Night Dinner перед Dinner': [...std, ['3.Night Dinner', 'nl'], ['3.Dinner', 'd']],
    'Night Lunch после Dinner': [...std, ['3.Dinner', 'd'], ['4.Night Lunch', 'nl']],
    'Ночной обед по-русски': [['Завтрак', 'b'], ['Ночной обед', 'nl'], ['Обед', 'l'], ['Ужин', 'd']],
    'русская «е» в Dinner': [...std, ['3.Night Dinner', 'nl'], ['3.Dinnеr', 'd']],
  })) {
    const f = own(make(H, L)),
      R = day(H, L, [L[0], { ...L[2], nl: '' }, L[3]]),
      r = R.days[0];
    t('ночной обед и ужин читаются отдельно: ' + name, !f.odd.length && !f.off.length && f.rows.map((p) => C.MEALS.map(([m]) => p[m] || '-').join()).join('|') === L.map((p) => ['b', 'l', 'd', 'nl'].map((m) => p[m] || '-').join()).join('|'), [f.odd, f.off, f.rows]);
    t('пропавший ночной обед найден, контроль сходится: ' + name, R.night && names(r.lost) === 'Cc Dd' && r.sum.nl === 1 && names(r.part) === 'Ee Ff' && r.part[0].nl === '01:15:00' && !r.part[0].d && r.ctl.gone === 2 && r.ctl.diff === 0 && R.firms[0].nl === 1, r);
  }
  const H = [...std, ['3.Dinner', 'd']];
  let x = own(make(H, [L[0], P('Cc Dd', '', '', '00:40:10', ''), P('Ee Ff', '', '', '23:45:00', '')]));
  t('00:40 и 23:45 в столбце Dinner — ночной обед', x.rows.map((p) => p.nl || '-').join() === '-,00:40:10,23:45:00' && !x.rows[1].d && x.rows[1].moved === 'nl', x.rows);
  x = own(make([...std, ['3.Night Dinner', 'nl']], [P('Aa Bb', '', '', '', '18:40:00'), P('Cc Dd', '', '', '', '01:10:00')]));
  t('18:40 в столбце Night Dinner — ужин', x.rows.map((p) => [p.d, p.nl].join('/')).join() === '18:40:00/,/01:10:00', x.rows);
  /* два одинаковых столбца: первый пустой */
  x = own(make([...std, ['3.Dinner', 'zz'], ['3.Dinner', 'd']], L.slice(0, 1)));
  t('столбец «3.Dinner» стоит дважды: ужин прочитан, незнакомых столбцов нет', x.rows[0].d === '18:40:00' && !x.odd.length, [x.rows, x.odd]);
  /* ночной обед только в «Out of time» */
  const S = [...H, ['5.Out of time', 'ot']],
    N = [L[0], P('Cc Dd', '', '', '', '', '00:12:30'), P('Ee Ff', '', '', '', '', '23:40:00')];
  let r = day(S, N, N.slice(0, 2));
  t('ночной обед из Out of time: есть у нас и в выгрузке', names(r.days[0].lost) === 'Ee Ff' && r.days[0].sum.nl === 1 && r.days[0].ctl.diff === 0 && !r.days[0].off.length && r.night, r.days[0]);
  r = day(H, N.slice(0, 1), N, { S, total: 5 });
  t('у нас ночного обеда нет, в выгрузке он только в Out of time: лишних нет, контроль не ломается', !r.days[0].lost.length && !r.days[0].extra.length && r.days[0].hush === 2 && r.days[0].ctl.diff === 0 && !r.night, r.days[0]);
  r = day(H, L.slice(0, 1), L.slice(0, 1));
  t('Permanent и Kerege: о ночном обеде ничего не говорим', !r.night && !r.days[0].off.length && r.days[0].ctl.diff === 0, r.days[0]);
  /* лист без шапки: порядок приёмов как на первом листе */
  const B = make([...std, ['3.Night Dinner', 'nl'], ['3.Dinner', 'd']], L),
    wb = require('../lib/xlsx-0.20.3.full.min.js');
  const w = wb.read(B.buffer, { type: 'buffer' });
  wb.utils.book_append_sheet(w, wb.utils.aoa_to_sheet([['Ii Jj', 'TOO NOCH', 'KITCHEN', '03-1-02-00008-25', '05.12.2026', 2, null, 0, null, 0, '00:50:00', 1, '18:05:00', 1]]), 'Ошибка выгрузки');
  const o = own({ ...B, buffer: Buffer.from(wb.write(w, { type: 'array', bookType: 'xlsx' })) }).rows.find((p) => p.nm === 'Ii Jj');
  t('лист без шапки: ночной обед и ужин на своих местах', o?.nl === '00:50:00' && o.d === '18:05:00' && !o.b && !o.l, o);
}
/* дописано вручную, появилось в выгрузке, повторы: контроль сходится, а сайт называет людей */
{
  const P = (nm, b, l, d) => [nm, 'TOO OBRAZEC', 'SECURITY', '03-1-02-00007-25', b, l, d],
    full = F.PEOPLE.reduce((n, p) => n + p.slice(4, 7).filter(Boolean).length, 0),
    go = (A, B, o) => C.compare({ '2026-12-05': own(F.own(5, A, { total: full, ...o })) }, [site(F.site([[5, B]]))]).days[0],
    a = F.PEOPLE[0];
  let c = go(F.PEOPLE, F.PEOPLE, { side: { 'take away': [[...P('Zlata Zaglushkina').slice(0, 4), '05.12.2026', 1, '12:30:00', 1]] } }).ctl;
  t('человека дописали вручную на другой лист: он посчитан, шапка названа', c.diff === 0 && c.was === full + 1 && c.seen === 1 && c.head === full && !c.fresh.length, c);
  c = go([...F.PEOPLE, P('Zlata Zaglushkina', '06:00:00', '', '')], F.PEOPLE).ctl;
  t('дописали на первый лист: то же самое', c.diff === 0 && c.was === full + 1 && c.seen === 1 && c.head === full && !c.fresh.length, c);
  c = go(F.PEOPLE, [...F.PEOPLE.slice(1), P('Zlata Zaglushkina', '06:00:00', '', '')]).ctl;
  t('в выгрузке появился новый человек: назван', c.diff === 0 && c.fresh.length === 1 && c.fresh[0].nm === 'Zlata Zaglushkina' && c.fresh[0].m === 'b' && c.fresh[0].t === '06:00:00', c);
  c = go(F.PEOPLE.slice(0, -1).concat([F.PEOPLE.at(-1).map((v, i) => (i === 5 ? '' : v))]), F.PEOPLE, { total: full - 1 }).ctl;
  t('у того же человека появился ещё приём: назван приём', c.diff === 0 && c.fresh.length === 1 && c.fresh[0].m === 'l', c);
  c = go(F.PEOPLE, F.PEOPLE).ctl;
  t('ничего не изменилось: пояснений нет', c.diff === 0 && !c.fresh.length && !c.same.length && c.head === null, c);
  /* повтор записан у нас на другом листе: новым его не называем */
  c = go(F.PEOPLE, [...F.PEOPLE, P(a[0], '06:09:09', '', ''), P('Zlata Zaglushkina', '06:00:00', '', '')], { total: full + 1, side: { 'Ошибка выгрузки': [[...a.slice(0, 4), '05.12.2026', 1, '06:09:09', 1]] } }).ctl;
  t('повтор с другого листа новым приёмом не назван', c.diff === 0 && c.fresh.map((p) => p.nm).join() === 'Zlata Zaglushkina', c);
}
/* лист без шапки: рядом со временем турникет, 1/0, примечание или пусто. Столбцов на приём один или два */
{
  const a = F.PEOPLE[3].slice(0, 4), // завтрака у него нет, обед 11:34:48, ужин 18:39:05
    e = F.PEOPLE[1].slice(0, 4), // завтрак 06:10:21, обеда нет, ужин 19:40:10
    day = '05.12.2026',
    trip = 'Turan Canteen Tripod 1',
    read = (...row) => own(F.own(5, F.PEOPLE, { side: { 'ошибка выгрузки': [row] } })),
    got = (o, nm) => C.MEALS.map(([m]) => m).filter((m) => o.rows.find((p) => p.nm === nm).add?.[m]).join();
  for (const [name, row, want] of [
    ['обед, рядом турникет', [7, ...e, day, 1, null, null, '11:31:50', trip], 'l'],
    ['обед, рядом пусто, столбцов два', [7, ...e, day, 1, null, null, '11:31:50'], 'l'],
    ['обед, столбец один', [7, ...e, day, 1, null, '11:31:50'], 'l'],
    ['обед в 11:05, рядом турникет', [7, ...e, day, 1, null, null, '11:05:00', trip], 'l'],
    ['обед, рядом 1', [...e, day, 1, null, 0, '11:31:50', 1, null, 0], 'l'],
  ]) t('лист без шапки: ' + name, got(read(...row), e[0]) === want, read(...row).rows.filter((p) => p.add));
  for (const [name, row, want] of [
    ['завтрак, рядом турникет', [7, ...a, day, 1, '06:15:49', trip], 'b'],
    ['ужин в третьем столбце, рядом примечание: это повтор', [7, ...a, day, 1, null, null, '17:00:54', 'примечание'], ''],
  ]) t('лист без шапки: ' + name, got(read(...row), a[0]) === want, read(...row).rows.filter((p) => p.add));
  const o = read(7, ...a, day, 1, null, null, null, null, '18:21:29', trip);
  t('лист без шапки: второй ужин, рядом турникет — это повтор', got(o, a[0]) === '' && o.rep.get(C.key(a[0]) + '|d') === 1 && !o.bad.length, [...o.rep]);
  const z = read(7, ...a, day, 1, null, '11:40:00', null, null, '18:21:29');
  t('время, которое не отнести к приёму, названо', z.bad.some((x) => /ошибка выгрузки.*18:21:29 не отнесено/.test(x.why)), z.bad);
}
/* столбцы удалены в нашем отчёте: человек, у которого не осталось ни одного приёма, пропавшим не считается */
{
  const P = (nm, b, l, d) => [nm, 'TOO OBRAZEC', 'SECURITY', '03-1-02-00007-25', b, l, d],
    L = [...F.PEOPLE, P('Zlata Zaglushkina', '', '12:10:00', '18:10:00'), P('Mira Zaglushkina', '06:10:00', '', '18:20:00')],
    cut = (f) => F.cut(F.cut(f, /lunch/i), /dinner/i),
    nms = (X) => X.map((p) => p.nm).join(),
    exp = [site(F.site([[5, F.PEOPLE]]))],
    only = { bare: [['Zlata Zaglushkina', 'TOO OBRAZEC', 'SECURITY', '03-1-02-00007-25', '05.12.2026', 1, null, 0, '12:10:00', 1]] };
  let R = C.compare({ '2026-12-05': own(cut(F.own(5, L))) }, exp),
    r = R.days[0];
  t('обед и ужин удалены: у кого был только обед, не пропал, у кого был завтрак — пропал', nms(r.lost) === 'Mira Zaglushkina' && nms(r.mute) === 'Zlata Zaglushkina' && r.sum.n === 1 && R.people.length === 1 && r.a === L.length - 1, r);
  r = C.compare({ '2026-12-05': own(F.own(5, L)) }, exp).days[0];
  t('столбцы на месте: пропали оба', nms(r.lost) === 'Zlata Zaglushkina,Mira Zaglushkina' && !r.mute.length, r);
  r = C.compare({ '2026-12-05': own(cut(F.own(5, L, { side: only }))) }, exp).days[0];
  t('обед удалён, но записан на другом листе: человек пропал', nms(r.lost) === 'Zlata Zaglushkina,Mira Zaglushkina' && !r.mute.length, r);
  R = C.compare({ '2026-12-05': own(cut(F.own(5, L))), '2026-12-06': own(F.own(6, L)) }, [site(F.site([[5, F.PEOPLE], [6, F.PEOPLE]]))]);
  const z = R.people.find((p) => p.nm === 'Zlata Zaglushkina');
  t('тот же человек в другой день считается как обычно', z.days.join() === '2026-12-06' && z.of === 1, z);
}
/* у нас две фамилии, в выгрузке одна (или наоборот), время до секунды то же: один человек */
{
  const P = (nm, b, l, d) => [nm, 'TOO OBRAZEC', 'SECURITY', '03-1-02-00007-25', b, l, d],
    T = ['06:01:02', '', '18:03:04'],
    go = (A, B) => C.compare({ '2026-12-05': own(F.own(5, A)) }, [site(F.site([[5, B]]))]).days[0],
    nms = (X) => X.map((p) => p.nm).join();
  for (const [a, b] of [['Zlata Zaglushkina Obrazcova', 'Zlata Zaglushkina'], ['Zlata Zaglushkina', 'Zlata Obrazcova Zaglushkina'], ['Zaglushkina Zlata Testovna', 'Zlata Zaglushkina']]) {
    const r = go([P(a, ...T), ...F.PEOPLE], [P(b, ...T), ...F.PEOPLE]);
    t(`лишнее слово в имени — один человек: ${a} / ${b}`, nms(r.twin) === a && r.twin[0].as === b && !r.lost.length && !r.extra.length && r.ctl.diff === 0, r);
  }
  let r = go([P('Zlata Zaglushkina Obrazcova', ...T), ...F.PEOPLE], [P('Zlata Zaglushkina', '06:01:03', '', T[2]), ...F.PEOPLE]);
  t('лишнее слово, но время другое: человек пропал', nms(r.lost) === 'Zlata Zaglushkina Obrazcova' && !r.twin.length && !r.lost[0].like, r);
  r = go([P('Zlata Zaglushkina', ...T), ...F.PEOPLE], [P('Zlata', ...T), ...F.PEOPLE]);
  t('общее слово одно: не склеиваем, даём подсказку', nms(r.lost) === 'Zlata Zaglushkina' && r.lost[0].like === 'Zlata' && r.ctl.diff === 0 && r.ctl.seen === 2 && r.ctl.fresh.length === 2, r);
  r = go([P('Zlata Zaglushkina Obrazcova', ...T), ...F.PEOPLE], [P('Zlata Zaglushkina', ...T), P('Zlata Obrazcova', ...T), ...F.PEOPLE]);
  t('подходят двое: не гадаем', nms(r.lost) === 'Zlata Zaglushkina Obrazcova' && !r.twin.length, r);
}
/* другие листы с шапкой: время не в своём столбце, вне столбцов или не записано. Ничего не пропускаем молча */
{
  const HB = ['Full Name', 'Organization', 'Department', 'Cost Code', 'Date', 'Nb Meals', '1.Breakfast', null],
    HA = [...HB, '2.Lunch', null, '3.Dinner', null, '4.NightDinner', null],
    P = (i, o = {}) => Object.assign([...F.PEOPLE[i].slice(0, 4), '05.12.2026', 1, ...Array(10).fill(null)], o),
    A = F.PEOPLE.map((r, i) => (i < 2 ? [...r.slice(0, 4), '', '', ''] : r)),
    full = A.reduce((n, r) => n + r.slice(4, 7).filter(Boolean).length, 0),
    day = (side) => own(F.own(5, A, { side })),
    go = (o, L) => C.compare({ '2026-12-05': o }, [site(F.site([[5, L]]))]).days[0],
    why = (o) => [...o.bad, ...o.notes].map((n) => n.why).join(' | '),
    with1 = (i, c, x) => A.map((r, j) => (j === i ? Object.assign([...r], { [c]: x }) : r));
  let o = day({ 'Ошибка выгрузки': [HA, P(0, { 8: '18:30:27', 9: 'Canteen Tripod 1' })] }),
    x = go(o, with1(0, 6, '18:30:27'));
  t('ужин записан под «Lunch»: посчитан ужином, пропавших нет', o.rows[0].d === '18:30:27' && !o.rows[0].l && !x.lost.length && !x.part.length && !x.ctl.diff && !x.ctl.fresh.length, [o.rows[0], x]);
  t('и об этом сказано', /05\.12\.2026: время стоит в столбце «обед», а по времени это ужин/.test(why(o)), why(o));
  o = day({ 'Ошибка выгрузки': [HA, P(0, { 14: '09:58:13' }), P(0, { 14: '10:24:01' }), P(1, { 14: '15:45:00' })] });
  x = go(o, with1(0, 4, '09:58:13'));
  t('время в столбце без заголовка: приём определён, второй такой же — повтор', o.rows[0].b === '09:58:13' && x.ctl.was === full + 2 && x.ctl.twice === 1 && !x.ctl.diff && !x.lost.length, [o.rows[0], x.ctl]);
  t('сказано и про него, и про время вне приёмов', /столбце без заголовка.*Записей: 2/.test(why(o)) && /время 15:45:00 не отнесено ни к одному приёму/.test(why(o)), why(o));
  o = day({ 'take away': [HB, P(0), P(1)] });
  x = go(o, with1(0, 4, '06:06:06'));
  t('на «take away» время не записано: завтрак всё равно считается и ищется', o.rows[0].b === 'да' && x.ctl.was === full + 2 && x.part.length + x.lost.length === 1 && x.ctl.seen === 1 && !x.ctl.diff && !x.ctl.fresh.length, [x.ctl, x.part, x.lost]);
  t('и об этом сказано одной строкой', o.bad.length === 1 && /время не записано. Посчитано как завтрак.*Записей: 2/.test(why(o)), why(o));
  o = day({ 'Ошибка выгрузки': [HA, P(2)] });
  t('приёмов на листе несколько, времени нет: не гадаем, но говорим', !o.rows.some((p) => p.add) && /нет ни одного времени приёма/.test(why(o)), why(o));
  const c = F.PEOPLE[2],
    k = [4, 5, 6].find((j) => c[j]);
  o = day({ 'Ошибка выгрузки': [HA, P(2, { [k * 2 - 2]: c[k] })] });
  x = go(o, A);
  t('одна и та же запись на двух листах: один приём, и об этом сказано', x.ctl.was === full && !x.ctl.twice && !x.ctl.diff && /уже записан на первом листе, посчитан один раз/.test(why(o)), [x.ctl, why(o)]);
}
/* «Сводка» городка: берём лист «MEALS SHEET REPORT», ручной Records и расчёты не читаем и говорим об этом */
{
  const wb = XL.read(F.own(5, F.PEOPLE).buffer, { type: 'buffer' }),
    rep = XL.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: null }),
    alien = rep.map((r, i) => (i > 1 && r[0] ? ['Ruchnoi Vvod', ...r.slice(1)] : r)),
    H = ['Full Name', 'Organization', 'Department', 'Costcode', 'Date', 'Nb Meals', 'Breakfast', 'Lunch', 'Dinner', 'комментарий'],
    L = ['Zlata Zaglushkina', 'TOO OBRAZEC', 'SECURITY', '03-1-02-00007-25', '05.12.2026', 1, '06:10:00', null, null, 'Take away'],
    f = C.read(F.book({ 'Meals Overview': alien, 'MEALS SHEET REСORDS': alien, 'Проверка Report': alien, 'MEALS SHEET REPORT': rep, Calculator: alien, 'Ошибка выгрузки': [H, L], 'TAKEAWAY ': [H.slice(0, 7), [...F.PEOPLE[0].slice(0, 4), '05.12.2026', 1, '06:59:59']] }), 'Сводка.xlsx'),
    o = C.ours(f)[0];
  t('из «Сводки» взяты только отчёты, take away и ошибка выгрузки', f.rows.length === F.PEOPLE.length && !o.rows.some((p) => p.nm === 'Ruchnoi Vvod') && [...new Set(f.more.map((p) => p.src))].join() === 'Ошибка выгрузки,TAKEAWAY ' && o.rows.some((p) => p.nm === 'Zlata Zaglushkina' && p.b === '06:10:00'), [f.rows.length, f.more]);
  t('остальные листы названы', f.skipped.join() === 'Meals Overview,MEALS SHEET REСORDS,Проверка Report,Calculator', f.skipped);
  /* в «Сводке» Permanent имя подписано «PersonName», а на листе ошибок после каждого приёма пустой столбец */
  const j = rep.findIndex((r) => r.includes('Full Name')),
    pers = rep.map((r, i) => (i === j ? r.map((c) => (c === 'Full Name' ? 'PersonName' : c)) : r)),
    H2 = ['Full Name', 'Organization', 'Department ', 'Costcode', 'Date', 'Nb Meals', 'Breakfast', null, 'Lunch', null, 'Dinner', ' Dinner Steak', 'комментариий '],
    g = C.read(F.book({ 'MEALS SHEET REСORDS': alien, 'MEALS SHEET REPORT': pers, 'Ошибки выгрузки': [H2, [...L.slice(0, 5), 2, '06:10:00', 1, null, null, null, '17:40:02', 'Take away']] }), 'Сводка.xlsx'),
    z = C.ours(g)[0].rows.find((p) => p.nm === 'Zlata Zaglushkina');
  t('столбец «PersonName» в «Сводке» — это имя', g.kind === 'report' && g.rows.length === F.PEOPLE.length && g.rows.map((p) => p.nm).join() === f.rows.map((p) => p.nm).join(), [g.kind, g.rows.length]);
  t('завтрак и стейк с листа «Ошибки выгрузки» взяты', z && z.b === '06:10:00' && z.d === '17:40:02' && !z.l, z);
  t('отдельный файл Records с «PersonName» отчётом не считается', C.read(F.book({ Details: [['PersonName', 'Organization', 'Cost Code', 'Date', 'Nb Meals', 'BREAKFAST', 'BREAKFAST (TAKE AWAY)', 'LUNCH', 'DINNER'], [...L.slice(0, 5), 1, 1, 0, 0, 0]] }), 'Records.xlsx').kind === 'record');
  t('в обычном отчёте дня читаются все листы', !own(F.own(5, F.PEOPLE, { side: { Лист1: [L] } })).skipped.length && own(F.own(5, F.PEOPLE, { side: { Лист1: [L.slice(0, 6).concat(['06:10:00'])] } })).more.length === 1);
}
/* весь месяц одним файлом: «Grand Total» сверяется за каждый день */
{
  const f = (d) => F.edit(F.own(d, F.PEOPLE), () => {}),
    XL2 = XL.utils,
    rows = [3, 4, 5].flatMap((d, i) => ((A) => (i ? A.slice(2) : A))(XL2.sheet_to_json(((w) => w.Sheets[w.SheetNames[0]])(XL.read(f(d).buffer, { type: 'buffer' })), { header: 1, defval: null }))),
    g = rows.findLastIndex((r) => r.includes('Grand Total')),
    n = F.PEOPLE.reduce((a, r) => a + r.slice(4, 7).filter(Boolean).length, 0);
  rows[g][5] = 99;
  const o = C.ours(C.read(F.book({ 'Meals report': rows }), 'декабрь.xlsx'));
  t('месяц одним файлом: три дня, у каждого свой Grand Total', o.length === 3 && o.every((x) => x.sum === n) && o.map((x) => x.grand).join() === [n, n, 99].join(), o.map((x) => [x.day, x.grand, x.sum]));
}
t('Record узнан и не считается', C.read(F.record().buffer, 'Record').kind === 'record');
let e = '';
try {
  C.read(F.book({ A: [['просто'], ['таблица']] }), 'x');
} catch (z) {
  e = z.message;
}
t('чужой Excel: понятная причина', /нет таблицы/.test(e), e);
console.log(`\nИтого: ${ok} из ${ok + bad}`);
process.exit(bad ? 1 : 0);

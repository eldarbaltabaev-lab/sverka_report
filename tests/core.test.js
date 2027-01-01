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
t('другое имя: человек в списке пропавших, рядом подсказка по времени', x.lost.length === 1 && x.lost[0].like === 'Aydar Testof', x.lost);
x = cmp([a, b], [[...a.slice(0, 4), a[4], a[5], ''], b]);
t('пропал только ужин: человек найден, приём отмечен отдельно', !x.lost.length && x.part.length === 1 && !x.part[0].b && x.part[0].d === a[6], x);
x = cmp([a, b], [a, a, b, c]);
t('дубль и лишний человек в выгрузке не мешают', !x.lost.length && x.extra.length === 1 && x.dup === 1, x);
x = C.compare({ '2026-12-05': own(F.own(5, [a, b], { side: [[c[0]]] })) }, [site(F.site([[5, [a, b, c]]]))]).days[0];
t('лишний объяснён листом «Take Away» нашего файла', x.extra[0].why === 'Take Away', x.extra);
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

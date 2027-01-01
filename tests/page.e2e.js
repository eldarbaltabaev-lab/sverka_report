/* Страница целиком на вымышленных данных: node tests/page.e2e.js */
const http = require('http'),
  fs = require('fs'),
  os = require('os'),
  path = require('path'),
  { chromium } = require('playwright'),
  F = require('./fake.js'),
  EJ = require('../lib/exceljs-4.4.0.min.js');
const ROOT = path.join(__dirname, '..'),
  SHOT = process.env.SHOT;
let ok = 0,
  bad = 0;
const t = (n, c, x) => {
  c ? ok++ : bad++;
  console.log((c ? '✓ ' : '✗ ') + n + (c || x === undefined ? '' : ' → ' + JSON.stringify(x).slice(0, 600)));
};
(async () => {
  const T = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.svg': 'image/svg+xml' };
  const s = http.createServer((q, r) => fs.readFile(path.join(ROOT, q.url.split('?')[0] === '/' ? 'index.html' : q.url.split('?')[0]), (e, d) => (r.writeHead(e ? 404 : 200, { 'content-type': (T[path.extname(q.url.split('?')[0])] || 'text/html') + ';charset=utf-8' }), r.end(d || '')))).listen(0, '127.0.0.1');
  await new Promise((k) => s.on('listening', k));
  const b = await chromium.launch(),
    er = [];
  const open = async (o) => {
    const c = await b.newContext({ viewport: { width: 1280, height: 900 }, acceptDownloads: true, ...o }),
      p = await c.newPage();
    p.on('pageerror', (e) => er.push(e.message));
    p.on('request', (r) => !r.url().startsWith('http://127.0.0.1') && !r.url().startsWith('blob:') && er.push('наружу: ' + r.url()));
    await p.goto(`http://127.0.0.1:${s.address().port}/`);
    return p;
  };
  const txt = (p, q) => p.evaluate((q) => (document.querySelector(q)?.innerText || '').replace(/\s+/g, ' '), q);
  const wait = (p) => p.waitForFunction(() => !document.querySelector('[data-pick]').disabled);
  const range = (a, b) => Array.from({ length: b - a + 1 }, (_, i) => a + i);
  const gone = {};
  range(3, 12).forEach((d) => (gone[d] = ['Aidar Testov'])); // десять дней подряд
  [5, 9, 20].forEach((d) => (gone[d] = [...(gone[d] || []), 'Petr Obrazcov']));
  const M = F.month(31, gone);

  await Promise.all([
    (async () => {
      const p = await open();
      await p.setInputFiles('#f-own', M.ours);
      await wait(p);
      t('31 наш файл: слот показывает дни', /31 файл, 31 день: с 01\.12 по 31\.12\.2026/.test(await txt(p, '#s-own [data-st]')), await txt(p, '#s-own [data-st]'));
      t('подсказано, чего не хватает', /добавьте выгрузку/.test(await txt(p, '#res')));
      await p.setInputFiles('#f-site', [M.site]);
      await wait(p);
      const sum = await txt(p, '.sum');
      t('итог: 2 человека, 13 записей, 11 дней из 31', /^2 человека пропали 13 записей по дням \d+ приёмов пищи 11 из 31/.test(sum), sum);
      t('календарь: 31 день, красных 11', (await p.locator('.day').count()) === 31 && (await p.locator('.day.hot').count()) === 11);
      await p.click('.day[data-d="2026-12-05"]');
      const d5 = await txt(p, '#body');
      t('день открывается по нажатию', /5 декабря/.test(d5) && /Aidar Testov/.test(d5) && /Petr Obrazcov/.test(d5) && !/9 декабря/.test(d5), d5);
      await p.click('[data-v="people"]');
      const pp = await txt(p, '#body');
      t('по людям: 10 дней подряд, выделен', /Aidar Testov .* 10 10 31 30 03\.12–12\.12/.test(pp) && (await p.locator('tr.often').count()) === 1, pp);
      await p.click('[data-v="firms"]');
      t('по компаниям', /AO "PRIMER-KAZAKHSTAN" 1 10/.test(await txt(p, '#body')), await txt(p, '#body'));
      await p.click('[data-v="days"]');
      await p.fill('#q', 'obrazcov');
      t('поиск по имени', (await p.locator('#body .box').count()) === 3);
      if (SHOT) {
        await p.fill('#q', '');
        await p.screenshot({ path: SHOT + 'page.png' });
      }
      const [dl] = await Promise.all([p.waitForEvent('download'), p.click('#dl')]),
        f = path.join(os.tmpdir(), 'lost-' + process.pid + '.xlsx');
      await dl.saveAs(f);
      if (SHOT) fs.copyFileSync(f, SHOT + 'made-up.xlsx');
      t('имя файла с месяцем', dl.suggestedFilename() === 'Пропали из выгрузки, декабрь 2026.xlsx', dl.suggestedFilename());
      const wb = new EJ.Workbook();
      await wb.xlsx.load(fs.readFileSync(f));
      fs.unlinkSync(f);
      const N = wb.worksheets.map((w) => w.name);
      t('листы: «Сводная», потом 01.12 … 31.12 по порядку', N[0] === 'Сводная' && N.slice(1).join() === range(1, 31).map((d) => String(d).padStart(2, '0') + '.12').join(), N);
      const val = (c) => (c.value && typeof c.value === 'object' && !(c.value instanceof Date) ? (c.value.result ?? c.value.text) : c.value),
        dump = (w) => {
          const o = [];
          w.eachRow((r) => o.push(Array.from({ length: w.columnCount }, (_, i) => val(r.getCell(i + 1)))));
          return o;
        };
      const sv = dump(wb.worksheets[0]),
        row = (x) => sv.find((r) => r.some((v) => v === x));
      t('сводная: общая сумма', row('Не хватает людей')[2] === 2 && row('Записей по дням')[2] === 13, [row('Не хватает людей'), row('Записей по дням')]);
      t('сводная: компании', JSON.stringify(row('AO "PRIMER-KAZAKHSTAN"').slice(3, 9)) === '[1,10,10,10,10,30]', row('AO "PRIMER-KAZAKHSTAN"'));
      t('сводная: кто пропадал часто, сколько дней подряд и какие', JSON.stringify(row('Aidar Testov').slice(4)) === '[10,10,31,30,"32 %","03.12–12.12"]', row('Aidar Testov'));
      const A = wb.getWorksheet('05.12'),
        d = dump(A),
        q = F.PEOPLE[0];
      t('лист дня: столбцы B–M как в ручной сверке', JSON.stringify([...d[2].slice(1, 5), ...d[2].slice(6, 13)]) === JSON.stringify([q[0], q[1], q[2], q[3], 3, q[4], 1, q[5], 1, q[6], 1]), d[2]);
      t('лист дня: дата и строка Total', d[2][5] instanceof Date && d[2][5].toISOString().startsWith('2026-12-05') && d[4][1] === 'Total' && JSON.stringify([d[4][6], d[4][8], d[4][10], d[4][12]]) === '[6,2,2,2]', d[4]);
      t('день без пропаж: лист есть и об этом сказано', /все люди на месте/.test(dump(wb.getWorksheet('01.12'))[0][0]));
      await p.close();
    })(),
    (async () => {
      const p = await open(),
        bad5 = F.own(5, F.PEOPLE, { date: { 1: '05,12,2026' } });
      await p.setInputFiles('#f-own', [bad5, { ...F.own(5, F.PEOPLE.slice(0, 3)), name: 'Report 05.12 копия.xlsx' }, F.record(), F.X('заметки.xlsx', F.book({ A: [['текст']] })), { name: 'фото.jpg', mimeType: 'image/jpeg', buffer: Buffer.from('x') }]);
      await wait(p);
      const n = await txt(p, '#notes');
      t('два файла за день: сказано, можно выбрать', /За один день несколько наших файлов/.test(n) && (await p.locator('select[data-day]').count()) === 1, n);
      t('Record, чужой Excel и картинка названы', /Record здесь не нужны, пропущены: 1/.test(n) && /заметки\.xlsx: нет таблицы/.test(n) && /Не Excel, пропущены: 1/.test(n), n);
      t('неверная дата: строка и человек названы', /строка 4: Ivan Primerov, дата «05,12,2026» не читается/.test(n), n);
      await p.setInputFiles('#f-own', [F.site([[5, F.PEOPLE.slice(0, 2)]])]);
      await wait(p);
      t('выгрузка в первом слоте сама уходит во второй', /положено во второй слот/.test(await txt(p, '#notes')) && /за 05\.12\.2026/.test(await txt(p, '#s-site [data-st]')));
      await p.selectOption('select[data-day]', bad5.name);
      t('выбран другой файл за день: пересчитано', /^3 человека/.test(await txt(p, '.sum')), await txt(p, '.sum'));
      await p.selectOption('select[data-day]', 'Report 05.12 копия.xlsx');
      t('и обратно', /^1 человек пропал/.test(await txt(p, '.sum')), await txt(p, '.sum'));
      await p.setInputFiles('#f-site', [{ ...F.site([[5, F.PEOPLE]]), name: 'Выгрузка новая.xlsx' }]);
      await wait(p);
      t('новая выгрузка за тот же день заменяет прежнюю, об этом сказано', /Прежняя выгрузка .* заменена/.test(await txt(p, '#notes')) && /Никто не пропал/.test(await txt(p, '#res')), await txt(p, '#res'));
      await p.click('[data-clear="site"]');
      t('«Убрать» очищает слот', /Перетащите файл сюда/.test(await txt(p, '#s-site [data-st]')));
      await p.close();
    })(),
    (async () => {
      const p = await open({ viewport: { width: 390, height: 800 }, colorScheme: 'dark' });
      await p.setInputFiles('#f-own', M.ours.slice(0, 9));
      await wait(p);
      await p.setInputFiles('#f-site', [M.site]);
      await wait(p);
      const w = await p.evaluate(() => document.documentElement.scrollWidth);
      t('телефон: страница не шире экрана', w <= 390, w);
      t('дни без нашего отчёта названы', /Нет нашего отчёта за дни/.test(await txt(p, '#notes')));
      if (SHOT) await p.screenshot({ path: SHOT + 'phone.png' });
      await p.close();
    })(),
  ]);
  t('ошибок и запросов наружу нет', !er.length, er);
  console.log(`\nИтого: ${ok} из ${ok + bad}`);
  await b.close();
  s.close();
  process.exit(bad ? 1 : 0);
})().catch((e) => {
  console.error(e);
  process.exit(1);
});

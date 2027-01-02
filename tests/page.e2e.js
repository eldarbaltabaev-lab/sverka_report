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
  const T = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.svg': 'image/svg+xml', '.woff2': 'font/woff2' };
  const s = http.createServer((q, r) => fs.readFile(path.join(ROOT, q.url.split('?')[0] === '/' ? 'index.html' : q.url.split('?')[0]), (e, d) => (r.writeHead(e ? 404 : 200, { 'content-type': (T[path.extname(q.url.split('?')[0])] || 'text/html') + ';charset=utf-8' }), r.end(d || '')))).listen(0, '127.0.0.1');
  await new Promise((k) => s.on('listening', k));
  const b = await chromium.launch(),
    er = [];
  const open = async (o) => {
    const c = await b.newContext({ viewport: { width: 1280, height: 900 }, acceptDownloads: true, reducedMotion: 'reduce', ...o }),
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
      t('итог: 2 человека, 13 пропаж, 11 дней из 31', /^2 человека пропали 13 пропаж за все дни \d+ приёмов пищи 11 из 31/.test(sum), sum);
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
      t('сводная: общая сумма', row('Не хватает людей')[2] === 2 && row('Пропаж за все дни (человек × день)')[2] === 13, [row('Не хватает людей'), row('Пропаж за все дни (человек × день)')]);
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
      const w = () => txt(p, 'dialog'),
        put = async (slot, L) => {
          await p.setInputFiles('#f-' + slot, L);
          await p.waitForFunction(() => document.querySelector('dialog') || !document.querySelector('[data-pick]').disabled);
          await p.waitForTimeout(30);
        },
        press = async (v) => {
          await p.click(`dialog button[value=${v}]`);
          await p.waitForFunction(() => !document.querySelector('[data-pick]').disabled);
          await p.waitForTimeout(30);
        },
        copy = (f, name) => ({ ...f, name });
      await put('own', [bad5, F.record(), F.X('заметки.xlsx', F.book({ A: [['текст']] })), { name: 'фото.jpg', mimeType: 'image/jpeg', buffer: Buffer.from('x') }]);
      let n = await txt(p, '#notes');
      t('Record, чужой Excel и картинка названы', /Record здесь не нужны, пропущены: 1/.test(n) && /заметки\.xlsx: нет таблицы/.test(n) && /Не Excel, пропущены: 1/.test(n), n);
      t('неверная дата: строка и человек названы', /строка 4: Ivan Primerov, дата «05,12,2026» не читается/.test(n), n);
      await put('own', [F.site([[5, F.PEOPLE.slice(0, 2)]])]);
      t('выгрузка в первом слоте сама уходит во второй', /положено во второй слот/.test(await txt(p, '#notes')) && /05\.12/.test(await txt(p, '#s-site [data-st]')));
      t('сравнение: нет троих', /^3 человека/.test(await txt(p, '.sum')), await txt(p, '.sum'));

      /* тот же день ещё раз: вопрос */
      const less = copy(F.own(5, F.PEOPLE.slice(0, 3)), 'Report 05.12 исправленный.xlsx');
      await put('own', [less]);
      n = await w();
      t('тот же день ещё раз: сайт спрашивает и называет оба файла', /Этот день уже загружен\. Заменить файл\?/.test(n) && /Сейчас: Meals_report_by_company_05\.12\.2026\.xlsx людей 5/.test(n) && /Новый: Report 05\.12 исправленный\.xlsx людей 3/.test(n), n);
      await press('no');
      t('«Оставить прежний»: ничего не изменилось', /^3 человека/.test(await txt(p, '.sum')) && /Оставлены прежние файлы: 5 декабря/.test(await txt(p, '#notes')), await txt(p, '.sum'));
      await put('own', [less]);
      await p.keyboard.press('Escape');
      await wait(p);
      t('Esc — тоже «оставить»', /^3 человека/.test(await txt(p, '.sum')));
      await put('own', [less]);
      await press('yes');
      t('«Заменить»: пересчитано по новому файлу', /^1 человек пропал/.test(await txt(p, '.sum')) && /Заменено: 5 декабря/.test(await txt(p, '#notes')), await txt(p, '.sum'));

      /* в пачке два файла за один день */
      await put('own', [F.own(6, F.PEOPLE), F.own(7, F.PEOPLE), copy(F.own(7, F.PEOPLE), 'Report 07.12 (1).xlsx'), F.own(5, F.PEOPLE), copy(F.own(5, F.PEOPLE.slice(1)), 'Report 05.12 старый.xlsx'), F.own(8, F.PEOPLE)]);
      n = await w();
      t('два файла за день в одной пачке: объявлено, что не приняты, оба названы', /Эти файлы не приняты/.test(n) && /дней: 2/.test(n) && /7 декабря содержимое одинаковое/.test(n) && /Report 07\.12 \(1\)\.xlsx/.test(n) && /Report 05\.12 старый\.xlsx/.test(n) && /загрузите один правильный/.test(n), n);
      if (SHOT) await p.screenshot({ path: SHOT + 'refused.png' });
      await press('ok');
      n = await txt(p, '#s-own [data-st]');
      t('остальные из пачки загружены, 7-го нет, за 5-е остался прежний', /^3 файла, 3 дня/.test(n) && /Нет файлов за: 07\.12/.test(n) && /остался прежний файл: Report 05\.12 исправленный/.test(await txt(p, '#notes')), n);
      t('объявление во всю ширину страницы', (await p.locator('.denied').boundingBox()).width > 900);
      t('объявление остаётся на странице', /Не приняты наши файлы, дней: 2/.test(await txt(p, '#notes .denied')));
      await put('own', [F.own(7, F.PEOPLE)]);
      n = await txt(p, '#notes .denied');
      t('догрузили правильный за 7-е: строка из объявления ушла, вопроса нет', /дней: 1/.test(n) && !/7 декабря/.test(n) && !(await p.locator('dialog').count()), n);

      /* вся пачка поверх */
      await put('own', [5, 6, 7, 8, 9].map((d) => F.own(d, F.PEOPLE.slice(0, 4))));
      n = await w();
      t('пачка поверх загруженного: один вопрос на все дни', /Уже загружено раньше: 4\. Заменить файлы\?/.test(n) && (await p.locator('dialog li input').count()) === 4, n);
      if (SHOT) await p.screenshot({ path: SHOT + 'ask.png' });
      await p.click('dialog li:nth-child(2) label');
      await press('yes');
      n = await txt(p, '#notes');
      t('снята галочка у одного дня: он остался, остальные заменены, новый день добавлен', /Заменено: 5 декабря, 7 декабря, 8 декабря/.test(n) && /Оставлены прежние файлы: 6 декабря/.test(n) && /^5 файлов, 5 дней/.test(await txt(p, '#s-own [data-st]')) && !/Не приняты/.test(n), n);
      await p.click('#s-own summary');
      await p.click('#s-own [data-id="2026-12-06"]');
      t('один файл можно убрать, список остаётся открытым', /^4 файла, 4 дня/.test(await txt(p, '#s-own [data-st]')) && (await p.locator('#s-own .fl li').count()) === 4);

      /* выгрузка: те же правила */
      const S1 = copy(F.site(range(5, 9).map((d) => [d, F.PEOPLE])), 'Выгрузка новая.xlsx');
      await put('site', [S1]);
      n = await w();
      t('выгрузка за тот же день: вопрос', /Выгрузка за 05\.12/.test(n), n);
      await press('no');
      n = await txt(p, '#s-site [data-st]');
      t('«Оставить»: 5-е из прежней выгрузки, остальные дни из новой', /2 файла/.test(n) && /05\.12–09\.12/.test(n) && /строк с людьми: 22/.test(n), n);
      await put('site', [S1]);
      await press('yes');
      n = await txt(p, '#s-site [data-st]');
      t('«Заменить»: осталась одна новая выгрузка', /1 файл/.test(n) && /строк с людьми: 25/.test(n) && /Никто не пропал/.test(await txt(p, '#res')), n);
      await p.click('[data-clear="site"]');
      await put('site', [S1, copy(S1, 'Выгрузка новая (1).xlsx')]);
      n = await w();
      t('две выгрузки за одни дни сразу: не приняты, дни одной строкой', /Не приняты файлы выгрузки, дней: 5/.test(n) && /05\.12–09\.12 содержимое одинаковое/.test(n) && /Перетащите файл сюда/.test(await txt(p, '#s-site [data-st]')), n);
      await press('ok');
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
    (async () => {
      /* с включёнными эффектами: числа доходят до верных, бросить файлы можно в любое место */
      const p = await open({ reducedMotion: 'no-preference', colorScheme: 'light' });
      const drop = (q, L) =>
        p.evaluate(
          ([q, L]) => {
            const d = new DataTransfer();
            L.forEach((f) => d.items.add(new File([Uint8Array.from(atob(f.b), (c) => c.charCodeAt(0))], f.name)));
            const o = { bubbles: true, cancelable: true, dataTransfer: d };
            document.querySelector(q).dispatchEvent(new DragEvent('dragover', o));
            const lit = document.body.classList.contains('drag');
            document.querySelector(q).dispatchEvent(new DragEvent('drop', o));
            return lit;
          },
          [q, L.map((f) => ({ name: f.name, b: f.buffer.toString('base64') }))],
        );
      t('файл над страницей: слоты подсвечены', await drop('footer', [...M.ours.slice(0, 12), M.site]));
      await p.waitForSelector('.sum');
      await p.waitForTimeout(1100);
      const s = await txt(p, '.sum');
      t('брошено мимо слотов: всё разложено само, числа верные', /^2 человека пропали 12 пропаж за все дни 36 приёмов пищи 10 из 12/.test(s), s);
      /* человек только с листа «Take Away» */
      await p.click('[data-clear="own"]');
      await p.setInputFiles('#f-own', [F.own(1, F.PEOPLE, { side: [['Timur Listov', 'TOO LISTOK', 'SECURITY', '03-1-02-00009-25', '01.12.2026', 1, '06:07:08', 1]] })]);
      await p.waitForFunction(() => /Timur Listov/.test(document.querySelector('#body')?.innerText || ''));
      await p.waitForTimeout(900);
      t('пропавший с другого листа: в таблице и в замечании назван лист', /Timur Listov с листа «Take Away» TOO LISTOK/.test(await txt(p, '#body')) && /С других листов добавлено: 1/.test(await txt(p, '#notes')), [await txt(p, '#body'), await txt(p, '#notes')]);
      const [dl] = await Promise.all([p.waitForEvent('download'), p.click('#dl')]),
        wb = new EJ.Workbook(),
        f = path.join(os.tmpdir(), 'side-' + process.pid + '.xlsx');
      await dl.saveAs(f);
      await wb.xlsx.load(fs.readFileSync(f));
      fs.unlinkSync(f);
      const r = wb.getWorksheet('01.12').getRow(3);
      t('и в Excel: данные человека и лист в примечании', r.getCell(2).value === 'Timur Listov' && r.getCell(8).value === '06:07:08' && r.getCell(14).value === 'С листа «Take Away»', r.values);
      /* в нашем отчёте удалён столбец завтрака */
      await p.click('[data-clear="own"]');
      await p.setInputFiles('#f-own', [F.cut(F.own(3, F.PEOPLE), /breakfast/i)]);
      await p.waitForFunction(() => /3 декабря/.test(document.querySelector('#body')?.innerText || ''));
      await p.waitForTimeout(900);
      const nb = [await txt(p, '#notes .off'), await txt(p, '#body')];
      t('столбец завтрака удалён: файл принят, сказано, что завтрак не сравнивается', /завтрак 03\.12 \(столбца нет\)/.test(nb[0]) && /Не сравнивается: завтрак/.test(nb[1]) && /Aidar Testov .* — 12:53:39 18:50:35 2/.test(nb[1]), nb);
      const [d2] = await Promise.all([p.waitForEvent('download'), p.click('#dl')]),
        w2 = new EJ.Workbook();
      await d2.saveAs(f);
      await w2.xlsx.load(fs.readFileSync(f));
      fs.unlinkSync(f);
      const q = w2.getWorksheet('03.12'),
        q3 = q.getRow(3);
      t('и в Excel: завтрак пустой, приёмов два, в заголовке пояснение', q3.getCell(8).value === null && q3.getCell(9).value === null && q3.getCell(7).value === 2 && q3.getCell(10).value === '12:53:39' && /завтрак: нет в нашем отчёте, не сравнивается/.test(q.getCell('A1').value), [q.getCell('A1').value, q3.values]);
      /* завтрак человека с первого листа записан на «take away» */
      await p.click('[data-clear="own"]');
      await p.click('[data-clear="site"]');
      const Z = ['Zavtrak Otdelno', 'TOO LISTOK', 'SECURITY', '03-1-02-00009-25'];
      await p.setInputFiles('#f-own', [F.own(9, [...F.PEOPLE, [...Z, '', '', '18:10:10']], { side: { 'take away': [[...Z, '09.12.2026', 1, '06:07:08', 1]] } })]);
      await wait(p);
      await p.setInputFiles('#f-site', [F.site([[9, F.PEOPLE]])]);
      await p.waitForSelector('#notes .plus');
      await p.waitForTimeout(900);
      const pl = [await txt(p, '.sum'), await txt(p, '#body'), await p.locator('#notes .plus').textContent()];
      t('завтрак с «take away» посчитан человеку с первого листа', /^1 человек пропал 1 пропаж за все дни 2 приёмов/.test(pl[0]) && /Zavtrak Otdelno завтрак с листа «take away» .* 06:07:08 — 18:10:10 2/.test(pl[1]) && /09\.12: Zavtrak Otdelno, завтрак 06:07:08, лист «take away»/.test(pl[2]), pl);
      const [d5] = await Promise.all([p.waitForEvent('download'), p.click('#dl')]),
        w5 = new EJ.Workbook();
      await d5.saveAs(f);
      await w5.xlsx.load(fs.readFileSync(f));
      fs.unlinkSync(f);
      const r5 = w5.getWorksheet('09.12').getRow(3);
      t('и в Excel: два приёма и пояснение', r5.getCell(7).value === 2 && r5.getCell(8).value === '06:07:08' && r5.getCell(14).value === 'Завтрак с листа «take away»', r5.values);
      /* контроль: считаем по записям в файле. 9 декабря завтрака с «take away» в шапке нет, 10-го всё сходится, 11-го в шапке нет Total */
      await p.setInputFiles('#f-own', [F.own(10, F.PEOPLE), F.own(11, F.PEOPLE, { total: null })]);
      await wait(p);
      await p.setInputFiles('#f-site', [F.site([[10, F.PEOPLE.slice(1)], [11, F.PEOPLE]])]);
      await p.waitForFunction(() => /разница/.test(document.querySelector('.sum')?.innerText || ''));
      await p.waitForTimeout(900);
      const ct = [await txt(p, '.sum'), await txt(p, '#body'), (await p.locator('#notes').textContent()).replace(/\s+/g, ' ')];
      if (SHOT) await p.screenshot({ path: SHOT + 'ctl.png', fullPage: true });
      t('контроль виден под числами и у дня, считается по файлу', /✓ Контроль сходится\. Приёмов в наших отчётах: 38, сейчас в выгрузке: 33, разница: 5\. Пропало: 5\./.test(ct[0]) && /9 декабря .*✓ Контроль по приёмам: .*разница 2: пропало 2, сходится/.test(ct[1]) && /10 декабря .*✓ Контроль по приёмам: .*разница 3: пропало 3, сходится/.test(ct[1]), ct);
      t('чужое число в шапке названо, контролю не мешает', /«Total» в шапке не совпадает с числом приёмов в файле, дней: 1\. Сайт считает по файлу/.test(ct[2]) && /09\.12: в шапке 13, в файле 14/.test(ct[2]) && !/10\.12: в шапке/.test(ct[2]), ct[2]);
      const [d6] = await Promise.all([p.waitForEvent('download'), p.click('#dl')]),
        w6 = new EJ.Workbook();
      await d6.saveAs(f);
      await w6.xlsx.load(fs.readFileSync(f));
      fs.unlinkSync(f);
      const s6 = [];
      w6.getWorksheet('Сводная').eachRow((r) => s6.push(r.values.slice(1).map((v) => v?.result ?? v?.text ?? v ?? '').join('|')));
      t('и в «Сводной»: результат по каждому дню', s6.some((r) => /\|09\.12\.2026\|Сходится\|14\|12\|2\|2\|0\|0\|В шапке «Total: 13», а приёмов в файле 14/.test(r)) && s6.some((r) => /\|10\.12\.2026\|Сходится\|12\|9\|3\|3\|0\|0(\||$)/.test(r)) && s6.some((r) => /\|11\.12\.2026\|Сходится\|12\|12\|0\|0\|0\|0(\||$)/.test(r)), s6.filter((r) => /ходится/.test(r)).map((r) => r.slice(0, 200)));
      /* имя записано по-разному: один такой человек и один по-настоящему пропавший */
      await p.click('[data-clear="own"]');
      await p.click('[data-clear="site"]');
      await p.setInputFiles('#f-own', [F.own(8, F.PEOPLE)]);
      await wait(p);
      await p.setInputFiles('#f-site', [F.site([[8, [['Aydar Testov', ...F.PEOPLE[0].slice(1)], ...F.PEOPLE.slice(2)]]])]);
      await p.waitForSelector('.twin');
      await p.waitForTimeout(900);
      const tw = [await txt(p, '.twin'), await txt(p, '.sum'), await txt(p, '#body .box > .sc'), await p.locator('#notes .twins').textContent()];
      t('имя записано по-разному: отдельный список, в пропавших и в сумме человека нет', /по-разному: 1\. Это не пропавшие/.test(tw[0]) && /Aidar Testov Aydar Testov/.test(tw[0]) && /^1 человек пропал 1 пропаж/.test(tw[1]) && /Ivan Primerov/.test(tw[2]) && !/Aidar/.test(tw[2]) && /у нас Aidar Testov, в выгрузке Aydar Testov: 08\.12/.test(tw[3]) && !/нет в нашем отчёте: 1/.test(await txt(p, '#body')), tw);
      if (SHOT) await p.screenshot({ path: SHOT + 'twin.png', fullPage: true });
      const [d4] = await Promise.all([p.waitForEvent('download'), p.click('#dl')]),
        w4 = new EJ.Workbook();
      await d4.saveAs(f);
      await w4.xlsx.load(fs.readFileSync(f));
      fs.unlinkSync(f);
      const v4 = (n) => {
        const o = [];
        w4.getWorksheet(n).eachRow((r) => o.push(r.values.map((v) => v?.result ?? v?.text ?? v ?? '').join('|')));
        return o;
      };
      const [all4, s4] = [v4('08.12'), v4('Сводная')],
        tot = all4.findIndex((r) => /\|Total\|/.test(r)),
        who = all4.findIndex((r) => /Aidar Testov/.test(r));
      t('и в Excel: после Total, в отдельном списке, без своей суммы', tot > 0 && who > tot && all4.filter((r) => /\|Total\|/.test(r)).length === 1 && /В выгрузке имя «Aydar Testov»/.test(all4[who]) && s4.filter((r) => /Aidar Testov/.test(r)).length === 1 && s4.some((r) => /Aidar Testov\|Aydar Testov/.test(r)) && s4.some((r) => /Не хватает людей\|.*\|1$/.test(r)), [all4, s4]);
      /* воскресный ужин в столбце «STEAK» и незнакомый столбец */
      await p.click('[data-clear="own"]');
      await p.click('[data-clear="site"]');
      await p.setInputFiles('#f-own', [F.rename(F.own(6, F.PEOPLE), /dinner/i, 'STEAK'), F.rename(F.own(7, F.PEOPLE), /dinner/i, 'Банкет')]);
      await wait(p);
      await p.setInputFiles('#f-site', [F.site([[6, F.PEOPLE], [7, F.PEOPLE]])]);
      await p.waitForSelector('#notes .steak');
      const sk = await txt(p, '#notes');
      t('столбец STEAK посчитан ужином, незнакомый столбец назван', /Ужином считается столбец «STEAK»: 06\.12\./.test(sk) && /07\.12: столбец «Банкет», времён \d/.test(sk) && /ужин 07\.12 \(столбца нет\)/.test(sk) && !/ужин 06\.12/.test(sk), sk);
      /* «Out of time» в выгрузке */
      const R = F.PEOPLE.map((r) => [...r]);
      R[0][4] = '04:45:10';
      R[1][6] = '15:45:00';
      const S = R.map((r) => [...r]);
      S[0].splice(4, 1, '');
      S[0][7] = '04:45:10';
      S[1].splice(6, 1, '', '15:46:00');
      await p.click('[data-clear="own"]');
      await p.click('[data-clear="site"]');
      await p.setInputFiles('#f-own', [F.own(4, R)]);
      await wait(p);
      await p.setInputFiles('#f-site', [F.site([[4, S]])]);
      await p.waitForSelector('.sum');
      await p.waitForTimeout(900);
      const ot = [await txt(p, '#notes'), await txt(p, '#body')];
      t('Out of time: сказано, сколько разложено и какое время не подошло', /разложено по приёмам: завтрак 1\./.test(ot[0]) && /не подходит ни к одному приёму: 1/.test(ot[0]) && (await p.locator('.stray li').textContent()) === '04.12: Ivan Primerov, 15:46:00', ot);
      t('человек с ранним завтраком не числится с пропавшим приёмом', /пропал приём пищи: 1/.test(ot[1]) && !/Aidar Testov/.test(ot[1]) && /Ivan Primerov в выгрузке в Out of time: 15:46:00/.test(ot[1]), ot[1]);
      const [d3] = await Promise.all([p.waitForEvent('download'), p.click('#dl')]),
        w3 = new EJ.Workbook();
      await d3.saveAs(f);
      await w3.xlsx.load(fs.readFileSync(f));
      fs.unlinkSync(f);
      const all3 = [];
      w3.getWorksheet('04.12').eachRow((x) => all3.push(x.values.join('|')));
      /* Туран: ночной обед отдельным столбцом на странице и в Excel, в обычных файлах его нет */
      t('без ночного обеда столбца нет ни на странице, ни в Excel', !/Ночной обед/i.test(ot[1]) && !all3.some((x) => /Ночной/.test(x)), ot[1]);
      const N = F.turan();
      await p.click('[data-clear="own"]');
      await p.click('[data-clear="site"]');
      await p.setInputFiles('#f-own', [N.ours]);
      await wait(p);
      await p.setInputFiles('#f-site', [N.site]);
      await p.waitForSelector('.sum');
      await p.waitForTimeout(900);
      const nt = [await txt(p, '#notes'), await txt(p, '#body'), await txt(p, '.sum')];
      t('Туран: «3.Dinner» рядом с «3.Night Dinner» читается, незнакомых столбцов нет', !/не знает/.test(nt[0]) && !/Ужином считается/.test(nt[0]), nt[0]);
      t('Туран: пропавший ночной обед виден, контроль сходится', /Ужин Ночной обед Приёмов 1 Petr Obrazcov/.test(nt[1]) && /00:40:10/.test(nt[1]) && /пропал приём пищи: 1/.test(nt[1]) && /01:15:00/.test(nt[1]) && /Контроль сходится/.test(nt[2]), nt);
      await p.click('[data-v=firms]');
      t('Туран: столбец есть и в «По компаниям»', /Ужин Ночной обед Приёмов 1 TOO OBRAZEC 1 1 0 0 0 1 1/.test(await txt(p, '#body')), await txt(p, '#body'));
      await p.click('[data-v=days]');
      const [dT] = await Promise.all([p.waitForEvent('download'), p.click('#dl')]),
        wT = new EJ.Workbook();
      await dT.saveAs(f);
      await wT.xlsx.load(fs.readFileSync(f));
      if (process.env.KEEP) fs.copyFileSync(f, process.env.KEEP);
      fs.unlinkSync(f);
      const nd = wT.getWorksheet('05.12'),
        ns = wT.getWorksheet('Сводная'),
        flat = [];
      ns.eachRow((x) => flat.push(x.values.map((v) => v?.result ?? v?.text ?? v).join('|')));
      t('Туран, Excel: лист дня со столбцом «Ночной обед» и суммой', nd.getCell('N2').value === 'Ночной обед' && nd.getCell('N3').value === '00:40:10' && nd.getCell('O3').value === 1 && nd.getCell('O4').value.formula === 'SUM(O3:O3)', nd.getRow(2).values);
      t('Туран, Excel: в «Сводной» ночные обеды в общей сумме, по компаниям и по дням', flat.some((x) => /Ночных обедов\|.*\|1$/.test(x)) && flat.some((x) => /TOO OBRAZEC\|TOO OBRAZEC\|1\|1\|0\|0\|0\|1\|1$/.test(x)) && flat.some((x) => /05\.12\.2026\|.*\|4\|3\|1\|0\|0\|0\|1\|0$/.test(x)), flat);
      /* в нашем отчёте удалён обед: у кого был только обед, пропавшим не считается, об этом сказано */
      await p.click('[data-clear="own"]');
      await p.click('[data-clear="site"]');
      await p.setInputFiles('#f-own', [F.cut(F.own(4, [...F.PEOPLE, ['Zlata Zaglushkina', 'TOO OBRAZEC', 'SECURITY', '03-1-02-00007-25', '', '12:10:00', '']]), /lunch/i)]);
      await wait(p);
      await p.setInputFiles('#f-site', [F.site([[4, F.PEOPLE.slice(1)]])]);
      await p.waitForSelector('.sum');
      await p.waitForTimeout(900);
      const mu = [await txt(p, '#notes'), await txt(p, '#body')];
      t('приёмы только в удалённом столбце: человека нет в пропавших, он назван в замечании', /пропавшим он не считается: 04\.12: Zlata Zaglushkina\./.test(mu[0]) && /Aidar Testov/.test(mu[1]) && !/Zlata/.test(mu[1]), mu);
      const [dM] = await Promise.all([p.waitForEvent('download'), p.click('#dl')]),
        wM = new EJ.Workbook();
      await dM.saveAs(f);
      await wM.xlsx.load(fs.readFileSync(f));
      fs.unlinkSync(f);
      t('и в Excel сказано', /обед: нет в нашем отчёте, не сравнивается\. Без приёмов в отчёте, пропавшими не считаются: Zlata Zaglushkina/.test(String(wM.getWorksheet('04.12').getCell('A1').value)), wM.getWorksheet('04.12').getCell('A1').value);
      /* «Grand Total» внизу не совпал с прочитанным, в выгрузке появился приём */
      await p.click('[data-clear="own"]');
      await p.click('[data-clear="site"]');
      await p.setInputFiles('#f-own', [F.edit(F.own(4, F.PEOPLE), (A) => (A.find((r) => r.includes('Grand Total'))[5] = 40))]);
      await wait(p);
      await p.setInputFiles('#f-site', [F.site([[4, [...F.PEOPLE, ['Zlata Zaglushkina', 'TOO OBRAZEC', 'SECURITY', '03-1-02-00007-25', '', '12:10:00', '']]]])]);
      await p.waitForSelector('.sum');
      await p.waitForTimeout(900);
      const gr = (await p.locator('#notes').textContent()).replace(/\s+/g, ' ');
      t('Grand Total внизу не совпал: сайт просит проверить файл', /«Grand Total» внизу файла не совпадает с тем, что прочитал сайт\. Проверьте эти файлы:04\.12: внизу 40, прочитано 12/.test(gr), gr);
      t('приём, которого нет в нашем отчёте, назван', /которых нет в наших отчётах: 1/.test(gr) && /04\.12: Zlata Zaglushkina \(обед 12:10:00\)/.test(gr) && /разница: -1\. Пропало: 0, появилось: 1\./.test(await txt(p, '#res')), [gr, await txt(p, '#res')]);
      /* «Сводка» городка: лишние листы не читаются и названы; время из Out of time совпало с нашим до секунды */
      {
        const XL = require('../lib/xlsx-0.20.3.full.min.js'),
          A = F.PEOPLE.map((r, i) => (i ? r : [...r.slice(0, 4), '', '11:01:11', ''])),
          w = XL.read(F.own(4, A).buffer, { type: 'buffer' }),
          R = XL.utils.sheet_to_json(w.Sheets[w.SheetNames[0]], { header: 1, defval: null });
        await p.click('[data-clear="own"]');
        await p.click('[data-clear="site"]');
        await p.setInputFiles('#f-own', [{ ...F.own(4, A), name: 'Сводка.xlsx', buffer: F.book({ 'MEALS SHEET REСORDS': R, 'MEALS SHEET REPORT': R, Calculator: R }) }]);
        await wait(p);
        await p.setInputFiles('#f-site', [F.site([[4, [[...A[0].slice(0, 4), '', '', '', '11:01:11'], ...A.slice(1)]]])]);
        await p.waitForSelector('.sum');
        await p.waitForTimeout(900);
        const bk = (await p.locator('#notes').textContent()).replace(/\s+/g, ' '),
          rs = await txt(p, '#res');
        t('«Сводка»: прочитан только лист с отчётами, остальные названы', /Сводка\.xlsx: взяты только листы с отчётами.*Не читались: «MEALS SHEET REСORDS», «Calculator»/.test(bk), bk);
        t('11:01:11 из Out of time найдено по нашему отчёту', new RegExp(`поэтому приём найден: 04\\.12 ${A[0][0]} \\(обед 11:01:11\\)`).test(bk) && !/Оно не учтено/.test(bk) && /Контроль сходится.*Пропало: 0/.test(rs), [bk, rs]);
      }
      t('и в Excel так же', all3.some((x) => /Ivan Primerov.*В выгрузке в Out of time: 15:46:00/.test(x)) && !all3.some((x) => /Aidar Testov/.test(x)), all3);
      await p.click('#theme');
      await p.reload();
      t('выбранная тема запоминается', (await p.evaluate(() => document.documentElement.dataset.theme)) === 'dark');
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

/* Excel с пропавшими. Первый лист «Сводная»: сколько всего не хватает, из каких компаний, кто пропадал часто, итог по дням.
   Дальше по листу на каждый день, как в ручной сверке:
   ФИО, компания, департамент, кост-код, дата, число приёмов, время завтрака, обеда и ужина с единицами, строка Total.
   Ночной обед (Туран) — ещё один столбец, он появляется, только если есть в файлах. */
window.Export = (() => {
  const { dmy, MEALS, NAMES, OFTEN } = Core;
  /* приёмы, которых нет в нашем отчёте за день: «завтрак не сравнивался» */
  /* имена через запятую, не больше пяти */
  const few = (L) => L.slice(0, 5).join(', ') + (L.length > 5 ? ` и ещё ${L.length - 5}` : '');
  const offText = (x) => (x.off?.length ? `${x.off.map((m) => NAMES[m]).join(', ')}: нет в нашем отчёте, не сравнивается${x.mute?.length ? `. Без приёмов в отчёте, пропавшими не считаются: ${few(x.mute.map((p) => p.nm))}` : ''}` : '');
  /* приём, дописанный с другого листа: «завтрак с листа «take away»» */
  const added = (p) => Object.entries(p.add || {}).map(([m, n]) => `${NAMES[m]} с листа «${n}»`).join(', ');
  /* контроль дня словами. Расхождение объясняем: в какую сторону и что это значит */
  const ctlText = (x) => {
    const c = x.ctl;
    if (c.no) return c.no === 'total' ? 'не проверить: в шапке нашего отчёта нет «Total»' : `не проверить: в нашем отчёте нет приёма (${x.off.map((m) => NAMES[m]).join(', ')})`;
    const t = `было ${c.was}, сейчас ${c.now}, исчезло ${c.gone}, найдено ${c.seen}${c.twice ? ` и повторов ${c.twice}` : ''}`;
    return c.diff ? `${t}, не сходится на ${Math.abs(c.diff)}` : `${t}, сходится`;
  };
  /* найдено больше, чем исчезло: причин может быть несколько сразу. Людей называем */
  const over = (c) => [c.stray ? `В «Out of time» есть время, которое не подошло ни к одному приёму: ${c.stray}. Из-за него приём посчитан пропавшим` : '', c.like ? `У пропавших есть приёмы, которые в выгрузке в те же секунды записаны на другое имя: ${c.like}. Возможно, это один человек` : '', c.hand ? `В нашем отчёте со всеми листами приёмов на ${c.hand} больше, чем в его «Total». Похоже, их дописали вручную, в выгрузке их и не было${c.who.length ? `. Проверьте: ${few(c.who.map((p) => `${p.nm} (лист «${p.src}»)`))}` : ''}` : '', c.fresh?.length ? `В выгрузке есть приёмы, которых нет в нашем отчёте: ${c.fresh.length}. Это ${few(c.fresh.map((p) => `${p.nm} (${NAMES[p.m]} ${p.t})`))}` : ''].filter(Boolean).join('. ') || 'Исчезло меньше, чем найдено. Возможно, в выгрузке появились новые приёмы или человека добавили в наш отчёт вручную';
  const ctlWhy = (c) => (c.diff > 0 ? 'Эти приёмы исчезли из выгрузки, но в нашем файле их нет ни на одном листе. Возможно, их удалили из отчёта и никуда не записали' : c.diff < 0 ? over(c) : '');
  const MON = ['января', 'февраля', 'марта', 'апреля', 'мая', 'июня', 'июля', 'августа', 'сентября', 'октября', 'ноября', 'декабря'],
    MONN = ['январь', 'февраль', 'март', 'апрель', 'май', 'июнь', 'июль', 'август', 'сентябрь', 'октябрь', 'ноябрь', 'декабрь'];
  const C = { dark: 'FF0B5D47', soft: 'FFE2EFEA', line: 'FFC9D5D0', ink: 'FF16211C', mu: 'FF66756E', bad: 'FFB0271C', bads: 'FFFDEBE8', tot: 'FFFFF1B8', white: 'FFFFFFFF' };
  const fill = (c) => ({ type: 'pattern', pattern: 'solid', fgColor: { argb: c } }),
    side = { style: 'thin', color: { argb: C.line } },
    box = { top: side, left: side, bottom: side, right: side },
    day = (d) => new Date(Date.UTC(+d.slice(0, 4), +d.slice(5, 7) - 1, +d.slice(8))),
    long = (d) => `${+d.slice(8)} ${MON[+d.slice(5, 7) - 1]} ${d.slice(0, 4)}`,
    tab = (d) => d.slice(8) + '.' + d.slice(5, 7),
    /* 01.12–05.12, 08.12 */
    runs = (L) => {
      const o = [];
      L.forEach((d, i) => (i && Date.parse(d) - Date.parse(L[i - 1]) === 864e5 ? (o[o.length - 1][1] = d) : o.push([d, d])));
      return o.map(([a, b]) => (a === b ? tab(a) : `${tab(a)}–${tab(b)}`)).join(', ');
    };
  const put = (c, v, o = {}) => {
    c.value = v;
    c.font = { name: 'Calibri', size: o.size || 12, bold: !!o.bold, color: { argb: o.color || C.ink }, underline: !!o.link };
    c.alignment = { vertical: 'middle', horizontal: o.al || 'left', wrapText: !!o.wrap, indent: !o.al || o.al === 'left' ? 1 : 0 };
    if (o.bg) c.fill = fill(o.bg);
    if (o.box !== false) c.border = box;
    if (o.fmt) c.numFmt = o.fmt;
  };
  const sheet = (wb, name, widths, o = {}) => {
    const ws = wb.addWorksheet(name, { properties: { tabColor: { argb: o.tab || C.dark } }, views: [{ state: 'frozen', ySplit: o.freeze || 2, showGridLines: false }], pageSetup: { orientation: 'landscape', paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0, printTitlesRow: o.freeze ? `1:${o.freeze}` : '1:2' } });
    widths.forEach((w, i) => (ws.getColumn(i + 1).width = w));
    return ws;
  };
  const title = (ws, r, n, t, color) => {
    ws.mergeCells(r, 1, r, n);
    put(ws.getCell(r, 1), t, { bold: true, size: 15, color: color || C.dark, box: false });
    ws.getRow(r).height = 30;
  };
  const head = (ws, r, L) => {
    L.forEach((t, i) => put(ws.getCell(r, i + 1), t, { bold: true, bg: C.dark, color: C.white, al: 'center', wrap: true }));
    ws.getRow(r).height = 32;
  };

  /* таблица людей за день; столбцы B–M стоят так же, как в ручной сверке */
  const HD = ['№', 'ФИО', 'Компания', 'Департамент', 'Кост-код', 'Дата', 'Приёмов'];
  const cap = (m) => NAMES[m][0].toUpperCase() + NAMES[m].slice(1);
  /* M — какие приёмы показываем: завтрак, обед, ужин и, если есть, ночной обед */
  const table = (ws, r, L, x, M, like, sums = true) => {
    const W = 7 + M.length * 2;
    head(ws, r, [...HD, ...M.flatMap((m) => [cap(m), '']), ...(like ? ['Примечание'] : [])]);
    M.forEach((m, j) => ws.mergeCells(r, 8 + j * 2, r, 9 + j * 2));
    L.forEach((p, i) => {
      const q = ++r,
        n = MEALS.filter(([m]) => p[m]).length,
        bg = i % 2 ? 'FFF6F9F8' : undefined,
        c = (j, v, o) => put(ws.getCell(q, j), v, { bg, ...o });
      c(1, i + 1, { al: 'center', color: C.mu });
      c(2, p.nm, { bold: true });
      c(3, p.o);
      c(4, p.dep);
      c(5, p.c, { al: 'center' });
      c(6, day(x.d), { al: 'center', fmt: 'dd.mm.yyyy' });
      c(7, n, { al: 'center', bold: true });
      M.forEach((m, j) => {
        c(8 + j * 2, p[m] || null, { al: 'center' });
        c(9 + j * 2, p[m] ? 1 : x.off?.includes(m) ? null : 0, { al: 'center', color: p[m] ? C.ink : C.mu });
      });
      if (like) c(W + 1, [p.as && `В выгрузке имя «${p.as}»`, p.src && `С листа «${p.src}»`, p.add && added(p).replace(/^./, (c) => c.toUpperCase()), p.like && `В выгрузке в то же время есть «${p.like}»`, p.stray?.length && !x.lost.includes(p) && `В выгрузке в Out of time: ${p.stray.join(', ')}`].filter(Boolean).join('. ') || null, { color: p.like ? C.bad : C.mu });
      ws.getRow(q).height = 19;
    });
    if (!sums) return r;
    r++;
    const a = r - L.length,
      sum = (col, v) => ({ formula: `SUM(${col}${a}:${col}${r - 1})`, result: v });
    for (let j = 1; j <= W; j++) put(ws.getCell(r, j), null, { bold: true, bg: C.tot, al: j === 2 ? 'left' : 'center' });
    ws.getCell(r, 2).value = 'Total';
    ws.getCell(r, 7).value = sum('G', L.reduce((s, p) => s + MEALS.filter(([m]) => p[m]).length, 0));
    M.forEach((m, j) => (ws.getCell(r, 9 + j * 2).value = sum('IKMO'[j], L.filter((p) => p[m]).length)));
    ws.getRow(r).height = 21;
    return r;
  };

  async function build(R, src) {
    const wb = new ExcelJS.Workbook(),
      D = R.days,
      cmp = D.filter((x) => !x.skip),
      first = cmp[0].d,
      last = cmp[cmp.length - 1].d;
    /* Сводная: один лист, блоки друг под другом */
    const M = MEALS.map(([m]) => m).filter((m) => m !== 'nl' || R.night),
      nl = M.length - 3, // 1, если есть столбец «Ночной обед»: тогда широкий последний столбец сдвигается на один
      W = 7 + M.length * 2,
      N = 10 + nl,
      ws = sheet(wb, 'Сводная', [6, 34, 42, 20, 13, 13, 13, 13, 13, ...(nl ? [13] : []), 58], { freeze: 1 }),
      rec = cmp.reduce((a, x) => a + x.lost.length, 0),
      eat = (m) => cmp.reduce((a, x) => a + x.sum[m], 0);
    /* слова слева, числа по центру; последний столбец широкий, с ночным обедом он одиннадцатый */
    const tail = (v, j) => (nl ? j === 10 || (j === 9 && typeof v === 'string') : j === 9),
      line = (r, L, o = {}) => L.forEach((v, j) => put(ws.getCell(r, j + 1), v, { al: j === 1 || j === 2 || tail(v, j) ? 'left' : 'center', wrap: tail(v, j), ...o, ...(o.at?.[j] || {}) }));
    /* в таблицах без приёмов последний столбец занимает и место ночного обеда */
    const wide = (r) => nl && ws.mergeCells(r, 10, r, 11);
    const total = (r, label, from, cols, n = N) => {
      line(r, Array(n).fill(null), { bold: true, bg: C.tot });
      ws.getCell(r, 2).value = label;
      for (const k in cols) ws.getCell(k + r).value = from > r - 1 ? cols[k] : { formula: `SUM(${k}${from}:${k}${r - 1})`, result: cols[k] };
    };
    const part = (r, t) => {
      ws.mergeCells(r, 1, r, N);
      put(ws.getCell(r, 1), t, { bold: true, size: 14, color: C.dark, box: false });
      ws.getRow(r).height = 26;
    };
    title(ws, 1, N, 'Сводная: кто есть в нашем отчёте, но пропал из выгрузки корпоративного сайта');
    ws.mergeCells(2, 1, 2, N);
    put(ws.getCell(2, 1), `${first === last ? long(first) : `С ${long(first)} по ${long(last)}`}. Поиск по имени, отдельно за каждый день. Выгрузка: ${src.site.join(', ')}. Наших файлов: ${src.own.length}.`, { box: false, color: C.mu, wrap: true });
    ws.getRow(2).height = 34;
    /* общая сумма */
    [
      ['Не хватает людей', R.people.length],
      ['Пропаж за все дни (человек × день)', rec],
      ['Приёмов пищи', eat('n')],
      ['Завтраков', eat('b')],
      ['Обедов', eat('l')],
      ['Ужинов', eat('d')],
      ...(nl ? [['Ночных обедов', eat('nl')]] : []),
    ].forEach(([t, v], j) => {
      ws.mergeCells(4 + j, 1, 4 + j, 2);
      const big = !j;
      put(ws.getCell(4 + j, 1), t, { bold: big, size: big ? 14 : 12, bg: big ? C.bads : C.soft });
      put(ws.getCell(4 + j, 2), undefined, { bold: big, bg: big ? C.bads : C.soft, size: big ? 14 : 12 });
      ws.getCell(4 + j, 1).value = t;
      put(ws.getCell(4 + j, 3), v, { bold: true, size: big ? 16 : 13, bg: big ? C.bads : C.soft, color: big ? C.bad : C.ink });
      ws.getRow(4 + j).height = big ? 26 : 20;
    });
    /* компании */
    let r = 11 + nl;
    part(r++, `Из каких компаний: ${R.firms.length}`);
    head(ws, r, ['№', 'Компания', '', 'Людей', 'Пропаж за все дни', ...M.map(cap), 'Приёмов']);
    ws.mergeCells(r, 2, r, 3);
    let from = r + 1;
    R.firms.forEach((e, i) => {
      line(++r, [i + 1, e.o, null, e.who, e.rec, ...M.map((m) => e[m]), e.n], { at: { 1: { bold: true }, 3: { bold: true, color: C.bad } } });
      ws.mergeCells(r, 2, r, 3);
    });
    total(++r, 'Всего', from, { D: R.people.length, E: rec, ...Object.fromEntries([...M, 'n'].map((m, j) => ['FGHIJ'[j], eat(m)])) }, 9 + nl);
    /* один человек мог пропасть под двумя компаниями: людей считаем по именам, а не суммой столбца */
    ws.getCell('D' + r).value = R.people.length;
    /* люди */
    r += 2;
    const often = R.people.filter((p) => p.often).length;
    part(r++, `Кто и сколько раз пропадал. Красным: ${OFTEN} дней и больше, таких ${often}`);
    head(ws, r, ['№', 'ФИО', 'Компания', 'Кост-код', 'Пропал дней', 'Из них подряд', 'Питался дней', 'Приёмов', 'Как часто', 'В какие дни']);
    wide(r);
    from = r + 1;
    R.people.forEach((p, i) => {
      const red = p.often ? { bg: C.bads } : {};
      line(++r, [i + 1, p.nm, p.o, p.c, p.days.length, p.run, p.of, p.n, p.days.length === p.of ? 'каждый раз' : `${Math.round((p.days.length / p.of) * 100)} %`, runs(p.days)], { ...red, at: { 1: { bold: true }, 4: { bold: true, color: p.often ? C.bad : C.ink } } });
      wide(r);
      const w = String(ws.getCell(r, 10).value).length;
      ws.getRow(r).height = Math.max(19, Math.ceil(w / 56) * 16 + 3);
    });
    if (R.people.length) total(++r, 'Всего', from, { E: rec, H: eat('n') });
    /* имя записано по-разному: в сумму пропавших не входят */
    if (R.twins.length) {
      r += 2;
      part(r++, `Имя записано по-разному: ${R.twins.length}. Время совпало до секунды, это не пропавшие, в сумму не входят`);
      head(ws, r, ['№', 'У нас', 'В выгрузке', 'Кост-код', 'Дней', 'Компания', '', '', '', 'В какие дни']);
      ws.mergeCells(r, 6, r, 9);
      wide(r);
      R.twins.forEach((p, i) => {
        line(++r, [i + 1, p.nm, p.as, p.c, p.days.length, p.o, null, null, null, runs(p.days)], { at: { 1: { bold: true }, 2: { bold: true, al: 'left' }, 5: { al: 'left' } } });
        ws.mergeCells(r, 6, r, 9);
        wide(r);
      });
    }
    /* дни */
    r += 2;
    part(r++, 'По дням. Нажмите на дату, чтобы открыть лист дня');
    head(ws, r, ['№', 'Дата', 'Примечание', 'В нашем отчёте', 'В выгрузке', 'Пропало', ...M.map(cap), 'Лишние в выгрузке (есть там, нет у нас)']);
    from = r + 1;
    [...D, ...R.noFile.map((d) => ({ d, noFile: true }))]
      .sort((a, b) => a.d.localeCompare(b.d))
      .forEach((x, i) => {
        r++;
        if (x.skip || x.noFile) return line(r, [i + 1, dmy(x.d), x.skip ? 'Выгрузка не охватывает этот день' : 'Нет нашего отчёта за этот день', x.skip ? x.a : null, null, null, ...M.map(() => null), null], { color: C.mu });
        line(r, [i + 1, { text: dmy(x.d), hyperlink: `#'${tab(x.d)}'!A1` }, [x.whole ? 'В выгрузке нет всего дня' : x.part.length ? `Ещё у ${x.part.length} нет части приёмов` : '', x.twin.length ? `Имя записано по-разному: ${x.twin.length}` : '', offText(x)].filter(Boolean).join('. ') || null, x.a, x.b, x.lost.length, ...M.map((m) => x.sum[m]), x.extra.length], { at: { 1: { link: true, bold: true, color: C.dark }, 5: x.lost.length ? { bold: true, color: C.bad, bg: C.bads } : {} } });
      });
    total(++r, 'Всего', from, { F: rec, ...Object.fromEntries(M.map((m, j) => ['GHIJ'[j], eat(m)])), [nl ? 'K' : 'J']: cmp.reduce((a, x) => a + x.extra.length, 0) });
    /* контроль */
    r += 2;
    part(r++, 'Контроль: сколько приёмов исчезло из выгрузки и сколько найдено');
    head(ws, r, ['№', 'Дата', 'Результат', 'Было при скачивании', 'Сейчас в выгрузке', 'Исчезло', 'Найдено', 'Повторы', 'Разница', 'Пояснение']);
    wide(r);
    from = r + 1;
    cmp.forEach((x, i) => {
      const c = x.ctl;
      r++;
      wide(r);
      if (c.no) return line(r, [i + 1, dmy(x.d), 'Не проверить', null, null, null, null, null, null, ctlText(x).replace('не проверить: ', '')], { color: C.mu });
      line(r, [i + 1, dmy(x.d), c.diff ? 'Не сходится' : 'Сходится', c.was, c.now, c.gone, c.seen, c.twice, c.diff, ctlWhy(c) || null], { at: { 2: { bold: true, color: c.diff ? C.bad : C.dark }, 8: c.diff ? { bold: true, color: C.bad, bg: C.bads } : {} } });
      if (c.diff) ws.getRow(r).height = 50;
    });
    const ck = (k) => cmp.reduce((a, x) => a + (x.ctl[k] || 0), 0);
    total(++r, 'Всего', from, { D: ck('was'), E: ck('now'), F: ck('gone'), G: ck('seen'), H: ck('twice'), I: ck('diff') });
    /* по дням */
    for (const x of cmp) {
      const like = x.lost.some((p) => p.like || p.src || p.add),
        tail = x.part.some((p) => p.stray?.length || p.add),
        two = x.twin.length,
        wd = sheet(wb, tab(x.d), [6, 30, 40, 44, 22, 13, 11, ...M.flatMap((m) => [m === 'nl' ? 15 : 11, 4]), ...(like || tail || two ? [46] : [])], { tab: x.lost.length ? C.bad : C.dark });
      title(wd, 1, W, (x.lost.length ? `${long(x.d)}: в выгрузке нет ${x.lost.length % 10 === 1 && x.lost.length % 100 !== 11 ? x.lost.length + ' человека' : x.lost.length + ' человек'}` : `${long(x.d)}: все люди на месте`) + (offText(x) ? `. ${offText(x)}` : ''), x.lost.length ? C.bad : C.dark);
      let q = 2;
      if (x.lost.length) q = table(wd, 2, x.lost, x, M, like) + 2;
      if (two) {
        title(wd, q, W, `Имя записано по-разному: ${two}. Это не пропавшие, в сумму не входят`);
        q = table(wd, q + 1, x.twin, x, M, true, false) + 2;
      }
      if (x.part.length) {
        title(wd, q, W, `Человек в выгрузке есть, но пропал приём пищи: ${x.part.length}`);
        table(wd, q + 1, x.part, x, M, tail);
      }
    }
    const m = [...new Set(cmp.map((x) => x.d.slice(0, 7)))].map((k) => `${MONN[+k.slice(5) - 1]} ${k.slice(0, 4)}`).join(', ');
    return { wb, name: `Пропали из выгрузки, ${first === last ? dmy(first) : m}.xlsx` };
  }
  async function save(R, src) {
    const { wb, name } = await build(R, src),
      a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([await wb.xlsx.writeBuffer()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
    a.download = name;
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 5000);
  }
  return { build, save, runs, added, few, ctlText, ctlWhy };
})();

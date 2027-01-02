/* Чтение файлов и поиск пропавших. Без страницы: работает и в браузере, и в проверках (node).
   Наш файл — ежедневный Report с компьютера, эталон. Выгрузка — Report с корпоративного сайта, за день или за месяц.
   Поиск как ВПР: берём имя из нашего файла и ищем его в выгрузке за тот же день. Не нашли — человек пропал. */
((root, make) => {
  if (typeof module === 'object' && module.exports) module.exports = make(require('./lib/xlsx-0.20.3.full.min.js'));
  else root.Core = make(root.XLSX);
})(typeof self !== 'undefined' ? self : this, (XLSX) => {
  const has = (x) => x != null && String(x).trim() !== '';
  /* имя для поиска: регистр, лишние и неразрывные пробелы и запятые не важны */
  const key = (s) =>
    String(s ?? '')
      .toLowerCase()
      .replace(/ё/g, 'е')
      .replace(/[,\s]+/g, ' ')
      .trim();
  const p2 = (n) => String(n).padStart(2, '0');
  const ymd = (y, m, d) => (+m >= 1 && +m <= 12 && +d >= 1 && +d <= new Date(y, m, 0).getDate() ? `${y}-${p2(m)}-${p2(d)}` : null);
  const iso = (v) => {
    if (v instanceof Date) {
      const x = new Date(v.getTime() + 432e5); // полдень: часовой пояс не сдвинет день
      return ymd(x.getFullYear(), x.getMonth() + 1, x.getDate());
    }
    if (typeof v === 'number' && v > 30000 && v < 80000) {
      const x = new Date(Math.round((v - 25569) * 864e5));
      return ymd(x.getUTCFullYear(), x.getUTCMonth() + 1, x.getUTCDate());
    }
    const s = String(v ?? ''),
      a = s.match(/(\d{4})[-./](\d{1,2})[-./](\d{1,2})/);
    if (a) return ymd(a[1], a[2], a[3]);
    const m = s.match(/(\d{1,2})[-._/](\d{1,2})[-._/](\d{4})/);
    return m ? ymd(m[3], m[2], m[1]) : null;
  };
  const dmy = (d) => d.split('-').reverse().join('.');
  const MEALS = [
    ['b', /breakfast|завтрак/],
    ['l', /lunch|обед/],
    ['d', /din+er|supper|ужин/],
    ['nl', /night|ночн/],
  ];
  /* в Туране ночной обед стоит отдельным столбцом: «Night Dinner», «Night Lunch», «Ночной обед». Это не обед и не ужин */
  const NIGHT = MEALS[3][1];
  /* по воскресеньям ужин подписан стейком: Steak, Stake, Steyk, «Стейк», «Стэйк». Это тоже ужин */
  const STEAK = /st[ea]+[iy]?c?k|ст[еэ]й?к/;
  /* русские и латинские буквы, одинаковые на вид, внутри одного слова («Dinnеr», «Cтейк»): пробуем прочитать и так, и так */
  const RU = 'аеокртсхумнв',
    EN = 'aeokptcxymhb',
    alike = (c, from, to) => c.replace(/\p{L}+/gu, (w) => (/[a-z]/.test(w) && /[а-яё]/.test(w) ? w.replace(/./g, (x) => to[from.indexOf(x)] || x) : w)),
    hit = (re, c) => re.test(c) || re.test(alike(c, RU, EN)) || re.test(alike(c, EN, RU)),
    isMeal = (c) => hit(STEAK, c) || MEALS.some(([, re]) => hit(re, c));
  /* время приёма: «07:05:44», дата Excel или доля суток */
  const NAMES = { b: 'завтрак', l: 'обед', d: 'ужин', nl: 'ночной обед' };
  const OFTEN = 5; // пропал столько дней и больше — выделяем в сводной
  const time = (v) => {
    if (!has(v)) return '';
    if (v instanceof Date) return `${p2(v.getHours())}:${p2(v.getMinutes())}:${p2(v.getSeconds())}`;
    if (typeof v === 'number' && v > 0 && v < 1) {
      const t = Math.round(v * 86400);
      return `${p2(Math.floor(t / 3600))}:${p2(Math.floor(t / 60) % 60)}:${p2(t % 60)}`;
    }
    return /\d/.test(String(v)) && v !== 0 ? String(v).trim() : '';
  };

  /* строка итога под списком: «Total», «Итого: 18», «Общее количество» рядом с числом или просто числа без единого слова.
     Это сумма приёмов, а не человек. Строка с кост-кодом или настоящим временем итогом не считается */
  const TOTAL = /^\s*((sub|grand)[\s-]*)?(total|итог\p{L}*|всего|сумма|общ(ий|ее|ая|ие|его)(?=\s|[:=.]|\d|$))(\s*[:=\-–]?\s*(nb|meals?|number|people|при[её]м\p{L}*|пищи|питани\p{L}*|количеств\p{L}*|кол-?во|сумма|человек|людей|итог\p{L}*|за|день|все\p{L}*))*\s*[:=.\-–]*\s*[\d\s]*$/iu,
    isNum = (v) => (typeof v === 'number' && (v === 0 || v >= 1) && v < 1e4) || (typeof v === 'string' && /^\s*\d{1,4}\s*$/.test(v)) || (v instanceof Date && v.getFullYear() >= 1900 && v.getFullYear() < 1928), // число, показанное как время, Excel отдаёт датой начала 1900-х
    isClock = (v) => (v instanceof Date && v.getFullYear() === 1899) || (typeof v === 'number' && v > 0 && v < 1) || (typeof v === 'string' && /^\s*\d{1,2}:\d{2}/.test(v)),
    isCost = (v) => (typeof v === 'string' && /^\s*(\d+-\d+-\d+|\d{5,7}\s*$)/.test(v)) || (Number.isInteger(v) && v >= 1e5 && v < 1e7),
    isTotal = (r) => {
      const L = r.filter(has);
      if (L.some(isClock) || L.some(isCost)) return false;
      return L.some((v) => typeof v === 'string' && TOTAL.test(v)) || (L.some(isNum) && L.every((v) => isNum(v) || !!iso(v)));
    };

  /* столбец «Out of time»: человек пробился раньше или позже приёма, и турникет записал время отдельно.
     Раскладываем по времени. Границы включены, последняя — до конца минуты. Ночной обед переходит через полночь, поэтому у него два куска */
  const EARLY = { b: [['04:00:00', '11:00:59']], l: [['11:15:00', '15:30:59']], d: [['16:00:00', '23:00:59']], nl: [['23:10:00', '23:59:59'], ['00:00:00', '03:30:59']] };
  const WHEN = Object.fromEntries(MEALS.map(([k]) => [k, `с ${EARLY[k][0][0].slice(0, 5)} до ${EARLY[k].at(-1)[1].slice(0, 5)}`])), // «с 23:10 до 03:30», для текста на странице
    mealAt = (t) => MEALS.map(([k]) => k).find((k) => EARLY[k].some(([a, b]) => a <= t && t <= b));
  const times = (v) => {
    const s = typeof v === 'string' ? v : time(v); // в ячейке бывает несколько времён сразу
    return [...s.matchAll(/(\d{1,2}):(\d{2})(?::(\d{2}))?\s*([ap]m)?/gi)].map(([, h, m, c, ap]) => `${p2(ap ? (+h % 12) + (/p/i.test(ap) ? 12 : 0) : +h)}:${m}:${c || '00'}`);
  };
  /* eat — приёмы из своих столбцов, дополняем на месте. early — что взято из «Out of time», stray — время, которое не попало ни в один промежуток,
     dbl — сколько раз приём записан ещё раз, хотя в своём столбце он уже есть */
  const spread = (r, X, eat) => {
    const early = {},
      dbl = {},
      stray = [];
    for (const t of X.ot.flatMap((j) => times(r[j]))) {
      const m = mealAt(t);
      if (!m) stray.push(t);
      else if (!eat[m]) early[m] = eat[m] = t;
      else dbl[m] = (dbl[m] || 0) + 1;
    }
    return { early, stray, dbl };
  };

  /* ужин и ночной обед различаем по времени, а не только по столбцу: 00:40 в «Dinner» — ночной обед, 18:40 в «Night Dinner» — ужин.
     Переносим, только если того приёма у человека ещё нет. Возвращает, что получилось: 'nl', 'd' или '' */
  const byTime = (eat) => {
    for (const [a, b] of [['d', 'nl'], ['nl', 'd']]) {
      const T = eat[a] && !eat[b] ? times(eat[a]) : [];
      if (T.length !== 1 || mealAt(T[0]) !== b) continue;
      [eat[a], eat[b]] = ['', eat[a]];
      return b;
    }
    return '';
  };
  const anyMeal = (eat) => MEALS.some(([k]) => eat[k]);
  /* другие листы ведут руками, и время там бывает не в своём столбце: 18:30 под «Lunch» — это ужин. Переносим по времени, если такого приёма
     у человека ещё нет. Возвращает, что перенесли: [[откуда, куда]] */
  const shift = (eat) =>
    MEALS.flatMap(([a]) => {
      const T = eat[a] ? times(eat[a]) : [],
        b = T.length === 1 && mealAt(T[0]);
      if (!b || b === a || eat[b]) return [];
      [eat[a], eat[b]] = ['', eat[a]];
      return [[a, b]];
    });

  /* где в листе таблица: строка с Full Name и Cost Code */
  const isHead = (r) => r.some((c) => typeof c === 'string' && /cost ?code|кост.?код/i.test(c)) && r.some((c) => typeof c === 'string' && isMeal(c.toLowerCase()));
  const head = (A, h = A.findIndex(isHead)) => {
    if (h < 0) return null;
    const H = A[h].map((c) => String(c ?? '').toLowerCase()),
      ix = (re) => H.findIndex((c) => hit(re, c)),
      meals = Object.fromEntries(MEALS.map(([k, re]) => [k, H.findIndex((c) => hit(re, c) && !hit(STEAK, c) && (k === 'nl' || !hit(NIGHT, c)))])),
      /* один и тот же столбец бывает в файле дважды («3.Dinner» и ещё раз «3.Dinner»): второй дополняет первый */
      word = (c) => alike(c, RU, EN).replace(/[^a-zа-яё]/g, ''),
      num = (c) => (c.match(/\d+/) || [''])[0],
      twin = Object.fromEntries(MEALS.map(([k]) => [k, meals[k] < 0 ? [] : H.flatMap((c, j) => (j !== meals[k] && word(c) === word(H[meals[k]]) && (num(c) === num(H[meals[k]]) || !num(c) || !num(H[meals[k]])) ? [j] : []))])),
      st = H.flatMap((c, j) => (hit(STEAK, c) ? [j] : []));
    /* st — все столбцы стейка. Нет «Dinner» — ужин берём из первого из них, остальные дополняют */
    if (meals.d < 0 && st.length) meals.d = st[0];
    return { h, H, ot: H.flatMap((c, j) => (/out\W*of\W*time|вне\W*врем/.test(c) ? [j] : [])), nm: ix(/full name|person ?name|фио/), o: ix(/organization|компания/), dep: ix(/department|департамент/), c: ix(/cost ?code|кост.?код/), dt: ix(/^\s*(date|дата)/), n: ix(/nb meals/), ...meals, st, twin };
  };

  /* приём в строке. После времени бывает столбец 1/0: единица без времени — тоже приём. Под объединённой шапкой время может стоять на столбец правее */
  const eaten = (r, X, k) => {
    const one = (j) => time(r[j]) || (X.H[j + 1] ? '' : r[j + 1] === 1 ? 'да' : isClock(r[j + 1]) ? time(r[j + 1]) : '');
    if (X[k] < 0) return '';
    return one(X[k]) || [...X.twin[k], ...(k === 'd' ? X.st.filter((j) => j !== X.d) : [])].map(one).find(Boolean) || '';
  };
  /* столбцы со временем, которые сайт не знает: [{col, n}]. Молча их не пропускаем */
  const strange = (A, X) => {
    const used = new Set([X.nm, X.o, X.dep, X.c, X.dt, X.n, ...[...MEALS.flatMap(([k]) => [X[k], ...X.twin[k]]), ...X.st, ...X.ot].filter((j) => j >= 0).flatMap((j) => (X.H[j + 1] ? [j] : [j, j + 1]))]),
      n = {};
    A.slice(X.h + 1).forEach((r) => has(r[X.nm]) && r.forEach((v, j) => !used.has(j) && isClock(v) && (n[j] = (n[j] || 0) + 1)));
    return Object.entries(n).filter(([, c]) => c > 2).map(([j, c]) => ({ col: String(A[X.h][j] ?? '').trim() ? `«${String(A[X.h][j]).trim()}»` : `${XLSX.utils.encode_col(+j)} без заголовка`, n: c }));
  };

  /* остальные листы нашего файла («Take Away», «Ошибка выгрузки», «Лист1»): их ведут руками, шапка есть не всегда, впереди бывает номер.
     Порядок один: имя, компания, департамент, кост-код, дата, число приёмов, время (и 1/0 рядом). Опора — ячейка с датой.
     Порядок приёмов — завтрак, обед, ужин, а если на первом листе есть ночной обед, то такой же, как там */
  const isName = (v) => typeof v === 'string' && v.trim().length < 60 && /\p{L}\s+\p{L}/u.test(v) && !/\d/.test(v),
    /* в строке одно имя без данных: каждое слово с большой буквы, чтобы не принять за человека заголовок */
    onlyName = (v) => isName(v) && v.trim().split(/\s+/).every((w) => /^\p{Lu}/u.test(w)) && !/take|away|total|итог|лист|ошибк|выгруз|report|meals|record|full name/i.test(v),
    clock = (v) => {
      const t = time(v);
      return /^\d{1,2}:\d{2}/.test(t) ? t : '';
    },
    isDay = (v) => (v instanceof Date && v.getFullYear() > 2000) || (typeof v === 'number' && Number.isInteger(v) && v > 40000 && v < 60000) || (typeof v === 'string' && /^\s*(\d{1,2}[./-]\d{1,2}[./-]\d{4}|\d{4}[./-]\d{1,2}[./-]\d{1,2})\s*$/.test(v) && !!iso(v)); // кост-код вида 03-1-02-00001-25 — не дата
  /* firms — компании с первого листа: если имя в строке забыли, компания не должна сойти за человека */
  const sideRows = (A, src, r0, firms, M) => {
    const X = head(A),
      seq = M.nl < 0 ? ['b', 'l', 'd'] : MEALS.map(([m]) => m).filter((m) => M[m] >= 0).sort((a, b) => M[a] - M[b]),
      out = [],
      bad = [],
      firm = (v) => firms.has(key(v)) || /^\s*(too|тоо|ao|ао|ип|llp)[\s"«]/i.test(v),
      man = (v) => isName(v) && !firm(v),
      bit = (v) => v === 0 || v === 1 || v === '0' || v === '1',
      /* only — единственный приём этого листа («take away» бывает только с завтраком) */
      only = X && X.nm >= 0 && !X.ot.length && !X.st.length && ((L) => (L.length === 1 ? L[0] : ''))(MEALS.map(([m]) => m).filter((m) => X[m] >= 0)),
      /* что сайт понял сам, называем одной строкой на день, а не на каждого человека */
      said = new Map(),
      say = (why, i, r, dt, nm) => {
        const d = dt >= 0 && isDay(r[dt]) ? dmy(iso(r[dt])) : '',
          e = said.get(d + why) || said.set(d + why, { row: i + r0, d, why, L: [] }).get(d + why);
        e.L.push(nm);
      };
    for (let i = X && X.nm >= 0 ? X.h + 1 : 0; i < A.length; i++) {
      const r = A[i];
      if (isTotal(r)) continue;
      let q;
      if (X && X.nm >= 0) q = { nm: X.nm, o: X.o, dep: X.dep, c: X.c, dt: X.dt, ...Object.fromEntries(MEALS.map(([m]) => [m, X[m]])), two: MEALS.some(([m]) => X[m] >= 0 && bit(r[X[m] + 1])) };
      else {
        const a = r.findIndex(isName); // первое слово в строке, имя это или нет, решаем ниже
        let j = r.findIndex((v, n) => n > a && isDay(v));
        if (j < 0) j = a + 4;
        const at = (n) => (j - n > a ? j - n : -1),
          full = (v) => v != null && String(v).trim() !== '',
          /* T — ячейки со временем после даты. Приём занимает один столбец или два: рядом бывает 1/0 или турникет («Turan Canteen Tripod 1»).
             Берём ту раскладку, при которой время подходит своему приёму. Если время не решает, смотрим, есть ли что-то рядом с ним */
          T = r.flatMap((v, n) => (n >= j + 2 && n < j + 2 + seq.length * 2 && !bit(v) && clock(v) ? [n] : [])),
          fits = (k) => T.filter((n) => mealAt(clock(r[n])) === seq[(n - j - 2) / k]).length,
          two = bit(r[j + 3]) || bit(r[j + 5]) || (!T.some((n) => (n - j) % 2) && (fits(2) > fits(1) || (fits(2) === fits(1) && T.some((n) => n > j + 2 && full(r[n + 1]))))),
          k = two ? 2 : 1;
        q = { nm: a, c: at(1), dep: at(2), o: at(3), dt: j, ...Object.fromEntries(MEALS.map(([m]) => [m, seq.includes(m) ? j + 2 + seq.indexOf(m) * k : -1])), two };
        /* время есть, а к какому приёму оно относится, непонятно: говорим об этом, молча не пропускаем */
        T.filter((n) => !seq.some((m) => q[m] === n)).forEach((n) => bad.push({ row: i + r0, why: `лист «${src}»: время ${clock(r[n])} не отнесено ни к одному приёму` }));
      }
      const s = (n) => (n < 0 ? '' : String(r[n] ?? '').trim()),
        nm = s(q.nm),
        eat = {},
        more = []; // приём записан в строке ещё раз: это повтор
      if (/^((sub|grand)\s*)?total$/i.test(nm) || /^((sub|grand)\s*)?total$/i.test(s(q.o))) continue;
      MEALS.forEach(([m]) => (eat[m] = q[m] < 0 ? '' : clock(r[q[m]]) || (q.two && (r[q[m] + 1] === 1 || r[q[m] + 1] === '1') ? 'да' : '')));
      if (X && X.nm >= 0) {
        eat.d = eat.d || X.st.map((j) => clock(r[j])).find(Boolean) || '';
        spread(r, X, eat);
        /* время правее таблицы, в столбце без заголовка: приём определяем по времени */
        r.forEach((v, n) => {
          const t = n > Math.max(X.nm, X.c, X.dt) && !X.H[n] && !MEALS.some(([m]) => X[m] === n) ? clock(v) : '',
            m = t && mealAt(t);
          if (!t || !man(nm)) return;
          if (!m) return bad.push({ row: i + r0, nm, why: `лист «${src}»: время ${t} не отнесено ни к одному приёму` });
          say('время стоит в столбце без заголовка, приём определён по времени', i, r, X.dt, nm);
          if (!eat[m]) eat[m] = t;
          else more.push({ m, t });
        });
        if (only && !anyMeal(eat) && man(nm) && isDay(r[q.dt])) {
          eat[only] = 'да';
          say(`время не записано. Посчитано как ${NAMES[only]}: других приёмов на этом листе нет`, i, r, X.dt, nm);
        }
      }
      shift(eat).forEach(([a, b]) => man(nm) && say(`время стоит в столбце «${NAMES[a]}», а по времени это ${NAMES[b]}. Посчитано по времени`, i, r, q.dt, nm));
      const any = anyMeal(eat),
        dated = q.dt >= 0 && isDay(r[q.dt]);
      if (!man(nm)) {
        if (any) bad.push({ row: i + r0, why: `лист «${src}»: есть приёмы пищи, но нет имени` });
        continue;
      }
      if (!any && !dated && !/\d/.test(s(q.c)) && !onlyName(nm)) continue; // заголовок или пояснение
      const full = any || dated || /\d/.test(s(q.c));
      const p = { nm, k: key(nm), o: full ? s(q.o) : '', dep: full ? s(q.dep) : '', c: full ? s(q.c) : '', day: dated ? iso(r[q.dt]) : null, raw: '', row: i + r0, n: 0, ...eat, src, bare: !any, full };
      out.push(p);
      more.forEach(({ m, t }) => out.push({ ...p, ...Object.fromEntries(MEALS.map(([x]) => [x, x === m ? t : ''])) }));
    }
    for (const e of said.values()) bad.push({ row: e.row, why: `лист «${src}»${e.d ? `, ${e.d}` : ''}: ${e.why}. ${e.L.length > 1 ? `Записей: ${e.L.length}, ` : ''}${[...new Set(e.L)].slice(0, 3).join(', ')}${new Set(e.L).size > 3 ? ' и другие' : ''}` });
    return { out, bad };
  };

  /* файл → {kind:'report'|'record', site, rows, days, from, to, side, bad}. site — похоже на выгрузку с корпоративного сайта */
  const read = (buf, name) => {
    /* «Сводка» городка: отчёты лежат на листе «MEALS SHEET REPORT», рядом ручной «Records», «Calculator» и другие. Берём только отчёты,
       «take away» и «ошибку выгрузки», остальные листы даже не читаем и говорим об этом (skipped) */
    const isBook = (n) => hit(/meals\s*sheet\s*report/, n.toLowerCase()),
      isRep = (n) => isBook(n) || /meals report/i.test(n),
      names = XLSX.read(buf, { type: 'array', bookSheets: true }).SheetNames,
      need = names.some(isBook) ? names.filter((n) => isBook(n) || hit(/take\W*away|ошибк|выгруз/, n.toLowerCase())) : null,
      skipped = need ? names.filter((n) => !need.includes(n)) : [];
    const wb = XLSX.read(buf, { type: 'array', cellDates: true, ...(need ? { sheets: need } : {}) }),
      full = (n) => !!wb.Sheets[n]?.['!ref'],
      sheet = (n) => XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null }),
      order = [...wb.SheetNames].sort((a, b) => isRep(b) - isRep(a));
    let A, X, main;
    /* есть лист «Meals report…», но таблицы на нём не видно: другой лист («Ошибка выгрузки») вместо него не берём, счёт был бы неверным */
    const named = order.filter((n) => isRep(n) && full(n));
    for (const n of named.length ? named : order) {
      if (!full(n)) continue;
      const a = sheet(n),
        x = head(a);
      if (x) {
        [A, X, main] = [a, x, n];
        break;
      }
    }
    if (!X && named.length) throw new Error(`на листе «${named[0]}» нет таблицы с приёмами пищи: нужен Cost Code и хотя бы один столбец Breakfast, Lunch или Dinner`);
    if (!X) throw new Error('нет таблицы со столбцами Cost Code и Breakfast, Lunch или Dinner');
    if (!isBook(main) && X.H.some((c) => /take ?away|packed|person ?name/.test(c)) && !X.H.some((c) => /full name/.test(c))) return { kind: 'record', name, rows: [], days: [] };
    if (X.nm < 0) throw new Error('нет столбца Full Name');
    const r0 = XLSX.utils.decode_range(wb.Sheets[main]['!ref']).s.r + 1,
      rows = [],
      bad = [],
      grand = [];
    /* период над таблицей: From 12/1/2026 to 12/31/2026 — месяц, день, год */
    let from = null,
      to = null;
    const period = (r) => {
      for (const c of r) {
        const m = String(c ?? '').match(/from\s+(\d{1,2})\/(\d{1,2})\/(\d{4})\s+to\s+(\d{1,2})\/(\d{1,2})\/(\d{4})/i);
        if (m) return [ymd(m[3], m[1], m[2]) || ymd(m[3], m[2], m[1]), ymd(m[6], m[4], m[5]) || ymd(m[6], m[5], m[4])];
      }
      return null;
    };
    /* в месячной выгрузке шапка и строка From … to … могут повторяться на каждый день: период берём общий, столбцы — из последней шапки */
    let now = null, // период текущего куска
      Y = X;
    const span = (r) => {
      const q = period(r);
      if (!q || !q[0] || !q[1]) return false;
      now = q;
      if (!from || q[0] < from) from = q[0];
      if (!to || q[1] > to) to = q[1];
      return true;
    };
    A.slice(0, X.h).forEach(span);
    let prev = null;
    for (let i = X.h + 1; i < A.length; i++) {
      if (isHead(A[i])) {
        const y = head(A, i);
        if (y.nm >= 0) Y = y;
        prev = null;
        continue;
      }
      if (span(A[i])) continue;
      const r = A[i],
        t = [r[Y.nm], r[Y.o]].map((x) => String(x ?? '').trim());
      if (t.some((x) => /^((sub|grand)\s*)?total$/i.test(x))) {
        if (t.some((x) => /^grand\s*total$/i.test(x)) && Y.n >= 0) grand.push({ d: iso(r[Y.dt]), n: +r[Y.n] });
        prev = null;
        continue;
      }
      if (isTotal(r)) continue;
      const eat = {};
      MEALS.forEach(([k]) => (eat[k] = eaten(r, Y, k)));
      /* cnt — сколько приёмов в строке, вместе с «Out of time», как в строке Total самой выгрузки */
      const cnt = MEALS.filter(([k]) => eat[k]).length + Y.ot.flatMap((j) => times(r[j])).length,
        moved = byTime(eat),
        out = spread(r, Y, eat),
        any = anyMeal(eat) || out.stray.length,
        raw = Y.dt < 0 ? null : r[Y.dt];
      let nm = t[0],
        o = t[1];
      /* в месячной выгрузке имя может стоять один раз на несколько дней подряд */
      if (!nm && !o && any && has(raw) && prev) [nm, o] = [prev.nm, prev.o];
      if (!nm) {
        if (any) bad.push({ row: i + r0, why: 'есть приёмы пищи, но нет имени' });
        continue;
      }
      const p = { nm, k: key(nm), o, dep: String(r[Y.dep] ?? '').trim(), c: String(r[Y.c] ?? '').trim(), day: iso(raw) || (!has(raw) && now && now[0] === now[1] ? now[0] : null), raw: raw instanceof Date ? '' : String(raw ?? '').trim(), row: i + r0, n: +r[Y.n] || 0, cnt, moved, ...eat, ...out };
      if (p.nm === prev?.nm) ((p.dep = p.dep || prev.dep), (p.c = p.c || prev.c));
      rows.push(p);
      prev = p;
    }
    const cnt = {};
    rows.forEach((p) => p.day && (cnt[p.day] = (cnt[p.day] || 0) + 1));
    const side = new Map(),
      more = [];
    for (const n of wb.SheetNames)
      if (n !== main && full(n)) {
        const a = sheet(n),
          x = sideRows(a, n, XLSX.utils.decode_range(wb.Sheets[n]['!ref']).s.r + 1, new Set(rows.map((p) => key(p.o))), X);
        more.push(...x.out);
        bad.push(...x.bad);
        for (const r of a) for (const c of r) if (typeof c === 'string' && /\S\s+\S/.test(c) && c.length < 60) side.set(key(c), side.get(key(c)) || n);
      }
    /* «Total: 813» над таблицей. Его иногда правят вручную, поэтому в расчёт не берём, только сообщаем, если он не совпал с файлом.
       grand — «Grand Total» внизу первого листа, sum — сколько приёмов прочитал сайт: должны совпасть */
    const was = A.slice(0, X.h).flat().map((c) => (typeof c === 'string' ? c.match(/total\s*:?\s*(\d[\d\s]*)$/i) : null)).find(Boolean);
    return { kind: 'report', name, skipped, grand: grand.length === 1 && grand[0].n >= 0 ? grand[0].n : null, grands: grand, sum: rows.reduce((n, p) => n + p.cnt, 0), was: was ? +was[1].replace(/\s/g, '') : null, has: MEALS.map(([k]) => k).filter((k) => X[k] >= 0), steak: X.st.map((j) => String(A[X.h][j]).trim()), odd: strange(A, X), site: X.H.some((c) => /personnel number/.test(c)) || !!from, rows, days: Object.keys(cnt).sort(), cnt, from, to, side, more, bad, gone: MEALS.map(([k]) => k).filter((k) => X[k] < 0) };
  };

  /* люди с остальных листов, которых нет на первом. Повторы между листами складываются в одну запись: пустой приём берётся со следующего листа */
  const extraRows = (main, more, day) => {
    const on = new Set(main.map((p) => p.k)),
      m = new Map();
    for (const p of more) {
      if (on.has(p.k)) continue;
      const e = m.get(p.k);
      if (!e) m.set(p.k, { ...p, day });
      else {
        ['o', 'dep', 'c', ...MEALS.map(([m]) => m)].forEach((f) => (e[f] = e[f] || p[f]));
        e.bare = e.bare && p.bare;
      }
    }
    return [...m.values()];
  };
  const sideNotes = (L, more, day) =>
    L.flatMap((p) => [
      ...more.filter((q) => q.k === p.k && q.day && q.day !== day).map((q) => ({ row: q.row, nm: q.nm, why: `лист «${q.src}»: дата ${dmy(q.day)}, а файл за ${dmy(day)}` })),
    ]);

  /* наш файл → список дней, обычно из одного. Строка с другой или нечитаемой датой остаётся в дне файла, но о ней говорим */
  const ours = (f) =>
    split(f).map((o) => {
      /* приём, которого нет в нашем отчёте за день (столбец удалён или пуст у всех), из выгрузки тоже не берём: off. Смотрим только первый лист */
      const L = o.rows.filter((p) => !p.src);
      /* ночного обеда обычно нет, это не удалённый столбец: про него решаем при сравнении */
      const off = MEALS.map(([m]) => m).filter((m) => m !== 'nl' && !L.some((p) => p[m] && !p.early?.[m]));
      /* человек есть на первом листе, а приём записан на другом («take away»): дописываем приём ему. Если такой приём на первом листе уже есть, это повтор, не берём.
         add — что и с какого листа дописано */
      const main = group(L),
        plus = new Map();
      for (const q of o.more || []) {
        if (!main.has(q.k)) continue;
        const e = plus.get(q.k) || {},
          miss = MEALS.map(([m]) => m).filter((m) => q[m] && !e[m] && !off.includes(m) && !main.get(q.k).some((p) => p[m]));
        if (!miss.length) continue;
        if (q.day && q.day !== o.day) {
          if (!f.days.includes(q.day)) o.notes.push({ row: q.row, nm: q.nm, why: `лист «${q.src}»: дата ${dmy(q.day)}, а файл за ${dmy(o.day)}. Приём не учтён` });
          continue;
        }
        miss.forEach((m) => (e[m] = { t: q[m], src: q.src }));
        plus.set(q.k, e);
      }
      const rows = o.rows.map((p) => {
        const r = { ...p, ...Object.fromEntries(off.filter((m) => p.early?.[m]).map((m) => [m, ''])) },
          e = !p.src && plus.get(p.k);
        if (!e) return r;
        plus.delete(p.k); // имя на первом листе стоит дважды — дописываем один раз
        return { ...r, ...Object.fromEntries(Object.entries(e).map(([m, x]) => [m, x.t])), add: Object.fromEntries(Object.entries(e).map(([m, x]) => [m, x.src])) };
      });
      /* rep — повторы: записи с других листов, которые в расчёт не взяты, потому что такой приём у человека уже есть. Нужны только для контроля */
      const today = (o.more || []).filter((q) => !q.day || q.day === o.day),
        /* та же запись до секунды (или без времени) уже есть на первом листе: это один приём, а не два. Считаем один раз и говорим об этом */
        same = (q, m) => !!main.get(q.k)?.some((p) => p[m] && (p[m] === q[m] || q[m] === 'да')),
        copy = today.flatMap((q) => MEALS.map(([m]) => m).filter((m) => q[m] && !off.includes(m) && same(q, m)).map((m) => ({ q, m })));
      if (copy.length) o.notes.push({ row: copy[0].q.row, why: `лист «${copy[0].q.src}»${f.days.length > 1 ? `, ${dmy(o.day)}` : ''}: приём уже записан на первом листе, посчитан один раз: ${copy.slice(0, 3).map(({ q, m }) => `${q.nm} (${NAMES[m]}${q[m] === 'да' ? '' : ' ' + q[m]})`).join(', ')}${copy.length > 3 ? ` и ещё ${copy.length - 3}` : ''}` });
      /* строка на другом листе есть, а приёма в ней нет */
      const fed = new Set(today.filter((q) => !q.bare).map((q) => q.k));
      today.filter((q) => q.bare && !fed.has(q.k) && (q.full || !main.has(q.k))).forEach((q) => o.notes.push({ row: q.row, nm: q.nm, why: `лист «${q.src}»: нет ни одного времени приёма` }));
      const all = new Set(),
        used = new Set(rows.flatMap((p) => MEALS.map(([m]) => `${p.k}|${m}|${p[m]}`))),
        again = new Map();
      today.forEach((q) => MEALS.forEach(([m]) => q[m] && !off.includes(m) && !same(q, m) && all.add(`${q.k}|${m}|${q[m]}`)));
      all.forEach((x) => {
        const k = x.slice(0, x.lastIndexOf('|')); // человек и приём
        if (!used.has(x)) again.set(k, (again.get(k) || 0) + 1);
      });
      /* held — у кого приём этого дня записан на другом листе, даже если такой приём мы не сравниваем */
      const held = new Set(today.filter(anyMeal).map((q) => q.k));
      return { ...o, off, rows, rep: again, held };
    });
  const split = (f) => {
    const top = Object.entries(f.cnt).sort((a, b) => b[1] - a[1])[0],
      byName = iso(f.name),
      day = top ? top[0] : byName,
      dated = Object.values(f.cnt).reduce((a, b) => a + b, 0);
    if (!day) return [];
    /* в одном файле несколько дней: раскладываем по датам строк */
    if (top && top[1] / dated < 0.8) return f.days.map((d) => ({ ...f, was: null, grand: ((L) => (L.length === 1 && L[0].n >= 0 ? L[0].n : null))(f.grands.filter((g) => g.d === d)), sum: f.rows.reduce((n, p) => n + (p.day === d ? p.cnt : 0), 0), day: d, notes: [], rows: ((L) => [...L, ...extraRows(L, (f.more || []).filter((p) => p.day === d), d)])(f.rows.filter((p) => p.day === d)), bad: d === f.days[0] ? [...f.bad, ...f.rows.filter((p) => !p.day).map((p) => ({ row: p.row, nm: p.nm, why: 'нет даты, а в файле несколько дней: строка не участвует' }))] : [] }));
    const notes = f.rows.filter((p) => p.day !== day).map((p) => ({ row: p.row, nm: p.nm, why: p.raw ? `дата «${p.raw}» не читается` : p.day ? `дата ${dmy(p.day)}, а файл за ${dmy(day)}` : 'нет даты' }));
    const add = extraRows(f.rows, f.more || [], day);
    return [{ ...f, day, notes: [...notes, ...sideNotes(add, f.more || [], day)], rows: [...f.rows.map((p) => ({ ...p, day })), ...add] }];
  };

  const group = (L) => {
    const m = new Map();
    L.forEach((p) => (m.get(p.k) || m.set(p.k, []).get(p.k)).push(p));
    return m;
  };
  /* за какие дни отвечает файл выгрузки: весь период «From … to …», а без него — от первой даты до последней */
  const cover = (f) => {
    const a = f.from || f.days[0],
      b = f.to || f.days[f.days.length - 1],
      o = [];
    if (a && b) for (let t = Date.parse(a); t <= Date.parse(b) && o.length < 400; t += 864e5) o.push(new Date(t).toISOString().slice(0, 10));
    return [...new Set([...o, ...f.days])].sort();
  };
  /* одна пачка файлов: за один день должен быть один файл. Дни, на которые претендуют несколько, не принимаем совсем —
     какой из файлов верный, решает человек. L: [{name, days}] → {ok: [{f, days}], no: [{day, files}]} */
  const batch = (L) => {
    const m = new Map();
    L.forEach((f) => f.days.forEach((d) => (m.get(d) || m.set(d, []).get(d)).push(f)));
    return {
      ok: L.map((f) => ({ f, days: f.days.filter((d) => m.get(d).length === 1) })).filter((x) => x.days.length),
      no: [...m].filter(([, v]) => v.length > 1).sort(([a], [b]) => a.localeCompare(b)).map(([day, files]) => ({ day, files })),
    };
  };
  /* содержимое совпадает до последнего человека */
  const same = (a, b) => {
    const t = (L) => L.map((p) => [p.k, p.o, p.c, ...MEALS.map(([m]) => p[m])].join('|')).sort().join('\n');
    return t(a) === t(b);
  };
  /* days: {день: наш файл}, exp: файлы выгрузки → по дням: кого нет */
  /* сколько букв надо поменять, вставить или убрать, чтобы из одного имени вышло другое */
  const letters = (a, b) => {
    let p = Array.from({ length: b.length + 1 }, (_, i) => i);
    for (let i = 1; i <= a.length; i++) {
      const q = [i];
      for (let j = 1; j <= b.length; j++) q[j] = Math.min(p[j] + 1, q[j - 1] + 1, p[j - 1] + (a[i - 1] !== b[j - 1]));
      p = q;
    }
    return p[b.length];
  };
  /* в одном из имён есть ещё слово (вторая фамилия, отчество), а все остальные слова те же. Общих слов нужно хотя бы два */
  const longer = (a, b) => {
    const [x, y] = [a.split(' '), b.split(' ')].sort((p, q) => p.length - q.length);
    return x.length > 1 && x.length < y.length && x.every((w) => y.includes(w) && y.splice(y.indexOf(w), 1));
  };
  /* похожие имена: отличие в 1–2 буквы, у совсем коротких — в одну, или лишнее слово. 0 — не похожи, меньше — ближе */
  const near = (a, b) => {
    const n = letters(a, b);
    return n <= Math.min(2, Math.floor(Math.min(a.length, b.length) / 4)) ? n : longer(a, b) ? 3 : 0;
  };
  const compare = (days, exp) => {
    const E = exp.flatMap((f) => f.rows),
      noDate = E.filter((p) => !p.day),
      one = exp.length && exp.every((f) => f.from && f.from === f.to) ? [...new Set(exp.map((f) => f.from))] : null;
    if (one && one.length === 1) noDate.forEach((p) => (p.day = one[0]));
    const inB = new Set(E.map((p) => p.day).filter(Boolean)),
      span = new Set(exp.flatMap((f) => (f.take ? [...f.take] : cover(f)))),
      covered = (d) => inB.has(d) || span.has(d),
      out = [];
    for (const d of Object.keys(days).sort()) {
      const f = days[d];
      if (!covered(d)) {
        out.push({ d, skip: true, a: group(f.rows).size });
        continue;
      }
      const A = group(f.rows),
        /* время из «Out of time» не подошло ни к одному приёму (11:01), а у нас та же секунда стоит в столбце приёма: это он и есть. met — что так нашли */
        met = [],
        Ed = E.filter((p) => p.day === d).map((e) =>
          (e.stray || []).reduce((q, t) => {
            const m = MEALS.map(([x]) => x).find((x) => !q[x] && (A.get(q.k) || []).some((p) => p[x] === t));
            if (!m) return q;
            met.push({ nm: q.nm, k: q.k, m, t });
            return { ...q, [m]: t, early: { ...q.early, [m]: t }, stray: q.stray.filter((x) => x !== t) };
          }, e),
        ),
        B = group(Ed),
        Bd = [...B.values()].flat(),
        /* приёма нет ни у нас, ни в выгрузке за этот день: сравнивать нечего, об этом не говорим. Так в Permanent и Kerege с ночным обедом */
        off = [...(f.off || []).filter((m) => !B.size || Bd.some((p) => p[m])), ...(Bd.some((p) => p.nl) && !f.rows.some((p) => p.nl) ? ['nl'] : [])],
        on = MEALS.map(([m]) => m).filter((m) => !off.includes(m)),
        /* в выгрузке у человека только приёмы, которых в нашем отчёте нет: за этот день он не считается */
        hush = new Set([...B].filter(([k, L]) => !A.has(k) && L.some((p) => off.some((m) => p[m])) && !L.some((p) => on.some((m) => p[m]))).map(([k]) => k)),
        /* и наоборот: столбцы приёмов в нашем отчёте удалены, и у человека не осталось ни одного приёма ни на одном листе. Пропавшим его не считаем */
        mute = off.length ? [...A].filter(([k, L]) => !B.has(k) && !f.held?.has(k) && L.every((p) => !p.src && !on.some((m) => p[m]))).map(([k, L]) => ({ k, nm: L[0].nm })) : [],
        quiet = new Set(mute.map((p) => p.k)),
        sign = (p) => on.map((m) => p[m]).join('|'),
        alone = [...B.keys()].filter((k) => !A.has(k) && !hush.has(k)),
        free = new Map();
      alone.forEach((k) => B.get(k).forEach((p) => on.some((m) => p[m]) && (free.get(sign(p)) || free.set(sign(p), []).get(sign(p))).push(p)));
      /* имя записано по-разному: время всех приёмов совпало до секунды, а имя отличается на 1–2 буквы или лишним словом. Это один человек, пропавшим не считаем.
         Если подходят двое, не гадаем: человек остаётся в пропавших с подсказкой */
      const pair = new Map(),
        taken = {};
      for (const [k, L] of A) {
        if (B.has(k)) continue;
        const c = new Map();
        L.forEach((p) => on.some((m) => /\d:\d\d:\d\d/.test(p[m])) && (free.get(sign(p)) || []).forEach((e) => near(k, e.k) && c.set(e.k, near(k, e.k))));
        const [x, y] = [...c].sort((a, b) => a[1] - b[1]);
        if (x && (!y || x[1] < y[1])) (pair.set(k, x[0]), (taken[x[0]] = (taken[x[0]] || 0) + 1));
      }
      for (const [k, e] of pair) if (taken[e] > 1) pair.delete(k);
      const found = new Set(pair.values()),
        extra = alone.filter((k) => !found.has(k)).map((k) => ({ ...B.get(k)[0], why: f.side?.get(k) || '' })),
        lost = [],
        part = [],
        twin = [];
      for (const [k, L] of A) {
        if (quiet.has(k)) continue;
        const M = B.get(k) || B.get(pair.get(k));
        if (pair.has(k)) twin.push({ ...L[0], as: M[0].nm });
        if (!M) {
          /* подсказка, на поиск не влияет: в выгрузке есть человек с другим именем и точно тем же временем приёмов */
          L.forEach((p) => lost.push({ ...p, like: (free.get(sign(p)) || []).find((e) => !found.has(e.k))?.nm || '' }));
          continue;
        }
        const gone = on.filter((m) => L.some((p) => p[m]) && !M.some((p) => p[m]));
        if (gone.length) part.push({ ...L[0], ...Object.fromEntries(MEALS.map(([m]) => [m, ''])), ...Object.fromEntries(gone.map((m) => [m, L.find((p) => p[m])[m]])), stray: [...new Set(M.flatMap((p) => p.stray || []))] });
      }
      const s = (X2) => MEALS.reduce((a, [m]) => ((a[m] = X2.filter((p) => p[m]).length), (a.n += a[m]), a), { n: 0 });
      /* контроль по фактическим записям: было в нашем файле (все листы) минус есть в выгрузке = пропало + повторы − появилось.
         «Total» в шапке не используем. Сравниваем только те приёмы, что есть в нашем отчёте. Приём человека считаем столько раз, сколько он записан */
      const times1 = (L, m) => L.reduce((n, p) => n + (p[m] ? 1 : 0) + (p.dbl?.[m] || 0), 0),
        loose = (L) => L.reduce((n, p) => n + (p.stray?.length || 0), 0),
        rep = (k, m) => f.rep?.get(`${k}|${m}`) || 0,
        all = (L) => on.reduce((n, m) => n + times1(L, m), 0) + loose(L),
        was = all(f.rows) + on.reduce((n, m) => n + [...A.keys()].reduce((x, k) => x + rep(k, m), 0), 0),
        now = all(Bd),
        seen = s(lost).n + s(part).n,
        /* fresh — приёмы выгрузки, которых у нас нет. same — у нас один приём записан на имя чаще, чем в выгрузке: скорее всего, это тёзки */
        fresh = [],
        same = [];
      let twice = 0;
      const extraOf = (L, m, n, mine) => {
        const T = L.filter((p) => p[m]).map((p) => p[m]),
          N = T.filter((x) => !mine.some((p) => p[m] === x));
        for (let i = 0; i < n; i++) fresh.push({ nm: L[0].nm, m, t: N[i] || T.at(-1) });
      };
      for (const [k, L] of A) {
        const M = B.get(k) || B.get(pair.get(k)) || [];
        for (const m of on) {
          const a = times1(L, m),
            b = times1(M, m),
            less = a + rep(k, m) - b;
          if (less < 0) extraOf(M, m, -less, L);
          if (less <= 0) continue;
          const left = less - (!M.length ? L.filter((p) => p[m]).length : a && !b ? 1 : 0),
            again = Math.min(left, rep(k, m) + a - L.filter((p) => p[m]).length);
          twice += again;
          if (left > again) same.push({ nm: L[0].nm, m, a, b });
        }
      }
      for (const k of alone) if (!found.has(k)) on.forEach((m) => extraOf(B.get(k), m, times1(B.get(k), m), []));
      const ctl = { was, now, gone: was - now, seen, twice, fresh, same, stray: loose(Bd) || loose(f.rows), diff: was - now - seen - twice + fresh.length, head: f.was != null && !off.length && f.was !== was ? f.was : null };
      out.push({ d, ctl, met, off, mute, a: A.size - mute.length, b: B.size - hush.size, hush: hush.size, lost, part, twin, extra, dup: [...B].filter(([k, L]) => L.length > 1 && (A.get(k)?.length || 0) < L.length).length, sum: s(lost), whole: !B.size });
    }
    const noFile = [...inB].filter((d) => !days[d]).sort();
    /* по людям: кто пропадает и в какие дни */
    const P = new Map();
    out.forEach((x) => x.lost?.forEach((p) => {
      const e = P.get(p.k) || P.set(p.k, { k: p.k, nm: p.nm, o: p.o, dep: p.dep, c: p.c, days: [], n: 0 }).get(p.k);
      if (!e.days.includes(x.d)) e.days.push(x.d);
      e.n += MEALS.filter(([m]) => p[m]).length;
    }));
    /* у кого имя записано по-разному и в какие дни */
    const W = new Map();
    out.forEach((x) => x.twin?.forEach((p) => {
      const k = p.k + '|' + key(p.as);
      (W.get(k) || W.set(k, { nm: p.nm, as: p.as, o: p.o, c: p.c, days: [] }).get(k)).days.push(x.d);
    }));
    /* ate — дни, когда человек есть в нашем отчёте, of — сколько их, run — сколько дней подряд пропадал */
    const eaten = new Map();
    out.forEach((x) => x.lost && new Set(days[x.d].rows.map((p) => p.k)).forEach((k) => !x.mute.some((p) => p.k === k) && (eaten.get(k) || eaten.set(k, []).get(k)).push(x.d)));
    for (const e of P.values()) {
      e.ate = eaten.get(e.k);
      e.of = e.ate.length;
      e.run = 0;
      e.days.reduce((a, d, i) => {
        const n = i && Date.parse(d) - Date.parse(e.days[i - 1]) === 864e5 ? a + 1 : 1;
        e.run = Math.max(e.run, n);
        return n;
      }, 0);
      e.often = e.days.length >= OFTEN;
    }
    /* по компаниям; кавычки в названии бывают разные */
    const K = new Map();
    out.forEach((x) => x.lost?.forEach((p) => {
      const k = key(p.o).replace(/["'«»“”]/g, ''),
        e = K.get(k) || K.set(k, { o: p.o || 'Компания не указана', who: new Set(), rec: 0, b: 0, l: 0, d: 0, nl: 0, n: 0 }).get(k);
      e.who.add(p.k);
      e.rec++;
      MEALS.forEach(([m]) => p[m] && (e[m]++, e.n++));
    }));
    const firms = [...K.values()].map((e) => ({ ...e, who: e.who.size })).sort((a, b) => b.who - a.who || b.rec - a.rec || a.o.localeCompare(b.o));
    /* night — показывать ли столбец «Ночной обед»: он есть в нашем отчёте или среди пропавших */
    const night = out.some((x) => !x.skip && ([...x.lost, ...x.part, ...x.twin].some((p) => p.nl) || days[x.d].rows.some((p) => p.nl && !p.early?.nl)));
    return { night, days: out, twins: [...W.values()].sort((a, b) => b.days.length - a.days.length || a.nm.localeCompare(b.nm)), firms, people: [...P.values()].sort((a, b) => b.days.length - a.days.length || a.nm.localeCompare(b.nm)), noFile, noDate: one ? [] : noDate };
  };
  return { read, ours, compare, cover, batch, same, key, iso, dmy, MEALS, NAMES, EARLY, WHEN, OFTEN };
});

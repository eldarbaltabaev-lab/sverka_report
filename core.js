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
    ['d', /dinner|ужин/],
  ];
  /* время приёма: «07:05:44», дата Excel или доля суток */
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

  /* где в листе таблица: строка с Full Name и Cost Code */
  const head = (A) => {
    const h = A.findIndex((r) => r.some((c) => /cost ?code/i.test(c ?? '')) && r.some((c) => /breakfast|завтрак/i.test(c ?? '')));
    if (h < 0) return null;
    const H = A[h].map((c) => String(c ?? '').toLowerCase()),
      ix = (re) => H.findIndex((c) => re.test(c));
    return { h, H, nm: ix(/full name|person name|фио/), o: ix(/organization|компания/), dep: ix(/department|департамент/), c: ix(/cost ?code/), dt: ix(/^\s*(date|дата)/), n: ix(/nb meals/), ...Object.fromEntries(MEALS.map(([k, re]) => [k, ix(re)])) };
  };

  /* файл → {kind:'report'|'record', site, rows, days, from, to, side, bad}. site — похоже на выгрузку с корпоративного сайта */
  const read = (buf, name) => {
    const wb = XLSX.read(buf, { type: 'array', cellDates: true }),
      sheet = (n) => XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null }),
      order = [...wb.SheetNames].sort((a, b) => /meals report/i.test(b) - /meals report/i.test(a));
    let A, X, main;
    for (const n of order) {
      if (!wb.Sheets[n]['!ref']) continue;
      const a = sheet(n),
        x = head(a);
      if (x) {
        [A, X, main] = [a, x, n];
        break;
      }
    }
    if (!X) throw new Error('нет таблицы со столбцами Cost Code и Breakfast');
    if (X.H.some((c) => /take ?away|packed|person name/.test(c)) && !X.H.some((c) => /full name/.test(c))) return { kind: 'record', name, rows: [], days: [] };
    if (X.nm < 0) throw new Error('нет столбца Full Name');
    const r0 = XLSX.utils.decode_range(wb.Sheets[main]['!ref']).s.r + 1,
      rows = [],
      bad = [];
    /* период над таблицей: From 12/1/2026 to 12/31/2026 — месяц, день, год */
    let from = null,
      to = null;
    for (const r of A.slice(0, X.h))
      for (const c of r) {
        const m = String(c ?? '').match(/from\s+(\d{1,2})\/(\d{1,2})\/(\d{4})\s+to\s+(\d{1,2})\/(\d{1,2})\/(\d{4})/i);
        if (m) [from, to] = [ymd(m[3], m[1], m[2]) || ymd(m[3], m[2], m[1]), ymd(m[6], m[4], m[5]) || ymd(m[6], m[5], m[4])];
      }
    let prev = null;
    for (let i = X.h + 1; i < A.length; i++) {
      const r = A[i],
        t = [r[X.nm], r[X.o]].map((x) => String(x ?? '').trim());
      if (t.some((x) => /^((sub|grand)\s*)?total$/i.test(x))) {
        prev = null;
        continue;
      }
      const eat = {};
      MEALS.forEach(([k]) => {
        const j = X[k];
        /* после времени бывает столбец 1/0: единица без времени — тоже приём */
        eat[k] = j < 0 ? '' : time(r[j]) || (!X.H[j + 1] && r[j + 1] === 1 ? 'да' : '');
      });
      const any = eat.b || eat.l || eat.d,
        raw = X.dt < 0 ? null : r[X.dt];
      let nm = t[0],
        o = t[1];
      /* в месячной выгрузке имя может стоять один раз на несколько дней подряд */
      if (!nm && !o && any && has(raw) && prev) [nm, o] = [prev.nm, prev.o];
      if (!nm) {
        if (any) bad.push({ row: i + r0, why: 'есть приёмы пищи, но нет имени' });
        continue;
      }
      const p = { nm, k: key(nm), o, dep: String(r[X.dep] ?? '').trim(), c: String(r[X.c] ?? '').trim(), day: iso(raw), raw: raw instanceof Date ? '' : String(raw ?? '').trim(), row: i + r0, n: +r[X.n] || 0, ...eat };
      if (p.nm === prev?.nm) ((p.dep = p.dep || prev.dep), (p.c = p.c || prev.c));
      rows.push(p);
      prev = p;
    }
    const cnt = {};
    rows.forEach((p) => p.day && (cnt[p.day] = (cnt[p.day] || 0) + 1));
    /* другие листы нашего файла («Take Away», «Ошибка выгрузки»): только чтобы объяснить лишнее в выгрузке */
    const side = new Map();
    for (const n of wb.SheetNames)
      if (n !== main && wb.Sheets[n]['!ref'])
        for (const r of sheet(n)) for (const c of r) if (typeof c === 'string' && /\S\s+\S/.test(c) && c.length < 60) side.set(key(c), side.get(key(c)) || n);
    return { kind: 'report', name, site: X.H.some((c) => /personnel number/.test(c)) || !!from, rows, days: Object.keys(cnt).sort(), cnt, from, to, side, bad };
  };

  /* наш файл → список дней, обычно из одного. Строка с другой или нечитаемой датой остаётся в дне файла, но о ней говорим */
  const ours = (f) => {
    const top = Object.entries(f.cnt).sort((a, b) => b[1] - a[1])[0],
      byName = iso(f.name),
      day = top ? top[0] : byName,
      dated = Object.values(f.cnt).reduce((a, b) => a + b, 0);
    if (!day) return [];
    /* в одном файле несколько дней: раскладываем по датам строк */
    if (top && top[1] / dated < 0.8) return f.days.map((d) => ({ ...f, day: d, notes: [], rows: f.rows.filter((p) => p.day === d), bad: d === f.days[0] ? [...f.bad, ...f.rows.filter((p) => !p.day).map((p) => ({ row: p.row, nm: p.nm, why: 'нет даты, а в файле несколько дней: строка не участвует' }))] : [] }));
    const notes = f.rows.filter((p) => p.day !== day).map((p) => ({ row: p.row, nm: p.nm, why: p.raw ? `дата «${p.raw}» не читается` : p.day ? `дата ${dmy(p.day)}, а файл за ${dmy(day)}` : 'нет даты' }));
    return [{ ...f, day, notes, rows: f.rows.map((p) => ({ ...p, day })) }];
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
    const t = (L) => L.map((p) => [p.k, p.o, p.c, p.b, p.l, p.d].join('|')).sort().join('\n');
    return t(a) === t(b);
  };
  /* days: {день: наш файл}, exp: файлы выгрузки → по дням: кого нет */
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
        B = group(E.filter((p) => p.day === d)),
        extra = [...B.keys()].filter((k) => !A.has(k)).map((k) => ({ ...B.get(k)[0], why: f.side?.get(k) || '' })),
        free = new Map();
      extra.forEach((p) => free.set([p.b, p.l, p.d].join('|'), p));
      const lost = [],
        part = [];
      for (const [k, L] of A) {
        const M = B.get(k);
        if (!M) {
          /* подсказка, на поиск не влияет: в выгрузке есть человек с другим именем и точно тем же временем приёмов */
          L.forEach((p) => lost.push({ ...p, like: free.get([p.b, p.l, p.d].join('|'))?.nm || '' }));
          continue;
        }
        const gone = MEALS.map(([m]) => m).filter((m) => L.some((p) => p[m]) && !M.some((p) => p[m]));
        if (gone.length) part.push({ ...L[0], b: '', l: '', d: '', ...Object.fromEntries(gone.map((m) => [m, L.find((p) => p[m])[m]])) });
      }
      const s = (X2) => MEALS.reduce((a, [m]) => ((a[m] = X2.filter((p) => p[m]).length), (a.n += a[m]), a), { n: 0 });
      out.push({ d, a: A.size, b: B.size, lost, part, extra, dup: [...B].filter(([k, L]) => L.length > 1 && (A.get(k)?.length || 0) < L.length).length, sum: s(lost), whole: !B.size });
    }
    const noFile = [...inB].filter((d) => !days[d]).sort();
    /* по людям: кто пропадает и в какие дни */
    const P = new Map();
    out.forEach((x) => x.lost?.forEach((p) => {
      const e = P.get(p.k) || P.set(p.k, { k: p.k, nm: p.nm, o: p.o, dep: p.dep, c: p.c, days: [], n: 0 }).get(p.k);
      if (!e.days.includes(x.d)) e.days.push(x.d);
      e.n += MEALS.filter(([m]) => p[m]).length;
    }));
    /* ate — дни, когда человек есть в нашем отчёте, of — сколько их, run — сколько дней подряд пропадал */
    const eaten = new Map();
    out.forEach((x) => x.lost && new Set(days[x.d].rows.map((p) => p.k)).forEach((k) => (eaten.get(k) || eaten.set(k, []).get(k)).push(x.d)));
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
        e = K.get(k) || K.set(k, { o: p.o || 'Компания не указана', who: new Set(), rec: 0, b: 0, l: 0, d: 0, n: 0 }).get(k);
      e.who.add(p.k);
      e.rec++;
      MEALS.forEach(([m]) => p[m] && (e[m]++, e.n++));
    }));
    const firms = [...K.values()].map((e) => ({ ...e, who: e.who.size })).sort((a, b) => b.who - a.who || b.rec - a.rec || a.o.localeCompare(b.o));
    return { days: out, firms, people: [...P.values()].sort((a, b) => b.days.length - a.days.length || a.nm.localeCompare(b.nm)), noFile, noDate: one ? [] : noDate };
  };
  return { read, ours, compare, cover, batch, same, key, iso, dmy, MEALS, OFTEN };
});

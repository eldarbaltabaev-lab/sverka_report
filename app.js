/* Страница: два слота с файлами, замечания, результат по дням и по людям. Чтение и поиск — core.js, Excel — export.js */
(() => {
  const $ = (s) => document.querySelector(s),
    esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
  const { dmy, MEALS, key } = Core;
  const MON = ['января', 'февраля', 'марта', 'апреля', 'мая', 'июня', 'июля', 'августа', 'сентября', 'октября', 'ноября', 'декабря'];
  const NOM = ['январь', 'февраль', 'март', 'апрель', 'май', 'июнь', 'июль', 'август', 'сентябрь', 'октябрь', 'ноябрь', 'декабрь'];
  const long = (d) => `${+d.slice(8)} ${MON[+d.slice(5, 7) - 1]}`,
    short = (d) => d.slice(8) + '.' + d.slice(5, 7);
  const pl = (n, a, b, c) => `${n} ${n % 10 === 1 && n % 100 !== 11 ? a : n % 10 > 1 && n % 10 < 5 && (n % 100 < 12 || n % 100 > 14) ? b : c}`,
    people = (n) => pl(n, 'человек', 'человека', 'человек'),
    files = (n) => pl(n, 'файл', 'файла', 'файлов');

  /* own — наши дни: {день: {day, name, mt, rows, notes, bad, side}}, за день один файл.
     site — файлы выгрузки, take — дни, за которые отвечает каждый. no — дни, не принятые из-за двух файлов сразу: {own: {день: [файлы]}, site: …} */
  const S = { own: {}, site: [], no: { own: {}, site: {} }, log: [], view: { '#lyudi': 'people', '#kompanii': 'firms' }[location.hash] || 'days', day: null, q: '', busy: 0, live: { own: [], site: [] } };
  let R = null;
  /* общая шапка с «Главной»: отклик на удачное действие и строка в карточке. В память браузера идут только числа, без имён и файлов */
  const cheer = (t) => window.SUITE?.cheer(t);
  const markDay = (o) => {
    if (!window.SUITE) return;
    try {
      localStorage.setItem('suite-day-sverka', JSON.stringify({ ts: Date.now(), ...o }));
    } catch {}
  };

  /* ── загрузка: файлы накладываются на уже загруженные ── */
  async function add(slot, list) {
    const L = list.filter((f) => /\.xls[xm]?$/i.test(f.name) && !f.name.startsWith('~$')),
      other = list.length - L.length;
    if (!list.length || S.busy) return;
    S.log = [];
    Fx.busy(true);
    const rec = [],
      moved = [],
      own = [],
      site = [];
    for (let i = 0; i < L.length; i++) {
      S.busy = { k: slot, t: `Читаю ${i + 1} из ${L.length}…`, p: (i + 1) / L.length };
      slots();
      await new Promise((r) => setTimeout(r));
      const f = L[i];
      try {
        const x = Core.read(new Uint8Array(await f.arrayBuffer()), f.name);
        x.mt = f.lastModified;
        if (x.kind === 'record') rec.push(f.name);
        else if (!x.rows.length) S.log.push(['bad', `${f.name}: в таблице нет ни одного человека`]);
        else if (slot === 'site' || x.site) {
          if (slot !== 'site') moved.push(f.name);
          else if (!x.site) S.log.push(['', `${f.name}: не похоже на выгрузку с корпоративного сайта (нет столбца Personnel Number). Проверьте, тот ли это файл.`]);
          const C = Core.cover(x);
          if (C.length) site.push({ name: x.name, x, days: C }), (S.live.site = C);
          else S.log.push(['bad', `${f.name}: в выгрузке нет ни одной даты`]);
        } else {
          const D = Core.ours(x);
          if (!D.length) S.log.push(['bad', `${f.name}: не понятно, за какой день файл. Нужна дата в столбце Date или в имени файла.`]);
          else S.live.own.push(...D.map((o) => o.day)), own.push({ name: x.name, D, days: D.map((o) => o.day), mt: x.mt, n: (d) => D.find((o) => o.day === d).rows });
        }
      } catch (e) {
        S.log.push(['bad', `${f.name}: ${/таблиц|столбц/.test(e.message) ? e.message : 'файл не открывается (' + e.message + ')'}`]);
      }
    }
    if (moved.length) S.log.push(['', `Похоже на выгрузку с сайта, поэтому положено во второй слот: ${moved.join(', ')}`]);
    if (rec.length) S.log.push(['inf', `Файлы Record здесь не нужны, пропущены: ${rec.length}`]);
    if (other) S.log.push(['inf', `Не Excel, пропущены: ${other}`]);

    /* 1. в одной пачке два файла за один день: не принимаем ни один, день остаётся как был */
    const bo = Core.batch(own),
      bs = Core.batch(site),
      said = [];
    const refuse = (k, no, rows) =>
      no.forEach(({ day, files }) => {
        const A = files.map((f) => ({ name: f.name, mt: f.mt, rows: rows(f, day) }));
        S.no[k][day] = A.map((a) => ({ name: a.name, mt: a.mt, n: a.rows.length, same: A.every((b) => Core.same(a.rows, b.rows)) }));
        said.push([k, day]);
      });
    refuse('own', bo.no, (f, d) => f.n(d));
    refuse('site', bs.no, (f, d) => f.x.rows.filter((p) => p.day === d));

    /* 2. день уже загружен раньше: спрашиваем, заменить ли */
    const ask = [];
    bo.ok.forEach(({ f, days }) =>
      days.forEach((d) => {
        const was = S.own[d];
        if (was) ask.push({ k: 'own', d, title: long(d), was: was.name, wasN: was.rows.length, wasT: was.mt, now: f.name, nowN: f.n(d).length, nowT: f.mt, same: Core.same(was.rows, f.n(d)) });
      }),
    );
    bs.ok.forEach(({ f, days }) =>
      S.site.forEach((y) => {
        const hit = days.filter((d) => y.take.has(d));
        if (!hit.length) return;
        const inHit = (r) => r.filter((p) => hit.includes(p.day));
        ask.push({ k: 'site', y, f, hit, title: 'Выгрузка ' + spans(hit), was: y.name, wasN: inHit(y.rows).length, wasT: y.mt, now: f.name, nowN: inHit(f.x.rows).length, nowT: f.x.mt, same: Core.same(inHit(y.rows), inHit(f.x.rows)) });
      }),
    );
    if (ask.length) {
      S.busy = { k: slot, t: 'Ответьте, заменить ли файлы', p: 1 };
      slots();
    }
    S.live = { own: [], site: [] };
    const yes = ask.length ? await askReplace(ask) : new Set(),
      keep = ask.filter((a) => !yes.has(a));
    S.busy = 0;
    Fx.busy(false);
    const done = ask.length - keep.length;
    if (done) S.log.push(['inf', `Заменено: ${ask.filter((a) => yes.has(a)).map((a) => a.title).join(', ')}`]);
    if (keep.length) S.log.push(['inf', `Оставлены прежние файлы: ${keep.map((a) => a.title).join(', ')}`]);

    /* 3. кладём принятое */
    bo.ok.forEach(({ f, days }) =>
      days.forEach((d) => {
        delete S.no.own[d];
        if (keep.some((a) => a.k === 'own' && a.d === d)) return;
        S.own[d] = f.D.find((o) => o.day === d);
      }),
    );
    bs.ok.forEach(({ f, days }) => {
      const take = new Set(days);
      days.forEach((d) => delete S.no.site[d]);
      ask.filter((a) => a.k === 'site' && a.f === f).forEach((a) => a.hit.forEach((d) => (yes.has(a) ? a.y.take.delete(d) : take.delete(d))));
      if (take.size) S.site.push({ ...f.x, take });
    });
    S.site = S.site.filter((y) => y.take.size);
    S.day = null;
    calc();
    if (said.length) await refused(said);
  }

  /* ── окна: вопрос о замене и объявление о непринятых файлах ── */
  const at = (t) => (t ? new Date(t).toLocaleString('ru', { day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' }) : ''),
    about = (n, t) => `людей ${n}${t ? ', сохранён ' + at(t) : ''}`,
    spans = (D) => (D.length === 1 ? 'за ' + short(D[0]) : 'за ' + Export.runs(D));
  const dialog = (html, first) =>
    new Promise((ok) => {
      const w = document.createElement('dialog');
      w.innerHTML = html;
      document.body.append(w);
      w.addEventListener('click', (e) => {
        const b = e.target.closest('button[value]');
        if (b) w.close(b.value);
        else if (e.target.id === 'all') w.querySelectorAll('li input').forEach((x) => (x.checked = e.target.checked));
      });
      w.addEventListener('close', () => {
        const on = [...w.querySelectorAll('li input:checked')].map((x) => +x.value);
        w.remove();
        ok({ v: w.returnValue, on });
      });
      w.showModal();
      w.querySelector(first).focus();
    });
  async function askReplace(A) {
    const one = A.length === 1,
      item = (a, i) =>
        `<li><label>${one ? '' : `<input type="checkbox" value="${i}" checked>`}<span><b>${esc(a.title)}</b>${a.same ? ' <em>содержимое одинаковое</em>' : ''}<br>Сейчас: ${esc(a.was)} <small>${about(a.wasN, a.wasT)}</small><br>Новый: ${esc(a.now)} <small>${about(a.nowN, a.nowT)}</small></span></label></li>`;
    const r = await dialog(
      `<h2>${one ? 'Этот день уже загружен. Заменить файл?' : `Уже загружено раньше: ${A.length}. Заменить файлы?`}</h2>${one ? '' : '<p>Отмеченные будут заменены, остальные останутся прежними.</p><label class="allb"><input type="checkbox" id="all" checked> Отметить все</label>'}<ul class="ask">${A.map(item).join('')}</ul><div class="bar"><button class="b main" value="yes">${one ? 'Заменить' : 'Заменить отмеченные'}</button><button class="b" value="no">${one ? 'Оставить прежний' : 'Оставить все прежние'}</button></div>`,
      'button[value=yes]',
    );
    return new Set(r.v === 'yes' ? (one ? A : r.on.map((i) => A[i])) : []);
  }
  const noList = (k) => {
    const g = [];
    Object.keys(S.no[k])
      .sort()
      .forEach((d) => {
        const id = S.no[k][d].map((f) => f.name + f.mt).join('|'),
          e = g.find((x) => x.id === id);
        e ? e.D.push(d) : g.push({ id, D: [d] });
      });
    return g
      .map(({ D }) => {
        const L = S.no[k][D[0]],
          sum = (i) => D.reduce((a, d) => a + S.no[k][d][i].n, 0),
          was = k === 'own' && S.own[D[0]];
        return `<li><b>${D.length > 1 ? Export.runs(D) : long(D[0])}</b>${D.every((d) => S.no[k][d][0].same) ? ' <em>содержимое одинаковое</em>' : ''}<br>${L.map((f, i) => `${esc(f.name)} <small>${about(sum(i), f.mt)}</small>`).join('<br>')}${was ? `<br><small>За этот день остался прежний файл: ${esc(was.name)}</small>` : ''}</li>`;
      })
      .join('');
  };
  const noText = (k) => `<b>${k === 'own' ? 'Не приняты наши файлы' : 'Не приняты файлы выгрузки'}, дней: ${Object.keys(S.no[k]).length}.</b> За один день загружено сразу несколько файлов. Проверьте их и загрузите один правильный.<ul>${noList(k)}</ul>`;
  const refused = (said) => dialog(`<h2>Эти файлы не приняты</h2>${['own', 'site'].filter((k) => said.some((x) => x[0] === k)).map((k) => `<div>${noText(k)}</div>`).join('')}<div class="bar"><button class="b main" value="ok">Понятно</button></div>`, 'button');

  /* файлы из перетащенной папки */
  const walk = async (e) => {
    if (e.isFile) return [await new Promise((ok, no) => e.file(ok, no))];
    const rd = e.createReader(),
      out = [];
    for (let part; (part = await new Promise((ok, no) => rd.readEntries(ok, no))).length; ) for (const x of part) out.push(...(await walk(x)));
    return out;
  };

  /* ── расчёт ── */
  function calc() {
    R = Object.keys(S.own).length && S.site.length ? Core.compare(S.own, S.site.map((f) => ({ ...f, rows: f.rows.filter((p) => !p.day || f.take.has(p.day)) }))) : null;
    draw(true);
  }

  /* ── слоты ── */
  const range = (D) => (D.length ? (D.length === 1 ? dmy(D[0]) : `с ${short(D[0])} по ${dmy(D[D.length - 1])}`) : '');
  function slots() {
    const own = Object.keys(S.own).sort(),
      n = new Set(own.map((d) => S.own[d].name)).size,
      gap = [];
    if (own.length) for (let t = Date.parse(own[0]); t < Date.parse(own[own.length - 1]); t += 864e5) { const d = new Date(t).toISOString().slice(0, 10); if (!S.own[d]) gap.push(d); }
    /* список загруженного: можно убрать один файл */
    const list = (k, L) => (L.length ? `<details data-k="${k}" ${document.querySelector(`details[data-k="${k}"]`)?.open ? 'open' : ''}><summary>Показать файлы</summary><ul class="fl">${L.map(([id, t, x]) => `<li><span><b>${t}</b> ${esc(x)}</span><button class="x" data-rm="${k}" data-id="${esc(id)}" aria-label="Убрать: ${esc(t)}" title="Убрать">✕</button></li>`).join('')}</ul></details>` : '');
    /* лента месяца: день загружен, не принят или пуст */
    const on = { own: new Set(own), site: new Set(S.site.flatMap((f) => [...f.take])) },
      MM = [...new Set([...on.own, ...on.site, ...S.live.own, ...S.live.site].map((d) => d.slice(0, 7)))].sort().slice(-4);
    const tape = (k) =>
      MM.map((m) => {
        const n = new Date(Date.UTC(+m.slice(0, 4), +m.slice(5), 0)).getUTCDate();
        return `<div class="tape" aria-hidden="true">${Array.from({ length: n }, (_, i) => {
          const d = `${m}-${String(i + 1).padStart(2, '0')}`,
            just = S.busy && !on[k].has(d) && S.live[k].includes(d);
          return `<i class="${S.no[k][d] && !just ? 'no-d' : on[k].has(d) ? 'on' : just ? 'on' + (S.live[k].at(-1) === d || k === 'site' ? ' just' : '') : ''}" title="${short(d)}${S.no[k][d] ? ': не принят' : on[k].has(d) ? '' : ': не загружен'}">${i + 1}</i>`;
        }).join('')}</div>`;
      }).join('');
    const empty = (t, n) => `<div class="empty"><span class="sheets">${'<i></i>'.repeat(n)}</span><span>${t}</span></div>`;
    document.body.classList.toggle('work', !!(own.length || S.site.length || S.busy));
    const put = (id, full, html) => {
      const e = $('#s-' + id);
      e.classList.toggle('full', full);
      e.classList.toggle('next', !S.busy && !full && !!(own.length || S.site.length));
      e.querySelector('[data-st]').innerHTML = S.busy?.k === id ? `<div><b>${S.busy.t}</b></div><div class="load"><u style="width:${S.busy.p * 100}%"></u></div>${tape(id)}` : html;
      e.querySelector('[data-clear]').hidden = !full;
      e.querySelectorAll('button').forEach((b) => (b.disabled = !!S.busy));
    };
    put('own', !!own.length, own.length || Object.keys(S.no.own).length ? `<div><b>${files(n)}</b>, ${pl(own.length, 'день', 'дня', 'дней')}${own.length ? ': ' + range(own) : ''}${gap.length ? `<br>Нет файлов за: ${Export.runs(gap)}` : ''}</div>${tape('own')}${list('own', own.map((d) => [d, short(d), S.own[d].name]))}` : empty('Перетащите файлы или папку сюда', 3));
    put('site', !!S.site.length, S.site.length ? `<div><b>${files(S.site.length)}</b>: ${Export.runs([...new Set(S.site.flatMap((f) => [...f.take]))].sort())}, строк с людьми: ${S.site.reduce((a, f) => a + f.rows.filter((p) => f.take.has(p.day)).length, 0)}</div>${tape('site')}${list('site', S.site.map((f, i) => [i, Export.runs([...f.take].sort()), f.name]))}` : empty('Перетащите файл сюда', 1));
  }

  /* ── замечания: всё, что сайт прочитал не так, как ждёт человек ── */
  const ul = (L, max = 12) => `<ul>${L.slice(0, max).map((x) => `<li>${x}</li>`).join('')}</ul>${L.length > max ? `… и ещё ${L.length - max}` : ''}`;
  function notes() {
    const h = ['own', 'site'].filter((k) => Object.keys(S.no[k]).length).map((k) => `<div class="note bad denied" data-no="${k}">${noText(k)}</div>`);
    h.push(...S.log.map(([c, t]) => `<div class="note ${c}">${esc(t)}</div>`));
    const bad = [...Object.values(S.own), ...S.site].flatMap((f) => [...(f.notes || []), ...f.bad].map((x) => `<b>${esc(f.name)}, строка ${x.row}</b>${x.nm ? ': ' + esc(x.nm) : ''}, ${esc(x.why)}`));
    if (bad.length) h.push(`<div class="note"><b>Строки с неточностями: ${bad.length}.</b> Люди с неверной датой всё равно учтены в дне своего файла.${ul(bad)}</div>`);
    /* из «Сводки» городка берём не все листы: остальные называем */
    const book = new Map(Object.values(S.own).filter((f) => f.skipped?.length).map((f) => [f.name, f.skipped]));
    for (const [n, L] of book) h.push(`<div class="note inf book"><b>${esc(n)}:</b> взяты только листы с отчётами, «take away» и «ошибка выгрузки». Не читались: ${L.map((x) => `«${esc(x.trim())}»`).join(', ')}.</div>`);
    const add = Object.keys(S.own).sort().flatMap((d) => S.own[d].rows.filter((p) => p.src).map((p) => `${short(d)}: ${esc(p.nm)}, ${esc(p.o)}, лист «${esc(p.src)}»`));
    if (add.length) h.push(`<div class="note inf more"><details><summary>С других листов добавлено: ${add.length}. На первом листе этих людей нет, поэтому они тоже ищутся в выгрузке</summary><ul>${add.map((x) => `<li>${x}</li>`).join('')}</ul></details></div>`);
    const plus = Object.keys(S.own).sort().flatMap((d) => S.own[d].rows.filter((p) => p.add).map((p) => `${short(d)}: ${esc(p.nm)}, ${Object.entries(p.add).map(([m, n]) => `${Core.NAMES[m]} ${esc(p[m])}, лист «${esc(n)}»`).join('; ')}`));
    if (plus.length) h.push(`<div class="note inf plus"><details><summary>Людям с первого листа дописаны приёмы с других листов: ${plus.length}</summary><ul>${plus.map((x) => `<li>${x}</li>`).join('')}</ul></details></div>`);
    if (R) {
      if (R.noDate.length) h.push(`<div class="note bad"><b>В выгрузке нет даты у строк: ${R.noDate.length}.</b> Эти люди не участвуют в сравнении.${ul(R.noDate.map((p) => `строка ${p.row}: ${esc(p.nm)}`))}</div>`);
      const w = R.days.filter((x) => x.whole),
        sk = R.days.filter((x) => x.skip);
      if (w.length) h.push(`<div class="note bad"><b>В выгрузке нет ни одного человека за ${w.map((x) => long(x.d)).join(', ')}.</b> Все люди из нашего отчёта за эти дни попали в пропавшие.</div>`);
      if (sk.length) h.push(`<div class="note">Выгрузка не охватывает эти дни, они не сравнивались: ${sk.map((x) => short(x.d)).join(', ')}</div>`);
      /* «Out of time» в выгрузке: сколько разложено и что не попало ни в один промежуток */
      const E = S.site.flatMap((f) => f.rows.filter((p) => p.day && f.take.has(p.day))),
        early = MEALS.map(([m]) => [m, E.filter((p) => p.early?.[m]).length]).filter(([, n]) => n),
        met = R.days.flatMap((x) => (x.met || []).map((p) => ({ ...p, d: x.d }))),
        stray = E.filter((p) => p.stray?.some((t) => !met.some((q) => q.d === p.day && q.k === p.k && q.t === t)));
      if (met.length) h.push(`<div class="note inf met">Время из Out of time не подходит ни к одному приёму, но у нас записано то же самое до секунды, поэтому приём найден: ${met.map((p) => `${short(p.d)} ${esc(p.nm)} (${Core.NAMES[p.m]} ${p.t})`).join(', ')}.</div>`);
      if (early.length) h.push(`<div class="note inf early"><b>Из столбца Out of time разложено по приёмам:</b> ${early.map(([m, n]) => `${Core.NAMES[m]} ${n}`).join(', ')}.</div>`);
      if (stray.length) h.push(`<div class="note stray"><details><summary>В Out of time есть время, которое не подходит ни к одному приёму: ${stray.length}. Оно не учтено</summary><p>Раскладывается так: ${MEALS.map(([m]) => `${Core.NAMES[m]} ${Core.WHEN[m]}`).join(', ')}.</p>${ul(stray.map((p) => `${short(p.day)}: ${esc(p.nm)}, ${p.stray.join(', ')}`), 60)}</details></div>`);
      /* стейк считаем ужином и говорим об этом; незнакомые столбцы со временем называем */
      const mine = R.days.map((x) => S.own[x.d]),
        steak = mine.filter((o) => o.steak.length),
        odd = mine.filter((o) => o.odd.length);
      if (steak.length) h.push(`<div class="note inf steak"><b>Ужином считается столбец</b> ${[...new Set(steak.flatMap((o) => o.steak))].map((n) => `«${esc(n)}»`).join(', ')}: ${Export.runs(steak.map((o) => o.day))}.</div>`);
      const moved = (m) => mine.reduce((a, o) => a + o.rows.filter((p) => p.moved === m).length, 0);
      if (moved('nl') || moved('d')) h.push(`<div class="note inf moved"><b>Ужин и ночной обед разделены по времени:</b> ${[moved('nl') && `из столбца ужина ${Core.WHEN.nl}, это ночной обед: ${moved('nl')}`, moved('d') && `из столбца ночного обеда ${Core.WHEN.d}, это ужин: ${moved('d')}`].filter(Boolean).join('; ')}.</div>`);
      if (odd.length) h.push(`<div class="note odd"><details open><summary>В нашем отчёте есть столбцы со временем, которых сайт не знает. Они не учтены</summary>${ul(odd.map((o) => `${short(o.day)}: ${o.odd.map((c) => `столбец ${esc(c.col)}, времён ${c.n}`).join('; ')}`), 31)}</details></div>`);
      if (R.twins.length) h.push(`<div class="note inf twins"><details><summary>Имя записано по-разному: ${people(R.twins.length)}. Время совпало до секунды, поэтому в пропавших их нет</summary>${ul(R.twins.map((p) => `у нас ${esc(p.nm)}, в выгрузке ${esc(p.as)}: ${Export.runs(p.days)}`), 60)}</details></div>`);
      const miss = R.days.filter((x) => x.ctl?.diff);
      if (miss.length) h.push(`<div class="note miss"><b>Контроль не сходится, эти дни стоит проверить:</b>${ul(miss.map((x) => `${short(x.d)}: ${Export.ctlText(x)}. ${esc(Export.ctlWhy(x.ctl))}`), 31)}</div>`);
      const news = R.days.filter((x) => x.ctl?.fresh.length),
        heads = R.days.filter((x) => x.ctl?.head != null),
        grand = mine.filter((o) => o.grand != null && !o.off.length && o.grand !== o.sum);
      if (news.length) h.push(`<div class="note inf news"><details><summary>В выгрузке есть приёмы, которых нет в наших отчётах: ${news.reduce((a, x) => a + x.ctl.fresh.length, 0)}</summary>${ul(news.map((x) => `${short(x.d)}: ${esc(x.ctl.fresh.map(Export.meal).join(', '))}`), 31)}</details></div>`);
      if (grand.length) h.push(`<div class="note grand"><b>«Grand Total» внизу файла не совпадает с тем, что прочитал сайт. Проверьте эти файлы:</b>${ul(grand.map((o) => `${short(o.day)}: внизу ${o.grand}, прочитано ${o.sum}`), 31)}</div>`);
      if (heads.length) h.push(`<div class="note inf heads"><details><summary>«Total» в шапке не совпадает с числом приёмов в файле, дней: ${heads.length}. Сайт считает по файлу</summary>${ul(heads.map((x) => `${short(x.d)}: в шапке ${x.ctl.head}, в файле ${x.ctl.was}`), 31)}</details></div>`);
      /* почему приём не сравнивается: столбца нет совсем или он есть, но времени в нём нет ни у кого */
      const offs = MEALS.flatMap(([m]) => [false, true].map((col) => [m, col, R.days.filter((x) => x.off?.includes(m) && S.own[x.d].has.includes(m) === col).map((x) => x.d)])).filter(([, , D]) => D.length);
      const quiet = R.days.filter((x) => x.mute?.length);
      if (offs.length) h.push(`<div class="note inf off"><b>Эти приёмы из выгрузки не берутся</b>, потому что их нет на первом листе нашего отчёта: ${offs.map(([m, col, D]) => `${Core.NAMES[m]} ${Export.runs(D)} (${col ? 'столбец есть, но времени в нём нет' : 'столбца нет'})`).join('; ')}.${quiet.length ? ` Если у человека в нашем отчёте за такой день не осталось ни одного приёма, пропавшим он не считается: ${quiet.map((x) => `${short(x.d)}: ${esc(Export.few(x.mute.map((p) => p.nm)))}`).join('; ')}.` : ''}</div>`);
      if (R.noFile.length) h.push(`<div class="note">Нет нашего отчёта за дни, которые есть в выгрузке: ${R.noFile.map(short).join(', ')}. Эти дни не проверены.</div>`);
    }
    $('#notes').innerHTML = h.join('');
  }

  /* ── результат ── */
  const cell = (v) => `<td class="t">${v ? esc(v) : '<span class="no-t">—</span>'}</td>`,
    meals = (p) => MEALS.filter(([m]) => p[m]).length,
    /* столбцы приёмов: «Ночной обед» появляется, только когда он есть в файлах */
    shown = () => MEALS.map(([m]) => m).filter((m) => m !== 'nl' || R.night),
    eats = (p) => shown().map((m) => cell(p[m])).join(''),
    caps = (cls = '') => shown().map((m) => `<th${cls}>${Core.NAMES[m][0].toUpperCase() + Core.NAMES[m].slice(1)}</th>`).join('');
  const rows = (L, like) => L.map((p, i) => `<tr><td class="n">${i + 1}</td><td><b>${esc(p.nm)}</b>${p.src ? `<small>с листа «${esc(p.src)}»</small>` : ''}${p.add ? `<small>${esc(Export.added(p))}</small>` : ''}${p.stray?.length && !like ? `<small class="like">в выгрузке в Out of time: ${p.stray.join(', ')}</small>` : ''}${like && p.like ? `<small class="like">В выгрузке в те же секунды есть «${esc(p.like)}». Возможно, это один человек.</small>` : ''}</td><td>${esc(p.o)}</td><td>${esc(p.dep)}</td><td class="t">${esc(p.c)}</td>${eats(p)}<td class="n">${meals(p)}</td></tr>`).join('');
  const HEAD = () => `<tr><th class="n">№</th><th>ФИО</th><th>Компания</th><th>Департамент</th><th>Кост-код</th>${caps()}<th class="n">Приёмов</th></tr>`;
  /* имя, в котором выделены буквы, отличающиеся от другого имени */
  const mark = (a, b) => {
    let i = 0,
      j = 0;
    while (i < a.length && a[i] === b[i]) i++;
    while (j < Math.min(a.length, b.length) - i && a[a.length - 1 - j] === b[b.length - 1 - j]) j++;
    return `${esc(a.slice(0, i))}${i < a.length - j ? `<mark>${esc(a.slice(i, a.length - j))}</mark>` : ''}${esc(a.slice(a.length - j))}`;
  };
  const twins = (L) => `<details class="twin" open><summary>Имя записано по-разному: ${L.length}. Это не пропавшие</summary><div class="sc"><table><tr><th class="n">№</th><th>У нас</th><th>В выгрузке</th><th>Компания</th><th>Кост-код</th>${caps()}</tr>${L.map((p, i) => `<tr><td class="n">${i + 1}</td><td><b>${mark(p.nm, p.as)}</b></td><td><b>${mark(p.as, p.nm)}</b></td><td>${esc(p.o)}</td><td class="t">${esc(p.c)}</td>${eats(p)}</tr>`).join('')}</table></div></details>`;
  const hit = (p) => !S.q || key(p.nm + ' ' + p.o + ' ' + p.c).includes(key(S.q));
  const ctl = (x) => `<p class="ctl ${x.ctl.diff ? 'differ' : 'ok'}">${x.ctl.diff ? '! ' : '✓ '}Контроль по приёмам: ${Export.ctlText(x)}</p>`;
  /* общий итог контроля под числами */
  function ctlSum(C) {
    const bad = C.filter((x) => x.ctl.diff),
      sum = (f) => C.reduce((a, x) => a + f(x.ctl), 0),
      twice = sum((c) => c.twice),
      fresh = sum((c) => c.fresh.length);
    return `<p class="ctl ${bad.length ? 'differ' : 'ok'}"><b>${bad.length ? `! Контроль не сходится за ${bad.length} из ${C.length} дней.` : '✓ Контроль сходится.'}</b> Приёмов в наших отчётах: ${sum((c) => c.was)}, сейчас в выгрузке: ${sum((c) => c.now)}, разница: ${sum((c) => c.gone)}. Пропало: ${sum((c) => c.seen)}${twice ? `, повторов: ${twice}` : ''}${fresh ? `, появилось: ${fresh}` : ''}.</p>`;
  }
  function dayBox(x) {
    const L = x.lost.filter(hit),
      T = x.twin.filter((p) => hit(p) || hit({ ...p, nm: p.as })),
      E = x.extra;
    if (S.q && !L.length && !T.length) return '';
    return `<article class="box"><header><h2>${long(x.d)}</h2><p>${x.lost.length ? 'пропало: ' + people(x.lost.length) : 'все на месте'}. В нашем отчёте ${x.a}, в выгрузке ${x.b}${E.length ? `, из них лишних ${E.length}` : ''}${x.off.length ? `. Не сравнивается: ${x.off.map((m) => Core.NAMES[m]).join(', ')}` : ''}</p>${ctl(x)}</header>${
      L.length ? `<div class="sc"><table>${HEAD()}${rows(L, true)}${S.q ? '' : `<tr class="tot"><td></td><td colspan="4">Всего</td>${shown().map((m) => `<td>${x.sum[m]}</td>`).join('')}<td class="n">${x.sum.n}</td></tr>`}</table></div>` : ''
    }${T.length ? twins(T) : ''}${x.part.length && !S.q ? `<details open><summary>Человек в выгрузке есть, но пропал приём пищи: ${x.part.length}</summary><div class="sc"><table>${HEAD()}${rows(x.part)}</table></div></details>` : ''}${
      E.length && !S.q ? `<details><summary>Есть в выгрузке, но нет в нашем отчёте: ${E.length}</summary><ul>${E.map((p) => `<li>${esc(p.nm)}, ${esc(p.o)}${p.why ? `. У нас на листе «${esc(p.why)}»` : ''}</li>`).join('')}</ul></details>` : ''
    }</article>`;
  }
  function body() {
    const C = R.days.filter((x) => !x.skip);
    if (S.view === 'people') {
      const L = R.people.filter(hit);
      return L.length
        ? `<article class="box"><header><h2>Кто и сколько раз пропадал</h2><p>Красным: ${Core.OFTEN} дней и больше, таких ${R.people.filter((p) => p.often).length}</p><p class="key"><span><i class="l"></i>пропал</span><span><i class="f"></i>нашёлся</span><span><i></i>не питался</span></p></header><div class="sc"><table><tr><th class="n">№</th><th>ФИО</th><th>Компания, кост-код</th><th class="n">Пропал дней</th><th class="n">Подряд</th><th class="n">Питался дней</th><th class="n">Приёмов</th><th>По дням</th></tr>${L.map((p, i) => `<tr class="${p.often ? 'often' : ''}"><td class="n">${i + 1}</td><td><b>${esc(p.nm)}</b></td><td>${esc(p.o)}<small>${esc(p.c)}</small></td><td class="n"><b>${p.days.length}</b></td><td class="n">${p.run}</td><td class="n">${p.of}</td><td class="n">${p.n}</td><td><div class="trail" style="--c:${C.length}" aria-hidden="true">${C.map((x) => `<i class="${p.days.includes(x.d) ? 'l' : p.ate.includes(x.d) ? 'f' : ''}" title="${short(x.d)}: ${p.days.includes(x.d) ? 'пропал' : p.ate.includes(x.d) ? 'нашёлся' : 'не питался'}"></i>`).join('')}</div>${Export.runs(p.days)}</td></tr>`).join('')}</table></div></article>`
        : S.q ? '<div class="note inf">Никого не найдено</div>' : '<div class="note inf">Пропавших нет</div>';
    }
    if (S.view === 'firms') {
      const L = R.firms.filter((e) => !S.q || key(e.o).includes(key(S.q)));
      const top = Math.max(...L.map((e) => e.rec));
      return L.length ? `<article class="box"><header><h2>Из каких компаний</h2><p>Полоса показывает число пропаж за все дни</p></header><div class="sc"><table><tr><th class="n">№</th><th>Компания</th><th class="n">Людей</th><th class="n">Пропаж за все дни</th>${caps(' class="n"')}<th class="n">Приёмов</th></tr>${L.map((e, i) => `<tr><td class="n">${i + 1}</td><td><b>${esc(e.o)}</b><span class="meter" style="--h:${e.rec / top}"></span></td><td class="n"><b>${e.who}</b></td>${[e.rec, ...shown().map((m) => e[m]), e.n].map((v) => `<td class="n">${v}</td>`).join('')}</tr>`).join('')}</table></div></article>` : `<div class="note inf">${S.q ? 'Ничего не найдено' : 'Пропавших нет'}</div>`;
    }
    const D = S.day ? C.filter((x) => x.d === S.day) : C.filter((x) => x.lost.length || x.part.length || x.twin.length || x.ctl.diff || x.ctl.fresh.length);
    return D.map(dayBox).join('') || (S.q ? '<div class="note inf">Никого не найдено</div>' : '');
  }
  /* fresh — новый расчёт: столбики растут, числа набегают. При нажатии на день или вкладку меняется только таблица */
  function draw(fresh) {
    slots();
    if (fresh) notes();
    $('#res').className = fresh ? 'fresh' : '';
    if (!R) {
      $('#res').innerHTML = Object.keys(S.own).length || S.site.length ? `<div class="note inf">Теперь добавьте ${Object.keys(S.own).length ? 'выгрузку с корпоративного сайта во второй слот' : 'наши отчёты в первый слот'}.</div>` : '';
      return;
    }
    const C = R.days.filter((x) => !x.skip),
      n = C.reduce((a, x) => a + x.lost.length, 0),
      m = C.reduce((a, x) => a + x.sum.n, 0),
      part = C.reduce((a, x) => a + x.part.length, 0);
    if (!C.length) {
      $('#res').innerHTML = '<div class="note bad"><b>Сравнить нечего:</b> у наших отчётов и выгрузки нет ни одного общего дня.</div>';
      return;
    }
    const all = [...new Set([...R.days.map((x) => x.d), ...R.noFile])].sort(),
      max = Math.max(1, ...C.map((x) => x.lost.length)),
      mm = [...new Set(all.map((d) => d.slice(0, 7)))],
      many = mm.length > 1,
      months = mm.map((m) => `${NOM[+m.slice(5) - 1]} ${m.slice(0, 4)}`).join(', ');
    $('#res').innerHTML = `<section class="sum ${n ? '' : 'ok'}"><div class="hot"><strong>${n ? R.people.length : 0}</strong><span>${pl(R.people.length, 'человек пропал', 'человека пропали', 'человек пропало').replace(/^\d+ /, '')}</span></div><div><strong>${n}</strong><span>пропаж за все дни</span></div><div><strong>${m}</strong><span>приёмов пищи</span></div><div><strong>${C.filter((x) => x.lost.length).length} из ${C.length}</strong><span>дней с пропажами</span></div><button class="b main" id="dl">Скачать Excel</button>${n ? '<p>Пропажа: один человек не нашёлся в один день. Не нашёлся 10 дней, значит 10 пропаж.</p>' : ''}${ctlSum(C)}</section>${
      n ? '' : `<div class="allok"><svg viewBox="0 0 48 48" aria-hidden="true"><circle cx="24" cy="24" r="22" fill="currentColor" opacity=".18"/><path d="M13 25l8 8 15-17" fill="none" stroke="currentColor" stroke-width="5" stroke-linecap="round" stroke-linejoin="round"/></svg><div><b>Никто не пропал.</b> Все люди из нашего отчёта есть в выгрузке${part ? ', но у некоторых нет части приёмов пищи' : ''}.</div></div>`
    }
    <section class="chart"><header><h2>Пропало по дням, ${months}</h2><small>Нажмите на день, чтобы оставить только его</small></header><div class="days ${n ? '' : 'flat'}" role="group" aria-label="Дни" style="--c:${Math.max(all.length, 16)}">${all
      .map((d, i) => {
        const x = R.days.find((y) => y.d === d),
          lab = `<b>${many ? +d.slice(8) + '.' + d.slice(5, 7) : +d.slice(8)}</b>`;
        if (!x || x.skip) return `<div class="day none" style="--i:${i}" title="${long(d)}: ${S.no.own[d] ? 'файл не принят' : x ? 'нет в выгрузке' : 'нет нашего отчёта'}"><i>?</i><u></u>${lab}</div>`;
        return `<button class="day ${x.lost.length ? 'hot' : 'ok'}" data-d="${d}" aria-pressed="${S.day === d}" style="--i:${i};--h:${x.lost.length / max}" title="${long(d)}: ${x.lost.length ? 'пропало ' + x.lost.length : 'все на месте'}"><i>${x.lost.length || '✓'}</i><u></u>${lab}</button>`;
      })
      .join('')}</div></section>
    <div class="tabs"><div class="seg"><button class="b" data-v="days" aria-pressed="${S.view === 'days'}">По дням</button><button class="b" data-v="people" aria-pressed="${S.view === 'people'}">По людям</button><button class="b" data-v="firms" aria-pressed="${S.view === 'firms'}">По компаниям</button></div><input type="search" id="q" placeholder="Найти по имени, компании или кост-коду" aria-label="Поиск" value="${esc(S.q)}"></div><div id="body" class="in">${body()}</div>`;
    if (fresh) {
      Fx.count(document.querySelectorAll('.sum strong'));
      markDay({ days: C.length, lost: n ? R.people.length : 0, n });
      if (!n) cheer('Никто не пропал');
    }
  }

  /* ── события ── */
  document.addEventListener('click', async (e) => {
    const t = e.target.closest('button');
    if (!t) return;
    if (t.dataset.pick) $('#' + t.dataset.pick).click();
    else if (t.dataset.clear) {
      S[t.dataset.clear] = t.dataset.clear === 'own' ? {} : [];
      S.no[t.dataset.clear] = {};
      S.log = [];
      S.day = null;
      S.q = '';
      calc();
    } else if (t.dataset.rm) {
      if (t.dataset.rm === 'own') delete S.own[t.dataset.id];
      else S.site.splice(+t.dataset.id, 1);
      S.log = [];
      S.day = null;
      calc();
    } else if (t.dataset.d) {
      S.day = S.day === t.dataset.d ? null : t.dataset.d;
      S.view = 'days';
      draw();
      document.querySelector(`.day[data-d="${t.dataset.d}"]`).focus({ preventScroll: true });
    } else if (t.dataset.v) {
      S.view = t.dataset.v;
      if (S.view !== 'days') S.day = null;
      draw();
      document.querySelector(`[data-v="${S.view}"]`).focus({ preventScroll: true });
    } else if (t.id === 'dl') {
      t.disabled = true;
      t.textContent = 'Собираю…';
      let ok = true;
      try {
        await Export.save(R, { own: [...new Set(Object.values(S.own).map((o) => o.name))], site: S.site.map((f) => f.name) });
      } catch (x) {
        ok = false;
        S.log = [['bad', 'Excel не собрался: ' + x.message]];
        notes();
      }
      t.disabled = false;
      t.textContent = ok ? 'Готово ✓' : 'Скачать Excel';
      t.classList.toggle('done', ok);
      if (ok) cheer('Excel готов');
      setTimeout(() => (t.classList.remove('done'), (t.textContent = 'Скачать Excel')), 1800);
    }
  });
  document.addEventListener('input', (e) => {
    if (e.target.id !== 'q') return;
    S.q = e.target.value;
    $('#body').className = '';
    $('#body').innerHTML = body();
  });
  document.addEventListener('change', (e) => {
    const t = e.target;
    if (t.type === 'file') {
      add(t.id === 'f-site' ? 'site' : 'own', [...t.files]);
      t.value = '';
    }
  });
  /* бросить файлы можно в любое место страницы: выгрузка сама уйдёт во второй слот */
  let off;
  const lift = (on, s) => {
    document.body.classList.toggle('drag', on);
    document.querySelectorAll('.slot').forEach((x) => x.classList.toggle('over', on && x === s));
  };
  document.addEventListener('dragover', (e) => {
    e.preventDefault();
    if (![...e.dataTransfer.types].includes('Files')) return;
    clearTimeout(off);
    off = setTimeout(lift, 180, false);
    lift(true, e.target.closest?.('.slot'));
  });
  document.addEventListener('drop', async (e) => {
    e.preventDefault();
    clearTimeout(off);
    lift(false);
    const s = e.target.closest?.('.slot'),
      it = [...e.dataTransfer.items].map((x) => x.webkitGetAsEntry?.()).filter(Boolean),
      plain = [...e.dataTransfer.files];
    add(s?.dataset.slot || 'own', it.length ? (await Promise.all(it.map(walk))).flat() : plain);
  });
  draw(true);
})();

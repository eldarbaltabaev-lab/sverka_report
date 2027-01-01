/* Страница: два слота с файлами, замечания, результат по дням и по людям. Чтение и поиск — core.js, Excel — export.js */
(() => {
  const $ = (s) => document.querySelector(s),
    esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
  const { dmy, MEALS, key } = Core;
  const MON = ['января', 'февраля', 'марта', 'апреля', 'мая', 'июня', 'июля', 'августа', 'сентября', 'октября', 'ноября', 'декабря'];
  const long = (d) => `${+d.slice(8)} ${MON[+d.slice(5, 7) - 1]}`,
    short = (d) => d.slice(8) + '.' + d.slice(5, 7);
  const pl = (n, a, b, c) => `${n} ${n % 10 === 1 && n % 100 !== 11 ? a : n % 10 > 1 && n % 10 < 5 && (n % 100 < 12 || n % 100 > 14) ? b : c}`,
    people = (n) => pl(n, 'человек', 'человека', 'человек'),
    files = (n) => pl(n, 'файл', 'файла', 'файлов');

  /* own — наши дни: {день: {day, name, mt, rows, notes, bad, side}}, за день один файл.
     site — файлы выгрузки, take — дни, за которые отвечает каждый. no — дни, не принятые из-за двух файлов сразу: {own: {день: [файлы]}, site: …} */
  const S = { own: {}, site: [], no: { own: {}, site: {} }, log: [], view: 'days', day: null, q: '', busy: 0 };
  let R = null;

  /* ── загрузка: файлы накладываются на уже загруженные ── */
  async function add(slot, list) {
    const L = list.filter((f) => /\.xls[xm]?$/i.test(f.name) && !f.name.startsWith('~$')),
      other = list.length - L.length;
    if (!list.length || S.busy) return;
    S.log = [];
    const rec = [],
      moved = [],
      own = [],
      site = [];
    for (let i = 0; i < L.length; i++) {
      S.busy = `Читаю ${i + 1} из ${L.length}…`;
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
          if (C.length) site.push({ name: x.name, x, days: C });
          else S.log.push(['bad', `${f.name}: в выгрузке нет ни одной даты`]);
        } else {
          const D = Core.ours(x);
          if (!D.length) S.log.push(['bad', `${f.name}: не понятно, за какой день файл. Нужна дата в столбце Date или в имени файла.`]);
          else own.push({ name: x.name, D, days: D.map((o) => o.day), mt: x.mt, n: (d) => D.find((o) => o.day === d).rows });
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
      S.busy = 'Ответьте, заменить ли файлы';
      slots();
    }
    const yes = ask.length ? await askReplace(ask) : new Set(),
      keep = ask.filter((a) => !yes.has(a));
    S.busy = 0;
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
    window._R = R;
    draw();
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
    const put = (id, full, html) => {
      const e = $('#s-' + id);
      e.classList.toggle('full', full);
      e.querySelector('[data-st]').innerHTML = S.busy || html;
      e.querySelector('[data-clear]').hidden = !full;
      e.querySelectorAll('button').forEach((b) => (b.disabled = !!S.busy));
    };
    put('own', !!own.length, own.length ? `<b>${files(n)}</b>, ${pl(own.length, 'день', 'дня', 'дней')}: ${range(own)}${gap.length ? `<br>Нет файлов за: ${Export.runs(gap)}` : ''}${list('own', own.map((d) => [d, short(d), S.own[d].name]))}` : 'Перетащите файлы или папку сюда');
    put('site', !!S.site.length, S.site.length ? `<b>${files(S.site.length)}</b>: ${Export.runs([...new Set(S.site.flatMap((f) => [...f.take]))].sort())}, строк с людьми: ${S.site.reduce((a, f) => a + f.rows.filter((p) => f.take.has(p.day)).length, 0)}${list('site', S.site.map((f, i) => [i, Export.runs([...f.take].sort()), f.name]))}` : 'Перетащите файл сюда');
  }

  /* ── замечания: всё, что сайт прочитал не так, как ждёт человек ── */
  const ul = (L, max = 12) => `<ul>${L.slice(0, max).map((x) => `<li>${x}</li>`).join('')}</ul>${L.length > max ? `… и ещё ${L.length - max}` : ''}`;
  function notes() {
    const h = ['own', 'site'].filter((k) => Object.keys(S.no[k]).length).map((k) => `<div class="note bad denied" data-no="${k}">${noText(k)}</div>`);
    h.push(...S.log.map(([c, t]) => `<div class="note ${c}">${esc(t)}</div>`));
    const bad = [...Object.values(S.own), ...S.site].flatMap((f) => [...(f.notes || []), ...f.bad].map((x) => `<b>${esc(f.name)}, строка ${x.row}</b>${x.nm ? ': ' + esc(x.nm) : ''}, ${esc(x.why)}`));
    if (bad.length) h.push(`<div class="note"><b>Строки с неточностями: ${bad.length}.</b> Люди с неверной датой всё равно учтены в дне своего файла.${ul(bad)}</div>`);
    if (R) {
      if (R.noDate.length) h.push(`<div class="note bad"><b>В выгрузке нет даты у строк: ${R.noDate.length}.</b> Эти люди не участвуют в сравнении.${ul(R.noDate.map((p) => `строка ${p.row}: ${esc(p.nm)}`))}</div>`);
      const w = R.days.filter((x) => x.whole),
        sk = R.days.filter((x) => x.skip);
      if (w.length) h.push(`<div class="note bad"><b>В выгрузке нет ни одного человека за ${w.map((x) => long(x.d)).join(', ')}.</b> Все люди из нашего отчёта за эти дни попали в пропавшие.</div>`);
      if (sk.length) h.push(`<div class="note">Выгрузка не охватывает эти дни, они не сравнивались: ${sk.map((x) => short(x.d)).join(', ')}</div>`);
      if (R.noFile.length) h.push(`<div class="note">Нет нашего отчёта за дни, которые есть в выгрузке: ${R.noFile.map(short).join(', ')}. Эти дни не проверены.</div>`);
    }
    $('#notes').innerHTML = h.join('');
  }

  /* ── результат ── */
  const cell = (v) => `<td class="t">${v ? esc(v) : '<span class="no-t">—</span>'}</td>`,
    meals = (p) => MEALS.filter(([m]) => p[m]).length;
  const rows = (L, like) => L.map((p, i) => `<tr><td class="n">${i + 1}</td><td><b>${esc(p.nm)}</b>${like && p.like ? `<small>В выгрузке в те же секунды есть «${esc(p.like)}». Возможно, это он.</small>` : ''}</td><td>${esc(p.o)}</td><td>${esc(p.dep)}</td><td class="t">${esc(p.c)}</td>${cell(p.b)}${cell(p.l)}${cell(p.d)}<td class="n">${meals(p)}</td></tr>`).join('');
  const HEAD = '<tr><th class="n">№</th><th>ФИО</th><th>Компания</th><th>Департамент</th><th>Кост-код</th><th>Завтрак</th><th>Обед</th><th>Ужин</th><th class="n">Приёмов</th></tr>';
  const hit = (p) => !S.q || key(p.nm + ' ' + p.o + ' ' + p.c).includes(key(S.q));
  function dayBox(x) {
    const L = x.lost.filter(hit),
      E = x.extra;
    if (S.q && !L.length) return '';
    return `<article class="box"><header><h2>${long(x.d)}</h2><p>${x.lost.length ? 'пропало: ' + people(x.lost.length) : 'все на месте'}. В нашем отчёте ${x.a}, в выгрузке ${x.b}${E.length ? `, из них лишних ${E.length}` : ''}</p></header>${
      L.length ? `<div class="sc"><table>${HEAD}${rows(L, true)}${S.q ? '' : `<tr class="tot"><td></td><td colspan="4">Всего</td>${MEALS.map(([m]) => `<td>${x.sum[m]}</td>`).join('')}<td class="n">${x.sum.n}</td></tr>`}</table></div>` : ''
    }${x.part.length && !S.q ? `<details open><summary>Человек в выгрузке есть, но пропал приём пищи: ${x.part.length}</summary><div class="sc"><table>${HEAD}${rows(x.part)}</table></div></details>` : ''}${
      E.length && !S.q ? `<details><summary>Есть в выгрузке, но нет в нашем отчёте: ${E.length}</summary><ul>${E.map((p) => `<li>${esc(p.nm)}, ${esc(p.o)}${p.why ? `. У нас на листе «${esc(p.why)}»` : ''}</li>`).join('')}</ul></details>` : ''
    }</article>`;
  }
  function body() {
    const C = R.days.filter((x) => !x.skip);
    if (S.view === 'people') {
      const L = R.people.filter(hit);
      return L.length
        ? `<article class="box"><header><h2>Кто и сколько раз пропадал</h2><p>Красным: ${Core.OFTEN} дней и больше, таких ${R.people.filter((p) => p.often).length}</p></header><div class="sc"><table><tr><th class="n">№</th><th>ФИО</th><th>Компания</th><th>Кост-код</th><th class="n">Пропал дней</th><th class="n">Подряд</th><th class="n">Питался дней</th><th class="n">Приёмов</th><th>В какие дни</th></tr>${L.map((p, i) => `<tr class="${p.often ? 'often' : ''}"><td class="n">${i + 1}</td><td><b>${esc(p.nm)}</b></td><td>${esc(p.o)}</td><td class="t">${esc(p.c)}</td><td class="n"><b>${p.days.length}</b></td><td class="n">${p.run}</td><td class="n">${p.of}</td><td class="n">${p.n}</td><td>${Export.runs(p.days)}</td></tr>`).join('')}</table></div></article>`
        : '<div class="note inf">Никого не найдено</div>';
    }
    if (S.view === 'firms') {
      const L = R.firms.filter((e) => !S.q || key(e.o).includes(key(S.q)));
      return L.length ? `<article class="box"><div class="sc"><table><tr><th class="n">№</th><th>Компания</th><th class="n">Людей</th><th class="n">Пропаж за все дни</th><th class="n">Завтрак</th><th class="n">Обед</th><th class="n">Ужин</th><th class="n">Приёмов</th></tr>${L.map((e, i) => `<tr><td class="n">${i + 1}</td><td><b>${esc(e.o)}</b></td><td class="n"><b>${e.who}</b></td>${[e.rec, e.b, e.l, e.d, e.n].map((v) => `<td class="n">${v}</td>`).join('')}</tr>`).join('')}</table></div></article>` : '<div class="note inf">Ничего не найдено</div>';
    }
    const D = S.day ? C.filter((x) => x.d === S.day) : C.filter((x) => x.lost.length || x.part.length);
    return D.map(dayBox).join('') || '<div class="note inf">Никого не найдено</div>';
  }
  function draw() {
    slots();
    notes();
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
    const all = [...new Set([...R.days.map((x) => x.d), ...R.noFile])].sort();
    $('#res').innerHTML = `<section class="sum ${n ? '' : 'ok'}"><div class="hot"><strong>${n ? R.people.length : 0}</strong><span>${pl(R.people.length, 'человек пропал', 'человека пропали', 'человек пропало').replace(/^\d+ /, '')}</span></div><div><strong>${n}</strong><span>пропаж за все дни</span></div><div><strong>${m}</strong><span>приёмов пищи</span></div><div><strong>${C.filter((x) => x.lost.length).length} из ${C.length}</strong><span>дней с пропажами</span></div><button class="b main" id="dl">Скачать Excel</button>${n ? '<p>Пропажа: один человек не нашёлся в один день. Не нашёлся 10 дней, значит 10 пропаж.</p>' : ''}</section>${
      n ? '' : `<div class="note inf"><b>Никто не пропал.</b> Все люди из нашего отчёта есть в выгрузке${part ? ', но у некоторых нет части приёмов пищи' : ''}.</div>`
    }
    <div class="days" role="group" aria-label="Дни">${all
      .map((d) => {
        const x = R.days.find((y) => y.d === d);
        if (!x || x.skip) return `<div class="day none"><b>${short(d)}</b><i>${S.no.own[d] ? 'не принят' : x ? 'нет в выгрузке' : 'нет отчёта'}</i></div>`;
        return `<button class="day ${x.lost.length ? 'hot' : 'ok'}" data-d="${d}" aria-pressed="${S.day === d}" title="${long(d)}: ${x.lost.length ? 'пропало ' + x.lost.length : 'все на месте'}"><b>${short(d)}</b><i>${x.lost.length || '✓'}</i></button>`;
      })
      .join('')}</div>
    <div class="tabs"><button class="b" data-v="days" aria-pressed="${S.view === 'days'}">По дням</button><button class="b" data-v="people" aria-pressed="${S.view === 'people'}">По людям</button><button class="b" data-v="firms" aria-pressed="${S.view === 'firms'}">По компаниям</button><input type="search" id="q" placeholder="Найти по имени, компании или кост-коду" aria-label="Поиск" value="${esc(S.q)}"></div><div id="body">${body()}</div>`;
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
      document.querySelector(`.day[data-d="${t.dataset.d}"]`).focus();
    } else if (t.dataset.v) {
      S.view = t.dataset.v;
      if (S.view !== 'days') S.day = null;
      draw();
    } else if (t.id === 'dl') {
      t.disabled = true;
      t.textContent = 'Собираю…';
      try {
        await Export.save(R, { own: [...new Set(Object.values(S.own).map((o) => o.name))], site: S.site.map((f) => f.name) });
      } catch (x) {
        S.log = [['bad', 'Excel не собрался: ' + x.message]];
        notes();
      }
      t.disabled = false;
      t.textContent = 'Скачать Excel';
    }
  });
  document.addEventListener('input', (e) => {
    if (e.target.id !== 'q') return;
    S.q = e.target.value;
    $('#body').innerHTML = body();
  });
  document.addEventListener('change', (e) => {
    const t = e.target;
    if (t.type === 'file') {
      add(t.id === 'f-site' ? 'site' : 'own', [...t.files]);
      t.value = '';
    }
  });
  ['dragover', 'drop', 'dragleave'].forEach((v) =>
    document.addEventListener(v, async (e) => {
      const s = e.target.closest?.('.slot');
      if (v !== 'dragleave') e.preventDefault();
      document.querySelectorAll('.slot').forEach((x) => x.classList.toggle('over', v === 'dragover' && x === s));
      if (v !== 'drop' || !s) return;
      const it = [...e.dataTransfer.items].map((x) => x.webkitGetAsEntry?.()).filter(Boolean),
        plain = [...e.dataTransfer.files];
      add(s.dataset.slot, it.length ? (await Promise.all(it.map(walk))).flat() : plain);
    }),
  );
  draw();
})();

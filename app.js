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

  /* own — дни наших файлов {day, name, mt, rows, notes, bad, side}; site — файлы выгрузки; pick — какой из двух файлов за день взять */
  const S = { own: [], site: [], pick: {}, log: [], view: 'days', day: null, q: '', busy: 0 };
  let R = null;

  /* ── загрузка ── */
  async function add(slot, list) {
    const L = list.filter((f) => /\.xls[xm]?$/i.test(f.name) && !f.name.startsWith('~$')),
      other = list.length - L.length;
    if (!list.length || S.busy) return;
    S.log = [];
    const rec = [],
      old = [],
      moved = [];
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
          const hit = S.site.filter((y) => y.days.some((d) => x.days.includes(d)));
          if (hit.length) old.push(...hit.map((y) => y.name));
          S.site = [...S.site.filter((y) => !hit.includes(y)), x];
        } else {
          const D = Core.ours(x);
          if (!D.length) S.log.push(['bad', `${f.name}: не понятно, за какой день файл. Нужна дата в столбце Date или в имени файла.`]);
          D.forEach((o) => {
            const j = S.own.findIndex((y) => y.name === o.name && y.day === o.day);
            j < 0 ? S.own.push(o) : S.own.splice(j, 1, o);
          });
        }
      } catch (e) {
        S.log.push(['bad', `${f.name}: ${/таблиц|столбц/.test(e.message) ? e.message : 'файл не открывается (' + e.message + ')'}`]);
      }
    }
    if (moved.length) S.log.push(['', `Похоже на выгрузку с сайта, поэтому положено во второй слот: ${moved.join(', ')}`]);
    if (old.length) S.log.push(['', `Прежняя выгрузка за эти же дни заменена новой: ${old.join(', ')}`]);
    if (rec.length) S.log.push(['inf', `Файлы Record здесь не нужны, пропущены: ${rec.length}`]);
    if (other) S.log.push(['inf', `Не Excel, пропущены: ${other}`]);
    S.busy = 0;
    S.day = null;
    calc();
  }
  /* файлы из перетащенной папки */
  const walk = async (e) => {
    if (e.isFile) return [await new Promise((ok, no) => e.file(ok, no))];
    const rd = e.createReader(),
      out = [];
    for (let part; (part = await new Promise((ok, no) => rd.readEntries(ok, no))).length; ) for (const x of part) out.push(...(await walk(x)));
    return out;
  };

  /* ── расчёт ── */
  const byDay = () => {
    const m = {};
    S.own.forEach((o) => (m[o.day] = m[o.day] || []).push(o));
    for (const d in m) m[d].sort((a, b) => (b.mt || 0) - (a.mt || 0));
    return m;
  };
  function calc() {
    const m = byDay(),
      days = {};
    for (const d in m) days[d] = m[d].find((o) => o.name === S.pick[d]) || m[d][0];
    R = S.own.length && S.site.length ? Core.compare(days, S.site) : null;
    window._R = R;
    draw();
  }

  /* ── слоты ── */
  const range = (D) => (D.length ? (D.length === 1 ? dmy(D[0]) : `с ${short(D[0])} по ${dmy(D[D.length - 1])}`) : '');
  function slots() {
    const own = [...new Set(S.own.map((o) => o.day))].sort(),
      n = new Set(S.own.map((o) => o.name)).size;
    const put = (id, full, html) => {
      const e = $('#s-' + id);
      e.classList.toggle('full', full);
      e.querySelector('[data-st]').innerHTML = S.busy || html;
      e.querySelector('[data-clear]').hidden = !full;
      e.querySelectorAll('button').forEach((b) => (b.disabled = !!S.busy));
    };
    put('own', !!S.own.length, S.own.length ? `<b>${files(n)}</b>, ${pl(own.length, 'день', 'дня', 'дней')}: ${range(own)}` : 'Перетащите файлы или папку сюда');
    const sd = [...new Set(S.site.flatMap((f) => f.days))].sort();
    put('site', !!S.site.length, S.site.length ? S.site.map((f) => `<b>${esc(f.name)}</b><br>${f.from ? (f.from === f.to ? 'за ' + dmy(f.from) : `с ${short(f.from)} по ${dmy(f.to)}`) : range(f.days)}, строк с людьми: ${f.rows.length}`).join('<br>') : 'Перетащите файл сюда');
    return sd;
  }

  /* ── замечания: всё, что сайт прочитал не так, как ждёт человек ── */
  const ul = (L, max = 12) => `<ul>${L.slice(0, max).map((x) => `<li>${x}</li>`).join('')}</ul>${L.length > max ? `… и ещё ${L.length - max}` : ''}`;
  function notes() {
    const h = S.log.map(([c, t]) => `<div class="note ${c}">${esc(t)}</div>`),
      m = byDay(),
      dbl = Object.keys(m).filter((d) => m[d].length > 1).sort();
    if (dbl.length)
      h.push(
        `<div class="note"><b>За один день несколько наших файлов.</b> Взят тот, что сохранён позже. Можно выбрать другой:<ul>${dbl
          .map((d) => `<li>${long(d)}: <select data-day="${d}" aria-label="Файл за ${long(d)}">${m[d].map((o) => `<option ${(S.pick[d] || m[d][0].name) === o.name ? 'selected' : ''} value="${esc(o.name)}">${esc(o.name)} (людей ${o.rows.length})</option>`).join('')}</select></li>`)
          .join('')}</ul></div>`,
      );
    const bad = [...S.own, ...S.site].flatMap((f) => [...(f.notes || []), ...f.bad].map((x) => `<b>${esc(f.name)}, строка ${x.row}</b>${x.nm ? ': ' + esc(x.nm) : ''}, ${esc(x.why)}`));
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
      return L.length ? `<article class="box"><div class="sc"><table><tr><th class="n">№</th><th>Компания</th><th class="n">Людей</th><th class="n">Записей по дням</th><th class="n">Завтрак</th><th class="n">Обед</th><th class="n">Ужин</th><th class="n">Приёмов</th></tr>${L.map((e, i) => `<tr><td class="n">${i + 1}</td><td><b>${esc(e.o)}</b></td><td class="n"><b>${e.who}</b></td>${[e.rec, e.b, e.l, e.d, e.n].map((v) => `<td class="n">${v}</td>`).join('')}</tr>`).join('')}</table></div></article>` : '<div class="note inf">Ничего не найдено</div>';
    }
    const D = S.day ? C.filter((x) => x.d === S.day) : C.filter((x) => x.lost.length || x.part.length);
    return D.map(dayBox).join('') || '<div class="note inf">Никого не найдено</div>';
  }
  function draw() {
    slots();
    notes();
    if (!R) {
      $('#res').innerHTML = S.own.length || S.site.length ? `<div class="note inf">Теперь добавьте ${S.own.length ? 'выгрузку с корпоративного сайта во второй слот' : 'наши отчёты в первый слот'}.</div>` : '';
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
    $('#res').innerHTML = `<section class="sum ${n ? '' : 'ok'}"><div class="hot"><strong>${n ? R.people.length : 0}</strong><span>${pl(R.people.length, 'человек пропал', 'человека пропали', 'человек пропало').replace(/^\d+ /, '')}</span></div><div><strong>${n}</strong><span>записей по дням</span></div><div><strong>${m}</strong><span>приёмов пищи</span></div><div><strong>${C.filter((x) => x.lost.length).length} из ${C.length}</strong><span>дней с пропажами</span></div><button class="b main" id="dl">Скачать Excel</button></section>${
      n ? '' : `<div class="note inf"><b>Никто не пропал.</b> Все люди из нашего отчёта есть в выгрузке${part ? ', но у некоторых нет части приёмов пищи' : ''}.</div>`
    }
    <div class="days" role="group" aria-label="Дни">${all
      .map((d) => {
        const x = R.days.find((y) => y.d === d);
        if (!x || x.skip) return `<div class="day none"><b>${short(d)}</b><i>${x ? 'нет в выгрузке' : 'нет отчёта'}</i></div>`;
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
      S[t.dataset.clear] = [];
      if (t.dataset.clear === 'own') S.pick = {};
      S.log = [];
      S.day = null;
      S.q = '';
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
        await Export.save(R, { own: [...new Set(S.own.map((o) => o.name))], site: S.site.map((f) => f.name) });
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
    if (t.dataset.day) {
      S.pick[t.dataset.day] = t.value;
      calc();
    } else if (t.type === 'file') {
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

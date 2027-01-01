/* Эффекты: «сканер» двух списков в шапке, бегущие числа, тема. На расчёт не влияют; если в системе выключена анимация
   или эффекты выключены в общей шапке, всё стоит на месте. Цвета сканера и вид луча — переменные --sc-* (style.css, suite.css). */
window.Fx = (() => {
  const still = matchMedia('(prefers-reduced-motion: reduce)'),
    calm = () => still.matches || window.SUITE?.fx === false,
    root = document.documentElement;

  /* ── тема ── */
  document.querySelector('#theme').addEventListener('click', () => {
    const t = root.dataset.theme === 'dark' ? 'light' : 'dark';
    root.dataset.theme = t;
    try {
      localStorage.setItem('sverka-theme', t);
    } catch {}
  });

  /* ── два списка: полоса идёт вниз и сверяет строки. Нашёлся — линия к соседу, пропал — строка краснеет, справа пусто ── */
  const cv = document.querySelector('#scan'),
    g = cv.getContext('2d'),
    STEP = 19;
  let W = 0,
    H = 0,
    rows = [],
    y = 0,
    hold = 0,
    last = 0,
    seen = true,
    fast = false,
    raf = 0,
    C = {};
  /* цвета и вид луча берём из стилей страницы: их меняют тема и стиль общей шапки */
  const look = () => {
    const s = getComputedStyle(cv);
    for (const k of ['idle', 'ok', 'lost', 'glow', 'head', 'paper', 'edge', 'line']) C[k] = s.getPropertyValue('--sc-' + k).trim();
    C.pad = C.paper === 'none' ? 0 : 12;
  };
  const deal = () => {
    rows = Array.from({ length: Math.ceil(H / STEP) + 1 }, (_, i) => ({ y: i * STEP + 12, a: 0.45 + Math.random() * 0.55, b: 0.2 + Math.random() * 0.3, lost: i > 0 && Math.random() < 0.2 }));
    if (!rows.slice(1, -2).some((r) => r.lost) && rows[3]) rows[3].lost = true;
  };
  const bar = (x, yy, w, c, a) => {
    g.globalAlpha = a;
    g.fillStyle = c;
    g.beginPath();
    g.roundRect(x, yy, w, 6, 3);
    g.fill();
  };
  const paint = () => {
    g.clearRect(0, 0, W, H);
    const sheet = C.pad > 0,
      col = W * 0.34 - C.pad / 2,
      R0 = W - col - C.pad,
      end = col + 2 * C.pad;
    if (sheet) {
      g.globalAlpha = 1;
      g.fillStyle = C.paper;
      g.strokeStyle = C.edge;
      g.lineWidth = 1.4;
      for (const x of [0.7, W - end + 0.7]) {
        g.beginPath();
        g.roundRect(x, 0.7, end - 1.4, H - 1.4, C.line === 'ruler' ? 1 : 7);
        g.fill();
        g.stroke();
      }
    }
    for (const r of rows) {
      if (sheet && r.y > H - 14) break;
      const k = Math.max(0, Math.min(1, (y - r.y) / 26)),
        c = k ? (r.lost ? C.lost : C.ok) : C.idle,
        al = k ? 0.35 + 0.6 * k : sheet ? 0.5 : 0.22,
        dx = r.lost ? -6 * k : 0,
        w1 = col * (sheet ? 0.56 : 0.62) * r.a,
        w2 = col * r.b * (sheet ? 0.72 : 0.9);
      bar(C.pad + dx, r.y, w1, c, al);
      bar(C.pad + dx + w1 + 7, r.y, w2, c, al * 0.55);
      if (!r.lost) {
        bar(R0, r.y, w1, c, al);
        bar(R0 + w1 + 7, r.y, w2, c, al * 0.55);
        if (k) {
          const x0 = sheet ? end + 5 : w1 + w2 + 18,
            x1 = sheet ? W - end - 5 : R0 - 10;
          g.globalAlpha = (sheet ? 0.6 : 0.34) * k;
          g.fillStyle = c;
          g.fillRect(x0, r.y + 2.5, (x1 - x0) * k, 1);
        }
      } else if (k) {
        g.globalAlpha = 0.5 * k;
        g.strokeStyle = c;
        g.lineWidth = 1;
        g.setLineDash([4, 4]);
        g.strokeRect(R0 + 0.5, r.y - 1.5, w1 + w2 + 7, 9);
        g.setLineDash([]);
      }
    }
    if (y < H + 30 && !calm()) {
      const q = g.createLinearGradient(0, y - 46, 0, y);
      q.addColorStop(0, C.glow + '00');
      q.addColorStop(1, C.glow + '42');
      g.globalAlpha = 1;
      g.fillStyle = q;
      g.fillRect(0, y - 46, W, 46);
      ray();
    }
    g.globalAlpha = 1;
  };
  /* луч: обычная полоса, линейка с делениями («Строгий»), волна («Море»), северное сияние («Аврора») */
  const ray = () => {
    g.globalAlpha = 0.9;
    g.fillStyle = g.strokeStyle = C.head;
    if (C.line === 'wave') {
      g.lineWidth = 2.5;
      g.beginPath();
      for (let x = 0; x <= W; x += 6) g.lineTo(x, y + 2.6 * Math.sin(x / 11 + y / 9));
      g.stroke();
    } else if (C.line === 'aurora') {
      const q = g.createLinearGradient(0, 0, W, 0);
      ['#2dd4bf00', '#2dd4bf', '#a78bfa', '#f472b6', '#f472b600'].forEach((c, i) => q.addColorStop(i / 4, c));
      g.fillStyle = q;
      g.shadowColor = '#a78bfa';
      g.shadowBlur = 12;
      g.fillRect(0, y - 1, W, 3);
      g.shadowBlur = 0;
    } else {
      g.fillRect(0, y, W, 1.5);
      if (C.line === 'ruler') for (let x = 0; x <= W; x += 8) g.fillRect(x, y - (x % 40 ? 4 : 8), 1, x % 40 ? 4 : 8);
    }
  };
  const tick = (t) => {
    raf = 0;
    const dt = Math.min(50, t - last);
    last = t;
    if (y < H + 40) y += (dt / 1000) * (fast ? 420 : 62);
    else if ((hold += dt) > (fast ? 120 : 2200)) {
      hold = 0;
      y = -20;
      deal();
    }
    paint();
    go();
  };
  const go = () => {
    if (!raf && seen && !document.hidden && !calm() && W) raf = requestAnimationFrame(tick);
  };
  const fit = () => {
    const b = cv.getBoundingClientRect(),
      d = Math.min(2, devicePixelRatio || 1);
    if (!b.width) return (W = 0);
    look();
    /* размер без учёта transform: на узком экране картинка уменьшена целиком */
    const grow = Math.abs(cv.offsetHeight - H) > STEP || !rows.length;
    W = cv.offsetWidth;
    H = cv.offsetHeight;
    cv.width = W * d;
    cv.height = H * d;
    g.setTransform(d, 0, 0, d, 0, 0);
    if (grow) deal();
    if (calm()) y = H + 99;
    paint();
    go();
  };
  new ResizeObserver(fit).observe(cv);
  new IntersectionObserver(([e]) => ((seen = e.isIntersecting), go())).observe(cv);
  document.addEventListener('visibilitychange', go);
  still.addEventListener('change', fit);
  /* сменили стиль, тему или выключили эффекты в общей шапке */
  const tint = document.querySelector('meta[name=theme-color]');
  const dress = () => {
    fit();
    const s = window.SUITE && getComputedStyle(root).getPropertyValue('--s-solid').trim();
    if (s) tint.content = s;
  };
  document.addEventListener('suite:change', dress);
  new MutationObserver(dress).observe(root, { attributes: true, attributeFilter: ['data-theme'] });
  dress();

  /* ── число набегает от нуля ── */
  const count = (L) => {
    if (calm()) return;
    L.forEach((e) => {
      const n = +e.textContent;
      if (!(n > 3)) return;
      const t0 = performance.now(),
        ms = 650;
      const f = (t) => {
        const k = Math.min(1, (t - t0) / ms);
        e.textContent = k < 1 ? Math.round(n * (1 - (1 - k) ** 4)) : n;
        if (k < 1) requestAnimationFrame(f);
      };
      f(t0);
      /* вкладка ушла в фон и кадры не идут: число всё равно верное */
      setTimeout(() => (e.textContent = n), ms + 200);
    });
  };
  return { count, busy: (v) => ((fast = v), go()) };
})();

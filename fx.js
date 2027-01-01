/* Эффекты: «сканер» двух списков в шапке, бегущие числа, тема. На расчёт не влияют; если в системе выключена анимация, всё стоит на месте. */
window.Fx = (() => {
  const still = matchMedia('(prefers-reduced-motion: reduce)'),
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
    raf = 0;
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
    const col = W * 0.34,
      R0 = W - col;
    for (const r of rows) {
      const k = Math.max(0, Math.min(1, (y - r.y) / 26)),
        c = k ? (r.lost ? '#ff8674' : '#7fe9bd') : '#bfe3d5',
        al = k ? 0.35 + 0.6 * k : 0.22,
        dx = r.lost ? -6 * k : 0,
        w1 = col * 0.62 * r.a,
        w2 = col * r.b * 0.9;
      bar(dx, r.y, w1, c, al);
      bar(dx + w1 + 7, r.y, w2, c, al * 0.55);
      if (!r.lost) {
        bar(R0, r.y, w1, c, al);
        bar(R0 + w1 + 7, r.y, w2, c, al * 0.55);
        if (k) {
          const x0 = w1 + w2 + 18,
            x1 = R0 - 10;
          g.globalAlpha = 0.34 * k;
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
    if (y < H + 30 && !still.matches) {
      const q = g.createLinearGradient(0, y - 46, 0, y);
      q.addColorStop(0, 'rgba(127,233,189,0)');
      q.addColorStop(1, 'rgba(127,233,189,.26)');
      g.globalAlpha = 1;
      g.fillStyle = q;
      g.fillRect(0, y - 46, W, 46);
      g.fillStyle = '#b9ffe0';
      g.globalAlpha = 0.85;
      g.fillRect(0, y, W, 1.5);
    }
    g.globalAlpha = 1;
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
    if (!raf && seen && !document.hidden && !still.matches && W) raf = requestAnimationFrame(tick);
  };
  const fit = () => {
    const b = cv.getBoundingClientRect(),
      d = Math.min(2, devicePixelRatio || 1);
    if (!b.width) return (W = 0);
    const grow = Math.abs(b.height - H) > STEP || !rows.length;
    W = b.width;
    H = b.height;
    cv.width = W * d;
    cv.height = H * d;
    g.setTransform(d, 0, 0, d, 0, 0);
    if (grow) deal();
    if (still.matches) y = H + 99;
    paint();
    go();
  };
  new ResizeObserver(fit).observe(cv);
  new IntersectionObserver(([e]) => ((seen = e.isIntersecting), go())).observe(cv);
  document.addEventListener('visibilitychange', go);
  still.addEventListener('change', fit);

  /* ── число набегает от нуля ── */
  const count = (L) => {
    if (still.matches) return;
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

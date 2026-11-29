/* 29 nov 2026: transición con efecto al pasar a «Entrenadores», a la app («Clientes», demos) y al volver a «Inicio».
   Un círculo turquesa y otro oscuro crecen desde el botón pulsado, aparece el logo con dos ondas y se cambia de página.
   En la página de destino, html.tbt-in (puesto en el <head>) muestra el logo y se desvanece (estilos en css/site.css).
   Solo transform y opacity. Sin animación si el sistema pide movimiento reducido. */
(function () {
  var d = document, h = d.documentElement, KEY = 'tbTr';
  var en = h.lang === 'en';
  var rm = window.matchMedia && matchMedia('(prefers-reduced-motion: reduce)').matches;
  try { sessionStorage.removeItem(KEY); } catch (e) {}
  if (h.classList.contains('tbt-in')) setTimeout(function () { h.classList.remove('tbt-in'); }, 1000);

  var LBL = {
    coach: en ? 'For trainers' : 'Para entrenadores',
    client: 'Team Biscuit',
    demo: 'Demo',
    home: 'Tactical Biscuit'
  };
  function kind(a) {
    if (a.target || a.hasAttribute('download') || a.origin !== location.origin || a.closest('.lang, .nav-lang')) return null;
    var p = a.pathname;
    if (p === location.pathname) return null;
    if (/\/app\/(demo|entrenadores)\.html$/.test(p)) return 'demo';
    if (/\/app\/(index\.html)?$/.test(p)) return 'client';
    if (/\/(entrenadores|trainers)\.html$/.test(p)) return 'coach';
    if (/^\/(en\/)?(index\.html)?$/.test(p)) return 'home';
    return null;
  }
  var logo = (d.querySelector('.brand img') || {}).src || '';
  logo = logo.replace(/logo-s\.jpg$/, 'logo-m.jpg');
  if (logo) { var pre = new Image(); pre.src = logo; }

  var busy = false, ov = null;
  function go(a, k, x, y) {
    busy = true;
    var W = innerWidth, H = innerHeight;
    var r = Math.hypot(Math.max(x, W - x), Math.max(y, H - y));
    var s = (2 * r) / 100 + 0.2;
    ov = d.createElement('div');
    ov.className = 'tbt tbt-' + k;
    ov.setAttribute('aria-hidden', 'true');
    ov.innerHTML = '<span class="tbt-d d1"></span><span class="tbt-d d2"></span>' +
      '<div class="tbt-m"><span class="tbt-w"></span><span class="tbt-w w2"></span>' +
      '<img class="tbt-logo" alt="" src="' + logo + '"><b class="tbt-l">' + LBL[k] + '</b></div>';
    [].forEach.call(ov.querySelectorAll('.tbt-d'), function (c) {
      c.style.left = x + 'px'; c.style.top = y + 'px'; c.style.setProperty('--s', s.toFixed(2));
    });
    d.body.appendChild(ov);
    try {
      sessionStorage.setItem(KEY, JSON.stringify({ k: k, l: LBL[k], at: Date.now() }));
      if (k === 'home') sessionStorage.setItem('tbIntro', '1'); // no repetir la entrada larga de la portada
    } catch (e) {}
    var href = a.href;
    setTimeout(function () { location.href = href; }, 640);
  }

  d.addEventListener('click', function (e) {
    if (rm || busy || e.defaultPrevented || e.button || e.metaKey || e.ctrlKey || e.shiftKey || e.altKey) return;
    var a = e.target.closest && e.target.closest('a[href]');
    if (!a) return;
    var k = kind(a);
    if (!k) return;
    e.preventDefault();
    var b = a.getBoundingClientRect();
    var x = e.clientX || b.left + b.width / 2, y = e.clientY || b.top + b.height / 2;
    go(a, k, x, y);
  });

  // Al volver con el botón «atrás» el navegador puede restaurar la página tal cual: quitar la capa
  addEventListener('pageshow', function (e) {
    if (!e.persisted) return;
    busy = false; h.classList.remove('tbt-in');
    if (ov) { ov.remove(); ov = null; }
  });
})();

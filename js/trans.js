/* Transiciones de la web (29-30 nov 2026). Solo transform y opacity; nada si el sistema pide movimiento reducido.
   1. Ir a «Entrenadores», a la app («Clientes», demos) o volver a «Inicio»: dos círculos crecen desde el botón,
      aparece el logo con dos ondas y su nombre, y la página nueva se descubre (html.tbt-in, puesto en el <head>).
   2. Cualquier otro cambio de página (idioma, legales, 404…): fundido suave con la cabecera quieta
      (View Transitions entre documentos donde el navegador las tiene; si no, fundido propio con html.tbt-fade).
      Al cambiar de idioma se vuelve al mismo punto de la página.
   3. Desplegables (servicios, preguntas): el contenido entra y sale con movimiento.
   Estilos en css/site.css. */
(function () {
  var d = document, h = d.documentElement, KEY = 'tbTr', POS = 'tbPos';
  var en = h.lang === 'en';
  var rm = window.matchMedia && matchMedia('(prefers-reduced-motion: reduce)').matches;
  var VT = 'onpagereveal' in window && window.CSS && CSS.supports && CSS.supports('view-transition-name: a');
  try { sessionStorage.removeItem(KEY); } catch (e) {}
  // 31 dic: el año del pie se pone solo (© 2027 desde el 1 de enero, sin volver a generar la web)
  d.querySelectorAll('.site-foot span').forEach(function (s) { s.textContent = s.textContent.replace(/© \d{4}/, '© ' + Math.max(2026, new Date().getFullYear())); });
  ['tbt-in', 'tbt-fade'].forEach(function (c) { if (h.classList.contains(c)) setTimeout(function () { h.classList.remove(c); }, 1000); });

  // Volver al mismo punto tras cambiar de idioma
  try {
    var ps = JSON.parse(sessionStorage.getItem(POS) || 'null');
    sessionStorage.removeItem(POS);
    if (ps && Date.now() - ps.at < 8000 && !location.hash) {
      var go2 = function () {
        var el = ps.id && d.getElementById(ps.id), y;
        if (el) y = el.getBoundingClientRect().top + scrollY + ps.off;
        else y = ps.r * (h.scrollHeight - innerHeight);
        if (y > 0) scrollTo({ top: y, behavior: 'instant' });
      };
      if (d.readyState === 'loading') d.addEventListener('DOMContentLoaded', go2); else go2();
      // Las fuentes e imágenes pueden mover la página al cargar: recolocar hasta que el usuario toque
      var stop = false, quit = function () { stop = true; };
      ['wheel', 'touchstart', 'keydown'].forEach(function (ev) { addEventListener(ev, quit, { once: true, passive: true }); });
      var again = function () { if (!stop) go2(); };
      if (d.fonts && d.fonts.ready) d.fonts.ready.then(again);
      addEventListener('load', again);
      setTimeout(again, 600); setTimeout(function () { again(); stop = true; }, 1500);
    }
  } catch (e) {}
  function savePos() {
    var best = null, ids = d.querySelectorAll('main [id], main[id]');
    for (var i = 0; i < ids.length; i++) { if (ids[i].getBoundingClientRect().top <= 90) best = ids[i]; }
    var max = Math.max(1, h.scrollHeight - innerHeight);
    try {
      sessionStorage.setItem(POS, JSON.stringify({
        id: best ? best.id : '', off: best ? -best.getBoundingClientRect().top : 0,
        r: scrollY / max, at: Date.now()
      }));
    } catch (e) {}
  }

  var LBL = {
    coach: en ? 'For professionals' : 'Para profesionales',
    client: 'Team Biscuit',
    demo: 'Demo',
    home: 'Tactical Biscuit'
  };
  function kind(a) {
    if (a.target || a.hasAttribute('download') || a.origin !== location.origin) return null;
    var p = a.pathname;
    if (a.closest('.lang, .nav-lang')) return p === location.pathname ? null : 'lang';
    if (p === location.pathname) return null;
    if (/\/app\/(demo|entrenadores)\.html$/.test(p)) return 'demo';
    if (/\/app\/(index\.html)?$/.test(p)) return 'client';
    if (/\/app\//.test(p)) return null;
    if (/\/(entrenadores|trainers)\.html$/.test(p)) return 'coach';
    if (/^\/(en\/)?(index\.html)?$/.test(p)) return 'home';
    if (/(\.html|\/)$/.test(p)) return 'page';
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
  // Fundido propio para navegadores sin View Transitions entre páginas
  function fade(a) {
    busy = true;
    try { sessionStorage.setItem(KEY, JSON.stringify({ k: 'fade', at: Date.now() })); } catch (e) {}
    h.classList.add('tbt-out');
    var href = a.href;
    setTimeout(function () { location.href = href; }, 200);
  }

  d.addEventListener('click', function (e) {
    if (rm || busy || e.defaultPrevented || e.button || e.metaKey || e.ctrlKey || e.shiftKey || e.altKey) return;
    var a = e.target.closest && e.target.closest('a[href]');
    if (!a) return;
    var k = kind(a);
    if (!k) return;
    if (k === 'lang') savePos();
    if (k === 'lang' || k === 'page') {
      if (VT) return; // el navegador hace el fundido (css: @view-transition)
      e.preventDefault(); fade(a); return;
    }
    e.preventDefault();
    var b = a.getBoundingClientRect();
    var x = e.clientX || b.left + b.width / 2, y = e.clientY || b.top + b.height / 2;
    go(a, k, x, y);
  });
  // Con la transición propia (círculos) no hace falta además el fundido del navegador
  addEventListener('pageswap', function (e) { if (ov && e.viewTransition) e.viewTransition.skipTransition(); });

  // Al volver con el botón «atrás» el navegador puede restaurar la página tal cual: quitar la capa
  addEventListener('pageshow', function (e) {
    if (!e.persisted) return;
    busy = false; h.classList.remove('tbt-in', 'tbt-out', 'tbt-fade');
    if (ov) { ov.remove(); ov = null; }
  });

  // Desplegables (<details>): el contenido entra y sale con movimiento en vez de aparecer de golpe
  if (!rm && Element.prototype.animate) {
    d.addEventListener('click', function (e) {
      var s = e.target.closest && e.target.closest('summary');
      if (!s || e.defaultPrevented) return;
      var det = s.parentElement;
      if (!det || det.tagName !== 'DETAILS') return;
      if (det._tbAnim) { e.preventDefault(); return; }
      var kids = [].filter.call(det.children, function (c) { return c !== s; });
      if (det.open) {
        e.preventDefault();
        det._tbAnim = true;
        var an = kids.map(function (c) {
          return c.animate([{ opacity: 1, transform: 'none' }, { opacity: 0, transform: 'translateY(-6px)' }], { duration: 160, easing: 'ease-in', fill: 'forwards' });
        });
        var fin = function () { det.open = false; an.forEach(function (x) { x.cancel(); }); det._tbAnim = false; };
        if (an.length) an[0].onfinish = fin; else fin();
      } else {
        requestAnimationFrame(function () {
          kids.forEach(function (c, i) {
            c.animate([{ opacity: 0, transform: 'translateY(-8px)' }, { opacity: 1, transform: 'none' }], { duration: 300, delay: i * 40, easing: 'cubic-bezier(.2,.8,.2,1)', fill: 'backwards' });
          });
        });
      }
    });
  }
})();

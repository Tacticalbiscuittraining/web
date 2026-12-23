/* Calculadoras gratis de tacticalbiscuit.com (11 dic 2026, propuesta K7).
   Una sola fuente para las 4 calculadoras; cada página lleva <main data-calc="1rm|rir|kcal|discos" data-lang="es|en">.
   Todo se calcula en el navegador: no se envía ni se guarda ningún dato. */
(function () {
  var main = document.querySelector('[data-calc]');
  if (!main) return;
  var kind = main.getAttribute('data-calc'), en = main.getAttribute('data-lang') === 'en';
  var nf = function (v, d) { return new Intl.NumberFormat(en ? 'en-GB' : 'es-ES', { maximumFractionDigits: d == null ? 1 : d, minimumFractionDigits: 0 }).format(v); };
  var $ = function (id) { return document.getElementById(id); };
  var num = function (id) { var v = parseFloat(String($(id).value).replace(',', '.')); return isFinite(v) ? v : NaN; };
  var r25 = function (v) { return Math.round(v / 2.5) * 2.5; };
  var r05 = function (v) { return Math.round(v * 2) / 2; };
  var T = en ? {
    kg: 'kg', perSide: 'Per side', onlyBar: 'Just the bar', left: 'cannot be loaded with these plates', warm: 'Suggested warm-up',
    bar: 'bar', rep: 'rep', reps: 'reps', under: 'Less than the bar', max20: 'Up to 20 reps: beyond that the estimate is not reliable.', fill: 'Fill in the fields to see the result.', loss: 'Fat loss', keep: 'Maintenance', gain: 'Muscle gain',
    prot: 'Protein', fat: 'Fat', carb: 'Carbohydrate', kcal: 'kcal a day', g: 'g', maint: 'Maintenance', bmr: 'Resting', target: 'Your target',
    weekly: 'Expected change: about ', perWeek: ' of body weight a week', precise: 'Less precise above 12 reps: take it as a guide.'
  } : {
    kg: 'kg', perSide: 'Por lado', onlyBar: 'Solo la barra', left: 'no se pueden poner con estos discos', warm: 'Calentamiento sugerido',
    bar: 'barra', rep: 'rep', reps: 'reps', under: 'Menos que la barra', max20: 'Hasta 20 repeticiones: con más, la estimación no es fiable.', fill: 'Rellena los datos para ver el resultado.', loss: 'Perder grasa', keep: 'Mantener', gain: 'Ganar músculo',
    prot: 'Proteína', fat: 'Grasa', carb: 'Hidratos', kcal: 'kcal al día', g: 'g', maint: 'Mantenimiento', bmr: 'En reposo', target: 'Tu objetivo',
    weekly: 'Cambio esperado: en torno a ', perWeek: ' del peso a la semana', precise: 'Menos preciso por encima de 12 repeticiones: tómalo como orientación.'
  };

  /* % de la fuerza máxima según repeticiones hechas + repeticiones en reserva (tabla RPE de Tuchscherer, usada por Helms 2016).
     1-12 repeticiones efectivas de la tabla; por encima, se sigue con la misma pendiente que la fórmula de Epley. */
  var CH = [100, 95.5, 92.2, 89.2, 86.3, 83.7, 81.1, 78.6, 76.2, 73.9, 70.7, 68.0];
  function pct(eff) {
    if (eff <= 1) return 100;
    if (eff <= 12) { var i = Math.floor(eff), f = eff - i; return i >= 12 ? CH[11] : CH[i - 1] + (CH[i] - CH[i - 1]) * f; }
    return CH[11] * (1 + 12 / 30) / (1 + eff / 30);
  }

  function out(html) { $('res').innerHTML = html; }

  var run = {
    '1rm': function () {
      var w = num('w'), r = num('r'), rir = num('rir') || 0;
      if (!(w > 0 && r >= 1 && r <= 20)) return out('<p class="c-empty">' + (r > 20 ? T.max20 : T.fill) + '</p>');
      var eff = r + rir, rm = w / (pct(eff) / 100);
      var rows = [100, 95, 90, 85, 80, 75, 70, 65, 60].map(function (p) { return '<tr><td>' + p + '&nbsp;%</td><td>' + nf(p === 100 ? r05(rm) : r25(rm * p / 100)) + ' ' + T.kg + '</td></tr>'; }).join('');
      var reps = [1, 2, 3, 4, 5, 6, 8, 10, 12].map(function (n) { return '<tr><td>' + n + ' ' + (n === 1 ? T.rep : T.reps) + '</td><td>' + nf(n === 1 ? r05(rm) : r25(rm * pct(n) / 100)) + ' ' + T.kg + '</td></tr>'; }).join('');
      out('<p class="c-big"><b>' + nf(r05(rm)) + '</b> ' + T.kg + '</p>' + (eff > 12 ? '<p class="c-note">' + T.precise + '</p>' : '') +
        '<div class="c-two"><table><caption>' + (en ? 'By percentage' : 'Por porcentaje') + '</caption>' + rows + '</table>' +
        '<table><caption>' + (en ? 'Maximum for each rep count' : 'Tu máximo para cada número de reps') + '</caption>' + reps + '</table></div>');
    },
    rir: function () {
      var r = num('r'), rir = num('rir'), rm = num('rm');
      if (!(r >= 1 && r <= 20 && rir >= 0)) return out('<p class="c-empty">' + (r > 20 ? T.max20 : T.fill) + '</p>');
      var p = pct(r + rir);
      out('<div class="c-tiles"><p><small>RIR</small><b>' + nf(rir) + '</b></p><p><small>RPE</small><b>' + nf(10 - rir) + '</b></p><p><small>% 1RM</small><b>' + nf(p, 0) + ' %</b></p></div>' +
        (rm > 0 ? '<p class="c-big"><b>' + nf(r25(rm * p / 100)) + '</b> ' + T.kg + '</p><p class="c-note">' + (en ? 'Load for ' : 'Peso para ') + r + ' ' + T.reps + (en ? ' at RIR ' : ' con RIR ') + nf(rir) + '</p>' : ''));
    },
    kcal: function () {
      var sex = $('sex').value, age = num('age'), w = num('w'), h = num('h'), act = parseFloat($('act').value), goal = $('goal').value;
      if (!(age >= 14 && age <= 99 && w >= 30 && w <= 300 && h >= 120 && h <= 230)) return out('<p class="c-empty">' + T.fill + '</p>');
      var bmr = 10 * w + 6.25 * h - 5 * age + (sex === 'm' ? 5 : -161), tdee = bmr * act;
      var f = goal === 'loss' ? 0.8 : goal === 'gain' ? 1.1 : 1, kc = Math.round(tdee * f / 10) * 10;
      var pg = Math.round(w * (goal === 'loss' ? 2.2 : 1.8)), fg = Math.round(Math.max(w * 0.6, kc * 0.25 / 9)), cg = Math.max(0, Math.round((kc - pg * 4 - fg * 9) / 4));
      var wk = goal === 'loss' ? '0,5–1 %' : goal === 'gain' ? '0,25–0,5 %' : '';
      if (en) wk = wk.replace(/,/g, '.');
      out('<p class="c-big"><b>' + nf(kc, 0) + '</b> ' + T.kcal + '</p>' +
        '<div class="c-tiles"><p><small>' + T.prot + '</small><b>' + pg + ' ' + T.g + '</b></p><p><small>' + T.carb + '</small><b>' + cg + ' ' + T.g + '</b></p><p><small>' + T.fat + '</small><b>' + fg + ' ' + T.g + '</b></p></div>' +
        '<p class="c-note">' + T.bmr + ': ' + nf(Math.round(bmr), 0) + ' kcal · ' + T.maint + ': ' + nf(Math.round(tdee / 10) * 10, 0) + ' kcal' + (wk ? '<br>' + T.weekly + wk + T.perWeek : '') + '</p>');
    },
    discos: function () {
      var kg = num('w'), bar = parseFloat($('bar').value);
      var P = [].slice.call(document.querySelectorAll('[name="pl"]:checked')).map(function (x) { return parseFloat(x.value); }).sort(function (a, b) { return b - a; });
      if (!(kg > 0)) return out('<p class="c-empty">' + T.fill + '</p>');
      if (kg <= bar) return out('<p class="c-big"><b>' + (kg < bar ? T.under : T.onlyBar) + '</b></p>' + (kg < bar ? '<p class="c-note">' + T.bar.charAt(0).toUpperCase() + T.bar.slice(1) + ': ' + nf(bar) + ' ' + T.kg + '</p>' : ''));
      var s = Math.round((kg - bar) / 2 * 100) / 100, L = [];
      P.forEach(function (p) { while (s >= p - 1e-9) { L.push(p); s = Math.round((s - p) * 100) / 100; } });
      var disc = function (p) { return '<i class="c-d c-d' + String(p).replace('.', '_') + '" style="height:' + Math.round(34 + p * 3.2) + 'px">' + nf(p, 2) + '</i>'; };
      var html = '<p class="c-note">' + T.perSide + ' (' + T.kg + ')</p><div class="c-bar" aria-label="' + T.perSide + ': ' + L.map(function (p) { return nf(p, 2); }).join(', ') + ' kg"><span class="c-sl"></span>' + L.map(disc).join('') + '</div>';
      if (s > 0) html += '<p class="c-note c-warn">' + nf(s * 2, 2) + ' ' + T.kg + ' ' + T.left + '</p>';
      if (kg >= bar + 15) {
        var W = [[.4, 10], [.6, 5], [.8, 3]].map(function (x) { return [Math.max(bar, r25(kg * x[0])), x[1]]; }).filter(function (x, i, a) { return x[0] < kg && (!i || x[0] > a[i - 1][0]); });
        if (W.length) html += '<p class="c-note"><b>' + T.warm + ':</b> ' + W.map(function (x) { return (x[0] === bar ? T.bar : nf(x[0]) + ' ' + T.kg) + ' × ' + x[1]; }).join(' · ') + '</p>';
      }
      out(html);
    }
  }[kind];
  main.addEventListener('input', run);
  main.addEventListener('change', run);
  run();
})();

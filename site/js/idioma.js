/*
 * Selector ES/EN del portal (EF-34).
 *
 * Los textos viven en i18n/<pagina>.<idioma>.json y en i18n/comun.<idioma>.json.
 * El HTML trae el español; este script cambia el texto en el sitio, sin
 * recargar ni cambiar de página, y recuerda el idioma en localStorage.
 *
 * Marcas en el HTML (la clave «comun.x» se busca en comun.<idioma>.json):
 *   data-i18n="clave"             texto del elemento
 *   data-i18n-html="clave"        HTML del elemento (solo textos propios)
 *   data-i18n-alt / -title / -aria-label / -content / -href="clave"
 *
 * Se carga en <head> sin defer: así oculta la página mientras llega el
 * inglés y no se ve un parpadeo en español.
 */
(function () {
  'use strict';

  var IDIOMAS = ['es', 'en'];
  var CLAVE_GUARDADA = 'portal.idioma';
  var ATRIBUTOS = ['alt', 'title', 'aria-label', 'content', 'href'];
  var raiz = document.documentElement;

  function idiomaValido(valor) {
    return IDIOMAS.indexOf(valor) >= 0 ? valor : null;
  }

  function leerParametro() {
    try { return idiomaValido(new URLSearchParams(location.search).get('lang')); } catch (e) { return null; }
  }

  function leerGuardado() {
    try { return idiomaValido(localStorage.getItem(CLAVE_GUARDADA)); } catch (e) { return null; }
  }

  function guardar(idioma) {
    try { localStorage.setItem(CLAVE_GUARDADA, idioma); } catch (e) { /* modo privado */ }
  }

  function idiomaInicial() {
    var porParametro = leerParametro();
    if (porParametro) { guardar(porParametro); return porParametro; }
    var guardado = leerGuardado();
    if (guardado) return guardado;
    var navegador = (navigator.language || 'es').toLowerCase();
    return navegador.indexOf('es') === 0 ? 'es' : 'en';
  }

  var actual = 'es';
  var pedido = idiomaInicial();
  var textos = { comun: {}, pagina: {} };
  var cache = {};

  raiz.classList.add('js');
  if (pedido !== 'es') {
    raiz.lang = pedido;
    raiz.classList.add('i18n-cargando');
    // Si los textos no llegan, se muestra el español antes que una página vacía.
    setTimeout(function () { raiz.classList.remove('i18n-cargando'); }, 2500);
  }

  function cargarJson(ruta) {
    if (!cache[ruta]) {
      cache[ruta] = fetch(ruta, { cache: 'no-cache' }).then(function (r) {
        if (!r.ok) throw new Error(ruta + ': HTTP ' + r.status);
        return r.json();
      });
    }
    return cache[ruta];
  }

  function cargarTextos(idioma) {
    var pagina = document.body.getAttribute('data-pagina');
    return Promise.all([
      cargarJson('i18n/comun.' + idioma + '.json'),
      cargarJson('i18n/' + pagina + '.' + idioma + '.json')
    ]).then(function (r) { return { comun: r[0], pagina: r[1] }; });
  }

  function buscar(clave) {
    if (clave.indexOf('comun.') === 0) return textos.comun[clave.slice(6)];
    return textos.pagina[clave];
  }

  /* t("clave", { n: 3 }) devuelve el texto con {n} reemplazado. */
  function t(clave, valores) {
    var texto = buscar(clave);
    if (typeof texto !== 'string') return clave;
    if (valores) {
      texto = texto.replace(/\{(\w+)\}/g, function (todo, nombre) {
        return Object.prototype.hasOwnProperty.call(valores, nombre) ? String(valores[nombre]) : todo;
      });
    }
    return texto;
  }

  function aplicar(ambito) {
    var base = ambito || document;
    var i, el, valor;
    var conTexto = base.querySelectorAll('[data-i18n]');
    for (i = 0; i < conTexto.length; i++) {
      el = conTexto[i];
      valor = buscar(el.getAttribute('data-i18n'));
      if (typeof valor === 'string') el.textContent = valor;
    }
    var conHtml = base.querySelectorAll('[data-i18n-html]');
    for (i = 0; i < conHtml.length; i++) {
      el = conHtml[i];
      valor = buscar(el.getAttribute('data-i18n-html'));
      if (typeof valor === 'string') el.innerHTML = valor;
    }
    ATRIBUTOS.forEach(function (atributo) {
      var lista = base.querySelectorAll('[data-i18n-' + atributo + ']');
      for (var j = 0; j < lista.length; j++) {
        var v = buscar(lista[j].getAttribute('data-i18n-' + atributo));
        if (typeof v === 'string') lista[j].setAttribute(atributo, v);
      }
    });
  }

  function marcarBotones() {
    var botones = document.querySelectorAll('[data-idioma]');
    for (var i = 0; i < botones.length; i++) {
      botones[i].setAttribute('aria-pressed', botones[i].getAttribute('data-idioma') === actual ? 'true' : 'false');
    }
  }

  function actualizarParametro() {
    try {
      var url = new URL(location.href);
      if (url.searchParams.has('lang')) {
        url.searchParams.set('lang', actual);
        history.replaceState(history.state, '', url);
      }
    } catch (e) { /* navegadores antiguos */ }
  }

  // Con cambios rápidos (ES, EN, ES) las respuestas pueden llegar en otro
  // orden: solo se aplica el último idioma pedido, y el selector compara con
  // ese pedido, no con el idioma que ya se ve.
  var ultimoPedido = 0;
  var objetivo = pedido;

  function cambiar(idioma) {
    idioma = idiomaValido(idioma) || 'es';
    var numero = ++ultimoPedido;
    objetivo = idioma;
    return cargarTextos(idioma).then(function (nuevos) {
      if (numero !== ultimoPedido) return actual;
      textos = nuevos;
      actual = idioma;
      raiz.lang = idioma;
      aplicar();
      marcarBotones();
      guardar(idioma);
      actualizarParametro();
      raiz.classList.remove('i18n-cargando');
      document.dispatchEvent(new CustomEvent('portal:idioma', { detail: { idioma: idioma } }));
      return idioma;
    }).catch(function (error) {
      if (numero !== ultimoPedido) return actual;
      // Sin los JSON (por ejemplo, al abrir el archivo sin servidor) queda el español del HTML.
      raiz.classList.remove('i18n-cargando');
      if (window.console) console.warn('Idioma: no se pudieron cargar los textos.', error);
      return actual;
    });
  }

  var resolverListo;
  var listo = new Promise(function (resolver) { resolverListo = resolver; });

  function iniciar() {
    document.addEventListener('click', function (evento) {
      var boton = evento.target.closest ? evento.target.closest('[data-idioma]') : null;
      if (boton && boton.getAttribute('data-idioma') !== objetivo) cambiar(boton.getAttribute('data-idioma'));
    });
    cambiar(pedido).then(resolverListo);
  }

  window.portal = {
    t: t,
    aplicar: aplicar,
    cambiar: cambiar,
    idioma: function () { return actual; },
    listo: listo
  };

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', iniciar);
  else iniciar();
})();

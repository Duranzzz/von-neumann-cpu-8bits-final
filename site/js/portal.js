/*
 * Comportamiento común del portal (EF-34): la página activa del menú, el
 * botón de menú en pantallas estrechas y los contenedores que se llenan con
 * datos del repositorio (la versión publicada y las fichas de las cápsulas).
 * Depende de js/idioma.js (window.portal).
 */
(function () {
  'use strict';

  var REPO_API = 'https://api.github.com/repos/Duranzzz/von-neumann-cpu-8bits-final';
  var PARES = 8;

  function t(clave, valores) { return window.portal.t(clave, valores); }

  /* ---- Menú ------------------------------------------------------------ */

  function marcarPagina() {
    var pagina = document.body.getAttribute('data-pagina');
    var enlaces = document.querySelectorAll('.navegacion a[data-pagina]');
    for (var i = 0; i < enlaces.length; i++) {
      if (enlaces[i].getAttribute('data-pagina') === pagina) enlaces[i].setAttribute('aria-current', 'page');
    }
  }

  function prepararMenu() {
    var boton = document.querySelector('.menu-boton');
    var menu = document.getElementById('navegacion');
    if (!boton || !menu) return;
    menu.classList.add('cerrada');
    boton.addEventListener('click', function () {
      var abierto = boton.getAttribute('aria-expanded') === 'true';
      boton.setAttribute('aria-expanded', abierto ? 'false' : 'true');
      menu.classList.toggle('cerrada', abierto);
    });
  }

  /* ---- Simulador: la versión publicada --------------------------------- */

  var version = null;

  function mostrarVersion() {
    var destino = document.getElementById('version-publicada');
    if (!destino || !version) return;
    var fecha = new Date(version.published_at);
    var formato = new Intl.DateTimeFormat(window.portal.idioma() === 'en' ? 'en-GB' : 'es-BO', { dateStyle: 'long' });
    destino.textContent = t('version_publicada', { version: version.tag_name, fecha: formato.format(fecha) });
    destino.hidden = false;
  }

  function cargarVersion() {
    if (!document.getElementById('version-publicada')) return;
    fetch(REPO_API + '/releases/latest', { headers: { Accept: 'application/vnd.github+json' } })
      .then(function (r) { if (!r.ok) throw new Error('HTTP ' + r.status); return r.json(); })
      .then(function (datos) { version = datos; mostrarVersion(); })
      .catch(function () { /* queda el texto general del enlace */ });
  }

  /* ---- Videos: las fichas de capsulas/par-N/capsula.json --------------- */

  var fichas = null;

  function textoDe(objeto, idioma) {
    if (!objeto) return null;
    return objeto[idioma] || objeto.es || null;
  }

  function entrada(nombre, datos, idioma) {
    var li = document.createElement('li');
    var etiqueta = document.createElement('span');
    var titulo = textoDe(datos && datos.titulo, idioma);
    etiqueta.textContent = t(nombre) + (titulo ? ': ' + titulo : '');
    li.appendChild(etiqueta);
    if (datos && datos.estado === 'lista' && datos.video) {
      var enlace = document.createElement('a');
      enlace.href = datos.video;
      enlace.textContent = t('ver_video');
      li.appendChild(enlace);
    } else {
      var estado = document.createElement('span');
      estado.className = 'estado';
      estado.textContent = t('en_preparacion');
      li.appendChild(estado);
    }
    return li;
  }

  function mostrarFichas() {
    var lista = document.getElementById('pares');
    if (!lista || !fichas) return;
    var idioma = window.portal.idioma();
    lista.textContent = '';
    fichas.forEach(function (ficha) {
      var par = document.createElement('li');
      par.className = 'par';
      var numero = document.createElement('p');
      numero.className = 'antetitulo';
      numero.textContent = t('par', { n: ficha.par });
      var tema = document.createElement('h3');
      tema.textContent = textoDe(ficha.tema, idioma);
      var entradas = document.createElement('ul');
      entradas.appendChild(entrada('teoria', ficha.teoria, idioma));
      entradas.appendChild(entrada('practica', ficha.practica, idioma));
      par.appendChild(numero);
      par.appendChild(tema);
      par.appendChild(entradas);
      lista.appendChild(par);
    });
    lista.setAttribute('aria-busy', 'false');
  }

  function cargarFichas() {
    var lista = document.getElementById('pares');
    if (!lista) return;
    var pedidos = [];
    for (var n = 1; n <= PARES; n++) {
      pedidos.push(fetch('capsulas/par-' + n + '/capsula.json').then(function (r) {
        if (!r.ok) throw new Error('HTTP ' + r.status);
        return r.json();
      }));
    }
    Promise.all(pedidos).then(function (datos) {
      fichas = datos;
      mostrarFichas();
    }).catch(function () {
      var aviso = document.getElementById('pares-error');
      if (aviso) aviso.hidden = false;
      lista.setAttribute('aria-busy', 'false');
    });
  }

  /* ---- Arranque --------------------------------------------------------- */

  function iniciar() {
    marcarPagina();
    prepararMenu();
    window.portal.listo.then(function () {
      cargarVersion();
      cargarFichas();
    });
    document.addEventListener('portal:idioma', function () {
      mostrarVersion();
      mostrarFichas();
    });
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', iniciar);
  else iniciar();
})();

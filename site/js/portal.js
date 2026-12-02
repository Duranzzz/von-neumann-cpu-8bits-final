/*
 * Comportamiento común del portal (EF-34): la página activa del menú, el
 * botón de menú en pantallas estrechas y los contenedores que se llenan con
 * datos del repositorio (la versión publicada). La galería de cápsulas está
 * en js/galeria.js (EF-37).
 * Depende de js/idioma.js (window.portal).
 */
(function () {
  'use strict';

  var REPO_API = 'https://api.github.com/repos/Duranzzz/von-neumann-cpu-8bits-final';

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

  /* ---- Arranque --------------------------------------------------------- */

  function iniciar() {
    marcarPagina();
    prepararMenu();
    window.portal.listo.then(cargarVersion);
    document.addEventListener('portal:idioma', mostrarVersion);
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', iniciar);
  else iniciar();
})();

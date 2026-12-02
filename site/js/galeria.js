/*
 * Galería de cápsulas (EF-37). Lee capsulas/par-N/capsula.json, el formato de
 * EF-39, y muestra los 8 pares con sus 16 espacios: teoría y práctica, lado
 * a lado.
 * - Una entrada en «reserva» muestra «Próximamente», sin ningún enlace.
 * - Una entrada en «lista» muestra el título en el idioma del portal, la
 *   duración, quién presenta, el reproductor y la transcripción, sacada de
 *   las pistas .vtt de la ficha. Pasar una ficha a «lista» basta: esta página
 *   no cambia.
 * Un video de YouTube (D-4) va en un iframe, con los subtítulos que se
 * subieron a YouTube y el del idioma del portal elegido de entrada. Un enlace
 * directo a un archivo (.mp4, .webm u .ogv) usa <video> con las dos pistas
 * del repositorio y botones para elegir la pista.
 * Depende de js/idioma.js (window.portal).
 */
(function () {
  'use strict';

  const PARES = 8;
  const ENTRADAS = ['teoria', 'practica'];
  const NOMBRES = { es: 'Español', en: 'English' };
  let fichas = null;
  let espacios = [];

  const t = (clave, valores) => window.portal.t(clave, valores);
  const idioma = () => window.portal.idioma();
  const enIdioma = (objeto) => (objeto ? objeto[idioma()] || objeto.es || objeto.en || null : null);

  function nodo(etiqueta, clase, texto) {
    const n = document.createElement(etiqueta);
    if (clase) n.className = clase;
    if (texto != null) n.textContent = texto;
    return n;
  }

  /* El identificador de un enlace de YouTube, o null. */
  function idYoutube(url) {
    const m = /^https:\/\/(?:www\.|m\.)?(?:youtube\.com\/(?:watch\?(?:[^#]*&)?v=|embed\/|shorts\/)|youtu\.be\/)([A-Za-z0-9_-]{11})/.exec(url || '');
    return m ? m[1] : null;
  }

  const esArchivo = (url) => /^https:\/\/[^?#]+\.(?:mp4|webm|ogv)(?:[?#].*)?$/i.test(url || '');

  function reloj(segundos) {
    const s = Math.max(0, Math.round(segundos));
    return `${Math.floor(s / 60)}:${String(s % 60).padStart(2, '0')}`;
  }

  /* WebVTT mínimo: cada cue con su inicio en segundos y su texto, sin etiquetas. */
  function leerVtt(texto) {
    const cues = [];
    for (const bloque of texto.replace(/\r\n?/g, '\n').split(/\n{2,}/)) {
      const lineas = bloque.split('\n');
      const i = lineas.findIndex((l) => l.includes('-->'));
      if (i < 0) continue;
      const m = /^\s*((?:\d+:)?\d{1,2}:\d{2}\.\d{3})\s+-->/.exec(lineas[i]);
      if (!m) continue;
      const inicio = m[1].split(':').reduce((total, parte) => total * 60 + Number(parte), 0);
      const frase = lineas.slice(i + 1).join(' ').replace(/<[^>]+>/g, '').trim();
      if (frase) cues.push({ inicio, frase });
    }
    return cues;
  }

  const rutaPista = (ficha, datos, lengua) => `capsulas/par-${ficha.par}/${datos.subtitulos[lengua]}`;

  /* ---- Un espacio: teoría o práctica de un par ------------------------- */

  function crearEspacio(ficha, nombre) {
    const datos = ficha[nombre] || {};
    const lista = datos.estado === 'lista' && typeof datos.video === 'string' && datos.video.startsWith('https://');
    const e = { ficha, nombre, datos, lista, pistas: {}, raiz: nodo('article', 'capsula') };
    e.raiz.id = `par-${ficha.par}-${nombre}`;
    e.cabecera = nodo('div', 'capsula__cabecera');
    e.raiz.append(e.cabecera);
    if (lista) {
      const yt = idYoutube(datos.video);
      if (yt) {
        const marco = nodo('div', 'capsula__marco');
        e.iframe = document.createElement('iframe');
        e.iframe.src = `https://www.youtube-nocookie.com/embed/${yt}?cc_load_policy=1&cc_lang_pref=${idioma()}&hl=${idioma()}&rel=0`;
        e.iframe.allow = 'accelerometer; encrypted-media; gyroscope; picture-in-picture; fullscreen';
        e.iframe.allowFullscreen = true;
        e.iframe.loading = 'lazy';
        e.iframe.referrerPolicy = 'strict-origin-when-cross-origin';
        marco.append(e.iframe);
        e.raiz.append(marco);
        e.nota = nodo('p', 'capsula__nota');
        e.raiz.append(e.nota);
      } else if (esArchivo(datos.video)) {
        e.video = document.createElement('video');
        e.video.controls = true;
        e.video.preload = 'metadata';
        e.video.src = datos.video;
        for (const lengua of ['es', 'en']) {
          const pista = document.createElement('track');
          pista.kind = 'subtitles';
          pista.srclang = lengua;
          pista.label = NOMBRES[lengua];
          pista.src = rutaPista(ficha, datos, lengua);
          if (lengua === idioma()) pista.default = true;
          e.video.append(pista);
        }
        e.raiz.append(e.video);
        e.selector = nodo('div', 'capsula__pistas');
        e.selector.setAttribute('role', 'group');
        e.selectorEtiqueta = nodo('span', null);
        e.selector.append(e.selectorEtiqueta);
        e.botones = {};
        for (const lengua of ['es', 'en']) {
          const boton = nodo('button', null, lengua.toUpperCase());
          boton.type = 'button';
          boton.lang = lengua;
          boton.setAttribute('aria-label', NOMBRES[lengua]);
          boton.addEventListener('click', () => mostrarPista(e, lengua));
          e.botones[lengua] = boton;
          e.selector.append(boton);
        }
        e.raiz.append(e.selector);
      } else {
        e.enlace = nodo('a', 'capsula__abrir');
        e.enlace.href = datos.video;
        e.raiz.append(e.enlace);
      }
      e.transcripcion = document.createElement('details');
      e.transcripcion.className = 'capsula__transcripcion';
      e.resumen = document.createElement('summary');
      e.cuerpo = nodo('div', null);
      e.transcripcion.append(e.resumen, e.cuerpo);
      e.raiz.append(e.transcripcion);
      cargarPistas(e);
    }
    pintarEspacio(e);
    if (e.video) {
      mostrarPista(e, idioma());
      vigilarPistas(e);
    }
    return e;
  }

  /* Los textos del espacio, en el idioma del portal. */
  function pintarEspacio(e) {
    const { datos } = e;
    const titulo = enIdioma(datos.titulo);
    e.cabecera.textContent = '';
    const tipo = nodo('p', 'capsula__tipo', t(e.nombre));
    e.cabecera.append(tipo);
    if (e.lista) {
      e.cabecera.append(nodo('h3', 'capsula__titulo', titulo || t(e.nombre)));
      const meta = [];
      if (typeof datos.duracion_s === 'number') meta.push(t('duracion', { tiempo: reloj(datos.duracion_s) }));
      if (datos.expositor) meta.push(t('presenta', { nombre: datos.expositor }));
      if (meta.length) e.cabecera.append(nodo('p', 'capsula__meta', meta.join(' · ')));
      if (e.iframe) {
        e.iframe.title = titulo || t(e.nombre);
        e.nota.textContent = t('youtube_cc');
      }
      if (e.video) {
        e.video.setAttribute('aria-label', titulo || t(e.nombre));
        e.selectorEtiqueta.textContent = `${t('subtitulos')}:`;
        e.selector.setAttribute('aria-label', t('subtitulos'));
      }
      if (e.enlace) e.enlace.textContent = t('abrir_video');
      e.resumen.textContent = t('transcripcion');
      pintarTranscripcion(e);
    } else {
      tipo.append(' ', nodo('span', 'estado', t('proximamente')));
      if (datos.expositor) e.cabecera.append(nodo('p', 'capsula__meta', t('presenta', { nombre: datos.expositor })));
    }
  }

  /* Muestra solo la pista elegida del <video> y marca su botón. */
  function mostrarPista(e, lengua) {
    e.lengua = lengua;
    for (const pista of e.video.textTracks) pista.mode = pista.language === lengua ? 'showing' : 'disabled';
    marcarBotones(e, lengua);
  }

  function marcarBotones(e, lengua) {
    for (const [l, boton] of Object.entries(e.botones)) boton.setAttribute('aria-pressed', l === lengua ? 'true' : 'false');
  }

  /*
   * Después de que la página elige la pista, el navegador puede encender otra
   * con su selección automática (según las preferencias de subtítulos del
   * usuario), y entonces se ven las dos. Por eso se revisan las pistas en cada
   * cambio y al reproducir: con más de una visible vuelve a quedar solo la
   * elegida; con una o ninguna, que puede venir del menú del propio
   * reproductor, los botones lo reflejan.
   */
  function vigilarPistas(e) {
    const revisar = () => {
      const visibles = Array.from(e.video.textTracks).filter((pista) => pista.mode === 'showing');
      if (visibles.length > 1) {
        mostrarPista(e, e.lengua || idioma());
      } else {
        e.lengua = visibles.length ? visibles[0].language : null;
        marcarBotones(e, e.lengua);
      }
    };
    e.video.textTracks.addEventListener('change', revisar);
    e.video.addEventListener('play', revisar);
  }

  function cargarPistas(e) {
    for (const lengua of ['es', 'en']) {
      e.pistas[lengua] = fetch(rutaPista(e.ficha, e.datos, lengua), { cache: 'no-cache' })
        .then((r) => { if (!r.ok) throw new Error(`HTTP ${r.status}`); return r.text(); })
        .then((texto) => { const cues = leerVtt(texto); if (!cues.length) throw new Error('sin cues'); return cues; });
      e.pistas[lengua].then(() => pintarTranscripcion(e), () => pintarTranscripcion(e));
    }
  }

  /* La transcripción del idioma del portal; con <video>, cada tiempo salta a ese punto. */
  function pintarTranscripcion(e) {
    const lengua = idioma();
    const promesa = e.pistas[lengua];
    if (!promesa) return;
    promesa.then((cues) => {
      if (lengua !== idioma()) return;
      e.cuerpo.textContent = '';
      const lista = nodo('ol', 'transcripcion');
      lista.lang = lengua;
      for (const cue of cues) {
        const fila = nodo('li', null);
        if (e.video) {
          const boton = nodo('button', 'transcripcion__tiempo', reloj(cue.inicio));
          boton.type = 'button';
          boton.setAttribute('aria-label', t('ir_a', { tiempo: reloj(cue.inicio) }));
          boton.addEventListener('click', () => { e.video.currentTime = cue.inicio; e.video.play().catch(() => {}); });
          fila.append(boton);
        } else {
          fila.append(nodo('span', 'transcripcion__tiempo', reloj(cue.inicio)));
        }
        fila.append(' ', cue.frase);
        lista.append(fila);
      }
      e.cuerpo.append(lista);
    }, () => {
      if (lengua !== idioma()) return;
      e.cuerpo.textContent = '';
      e.cuerpo.append(nodo('p', 'doc-aviso', t('transcripcion_error')));
    });
  }

  /* ---- Los 8 pares ------------------------------------------------------- */

  function pintarPares() {
    const lista = document.getElementById('pares');
    lista.textContent = '';
    espacios = [];
    for (const ficha of fichas) {
      const par = nodo('li', 'par');
      par.id = `par-${ficha.par}`;
      par.append(nodo('p', 'antetitulo', t('par', { n: ficha.par })));
      const tema = nodo('h2', 'par__tema', enIdioma(ficha.tema));
      par.append(tema);
      const entradas = nodo('div', 'par__entradas');
      for (const nombre of ENTRADAS) {
        const e = crearEspacio(ficha, nombre);
        e.tema = tema;
        espacios.push(e);
        entradas.append(e.raiz);
      }
      par.append(entradas);
      lista.append(par);
    }
    lista.setAttribute('aria-busy', 'false');
  }

  /* Cambio de idioma: textos y transcripciones nuevos, sin recrear los reproductores. */
  function cambiarIdioma() {
    if (!fichas) return;
    for (const e of espacios) {
      e.tema.textContent = enIdioma(e.ficha.tema);
      pintarEspacio(e);
      if (e.video) mostrarPista(e, idioma());
    }
  }

  function cargar() {
    const lista = document.getElementById('pares');
    if (!lista) return;
    const pedidos = [];
    for (let n = 1; n <= PARES; n++) {
      pedidos.push(fetch(`capsulas/par-${n}/capsula.json`, { cache: 'no-cache' })
        .then((r) => { if (!r.ok) throw new Error(`HTTP ${r.status}`); return r.json(); }));
    }
    Promise.all(pedidos).then((datos) => {
      fichas = datos;
      pintarPares();
    }).catch((error) => {
      console.warn('Galería:', error);
      const aviso = document.getElementById('pares-error');
      if (aviso) aviso.hidden = false;
      lista.setAttribute('aria-busy', 'false');
    });
  }

  function iniciar() {
    window.portal.listo.then(cargar);
    document.addEventListener('portal:idioma', cambiarIdioma);
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', iniciar);
  else iniciar();
})();

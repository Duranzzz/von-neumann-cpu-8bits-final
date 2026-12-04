// Diapositivas de apoyo de las cápsulas (EF-63): portadas ES/EN y
// navegación. Lo usan las teorías (par-N/teoria.diapositivas.html) y las
// portadas de todas las cápsulas (portadas.html#p3-practica).
// Teclas: → ← espacio, Re Pág / Av Pág, Inicio / Fin, F pantalla completa,
// C marca la esquina reservada a la cámara. El número de la diapositiva va
// en la URL (#3), así que un guion enlaza la diapositiva exacta.
(function () {
  'use strict';

  // Títulos fijados por los guiones (EF-63). Los mismos van en cada guion.
  var EXPOSITOR = {
    luna: 'Luna Saleth Gallego Martínez',
    leonardo: 'Leonardo Durán Cuenca',
    belen: 'Belén Mejía Medina'
  };
  var CAPSULAS = {
    1: {
      teoria: { es: 'La máquina de Von Neumann y el ciclo de instrucción', en: 'The Von Neumann machine and the instruction cycle', quien: 'luna' },
      practica: { es: 'Una suma paso a paso: PC, IR, ALU y registros', en: 'One addition step by step: PC, IR, ALU and registers', quien: 'luna' }
    },
    2: {
      teoria: { es: 'Buses, buffers tri-estado y la micro-palabra', en: 'Buses, tri-state buffers and the control word', quien: 'leonardo' },
      practica: { es: 'Transferencias por bus, pulso a pulso', en: 'Bus transfers, pulse by pulse', quien: 'leonardo' }
    },
    3: {
      teoria: { es: 'Cachés L1I, L1D y L2: por qué la localidad acelera', en: 'L1I, L1D and L2 caches: why locality pays off', quien: 'belen' },
      practica: { es: 'Fallo, acierto y escritura en las cachés', en: 'Miss, hit and write in the caches', quien: 'belen' }
    },
    4: {
      teoria: { es: 'Memoria virtual: páginas, marcos y reemplazo', en: 'Virtual memory: pages, frames and replacement', quien: 'luna' },
      practica: { es: 'Un fallo de página en vivo: víctima, write-back y recarga', en: 'A live page fault: victim, write-back and reload', quien: 'luna' }
    },
    5: {
      teoria: { es: 'E/S mapeada: cola del teclado, LCD, IN y OUT', en: 'Memory-mapped I/O: keyboard queue, LCD, IN and OUT', quien: 'belen' },
      practica: { es: 'Del teclado al LCD, carácter a carácter', en: 'From keyboard to LCD, one character at a time', quien: 'belen' }
    },
    6: {
      teoria: { es: 'Diseño de la ISA: del mnemónico al código máquina', en: 'Designing the ISA: from mnemonic to machine code', quien: 'leonardo' },
      practica: { es: 'El editor CRUD en vivo: crear, editar, ejecutar y borrar', en: 'The CRUD editor live: create, edit, run and delete', quien: 'leonardo' }
    },
    7: {
      teoria: { es: 'Kanban y Gitflow: cómo trabajamos en equipo', en: 'Kanban and Gitflow: how we work as a team', quien: 'luna' },
      practica: { es: 'GitHub Projects y Git en vivo: de la tarjeta al merge', en: 'GitHub Projects and Git live: from card to merge', quien: 'leonardo' }
    },
    8: {
      teoria: { es: 'Qubits, entrelazamiento y el hardware que los sostiene', en: 'Qubits, entanglement and the hardware behind them', quien: 'belen' },
      practica: { es: 'El estado de Bell en Qiskit: circuito e histograma', en: 'The Bell state in Qiskit: circuit and histogram', quien: 'belen' }
    }
  };
  var ENTRADA = { teoria: ['Teoría', 'Theory'], practica: ['Práctica', 'Practice'] };
  window.CAPSULAS = CAPSULAS;

  var cuerpo = document.body;
  var raiz = cuerpo.getAttribute('data-raiz') || '../';
  var lienzo = document.getElementById('lienzo');

  function el(tag, clase, texto) {
    var e = document.createElement(tag);
    if (clase) e.className = clase;
    if (texto !== undefined) e.textContent = texto;
    return e;
  }

  // --- portada de una cápsula, en ES y EN ---
  function llenarPortada(s, par, entrada) {
    var c = CAPSULAS[par] && CAPSULAS[par][entrada];
    if (!c) return false;
    s.innerHTML = '';
    var ucb = el('img', 'ucb');
    ucb.src = raiz + 'assets/branding/ucb-horizontal-oscuro.png';
    ucb.alt = 'Universidad Católica Boliviana «San Pablo»';
    s.appendChild(ucb);
    var b = el('div', 'bloque');
    b.appendChild(el('p', 'equipo', '«En mi compu sí le daba»'));
    var h = el('h1', '', c.es); h.lang = 'es'; b.appendChild(h);
    var en = el('p', 'titulo-en', c.en); en.lang = 'en'; b.appendChild(en);
    b.appendChild(el('p', 'par', 'Par ' + par + ' · ' + ENTRADA[entrada][0] + ' · Pair ' + par + ' · ' + ENTRADA[entrada][1]));
    b.appendChild(el('p', 'expositor', EXPOSITOR[c.quien]));
    s.appendChild(b);
    var logo = el('img', 'logo');
    logo.src = raiz + 'assets/branding/team-logo.jpeg';
    logo.alt = 'Logo del equipo «En mi compu sí le daba»';
    s.appendChild(logo);
    var cat = el('div', 'catedra');
    ['Universidad Católica Boliviana «San Pablo» · Sede Santa Cruz',
     'CIR · Ciencias Informáticas y Robótica UCB · Carrera de Ingeniería en Inteligencia Artificial',
     'SIS-131 Arquitectura de Computadoras · Examen Final · Semestre II-2026 · Ing. Paulo César Loayza Carrasco'
    ].forEach(function (t) { cat.appendChild(el('div', '', t)); });
    s.appendChild(cat);
    document.title = 'Par ' + par + ' · ' + ENTRADA[entrada][0] + ' · ' + c.es;
    return true;
  }

  var par = cuerpo.getAttribute('data-par');
  var entradaPagina = cuerpo.getAttribute('data-entrada');

  // portadas.html: la cápsula sale del hash (#p3-practica)
  if (cuerpo.hasAttribute('data-portadas')) {
    var m = /^#p([1-8])-(teoria|practica)$/.exec(location.hash || '');
    var unica = document.getElementById('portada');
    var indice = document.getElementById('indice');
    if (m) {
      llenarPortada(unica, m[1], m[2]);
      indice.classList.remove('activa');
      unica.classList.add('activa');
    }
    window.addEventListener('hashchange', function () { location.reload(); });
  } else {
    Array.prototype.forEach.call(document.querySelectorAll('.slide[data-portada]'), function (s) {
      llenarPortada(s, par, s.getAttribute('data-portada'));
    });
  }

  // --- escala del lienzo ---
  function escalar() {
    var k = Math.min(window.innerWidth / 1920, window.innerHeight / 1080);
    lienzo.style.transform = 'translate(-50%, -50%) scale(' + k + ')';
  }
  window.addEventListener('resize', escalar);
  escalar();

  // --- guía de la cámara ---
  var guia = el('div', 'camara', 'cámara · camera');
  lienzo.appendChild(guia);

  if (cuerpo.hasAttribute('data-portadas')) {
    document.addEventListener('keydown', function (e) {
      if (e.key === 'c' || e.key === 'C') cuerpo.classList.toggle('guia-camara');
      else if (e.key === 'f' || e.key === 'F') pantallaCompleta();
    });
    return;
  }

  // --- navegación de una presentación ---
  var slides = Array.prototype.slice.call(document.querySelectorAll('.slide'));
  var actual = 0;
  var nombre = 'Par ' + par + ' · ' + ((ENTRADA[entradaPagina] || ENTRADA.teoria)[0]);
  slides.forEach(function (s, i) {
    var p = el('div', 'pie', nombre + ' · ' + (i + 1) + ' / ' + slides.length);
    s.appendChild(p);
  });
  function mostrar(n) {
    actual = Math.max(0, Math.min(slides.length - 1, n));
    slides.forEach(function (s, i) { s.classList.toggle('activa', i === actual); });
    try { history.replaceState(null, '', '#' + (actual + 1)); } catch (e) { /* file:// */ }
  }
  function pantallaCompleta() {
    if (document.fullscreenElement) document.exitFullscreen();
    else if (document.documentElement.requestFullscreen) document.documentElement.requestFullscreen();
  }
  document.addEventListener('keydown', function (e) {
    if (e.altKey || e.ctrlKey || e.metaKey) return;
    var k = e.key;
    if (k === 'ArrowRight' || k === 'PageDown' || k === ' ') { e.preventDefault(); mostrar(actual + 1); }
    else if (k === 'ArrowLeft' || k === 'PageUp') { e.preventDefault(); mostrar(actual - 1); }
    else if (k === 'Home') mostrar(0);
    else if (k === 'End') mostrar(slides.length - 1);
    else if (k === 'f' || k === 'F') pantallaCompleta();
    else if (k === 'c' || k === 'C') cuerpo.classList.toggle('guia-camara');
  });
  window.addEventListener('hashchange', function () {
    var n = parseInt((location.hash || '').slice(1), 10);
    if (!isNaN(n) && n - 1 !== actual) mostrar(n - 1);
  });
  var desde = parseInt((location.hash || '').slice(1), 10);
  mostrar(isNaN(desde) ? 0 : desde - 1);
})();

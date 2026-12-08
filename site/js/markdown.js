/*
 * Página Documentación (EF-34): muestra el README y el manual del repositorio
 * en el idioma elegido, con los diagramas Mermaid dibujados.
 *
 * El workflow del portal copia los .md, docs/img y assets/branding junto a
 * las páginas, así que las rutas relativas de los documentos funcionan igual
 * que en el repositorio. Marked y Mermaid llegan de jsDelivr, con la versión
 * fijada (ver NOTICE.md).
 */
const MARKED = 'https://cdn.jsdelivr.net/npm/marked@18.4.0/lib/marked.esm.js';
const MERMAID = 'https://cdn.jsdelivr.net/npm/mermaid@12.4.1/dist/mermaid.esm.min.mjs';
const REPO = 'https://github.com/Duranzzz/von-neumann-cpu-8bits-final';
const RAMA = 'develop';

/* Los documentos que se muestran aquí, por idioma. */
const DOCUMENTOS = {
  readme: { es: 'README.md', en: 'README_EN.md' },
  manual: { es: 'docs/MANUAL.md', en: 'docs/MANUAL_EN.md' },
  aviso: { es: 'NOTICE.md', en: 'NOTICE.md' }
};

/* Carpetas que el workflow copia al sitio: sus archivos se enlazan en local. */
const COPIADAS = ['docs/', 'capsulas/', 'cuantica/salida/', 'assets/branding/'];

const t = (clave, valores) => window.portal.t(clave, valores);
let marked = null;
let mermaid = null;
let renderizado = 0;

function documentoPedido() {
  const doc = new URLSearchParams(location.search).get('doc');
  return Object.prototype.hasOwnProperty.call(DOCUMENTOS, doc) ? doc : 'readme';
}

/* Ruta del repositorio de un enlace relativo escrito en el documento «desde». */
function resolver(desde, enlace) {
  const partes = desde.split('/').slice(0, -1);
  for (const trozo of enlace.split('/')) {
    if (trozo === '..') partes.pop();
    else if (trozo !== '.' && trozo !== '') partes.push(trozo);
  }
  return partes.join('/') + (enlace.endsWith('/') ? '/' : '');
}

function esExterno(enlace) {
  return /^(?:[a-z][a-z0-9+.-]*:|\/\/)/i.test(enlace);
}

function buscarDocumento(ruta) {
  for (const [clave, rutas] of Object.entries(DOCUMENTOS)) {
    for (const [idioma, archivo] of Object.entries(rutas)) {
      if (archivo === ruta && !(clave === 'aviso' && idioma === 'en')) return { clave, idioma };
    }
  }
  return null;
}

/* Igual que GitHub: minúsculas, sin puntuación y con guiones por espacios. */
function ancla(texto, usadas) {
  const base = texto.trim().toLowerCase()
    .replace(/[^\p{L}\p{M}\p{N}\p{Pc} -]/gu, '')
    .replace(/ /g, '-');
  let id = base;
  for (let n = 1; usadas.has(id); n++) id = base + '-' + n;
  usadas.add(id);
  return id;
}

function ajustarEnlaces(articulo, ruta) {
  for (const a of articulo.querySelectorAll('a[href]')) {
    const href = a.getAttribute('href');
    if (!href || href.startsWith('#') || esExterno(href)) continue;
    const [camino, fragmento] = href.split('#');
    const destino = resolver(ruta, camino);
    const doc = buscarDocumento(destino);
    if (doc) {
      const idioma = doc.clave === 'aviso' ? window.portal.idioma() : doc.idioma;
      a.setAttribute('href', `documentacion.html?doc=${doc.clave}&lang=${idioma}${fragmento ? '#' + fragmento : ''}`);
    } else if (!destino.endsWith('.md') && COPIADAS.some((c) => destino.startsWith(c))) {
      a.setAttribute('href', destino + (fragmento ? '#' + fragmento : ''));
    } else {
      const tipo = destino.endsWith('/') || !/\.[^/]+$/.test(destino) ? 'tree' : 'blob';
      a.setAttribute('href', `${REPO}/${tipo}/${RAMA}/${destino.replace(/\/$/, '')}${fragmento ? '#' + fragmento : ''}`);
    }
  }
  for (const img of articulo.querySelectorAll('img[src]')) {
    const src = img.getAttribute('src');
    if (!esExterno(src)) img.setAttribute('src', resolver(ruta, src));
    img.loading = 'lazy';
    img.decoding = 'async';
  }
  // El portal es claro: la variante para modo oscuro de un <picture> quedaría invisible.
  for (const fuente of articulo.querySelectorAll('picture source[media*="prefers-color-scheme"]')) fuente.remove();
}

function ajustarTablas(articulo) {
  for (const tabla of articulo.querySelectorAll('table')) {
    const caja = document.createElement('div');
    caja.className = 'tabla-desplazable';
    tabla.replaceWith(caja);
    caja.appendChild(tabla);
  }
}

function ponerAnclas(articulo) {
  const usadas = new Set();
  for (const h of articulo.querySelectorAll('h1, h2, h3, h4, h5, h6')) h.id = ancla(h.textContent, usadas);
}

async function dibujarDiagramas(articulo, turno) {
  const bloques = articulo.querySelectorAll('pre > code.language-mermaid');
  if (!bloques.length) return;
  const nodos = [];
  for (const codigo of bloques) {
    const caja = document.createElement('div');
    caja.className = 'mermaid-caja';
    const pre = document.createElement('pre');
    pre.className = 'mermaid';
    pre.textContent = codigo.textContent;
    caja.appendChild(pre);
    codigo.parentElement.replaceWith(caja);
    nodos.push(pre);
  }
  try {
    if (!mermaid) {
      mermaid = (await import(MERMAID)).default;
      mermaid.initialize({ startOnLoad: false, securityLevel: 'strict', theme: 'default', fontFamily: 'system-ui, sans-serif' });
    }
    if (turno !== renderizado) return;
    await mermaid.run({ nodes: nodos, suppressErrors: true });
  } catch (error) {
    console.warn('Mermaid:', error);
  }
  // Mermaid atiende las llamadas en cola. Si mientras dibujaba llegó otra
  // renderización (un cambio de idioma o de documento), el artículo ya tiene
  // otros diagramas, todavía en cola: no son de esta renderización y no hay
  // que avisar de nada. Solo se revisan los nodos propios que siguen en la página.
  if (turno !== renderizado) return;
  for (const pre of nodos) {
    if (!pre.isConnected || dibujado(pre)) continue;
    const aviso = document.createElement('p');
    aviso.className = 'doc-aviso';
    aviso.textContent = t('diagrama_error');
    pre.before(aviso);
  }
}

/* Un diagrama está dibujado si Mermaid dejó su SVG, y no el de error. */
function dibujado(pre) {
  const svg = pre.querySelector('svg');
  return !!svg && svg.getAttribute('aria-roledescription') !== 'error' && !svg.querySelector('.error-icon');
}

function marcarPestana(doc) {
  for (const a of document.querySelectorAll('.pestanas a[data-doc]')) {
    if (a.getAttribute('data-doc') === doc) a.setAttribute('aria-current', 'page');
    else a.removeAttribute('aria-current');
  }
}

async function mostrar() {
  const turno = ++renderizado;
  const doc = documentoPedido();
  const idioma = window.portal.idioma();
  const ruta = DOCUMENTOS[doc][idioma];
  const articulo = document.getElementById('documento');
  const enGithub = document.getElementById('doc-github');
  marcarPestana(doc);
  enGithub.href = `${REPO}/blob/${RAMA}/${ruta}`;
  articulo.setAttribute('aria-busy', 'true');
  articulo.innerHTML = `<p class="doc-aviso">${t('cargando')}</p>`;
  try {
    const respuesta = await fetch(ruta, { cache: 'no-cache' });
    if (!respuesta.ok) throw new Error(`${ruta}: HTTP ${respuesta.status}`);
    const texto = await respuesta.text();
    if (!marked) marked = new (await import(MARKED)).Marked({ gfm: true });
    if (turno !== renderizado) return;
    articulo.innerHTML = marked.parse(texto);
    ponerAnclas(articulo);
    ajustarEnlaces(articulo, ruta);
    ajustarTablas(articulo);
    articulo.setAttribute('aria-busy', 'false');
    if (location.hash) {
      const destino = document.getElementById(decodeURIComponent(location.hash.slice(1)));
      if (destino) destino.scrollIntoView();
    }
    await dibujarDiagramas(articulo, turno);
  } catch (error) {
    console.warn('Documentación:', error);
    if (turno !== renderizado) return;
    articulo.innerHTML = '';
    const aviso = document.createElement('p');
    aviso.className = 'doc-aviso';
    aviso.append(t('error') + ' ');
    const enlace = document.createElement('a');
    enlace.href = `${REPO}/blob/${RAMA}/${ruta}`;
    enlace.textContent = ruta;
    aviso.append(enlace);
    articulo.append(aviso);
    articulo.setAttribute('aria-busy', 'false');
  }
}

await window.portal.listo;
mostrar();
document.addEventListener('portal:idioma', mostrar);

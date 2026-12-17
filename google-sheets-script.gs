/**
 * MI BAZAR – copia en Google Sheets
 * Pegar este código en: Hoja de Google > Extensiones > Apps Script
 * 1) Cambia la CLAVE de abajo por una palabra secreta tuya.
 * 2) Implementar > Nueva implementación > Aplicación web
 *    - Ejecutar como: Yo
 *    - Quién tiene acceso: Cualquier usuario
 * 3) Copia la URL que termina en /exec y pégala en la app (pestaña Más).
 */
const CLAVE = 'cambia-esta-clave';
// ID de la hoja (lo que va entre /d/ y /edit en su dirección). Vacío = la hoja donde está pegado el script.
const HOJA_ID = '';

const HOJAS = {
  Productos: {
    titulos: ['Nombre', 'Descripción', 'Categoría', 'En catálogo', 'Foto', 'Por caja', 'Costo unit.', 'Transporte', 'Costo final unit.', 'Precio de venta', 'Ganancia unidad', 'Eliminado'],
    fila: p => {
      const pr = preciosDe(p);
      return [p.nombre, p.descripcion, p.categoria || '', p.enCatalogo === false ? 'no' : 'sí', p.fotoUrl || '', p.porCaja, p.costoUnit, p.transporte, pr.costo,
        pr.unidad, redondo(pr.unidad - pr.costo), p.deleted ? 'sí' : ''];
    }
  },
  Movimientos: {
    titulos: ['Fecha', 'Tipo', 'Producto', 'Modo', 'Cantidad', 'Unidades', 'Precio/Costo unit.', 'Total', 'Ganancia', 'Usuario', 'Nota', 'Anulado'],
    fila: (m, nombres) => [new Date(m.fecha), m.tipo, nombres[m.productId] || '', m.modo || '', m.cantidad || m.cajas || '',
      m.tipo === 'venta' ? -m.unidades : m.unidades, m.tipo === 'venta' ? m.precioUnit : (m.costoUnit || ''), m.total || '',
      m.tipo === 'venta' ? redondo(m.total - m.costoUnit * m.unidades) : '', m.usuario || '', m.nota || '', m.deleted ? 'sí' : '']
  }
};

function redondo(n) { return Math.round((+n || 0) * 100) / 100; }

// Precios de venta: los escritos a mano en la app; si no hay, los calculados con % (productos antiguos)
function preciosDe(p) {
  const cu = p.porCaja ? (p.porCaja * p.costoUnit + (+p.transporte || 0)) / p.porCaja : 0;
  const calc = m => (m < 1 ? redondo(cu / (1 - m)) : 0);
  const fijo = (v, m) => (+v > 0 ? redondo(v) : calc(m));
  const u = fijo(p.precioUnidad, p.margenUnit); // un solo precio de venta
  return { costo: redondo(cu), unidad: u, mayor: u, caja: u };
}

// Categorías de los productos iniciales (se aplican una sola vez si nadie los editó).
const CATEGORIAS_INICIALES = { 'inicial-1': 'Zapateros y percheros', 'inicial-2': 'Zapateros y percheros',
  'inicial-3': 'Zapateros y percheros', 'inicial-4': 'Zapateros y percheros', 'inicial-5': 'Baño' };

function doGet(e) {
  if (e && e.parameter && e.parameter.catalogo) return salida(catalogo());
  return salida({ ok: true, mensaje: 'Mi Bazar: sincronización activa' });
}

// Datos PÚBLICOS para el catálogo de clientes: nunca costos, márgenes ni cantidades exactas.
function catalogo() {
  const ss = HOJA_ID ? SpreadsheetApp.openById(HOJA_ID) : SpreadsheetApp.getActiveSpreadsheet();
  const prods = leerDatos(ss, 'Productos'), movs = leerDatos(ss, 'Movimientos');
  const stock = {};
  movs.forEach(m => {
    if (m.deleted) return;
    stock[m.productId] = (stock[m.productId] || 0) + (m.tipo === 'venta' ? -m.unidades : m.unidades);
  });
  const hayMovs = movs.some(m => !m.deleted);
  const props = PropertiesService.getScriptProperties();
  const lista = prods.filter(p => !p.deleted && p.enCatalogo !== false).map(p => {
    const pr = preciosDe(p);
    return { id: p.id, nombre: p.nombre, descripcion: p.descripcion || '', categoria: p.categoria || 'Otros',
      foto: p.fotoUrl || p.foto || '', fotoChica: p.foto || '',
      precioUnidad: pr.unidad,
      disponible: hayMovs ? (stock[p.id] || 0) > 0 : true };
  }).sort((a, b) => a.nombre.localeCompare(b.nombre));
  return { ok: true, negocio: props.getProperty('negocio') || 'Mi Bazar', whatsapp: props.getProperty('whatsapp') || '',
    actualizado: Date.now(), productos: lista };
}

function leerDatos(ss, nombre) {
  const sh = ss.getSheetByName(nombre);
  if (!sh || sh.getLastRow() < 2) return [];
  const col = columnaDatos(sh);
  const out = [];
  if (!col) return out;
  sh.getRange(2, col, sh.getLastRow() - 1, 1).getValues().forEach(r => { try { if (r[0]) out.push(JSON.parse(r[0])); } catch (err) {} });
  return out;
}

// Guarda la foto grande en Google Drive (carpeta "Mi Bazar – fotos") y deja solo su dirección.
function subirFoto(p) {
  const datos = p.fotoPendiente;
  delete p.fotoPendiente;
  try {
    const m = /^data:(image\/\w+);base64,(.+)$/.exec(datos || '');
    if (!m) return;
    const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], (p.nombre || p.id) + '.jpg');
    const archivo = carpetaFotos().createFile(blob);
    archivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    p.fotoId = archivo.getId();
    p.fotoUrl = 'https://lh3.googleusercontent.com/d/' + archivo.getId();
    p.updatedAt = (p.updatedAt || 0) + 1; // así los celulares reciben la versión con la dirección de la foto
  } catch (err) { /* si falla, el catálogo usa la foto pequeña */ }
}

function carpetaFotos() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('carpetaFotos');
  if (id) { try { return DriveApp.getFolderById(id); } catch (err) {} }
  const c = DriveApp.createFolder('Mi Bazar – fotos');
  props.setProperty('carpetaFotos', c.getId());
  return c;
}

function borrarFoto(id) { try { DriveApp.getFileById(id).setTrashed(true); } catch (err) {} }

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return salida({ ok: false, error: 'Datos inválidos' }); }
  if (body.clave !== CLAVE) return salida({ ok: false, error: 'Clave incorrecta' });
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = HOJA_ID ? SpreadsheetApp.openById(HOJA_ID) : SpreadsheetApp.getActiveSpreadsheet();
    // Ajustes públicos del negocio (solo se guardan si vienen llenos)
    const aj = body.ajustes || {}, props = PropertiesService.getScriptProperties();
    if (aj.negocio) props.setProperty('negocio', String(aj.negocio).slice(0, 80));
    if (aj.whatsapp) props.setProperty('whatsapp', String(aj.whatsapp).replace(/[^0-9]/g, '').slice(0, 15));
    (body.products || []).forEach(p => { if (p && p.fotoPendiente) subirFoto(p); else if (p) delete p.fotoPendiente; });
    const products = combinar(ss, 'Productos', body.products || [], {});
    const nombres = {};
    products.forEach(p => nombres[p.id] = p.nombre);
    const movements = combinar(ss, 'Movimientos', body.movements || [], nombres);
    return salida({ ok: true, products: products, movements: movements });
  } finally {
    lock.releaseLock();
  }
}

// Columnas: A = id, B = actualizado, C.. = columnas legibles, última = datos (JSON)
function combinar(ss, nombre, entrantes, nombres) {
  const def = HOJAS[nombre];
  let sh = ss.getSheetByName(nombre);
  if (!sh) sh = ss.insertSheet(nombre);
  const ncol = def.titulos.length + 3;
  const mapa = {};
  const last = sh.getLastRow(), col = columnaDatos(sh);
  if (last > 1 && col) {
    sh.getRange(2, 1, last - 1, col).getValues().forEach(r => {
      if (!r[0]) return;
      try { mapa[r[0]] = JSON.parse(r[col - 1]); } catch (err) {}
    });
  }
  entrantes.forEach(x => {
    if (!x || !x.id) return;
    const y = mapa[x.id];
    if (!y || (x.updatedAt || 0) > (y.updatedAt || 0)) {
      if (y && y.fotoId && y.fotoId !== x.fotoId) borrarFoto(y.fotoId); // foto reemplazada o quitada
      mapa[x.id] = x;
    } else if (x.fotoId && x.fotoId !== y.fotoId) borrarFoto(x.fotoId); // foto subida pero el cambio era viejo
  });
  if (nombre === 'Productos') Object.keys(CATEGORIAS_INICIALES).forEach(id => {
    const p = mapa[id];
    if (p && p.updatedAt === 1 && p.categoria === undefined) {
      p.categoria = CATEGORIAS_INICIALES[id]; p.enCatalogo = true; p.updatedAt = 2;
    }
  });
  const todos = Object.keys(mapa).map(k => mapa[k]);
  if (nombre === 'Movimientos') todos.sort((a, b) => a.fecha - b.fecha);
  const filas = todos.map(x => [x.id, new Date(x.updatedAt || 0)].concat(def.fila(x, nombres), [JSON.stringify(x)]));
  sh.clearContents();
  sh.getRange(1, 1, 1, ncol).setValues([['id', 'Actualizado'].concat(def.titulos, ['datos (no tocar)'])]).setFontWeight('bold');
  if (filas.length) sh.getRange(2, 1, filas.length, ncol).setValues(filas);
  sh.setFrozenRows(1);
  return todos;
}

// Busca la columna "datos (no tocar)" por su título (así se pueden agregar columnas sin perder datos).
function columnaDatos(sh) {
  const lc = sh.getLastColumn();
  if (!lc) return 0;
  const t = sh.getRange(1, 1, 1, lc).getValues()[0];
  return t.indexOf('datos (no tocar)') + 1;
}

function salida(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

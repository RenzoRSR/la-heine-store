/*
  LA HEINE STORE · Conecta la web con tu Google Sheets y tu Google Calendar.

  Pestañas que crea en la hoja:
  - Inventario: cada modelo (color/diseño) con su precio y las unidades por talla. La web lo lee sola.
  - Ventas:     todas las ventas de todos los canales (Web, TikTok, Tienda, Instagram, WhatsApp).
                Cada fila nueva descuenta del inventario.
  - Pedidos:    los pedidos que llegan de la web. Al pasar el Estado a "Confirmado" se crea la venta
                y se descuenta el inventario. Si luego lo pasas a "Cancelado", se devuelve.
  - Correos:    los correos de "Entérate primero".
  Y en tu Google Calendar: un evento diario "📦 Despachos LA HEINE (N)" con los pedidos a despachar.

  CÓMO CONECTARLO (una sola vez, unos 5 minutos, desde el computador):
  1. Crea una hoja nueva en Google Sheets (sheets.new) y ponle de nombre "LA HEINE · Operación".
  2. En la hoja: Extensiones > Apps Script. Borra lo que aparece, pega TODO este archivo y guarda.
  3. Arriba, en la lista de funciones, elige "configurar" y dale Ejecutar. Autoriza con tu cuenta
     (pide permiso para la hoja y el Calendar). Esto crea las pestañas.
  4. Implementar > Nueva implementación > tipo "Aplicación web".
       Ejecutar como: Yo
       Quién tiene acceso: Cualquier persona
     Toca Implementar y copia la "URL de la aplicación web" (termina en /exec). Pásasela a Claude.
  Si después cambias este código: Implementar > Gestionar implementaciones > editar > Nueva versión.
*/

/* ---------- Ajustes ---------- */
const HORA_DESPACHO = 11;      // a qué hora quieres despachar (24 h). Pedidos después de esta hora pasan al siguiente día.
const DURACION_MIN = 60;       // cuánto dura el bloque de despachos en tu calendario
const DIAS_SIN_DESPACHO = [0]; // 0 = domingo. Esos días no se programan despachos.
const ZONA = 'America/Bogota';

const ESTADOS = ['Por confirmar', 'Confirmado', 'Despachado', 'Entregado', 'Cancelado'];
const CANALES = ['Web', 'TikTok', 'Tienda', 'Instagram', 'WhatsApp'];
const TALLAS = ['28', '30', '32', '34', '36', '38', '40', 'S', 'M', 'L', 'XL', 'Única'];
const CORTES = ['barrel', 'bordado', 'recto', 'wide-leg', 'baggy', 'super-baggy', 'sudadera-baggy', 'jorts',
  'oversize', 'acid-wash', 'boxy-fit', 'basica-terry', 'doble-manga',
  'hoodie-boxyfit', 'hoodie-oversize', 'hoodie-acidwash', 'hoodie-mediacremallera', 'ovejero',
  'chaqueta-algodon', 'chaqueta-denim', 'chaqueta-cuerina', 'chaqueta-bomber', 'accesorios'];

const INV_COLS = ['ID (fotos)', 'Corte', 'Nombre', 'Precio', 'Descripción', 'Color (código)', 'Etiqueta', 'Activo', ...TALLAS, 'Total'];
const INV_T0 = 9; // columna donde empiezan las tallas
const VENTAS_COLS = ['Fecha', 'Canal', 'ID (fotos)', 'Talla', 'Cantidad', 'Precio unitario', 'Total', 'Pedido', 'Notas', 'Descontado'];
const PED_COLS = ['Fecha', 'Código', 'Cliente', 'Celular', 'Correo', 'Entrega', 'Cédula', 'Oficina', 'Dirección', 'Barrio', 'Indicaciones',
  'Ciudad', 'Departamento', 'Pago', 'Prendas', 'Unidades', 'Subtotal web', 'Canal', 'Estado', 'Despachar el', 'Guía transportadora', 'Notas',
  'Detalle (no editar)', 'Descontado'];
const P = n => PED_COLS.indexOf(n) + 1;

/* ---------- Puesta en marcha ---------- */
function configurar() {
  const inv = hojaCon('Inventario', INV_COLS);
  if (inv.getLastRow() === 1) {
    const fila = ['baggy-carpenter-azul', 'baggy', 'Baggy Carpenter Azul Clásico', 139900,
      'Baggy tipo carpenter en azul clásico de denim, con un lavado desgastado que le da carácter desde el primer día. Trae los detalles del pantalón de trabajo de siempre: bolsillo lateral y tira martillera en la pierna. Bota ancha y caída suelta de la cadera al tobillo; con una camiseta boxy o un hoodie oversize, el fit está listo.',
      '#7f97b3', 'Nuevo', 'Sí'];
    TALLAS.forEach(t => fila.push(['28', '30', '32', '34'].includes(t) ? 1 : ''));
    inv.appendRow(fila);
  }
  const n = 1000;
  inv.getRange(2, 2, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(CORTES, true).build());
  inv.getRange(2, 8, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Sí', 'No'], true).build());
  inv.getRange(2, 4, n, 1).setNumberFormat('$#,##0');
  const tot = INV_T0 + TALLAS.length, a = colLetra(INV_T0), b = colLetra(tot - 1);
  inv.getRange(2, tot).setFormula(`=ARRAYFORMULA(IF(A2:A="",,MMULT(IFERROR(--(${a}2:${b}),0),TRANSPOSE(COLUMN(${a}1:${b}1)^0))))`);
  inv.getRange(1, INV_T0, 1, TALLAS.length).setHorizontalAlignment('center');
  inv.setFrozenColumns(3);

  const v = hojaCon('Ventas', VENTAS_COLS);
  v.getRange(2, 2, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(CANALES, true).build());
  v.getRange(2, 4, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(TALLAS, true).build());
  v.getRange(2, 6, n, 2).setNumberFormat('$#,##0');

  hojaCon('Pedidos', PED_COLS);
  hojaCon('Correos', ['Fecha', 'Correo', 'Autoriza promociones', 'Origen']);
}

/* ---------- La web lee el inventario ---------- */
function doGet(e) {
  const inv = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Inventario');
  const refs = [];
  if (inv && inv.getLastRow() > 1) {
    const filas = inv.getRange(2, 1, inv.getLastRow() - 1, INV_COLS.length).getValues();
    filas.forEach(f => {
      const [id, corte, nombre, precio, desc, color, etiqueta, activo] = f;
      if (!id || !corte || !nombre || String(activo).trim().toLowerCase() === 'no') return;
      const sizes = [];
      TALLAS.forEach((t, i) => { const c = f[INV_T0 - 1 + i]; if (c !== '' && c !== null) sizes.push([t, Number(c) > 0 ? 1 : 0]); });
      const r = { id: String(id).trim(), style: String(corte).trim(), name: String(nombre).trim(), price: Number(precio) || null, sizes };
      if (desc) r.desc = String(desc);
      if (color) r.color = String(color);
      if (etiqueta) r.tag = String(etiqueta);
      refs.push(r);
    });
  }
  return ContentService.createTextOutput(JSON.stringify({ refs })).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const p = (e && e.parameter) || {};
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (p.tipo === 'pedido') return guardarPedido(p);
    return guardarCorreo(p);
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Correos ---------- */
function guardarCorreo(p) {
  const correo = String(p.correo || '').trim().toLowerCase();
  if (correo.length > 120 || !/^[^\s@=+\-][^\s@]*@[^\s@]+\.[^\s@]+$/.test(correo)) return responder('invalido');
  if (p.acepta !== 'si') return responder('invalido');

  const hoja = hojaCon('Correos', ['Fecha', 'Correo', 'Autoriza promociones', 'Origen']);
  const filas = hoja.getLastRow() - 1;
  const existentes = filas > 0 ? hoja.getRange(2, 2, filas, 1).getValues().map(f => String(f[0])) : [];
  if (existentes.includes(correo)) return responder('repetido');

  hoja.appendRow([new Date(), correo, 'Sí', 'Web · Entérate primero']);
  return responder('ok');
}

/* ---------- Pedidos de la web ---------- */
function guardarPedido(p) {
  const limpio = (v, max) => String(v || '').replace(/^[=+\-@]+/, '').trim().slice(0, max);
  const codigo = limpio(p.codigo, 20), nombre = limpio(p.nombre, 60), ciudad = limpio(p.ciudad, 60);
  const celular = String(p.celular || '').replace(/\D/g, '').slice(0, 10), correo = limpio(p.correo, 120).toLowerCase();
  const depto = limpio(p.depto, 40), direccion = limpio(p.direccion, 120), barrio = limpio(p.barrio, 60), indicaciones = limpio(p.indicaciones, 160);
  const entrega = p.entrega === 'Oficina' ? 'Oficina' : 'Domicilio';
  const cedula = String(p.cedula || '').replace(/\D/g, '').slice(0, 12), oficina = limpio(p.oficina, 120);
  const pago = p.pago === 'Anticipado' ? 'Anticipado' : 'Contraentrega';
  const items = limpio(p.items, 600);
  const unidades = Math.max(0, Math.min(99, parseInt(p.unidades, 10) || 0));
  const total = Math.max(0, Math.min(50000000, parseInt(p.total, 10) || 0));
  let detalle = [];
  try {
    detalle = JSON.parse(p.detalle || '[]').slice(0, 30).map(l => ({
      id: limpio(l.id, 60), talla: limpio(l.talla, 10), cant: Math.max(1, Math.min(20, parseInt(l.cant, 10) || 1)), precio: Math.max(0, parseInt(l.precio, 10) || 0)
    })).filter(l => l.id && TALLAS.includes(l.talla));
  } catch (err) {}
  if (!codigo || !nombre || !items) return responder('invalido');

  const despacho = proximoDespacho(new Date());
  const hoja = hojaCon('Pedidos', PED_COLS);
  hoja.appendRow([new Date(), codigo, nombre, "'" + celular, correo, entrega, cedula ? "'" + cedula : '', oficina, direccion, barrio, indicaciones,
    ciudad, depto, pago, items, unidades, total || '', 'Web', ESTADOS[0], despacho, '', '', JSON.stringify(detalle), '']);
  const fila = hoja.getLastRow();
  hoja.getRange(fila, P('Estado')).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ESTADOS, true).build());
  hoja.getRange(fila, P('Subtotal web')).setNumberFormat('$#,##0');
  hoja.getRange(fila, P('Despachar el')).setNumberFormat('dd/mm/yyyy');

  const destino = entrega === 'Oficina'
    ? 'Recoge en oficina' + (oficina ? ' ' + oficina : '') + ' · CC ' + cedula
    : direccion + ', ' + barrio + (indicaciones ? ' (' + indicaciones + ')' : '');
  agregarAlCalendar(despacho, `• ${codigo} · ${nombre} · ${celular} · ${pago}\n   ${destino} · ${ciudad}, ${depto}\n   ${items}${total ? ' · $' + total.toLocaleString('es-CO') : ''}`);
  return responder('ok');
}

/* ---------- Al editar la hoja: confirmar pedidos y registrar ventas ---------- */
function onEdit(e) {
  if (!e || !e.range) return;
  const hoja = e.range.getSheet(), nombre = hoja.getName(), fila = e.range.getRow();
  if (fila < 2) return;
  if (nombre === 'Pedidos' && e.range.getColumn() <= P('Estado') && e.range.getLastColumn() >= P('Estado')) {
    for (let r = fila; r <= e.range.getLastRow(); r++) revisarPedido(hoja, r);
  }
  if (nombre === 'Ventas') {
    for (let r = fila; r <= e.range.getLastRow(); r++) revisarVenta(hoja, r);
  }
}

function revisarPedido(hoja, r) {
  const estado = hoja.getRange(r, P('Estado')).getValue();
  const marca = hoja.getRange(r, P('Descontado'));
  const codigo = hoja.getRange(r, P('Código')).getValue();
  const cuenta = ['Confirmado', 'Despachado', 'Entregado'].includes(estado);
  if (cuenta && !marca.getValue()) {
    let detalle = [];
    try { detalle = JSON.parse(hoja.getRange(r, P('Detalle (no editar)')).getValue() || '[]'); } catch (err) {}
    const ventas = hojaCon('Ventas', VENTAS_COLS);
    detalle.forEach(l => {
      ventas.appendRow([new Date(), 'Web', l.id, l.talla, l.cant, l.precio || '', l.precio ? l.precio * l.cant : '', codigo, '', '']);
      revisarVenta(ventas, ventas.getLastRow());
    });
    marca.setValue(new Date());
  } else if (estado === 'Cancelado' && marca.getValue()) {
    const ventas = hojaCon('Ventas', VENTAS_COLS);
    const datos = ventas.getLastRow() > 1 ? ventas.getRange(2, 1, ventas.getLastRow() - 1, VENTAS_COLS.length).getValues() : [];
    datos.forEach((f, i) => {
      if (f[7] === codigo && f[9] && Number(f[4]) > 0) {
        moverInventario(f[2], String(f[3]), Number(f[4]));
        ventas.getRange(i + 2, 9).setValue('Cancelado: inventario devuelto');
        ventas.getRange(i + 2, 5).setValue(0);
      }
    });
    marca.setValue('');
  }
}

function revisarVenta(hoja, r) {
  const f = hoja.getRange(r, 1, 1, VENTAS_COLS.length).getValues()[0];
  const [fecha, canal, id, talla, cant, precio, total, , , descontado] = f;
  if (descontado || !id || !talla || !(Number(cant) > 0)) return;
  if (!fecha) hoja.getRange(r, 1).setValue(new Date());
  if (!canal) hoja.getRange(r, 2).setValue('Tienda');
  if (!precio) { const pr = precioDe(id); if (pr) hoja.getRange(r, 6).setValue(pr); }
  const pu = Number(hoja.getRange(r, 6).getValue()) || 0;
  if (!total && pu) hoja.getRange(r, 7).setValue(pu * Number(cant));
  const ok = moverInventario(id, String(talla), -Number(cant));
  hoja.getRange(r, 10).setValue(ok ? new Date() : 'No encontré ese ID o talla en Inventario');
}

function moverInventario(id, talla, delta) {
  const inv = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Inventario');
  if (!inv || inv.getLastRow() < 2) return false;
  const ids = inv.getRange(2, 1, inv.getLastRow() - 1, 1).getValues().map(x => String(x[0]).trim());
  const i = ids.indexOf(String(id).trim()), t = TALLAS.indexOf(talla);
  if (i < 0 || t < 0) return false;
  const celda = inv.getRange(i + 2, INV_T0 + t);
  celda.setValue(Math.max(0, (Number(celda.getValue()) || 0) + delta));
  return true;
}

function precioDe(id) {
  const inv = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Inventario');
  if (!inv || inv.getLastRow() < 2) return 0;
  const f = inv.getRange(2, 1, inv.getLastRow() - 1, 4).getValues().find(x => String(x[0]).trim() === String(id).trim());
  return f ? Number(f[3]) || 0 : 0;
}

/* ---------- Calendar: un solo evento por día con todos los pedidos de ese despacho ---------- */
function agregarAlCalendar(dia, linea) {
  const cal = CalendarApp.getDefaultCalendar();
  const inicio = new Date(dia); inicio.setHours(HORA_DESPACHO, 0, 0, 0);
  const fin = new Date(inicio.getTime() + DURACION_MIN * 60000);
  const prefijo = '📦 Despachos LA HEINE';
  const evento = cal.getEvents(inicio, fin).find(ev => ev.getTitle().indexOf(prefijo) === 0);
  const pie = '\n\nAntes de empacar, confirma cada pedido por WhatsApp y pásalo a "Confirmado" en la hoja "Pedidos" (eso descuenta el inventario).';
  if (evento) {
    const previo = evento.getDescription().split(pie)[0];
    const n = (previo.match(/^• /gm) || []).length + 1;
    evento.setTitle(`${prefijo} (${n})`);
    evento.setDescription(previo + '\n' + linea + pie);
  } else {
    const ev = cal.createEvent(`${prefijo} (1)`, inicio, fin, { description: linea + pie });
    ev.addPopupReminder(30);
  }
}

function proximoDespacho(ahora) {
  const d = new Date(Utilities.formatDate(ahora, ZONA, "yyyy-MM-dd'T'HH:mm:ss"));
  if (d.getHours() >= HORA_DESPACHO) d.setDate(d.getDate() + 1);
  while (DIAS_SIN_DESPACHO.includes(d.getDay())) d.setDate(d.getDate() + 1);
  d.setHours(0, 0, 0, 0);
  return d;
}

/* ---------- utilidades ---------- */
function hojaCon(nombre, encabezados) {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = libro.getSheetByName(nombre) || libro.insertSheet(nombre);
  if (hoja.getLastRow() === 0) {
    hoja.appendRow(encabezados);
    hoja.getRange(1, 1, 1, encabezados.length).setFontWeight('bold');
    hoja.setFrozenRows(1);
  }
  return hoja;
}

function colLetra(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }

function responder(estado) {
  return ContentService.createTextOutput(JSON.stringify({ estado: estado }))
    .setMimeType(ContentService.MimeType.JSON);
}

/* Prueba manual desde el editor: selecciona "probarPedido" y dale Ejecutar */
function probarPedido() {
  guardarPedido({ codigo: 'LHS-PRUEBA', nombre: 'Prueba', celular: '3001234567', correo: 'prueba@correo.com', entrega: 'Domicilio',
    direccion: 'Calle 1 # 2-3', barrio: 'Centro', indicaciones: 'Apto 101', ciudad: 'Bogotá', depto: 'Cundinamarca', pago: 'Contraentrega',
    items: 'Baggy Carpenter Azul Clásico T32 x1', unidades: '1', total: '139900',
    detalle: JSON.stringify([{ id: 'baggy-carpenter-azul', talla: '32', cant: 1, precio: 139900 }]) });
}

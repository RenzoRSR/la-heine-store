/*
  LA HEINE STORE · Conecta la web con tu Google Sheets y tu Google Calendar.

  Hace dos cosas:
  1. Guarda los correos de "Entérate primero" (hoja "Correos").
  2. Registra cada pedido de la web (hoja "Pedidos") y lo pone en tu Google Calendar
     dentro de un evento diario "📦 Despachos LA HEINE", a la hora de despacho.

  CÓMO CONECTARLO (una sola vez, unos 5 minutos, desde el computador):
  1. Crea una hoja nueva en Google Sheets (sheets.new) y ponle de nombre "LA HEINE · Operación".
  2. En la hoja: Extensiones > Apps Script. Borra lo que aparece, pega TODO este archivo y guarda.
  3. Implementar > Nueva implementación > tipo "Aplicación web".
       Ejecutar como: Yo
       Quién tiene acceso: Cualquier persona
     Toca Implementar y autoriza con tu cuenta (pide permiso para la hoja y el Calendar).
  4. Copia la "URL de la aplicación web" (termina en /exec) y pásasela a Claude,
     o pégala en index.html en  const SHEET_URL = '';
  Si después cambias este código: Implementar > Gestionar implementaciones > editar > Nueva versión.
*/

/* ---------- Ajustes ---------- */
const HORA_DESPACHO = 11;      // a qué hora quieres despachar (24 h). Pedidos después de esta hora pasan al siguiente día.
const DURACION_MIN = 60;       // cuánto dura el bloque de despachos en tu calendario
const DIAS_SIN_DESPACHO = [0]; // 0 = domingo. Esos días no se programan despachos.
const ZONA = 'America/Bogota';

const ESTADOS = ['Por confirmar', 'Confirmado', 'Despachado', 'Entregado', 'Cancelado'];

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

/* ---------- Pedidos ---------- */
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
  if (!codigo || !nombre || !items) return responder('invalido');

  const despacho = proximoDespacho(new Date());
  const hoja = hojaCon('Pedidos', ['Fecha', 'Código', 'Cliente', 'Celular', 'Correo', 'Entrega', 'Cédula', 'Oficina', 'Dirección', 'Barrio', 'Indicaciones', 'Ciudad', 'Departamento', 'Pago', 'Prendas', 'Unidades', 'Subtotal web', 'Canal', 'Estado', 'Despachar el', 'Guía transportadora', 'Notas']);
  hoja.appendRow([new Date(), codigo, nombre, "'" + celular, correo, entrega, cedula ? "'" + cedula : '', oficina, direccion, barrio, indicaciones, ciudad, depto, pago, items, unidades, total || '', 'Web', ESTADOS[0], despacho, '', '']);
  const fila = hoja.getLastRow();
  hoja.getRange(fila, 19).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ESTADOS, true).build());
  hoja.getRange(fila, 17).setNumberFormat('$#,##0');
  hoja.getRange(fila, 20).setNumberFormat('dd/mm/yyyy');

  agregarAlCalendar(despacho, `• ${codigo} · ${nombre} · ${celular} · ${pago}\n   ${entrega === 'Oficina' ? 'Recoge en oficina' + (oficina ? ' ' + oficina : '') + ' · CC ' + cedula : direccion + ', ' + barrio + (indicaciones ? ' (' + indicaciones + ')' : '')} · ${ciudad}, ${depto}\n   ${items}${total ? ' · $' + total.toLocaleString('es-CO') : ''}`);
  return responder('ok');
}

/* Un solo evento por día con todos los pedidos de ese despacho */
function agregarAlCalendar(dia, linea) {
  const cal = CalendarApp.getDefaultCalendar();
  const inicio = new Date(dia); inicio.setHours(HORA_DESPACHO, 0, 0, 0);
  const fin = new Date(inicio.getTime() + DURACION_MIN * 60000);
  const prefijo = '📦 Despachos LA HEINE';
  const evento = cal.getEvents(inicio, fin).find(ev => ev.getTitle().indexOf(prefijo) === 0);
  const pie = '\n\nAntes de empacar, confirma cada pedido por WhatsApp. Actualiza el estado en la hoja "Pedidos".';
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

function responder(estado) {
  return ContentService.createTextOutput(JSON.stringify({ estado: estado }))
    .setMimeType(ContentService.MimeType.JSON);
}

/* Prueba manual desde el editor: selecciona "probarPedido" y dale Ejecutar */
function probarPedido() {
  guardarPedido({ codigo: 'LHS-PRUEBA', nombre: 'Prueba', celular: '3001234567', correo: 'prueba@correo.com', direccion: 'Calle 1 # 2-3', barrio: 'Centro', indicaciones: 'Apto 101', ciudad: 'Bogotá', depto: 'Cundinamarca', pago: 'Contraentrega', items: 'Baggy Carpenter Azul Clásico T32 x1', unidades: '1', total: '139900' });
}

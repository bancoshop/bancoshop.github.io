/**
 * BANCO SHOP - Pedidos web (etapa 2).
 *
 * Archivo nuevo del proyecto. No modifica funciones existentes: para grabar ventas
 * usa registrarVenta() y para anular, anularVenta(), las mismas que usa el local.
 *
 * Flujo (por ahora se paga al retirar):
 *   Efectivo o Tarjeta: RESERVADO -> (shop marca listo, se avisa por mail) LISTO -> (shop cobra) ENTREGADO
 *   Sin retirar: vence al terminar el día de retiro elegido -> VENCIDO (libera stock)
 *
 * La venta entra en la hoja Ventas al entregar, como 'Efectivo' o 'Tarjeta',
 * origen 'ecommerce efectivo' o 'ecommerce tarjeta'.
 * Mientras no hay venta grabada, las unidades quedan reservadas: la web muestra stock - reservado.
 *
 * Propiedades del script (Configuración del proyecto > Propiedades del script):
 *   PIN_PEDIDOS          obligatorio. PIN del panel del shop.
 *   DATOS_TRANSFERENCIA  texto con alias / CBU / titular que ve el cliente.
 *   MAIL_SHOP            opcional. Mail que recibe aviso de cada pedido nuevo. También es el
 *                        "responder a" del mail al cliente.
 *   MAILS_CLIENTE        'SI' para mandarle al cliente el mail de confirmación. Sale desde la cuenta
 *                        que hizo la implementación: activarlo cuando esa sea la cuenta del shop.
 */

const SHEET_PEDIDOS = 'Pedidos';
const PED_COL = {
  ID: 1, FECHA: 2, ESTADO: 3, PAGO: 4, NOMBRE: 5, TELEFONO: 6, EMAIL: 7, RETIRO: 8,
  DETALLE: 9, ITEMS: 10, TOTAL: 11, VENCE: 12, VENTA_ID: 13, HISTORIAL: 14,
};
const PED_NCOLS = 14;
const PED_HEADERS = ['Pedido', 'Fecha', 'Estado', 'Pago', 'Nombre', 'Teléfono', 'Email', 'Retiro',
  'Detalle', 'Items (no editar)', 'Total', 'Vence', 'VentaID', 'Historial'];

const MAX_UNIDADES_PEDIDO = 20;
const PAGOS_WEB = { Efectivo: 'Efectivo', Tarjeta: 'Tarjeta', Transferencia: 'Tarjeta' }; // pago web -> método en Ventas (define el precio)
const PAGOS_OFRECIDOS = ['Efectivo', 'Tarjeta']; // por ahora se paga al retirar

// Fechas de retiro. Para sumar o sacar fechas, editar esta lista (mes de 1 a 12, horas de 0 a 23).
// Una fecha se ofrece en la web hasta la hora de inicio del retiro.
const RETIROS_WEB = [
  { id: 'R-1912', label: 'Sábado 19/12 de 18 a 20 hs · Boutique del club', anio: 2026, mes: 12, dia: 19, desde: 18, hasta: 20 },
  { id: 'R-2312', label: 'Miércoles 23/12 de 12 a 21 hs · Administración del club', anio: 2026, mes: 12, dia: 23, desde: 12, hasta: 21 },
  { id: 'R-3012', label: 'Miércoles 30/12 de 12 a 21 hs · Administración del club', anio: 2026, mes: 12, dia: 30, desde: 12, hasta: 21 },
];

function retirosDisponibles_() {
  const ahora = Date.now();
  return RETIROS_WEB.filter(function (r) { return new Date(r.anio, r.mes - 1, r.dia, r.desde).getTime() > ahora; });
}

/** El pedido queda reservado hasta el final del día de retiro. */
function venceRetiro_(r) {
  return new Date(r.anio, r.mes - 1, r.dia, 23, 59);
}

const EST = {
  ESPERANDO_PAGO: 'Esperando transferencia',
  RESERVADO: 'Reservado (paga al retirar)',
  PAGADO: 'Pagado',
  LISTO: 'Listo para retirar',
  ENTREGADO: 'Entregado',
  VENCIDO: 'Vencido',
  CANCELADO: 'Cancelado',
};
const EST_ACTIVOS = [EST.ESPERANDO_PAGO, EST.RESERVADO, EST.PAGADO, EST.LISTO];

// ============================================================
// HOJA
// ============================================================

function hojaPedidos_() {
  let sh = SS.getSheetByName(SHEET_PEDIDOS);
  if (sh) return sh;
  sh = SS.insertSheet(SHEET_PEDIDOS);
  sh.getRange(1, 1, 1, PED_NCOLS).setValues([PED_HEADERS])
    .setFontWeight('bold').setBackground('#0a2f5c').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  sh.setColumnWidth(PED_COL.DETALLE, 320);
  sh.setColumnWidth(PED_COL.ITEMS, 120);
  sh.setColumnWidth(PED_COL.HISTORIAL, 320);
  return sh;
}

function leerPedidos_() {
  const sh = hojaPedidos_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, PED_NCOLS).getValues().map(function (r, i) {
    let items = [];
    try { items = JSON.parse(r[PED_COL.ITEMS - 1] || '[]'); } catch (e) { items = []; }
    return {
      fila: i + 2,
      id: String(r[PED_COL.ID - 1] || ''),
      fecha: r[PED_COL.FECHA - 1],
      estado: String(r[PED_COL.ESTADO - 1] || ''),
      pago: String(r[PED_COL.PAGO - 1] || ''),
      nombre: String(r[PED_COL.NOMBRE - 1] || ''),
      telefono: String(r[PED_COL.TELEFONO - 1] || ''),
      email: String(r[PED_COL.EMAIL - 1] || ''),
      retiro: String(r[PED_COL.RETIRO - 1] || ''),
      detalle: String(r[PED_COL.DETALLE - 1] || ''),
      items: items,
      total: Number(r[PED_COL.TOTAL - 1]) || 0,
      vence: r[PED_COL.VENCE - 1],
      ventaId: String(r[PED_COL.VENTA_ID - 1] || ''),
      historial: String(r[PED_COL.HISTORIAL - 1] || ''),
    };
  }).filter(function (p) { return p.id; });
}

function sello_(texto, usuario) {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM HH:mm') + ' ' + texto +
    (usuario ? ' (' + usuario + ')' : '');
}

function actualizarPedido_(p, cambios, nota, usuario) {
  const sh = hojaPedidos_();
  if (cambios.estado !== undefined) sh.getRange(p.fila, PED_COL.ESTADO).setValue(cambios.estado);
  if (cambios.ventaId !== undefined) sh.getRange(p.fila, PED_COL.VENTA_ID).setValue(cambios.ventaId);
  if (nota) {
    const h = p.historial ? p.historial + '\n' : '';
    sh.getRange(p.fila, PED_COL.HISTORIAL).setValue(h + sello_(nota, usuario));
  }
}

/** Un pedido reserva stock mientras está activo y su venta todavía no se grabó. */
function reservaStock_(p, ahora) {
  if (p.ventaId) return false;
  if (EST_ACTIVOS.indexOf(p.estado) === -1) return false;
  return !(p.vence instanceof Date) || p.vence.getTime() > ahora;
}

/** Pasa a VENCIDO los pedidos sin venta cuyo plazo terminó. Devuelve cuántos venció. */
function vencerPedidos_() {
  const ahora = Date.now();
  let n = 0;
  leerPedidos_().forEach(function (p) {
    if (p.ventaId || EST_ACTIVOS.indexOf(p.estado) === -1) return;
    if (p.vence instanceof Date && p.vence.getTime() <= ahora) {
      actualizarPedido_(p, { estado: EST.VENCIDO }, 'Venció sin retirar/pagar; stock liberado');
      n++;
    }
  });
  if (n) limpiarCacheCatalogo_();
  return n;
}

/** { cod: unidades reservadas } */
function reservasPorCod_() {
  const ahora = Date.now();
  const out = {};
  leerPedidos_().forEach(function (p) {
    if (!reservaStock_(p, ahora)) return;
    p.items.forEach(function (it) { out[it.cod] = (out[it.cod] || 0) + (Number(it.cantidad) || 0); });
  });
  return out;
}

function limpiarCacheCatalogo_() {
  CacheService.getScriptCache().remove(WEB_CACHE_KEY);
}

// ============================================================
// CREAR PEDIDO (lo llama la web por POST)
// ============================================================

/**
 * d = { nombre, telefono, email, retiro: 'Shop'|'Administración', pago: 'Transferencia'|'Efectivo',
 *       items: [{ cod, cantidad }], clientId, web (trampa para bots: tiene que venir vacío) }
 */
function crearPedido_(d) {
  d = d || {};
  if (d.web) return { ok: false, error: 'Pedido inválido.' };
  const nombre = String(d.nombre || '').trim().slice(0, 80);
  const telefono = String(d.telefono || '').replace(/[^\d+]/g, '').slice(0, 20);
  const email = String(d.email || '').trim().slice(0, 100);
  const slot = retirosDisponibles_().filter(function (r) { return r.id === d.retiro; })[0];
  const retiro = slot ? slot.label : '';
  const pago = d.pago;
  if (nombre.length < 3) return { ok: false, error: 'Completá tu nombre y apellido.' };
  if (telefono.replace(/\D/g, '').length < 8) return { ok: false, error: 'Completá un teléfono válido.' };
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return { ok: false, error: 'Completá un mail válido para recibir la confirmación.' };
  if (!retiro) return { ok: false, error: 'Elegí una fecha de retiro disponible.' };
  if (PAGOS_OFRECIDOS.indexOf(pago) === -1) return { ok: false, error: 'Elegí cómo vas a pagar: efectivo o tarjeta.' };

  const agrupado = {};
  (Array.isArray(d.items) ? d.items : []).forEach(function (it) {
    const cod = String(it && it.cod || '').trim();
    const q = Math.floor(Number(it && it.cantidad) || 0);
    if (cod && q > 0) agrupado[cod] = (agrupado[cod] || 0) + q;
  });
  const cods = Object.keys(agrupado);
  if (!cods.length) return { ok: false, error: 'El pedido está vacío.' };
  const unidades = cods.reduce(function (a, c) { return a + agrupado[c]; }, 0);
  if (unidades > MAX_UNIDADES_PEDIDO) return { ok: false, error: 'Máximo ' + MAX_UNIDADES_PEDIDO + ' unidades por pedido.' };

  const cache = CacheService.getScriptCache();
  const clientKey = d.clientId ? 'ped_cli_' + String(d.clientId).slice(0, 40) : '';
  if (clientKey) {
    const previo = cache.get(clientKey);
    if (previo) return JSON.parse(previo); // doble envío: devolver el mismo pedido
  }
  const rlKey = 'ped_tel_' + telefono.replace(/\D/g, '');
  if (cache.get(rlKey)) return { ok: false, error: 'Ya recibimos un pedido con ese teléfono hace instantes. Esperá un minuto.' };

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let res;
  try {
    vencerPedidos_();
    const inv = indexInventarioPorCod_(SS.getSheetByName(SHEET_INV));
    const reservas = reservasPorCod_();
    const metodo = PAGOS_WEB[pago];
    const sinStock = [];
    const lineas = [];
    let total = 0;
    cods.forEach(function (cod) {
      const prod = inv[cod];
      const activo = prod && String(prod.activo).trim().toLowerCase().indexOf('s') === 0;
      const precio = prod ? (metodo === 'Tarjeta' ? prod.precioTarjeta : prod.precioEfectivo) : 0;
      const disp = prod ? Math.max(0, prod.stockActual - (reservas[cod] || 0)) : 0;
      if (!prod || !activo || !precio) { sinStock.push({ cod: cod, disponible: 0 }); return; }
      if (agrupado[cod] > disp) { sinStock.push({ cod: cod, disponible: disp }); return; }
      total += precio * agrupado[cod];
      lineas.push({ cod: cod, cantidad: agrupado[cod], precio: precio, articulo: prod.articulo });
    });
    if (sinStock.length) {
      res = { ok: false, error: 'Algunos productos ya no tienen stock suficiente.', sinStock: sinStock };
    } else {
      const sh = hojaPedidos_();
      const existentes = {};
      leerPedidos_().forEach(function (p) { existentes[p.id] = true; });
      let id;
      do { id = 'W-' + Math.random().toString(36).slice(2, 6).toUpperCase(); } while (existentes[id] || id.length < 6);
      const ahora = new Date();
      const vence = venceRetiro_(slot);
      const detalle = lineas.map(function (l) {
        return l.cantidad + ' x ' + l.articulo + ' (' + l.cod + ') $' + (l.precio * l.cantidad).toLocaleString('es-AR');
      }).join('\n');
      const estado = EST.RESERVADO;
      sh.appendRow([id, ahora, estado, pago, nombre, telefono, email, retiro, detalle,
        JSON.stringify(lineas.map(function (l) { return { cod: l.cod, cantidad: l.cantidad, precio: l.precio }; })),
        total, vence, '', sello_('Pedido creado desde la web')]);
      SpreadsheetApp.flush();
      limpiarCacheCatalogo_();
      res = {
        ok: true, pedidoId: id, total: total, pago: pago, retiro: retiro, estado: estado,
        vence: Utilities.formatDate(vence, Session.getScriptTimeZone(), 'dd/MM/yyyy'),
      };
      avisarShop_(res, nombre, telefono, detalle);
      confirmarCliente_(res, nombre, email, detalle);
    }
  } finally {
    lock.releaseLock();
  }
  if (res.ok) {
    cache.put(rlKey, '1', 60);
    if (clientKey) cache.put(clientKey, JSON.stringify(res), 600);
  }
  return res;
}

function mailCliente_(email, asunto, cuerpo) {
  const props = PropertiesService.getScriptProperties();
  if (String(props.getProperty('MAILS_CLIENTE') || '').toUpperCase() !== 'SI' || !email) return false;
  const shop = props.getProperty('MAIL_SHOP') || '';
  try {
    const op = { name: 'Banco Shop' };
    if (shop) op.replyTo = shop;
    MailApp.sendEmail(email, asunto, cuerpo, op);
    return true;
  } catch (e) { return false; } // el pedido sigue igual aunque falle el mail
}

function textoPago_(pago, total) {
  return 'Total a pagar al retirar: $' + Number(total).toLocaleString('es-AR') + (pago === 'Tarjeta' ? ' con tarjeta' : ' en efectivo') + '.' +
    '\nPor ahora el pago se hace al momento de retirar el pedido.';
}

function confirmarCliente_(res, nombre, email, detalle) {
  const cuerpo = 'Hola ' + nombre.split(' ')[0] + ',\n\nRecibimos tu pedido ' + res.pedidoId + '.\n\n' + detalle +
    '\n\n' + textoPago_(res.pago, res.total) +
    '\n\nRetiro: ' + res.retiro + '. Te lo reservamos hasta ese día. Llevá tu DNI.' +
    '\nTe avisamos por mail cuando el pedido esté listo para retirar.' +
    '\n\nBanco Shop\nClub Atlético Banco de la Nación Argentina';
  mailCliente_(email, 'Tu pedido ' + res.pedidoId + ' en Banco Shop', cuerpo);
}

/** Mail al comprador cuando el shop marca el pedido como listo. */
function avisarListo_(p) {
  const cuerpo = 'Hola ' + p.nombre.split(' ')[0] + ',\n\nTu pedido ' + p.id + ' ya está listo para retirar.\n\n' + p.detalle +
    '\n\n' + textoPago_(p.pago, p.total) +
    '\n\nRetiro: ' + p.retiro + '. Club Banco Nación, Fray Luis Beltrán 2760, Grand Bourg. Llevá tu DNI.' +
    '\n\nBanco Shop\nClub Atlético Banco de la Nación Argentina';
  return mailCliente_(p.email, 'Tu pedido ' + p.id + ' está listo para retirar', cuerpo);
}

function avisarShop_(res, nombre, telefono, detalle) {
  const to = PropertiesService.getScriptProperties().getProperty('MAIL_SHOP');
  if (!to) return;
  try {
    MailApp.sendEmail(to, 'Pedido web ' + res.pedidoId + ' · ' + res.pago + ' · $' + res.total.toLocaleString('es-AR'),
      'Pedido ' + res.pedidoId + '\nEstado: ' + res.estado + '\nCliente: ' + nombre + ' · ' + telefono +
      '\nRetira: ' + res.retiro + '\n\n' + detalle +
      '\n\nTotal a cobrar al retirar (' + res.pago.toLowerCase() + '): $' + res.total.toLocaleString('es-AR') +
      '\n\nCuando esté preparado, marcalo "Listo" en el panel: al comprador le llega un mail para que lo retire.', { name: 'Banco Shop web' });
  } catch (e) { /* el pedido queda grabado aunque falle el mail */ }
}

// ============================================================
// PANEL DEL SHOP (lo llama PanelPedidos.html con google.script.run)
// ============================================================

function validarPin_(pin) {
  const ok = PropertiesService.getScriptProperties().getProperty('PIN_PEDIDOS');
  if (!ok) throw new Error('Falta configurar PIN_PEDIDOS en las propiedades del script.');
  if (String(pin || '') !== ok) throw new Error('PIN incorrecto.');
}

function panelPedidos(pin, todos) {
  validarPin_(pin);
  vencerPedidos_();
  const tz = Session.getScriptTimeZone();
  const limite = Date.now() - 30 * 864e5;
  return leerPedidos_().filter(function (p) {
    if (EST_ACTIVOS.indexOf(p.estado) !== -1) return true;
    return todos && p.fecha instanceof Date && p.fecha.getTime() > limite;
  }).map(function (p) {
    return {
      id: p.id, estado: p.estado, pago: p.pago, nombre: p.nombre, telefono: p.telefono, email: p.email,
      retiro: p.retiro, detalle: p.detalle, total: p.total, ventaId: p.ventaId, historial: p.historial,
      fecha: p.fecha instanceof Date ? Utilities.formatDate(p.fecha, tz, 'dd/MM HH:mm') : '',
      vence: p.vence instanceof Date ? Utilities.formatDate(p.vence, tz, 'dd/MM HH:mm') : '',
      orden: p.fecha instanceof Date ? p.fecha.getTime() : 0,
    };
  }).sort(function (a, b) { return b.orden - a.orden; });
}

function buscarPedido_(id) {
  const p = leerPedidos_().filter(function (x) { return x.id === id; })[0];
  if (!p) throw new Error('No se encontró el pedido ' + id + '.');
  return p;
}

function grabarVentaPedido_(p, usuario) {
  const metodo = PAGOS_WEB[p.pago];
  const r = registrarVenta({
    ventaId: 'V-WEB-' + p.id,
    vendedor: 'Ecommerce' + (usuario ? ' · ' + usuario : ''),
    cliente: p.nombre + ' · ' + p.telefono + ' · ' + p.id,
    metodoPago: metodo,
    items: p.items.map(function (i) { return { cod: i.cod, cantidad: i.cantidad }; }),
    timestampLocal: Date.now(),
    origen: 'ecommerce ' + p.pago.toLowerCase(),
  });
  return r;
}

/**
 * accion: 'pago' (confirma transferencia), 'listo', 'entregado', 'cancelar'.
 * Devuelve { ok, aviso? }.
 */
function accionPedido(pin, id, accion, usuario) {
  validarPin_(pin);
  usuario = String(usuario || '').trim().slice(0, 40);
  if (!usuario) throw new Error('Completá tu nombre arriba antes de operar.');
  let p = buscarPedido_(id);
  let aviso = '';
  let info = '';

  if (accion === 'pago') {
    if (p.pago !== 'Transferencia' || p.estado !== EST.ESPERANDO_PAGO) throw new Error('Este pedido no está esperando una transferencia.');
    const r = grabarVentaPedido_(p, usuario);
    p = buscarPedido_(id);
    actualizarPedido_(p, { estado: EST.PAGADO, ventaId: r.ventaId }, 'Transferencia confirmada, venta grabada $' + r.total.toLocaleString('es-AR'), usuario);
    if (r.total !== p.total) aviso = 'Ojo: el precio cambió desde que se hizo el pedido. Se grabó $' + r.total.toLocaleString('es-AR') + '.';
  } else if (accion === 'listo') {
    if ([EST.PAGADO, EST.RESERVADO].indexOf(p.estado) === -1) throw new Error('Solo se puede marcar listo un pedido pagado o reservado.');
    const mandado = avisarListo_(p);
    actualizarPedido_(p, { estado: EST.LISTO }, 'Marcado listo para retirar' + (mandado ? '; mail enviado al comprador' : ''), usuario);
    if (mandado) info = 'Listo. Le mandamos un mail a ' + p.email + ' avisando que puede retirarlo.';
    else aviso = 'Quedó listo, pero no se pudo mandar el mail al comprador. Avisale por WhatsApp.';
  } else if (accion === 'entregado') {
    if ([EST.PAGADO, EST.RESERVADO, EST.LISTO].indexOf(p.estado) === -1) throw new Error('Este pedido no se puede entregar.');
    if (!p.ventaId) {
      if (p.pago === 'Transferencia') throw new Error('Falta confirmar el pago antes de entregar.');
      const r = grabarVentaPedido_(p, usuario);
      p = buscarPedido_(id);
      actualizarPedido_(p, { estado: EST.ENTREGADO, ventaId: r.ventaId }, 'Entregado y cobrado (' + p.pago.toLowerCase() + ') $' + r.total.toLocaleString('es-AR'), usuario);
      if (r.total !== p.total) aviso = 'Ojo: el precio cambió desde que se hizo el pedido. Cobrá $' + r.total.toLocaleString('es-AR') + '.';
    } else {
      actualizarPedido_(p, { estado: EST.ENTREGADO }, 'Entregado', usuario);
    }
  } else if (accion === 'cancelar') {
    if (EST_ACTIVOS.indexOf(p.estado) === -1) throw new Error('Este pedido ya está cerrado.');
    if (p.ventaId) {
      anularVenta(p.ventaId, usuario); // falla si la venta ya entró en un cierre de caja
      aviso = 'Se anuló la venta ' + p.ventaId + '. Si el cliente ya pagó, hay que devolverle la plata.';
    }
    actualizarPedido_(p, { estado: EST.CANCELADO }, 'Cancelado' + (p.ventaId ? ' y venta anulada' : ''), usuario);
  } else {
    throw new Error('Acción desconocida.');
  }
  limpiarCacheCatalogo_();
  return { ok: true, aviso: aviso, info: info };
}

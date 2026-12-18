/**
 * BANCO SHOP - API para el ecommerce.
 *
 * Archivo nuevo del proyecto. No modifica ninguna función existente.
 * Lo único que cambia en Código.gs es la primera línea de doGet (ver README).
 *
 * GET  <url /exec>?action=catalogo
 *   -> { ok:true, actualizado:'...', productos:[{ cod, articulo, categoria, deporte,
 *        precioTarjeta, precioEfectivo, stock }] }
 *   Solo productos activos. stock = stock actual - lo reservado en pedidos web.
 *   NUNCA devuelve costo, costo total ni margen.
 * GET  <url /exec>?action=pedidos  -> panel del shop (pide PIN). Ver Pedidos.gs.
 * POST <url /exec>  body (text/plain) = JSON { action:'crearPedido', ... } -> ver crearPedido_()
 */

const WEB_CACHE_KEY = 'web_catalogo_v1';
const WEB_CACHE_SEG = 60; // el stock se refresca como mucho cada 1 minuto

function apiGet_(e) {
  let out;
  try {
    const action = String(e.parameter.action || '');
    if (action === 'catalogo') out = webCatalogo_();
    else if (action === 'pedidos') {
      return HtmlService.createHtmlOutputFromFile('PanelPedidos')
        .setTitle('Banco Shop · Pedidos web')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    }
    else out = { ok: false, error: 'Acción desconocida: ' + action };
  } catch (err) {
    out = { ok: false, error: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  let out;
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (d.action === 'crearPedido') out = crearPedido_(d);
    else out = { ok: false, error: 'Acción desconocida.' };
  } catch (err) {
    out = { ok: false, error: 'No pudimos procesar el pedido. Probá de nuevo en un rato.' };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

function webCatalogo_() {
  const cache = CacheService.getScriptCache();
  const enCache = cache.get(WEB_CACHE_KEY);
  if (enCache) return JSON.parse(enCache);

  const sh = SS.getSheetByName(SHEET_INV);
  const lastRow = sh.getLastRow();
  const productos = [];
  const reservas = reservasPorCod_();
  if (lastRow >= INV_FIRST_DATA_ROW) {
    const values = sh.getRange(INV_FIRST_DATA_ROW, 1, lastRow - INV_FIRST_DATA_ROW + 1, INV_COL.DEPORTE).getValues();
    values.forEach(function (r) {
      const cod = r[INV_COL.COD - 1];
      if (!cod || typeof cod !== 'string') return;
      const activo = String(r[INV_COL.ACTIVO - 1] || '').trim().toLowerCase();
      if (activo !== 'sí' && activo !== 'si') return;
      const stock = Number(r[INV_COL.STOCK_ACTUAL - 1]);
      productos.push({
        cod: cod.trim(),
        articulo: String(r[INV_COL.ARTICULO - 1] || '').trim(),
        categoria: String(r[INV_COL.CATEGORIA - 1] || '').trim(),
        deporte: normalizarDeporte_(r[INV_COL.DEPORTE - 1]),
        precioTarjeta: Number(r[INV_COL.P_TARJETA - 1]) || 0,
        precioEfectivo: Number(r[INV_COL.P_EFECTIVO - 1]) || 0,
        stock: isNaN(stock) ? 0 : Math.max(0, stock - (reservas[cod.trim()] || 0)),
      });
    });
  }
  const out = {
    ok: true,
    actualizado: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm:ss"),
    productos: productos,
    retiros: retirosDisponibles_().map(function (r) { return { id: r.id, label: r.label }; }),
  };
  const txt = JSON.stringify(out);
  if (txt.length < 90000) cache.put(WEB_CACHE_KEY, txt, WEB_CACHE_SEG);
  return out;
}

/** Para probar desde el editor: Ejecutar > probarCatalogo y mirar el registro. */
function probarCatalogo() {
  CacheService.getScriptCache().remove(WEB_CACHE_KEY);
  const c = webCatalogo_();
  Logger.log(c.productos.length + ' productos activos');
  Logger.log(JSON.stringify(c.productos.slice(0, 3)));
}

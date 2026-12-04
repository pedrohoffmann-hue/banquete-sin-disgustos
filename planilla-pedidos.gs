/**
 * PLANILLA DE PEDIDOS · Banquete Navideño (La Nube + La Kitchen)
 *
 * Cada vez que alguien toca "Ya pagué" / "Ya transferí" en la web, el pedido
 * cae en la hoja "Pedidos" de esta planilla. Ustedes chequean el pago en
 * Mercado Pago o en el banco y tildan la columna "Pagado".
 *
 * CÓMO INSTALARLA (una sola vez, ~5 minutos):
 *  1. Crear una planilla nueva en Google Sheets (sheets.new).
 *  2. Menú Extensiones > Apps Script. Borrar lo que haya y pegar TODO este archivo.
 *  3. Guardar (ícono de disquete).
 *  4. Botón azul "Implementar" > "Nueva implementación".
 *     - Tipo (engranaje): "Aplicación web".
 *     - Ejecutar como: "Yo".
 *     - Quién tiene acceso: "Cualquier persona".
 *     - Implementar. Google pide autorizar: aceptar con tu cuenta
 *       (si dice "Google no verificó esta app": Configuración avanzada > Ir a ... ).
 *  5. Copiar la "URL de la aplicación web" (termina en /exec) y pasársela a Pedro
 *     para que la cargue en la web (CONFIG.planilla en index.html).
 */

const HOJA = "Pedidos";
const COLUMNAS = ["Fecha", "Código", "Nombre", "WhatsApp", "Email", "Entradas", "Veggie", "Total", "Medio de pago", "Pagado", "Notas"];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    const hoja = obtenerHoja();

    const fila = [
      new Date(),
      limpiar(d.codigo, 12),
      limpiar(d.nombre, 80),
      limpiar(d.whatsapp, 30),
      limpiar(d.email, 80),
      numero(d.entradas),
      numero(d.veggie),
      numero(d.total),
      limpiar(d.medio, 40)
    ];
    if (!fila[1]) return respuesta("sin código");

    // mismo código = mismo pedido: se actualiza la fila en vez de duplicarla
    const codigos = hoja.getRange(2, 2, Math.max(hoja.getLastRow() - 1, 1), 1).getValues().map(r => r[0]);
    const i = codigos.indexOf(fila[1]);
    if (i >= 0) {
      hoja.getRange(i + 2, 1, 1, fila.length).setValues([fila]);
    } else {
      hoja.appendRow(fila.concat([false, ""]));
      hoja.getRange(hoja.getLastRow(), 10).insertCheckboxes();
    }
    return respuesta("ok");
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return respuesta("La planilla de pedidos está funcionando.");
}

function obtenerHoja() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let hoja = ss.getSheetByName(HOJA);
  if (!hoja) {
    hoja = ss.insertSheet(HOJA, 0);
    hoja.appendRow(COLUMNAS);
    hoja.setFrozenRows(1);
    hoja.getRange(1, 1, 1, COLUMNAS.length).setFontWeight("bold").setBackground("#FF1001").setFontColor("#ffffff");
    hoja.getRange("A:A").setNumberFormat("dd/mm hh:mm");
    hoja.getRange("H:H").setNumberFormat("$#,##0");
  }
  return hoja;
}

// texto corto y sin fórmulas (evita que alguien meta "=..." en la planilla)
function limpiar(v, max) {
  let s = String(v == null ? "" : v).trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}
function numero(v) {
  const n = Number(v);
  return isFinite(n) && n >= 0 ? Math.round(n) : 0;
}
function respuesta(t) {
  return ContentService.createTextOutput(t);
}

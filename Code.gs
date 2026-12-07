/**
 * Recibe las inscripciones del sitio y las guarda en Google Sheets
 * con fecha y hora. Rechaza nombres que ya estén inscritos.
 *
 * Columnas de la hoja "Inscripciones":
 *   A: Fecha y hora | B: Nombre completo | C: Categoría | D: Clave (control de duplicados)
 */

const HOJA = "Inscripciones";
const ZONA_HORARIA = "America/Costa_Rica";
const CATEGORIAS_VALIDAS = ["Open", "Juvenil", "Máster", "Femenino", "MTB"];

// Quita tildes, pasa a minúsculas y unifica espacios: "José  PÉREZ" -> "jose perez"
function normalizar(texto) {
  return String(texto)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/\s+/g, " ")
    .trim();
}

// Evita que un nombre que empiece con = + - @ se interprete como fórmula en Sheets
function limpiar(texto) {
  const t = String(texto).replace(/\s+/g, " ").trim();
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}

function responder(objeto) {
  return ContentService
    .createTextOutput(JSON.stringify(objeto))
    .setMimeType(ContentService.MimeType.JSON);
}

function obtenerHoja() {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  let hoja = libro.getSheetByName(HOJA);
  if (!hoja) {
    hoja = libro.insertSheet(HOJA);
    hoja.appendRow(["Fecha y hora", "Nombre completo", "Categoría", "Clave"]);
    hoja.setFrozenRows(1);
    hoja.getRange("A1:D1").setFontWeight("bold");
  }
  return hoja;
}

function doPost(e) {
  const candado = LockService.getScriptLock();
  let bloqueado = false;
  try {
    // El candado evita que dos envíos simultáneos se salten el control de duplicados
    candado.waitLock(20000);
    bloqueado = true;

    const datos = JSON.parse(e.postData.contents);
    const nombre = String(datos.nombre || "").trim();
    const categoria = String(datos.categoria || "").trim();

    if (nombre.split(/\s+/).length < 2 || nombre.length > 100) {
      return responder({ ok: false, error: "nombre", mensaje: "Nombre completo no válido." });
    }
    if (CATEGORIAS_VALIDAS.indexOf(categoria) === -1) {
      return responder({ ok: false, error: "categoria", mensaje: "Categoría no válida." });
    }

    const hoja = obtenerHoja();
    const clave = normalizar(nombre);
    const ultima = hoja.getLastRow();

    if (ultima > 1) {
      const claves = hoja.getRange(2, 4, ultima - 1, 1).getValues().flat();
      if (claves.indexOf(clave) !== -1) {
        return responder({ ok: false, error: "duplicado" });
      }
    }

    const fechaHora = Utilities.formatDate(new Date(), ZONA_HORARIA, "yyyy-MM-dd HH:mm:ss");
    hoja.appendRow([fechaHora, limpiar(nombre), categoria, clave]);

    return responder({ ok: true });
  } catch (err) {
    return responder({ ok: false, error: "servidor", mensaje: "Error al procesar la inscripción." });
  } finally {
    if (bloqueado) candado.releaseLock();
  }
}

// Permite comprobar en el navegador que el script está publicado
function doGet() {
  return ContentService.createTextOutput("El servicio de inscripciones está activo.");
}

/**
 * Recibe las inscripciones del sitio y las guarda en Google Sheets
 * con fecha y hora. Usa el correo electrónico como clave única:
 * rechaza correos que ya estén inscritos.
 *
 * Columnas de la hoja "Inscripciones":
 *   A: Fecha y hora | B: Nombre | C: Primer apellido | D: Segundo apellido
 *   E: Correo | F: Categoría | G: Clave (control de duplicados)
 */

const HOJA = "Inscripciones";
const ZONA_HORARIA = "America/Costa_Rica";
const CATEGORIAS_VALIDAS = ["Open", "Juvenil", "Máster", "Femenino", "MTB"];
const COLUMNA_CLAVE = 7; // G

// Solo letras (con tildes, ñ, ü...), separadas por espacio, guion o apóstrofo
const REGEX_NOMBRE = /^\p{L}+(?:[ '’-]\p{L}+)*$/u;
const REGEX_CORREO = /^[A-Za-z0-9][A-Za-z0-9._%+-]*@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}$/;

function limpiarTexto(texto) {
  return String(texto || "").normalize("NFC").replace(/\s+/g, " ").trim();
}

function nombreValido(texto) {
  return texto.length >= 2 && texto.length <= 40 && REGEX_NOMBRE.test(texto);
}

// Convierte el correo en una clave comparable:
//  - minúsculas
//  - quita la parte "+etiqueta" (juan+carrera@x.com -> juan@x.com)
//  - en Gmail ignora los puntos (j.uan@gmail.com -> juan@gmail.com)
function claveCorreo(correo) {
  const partes = correo.toLowerCase().split("@");
  let local = partes[0].split("+")[0];
  let dominio = partes[1];
  if (dominio === "gmail.com" || dominio === "googlemail.com") {
    local = local.replace(/\./g, "");
    dominio = "gmail.com";
  }
  return local + "@" + dominio;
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
    hoja.appendRow([
      "Fecha y hora", "Nombre", "Primer apellido", "Segundo apellido",
      "Correo", "Categoría", "Clave"
    ]);
    hoja.setFrozenRows(1);
    hoja.getRange("A1:G1").setFontWeight("bold");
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
    const nombre = limpiarTexto(datos.nombre);
    const apellido1 = limpiarTexto(datos.apellido1);
    const apellido2 = limpiarTexto(datos.apellido2);
    const correo = String(datos.correo || "").trim().toLowerCase();
    const categoria = limpiarTexto(datos.categoria);

    if (!nombreValido(nombre) || !nombreValido(apellido1) || !nombreValido(apellido2)) {
      return responder({ ok: false, error: "nombre", mensaje: "El nombre y los apellidos solo pueden contener letras." });
    }
    if (correo.length > 254 || !REGEX_CORREO.test(correo)) {
      return responder({ ok: false, error: "correo", mensaje: "Correo electrónico no válido." });
    }
    if (CATEGORIAS_VALIDAS.indexOf(categoria) === -1) {
      return responder({ ok: false, error: "categoria", mensaje: "Categoría no válida." });
    }

    const hoja = obtenerHoja();

    // Protección: si la pestaña tiene el formato anterior, no mezclar datos
    if (hoja.getLastRow() > 0 && hoja.getRange(1, 5).getValue() !== "Correo") {
      return responder({
        ok: false,
        error: "formato",
        mensaje: "La hoja tiene un formato anterior. El organizador debe eliminar la pestaña 'Inscripciones' para que se cree de nuevo."
      });
    }

    const clave = claveCorreo(correo);
    const ultima = hoja.getLastRow();

    if (ultima > 1) {
      const claves = hoja.getRange(2, COLUMNA_CLAVE, ultima - 1, 1).getValues().flat();
      if (claves.indexOf(clave) !== -1) {
        return responder({ ok: false, error: "duplicado" });
      }
    }

    const fechaHora = Utilities.formatDate(new Date(), ZONA_HORARIA, "yyyy-MM-dd HH:mm:ss");
    hoja.appendRow([fechaHora, nombre, apellido1, apellido2, correo, categoria, clave]);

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

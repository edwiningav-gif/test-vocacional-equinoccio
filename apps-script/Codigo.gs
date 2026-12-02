/* =====================================================================
   REGISTRO DE RESULTADOS – TEST VOCACIONAL PRE EQUINOCCIO
   Google Apps Script vinculado a una hoja de Google Sheets.

   Qué hace cada vez que un estudiante termina el test:
   1. Agrega una fila con sus datos y resultados en la pestaña "Resultados".
   2. Envía un correo de aviso a CORREO_AVISO con el resumen y dos botones
      de WhatsApp para mandar el informe al estudiante y a su representante.

   Protección de datos (LOPDP):
   - "Promociones estudiante" = lo que marcó el estudiante en la casilla opcional.
     Solo a quienes dicen "Sí" se les puede invitar a simuladores u ofrecer cursos.
   - "Promociones representante" empieza en "Pendiente": el estudiante no puede
     aceptar por su representante. El mensaje del informe le pregunta si quiere
     recibir invitaciones; cambia la celda a "Sí" o "No" según lo que responda.
   - Si alguien responde "NO" o pide borrar sus datos, actualiza o borra su fila.
   - Los datos se conservan hasta 2 años (así lo dice el aviso de privacidad).

   La hoja se descarga como Excel en: Archivo → Descargar → Microsoft Excel (.xlsx).
   ===================================================================== */

const CORREO_AVISO = "edwiningav@gmail.com";
const NOMBRE_HOJA = "Resultados";

const AREAS = [
  ["R", "Realista"], ["I", "Investigador"], ["A", "Artístico"],
  ["S", "Social"], ["E", "Emprendedor"], ["C", "Convencional"]
];
const APTITUDES = [["V", "Verbal"], ["N", "Numérico"], ["L", "Lógico-abstracto"]];

const ENCABEZADOS = [
  "Fecha y hora", "Nombre y apellido", "Celular estudiante", "Celular representante",
  "Colegio", "Curso", "Código Holland", "Áreas principales"
].concat(AREAS.map(function (a) { return "Interés " + a[1] + " (%)"; }))
 .concat(APTITUDES.map(function (a) { return "Aptitud " + a[1]; }))
 .concat(["Carreras sugeridas", "WhatsApp estudiante", "WhatsApp representante",
          "Acepta aviso de privacidad", "Declara 15+ o autorización del representante",
          "Promociones estudiante", "Promociones representante",
          "Fecha de autorización", "ID"]);

/* ---------------------------------------------------------------------
   Punto de entrada: el test envía aquí los datos (POST).
   --------------------------------------------------------------------- */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const error = validar(d);
    if (error) return salida({ ok: false, error: error });

    const hoja = obtenerHoja();
    if (yaRegistrado(hoja, d.id)) return salida({ ok: true, duplicado: true });

    hoja.appendRow(construirFila(d));
    const fila = hoja.getLastRow();
    // Celulares como texto (para no perder el 0 inicial) y enlaces de WhatsApp
    hoja.getRange(fila, 3, 1, 2).setNumberFormat("@").setValues([[d.telefono, d.telefonoRep]]);
    const colWa = ENCABEZADOS.indexOf("WhatsApp estudiante") + 1;
    hoja.getRange(fila, colWa, 1, 2).setRichTextValues([[
      textoConEnlace("Enviar informe", enlaceWhatsApp(d.telefono, mensajeInforme(d, false))),
      textoConEnlace("Enviar informe", enlaceWhatsApp(d.telefonoRep, mensajeInforme(d, true)))
    ]]);

    enviarCorreo(d);
    return salida({ ok: true });
  } catch (err) {
    console.error(err);
    return salida({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/* Para comprobar que el enlace funciona desde el navegador. */
function doGet() {
  return salida({ ok: true, mensaje: "Registro del Test Vocacional Equinoccio activo." });
}

/* ---------------------------------------------------------------------
   PRUEBA: ejecútala una vez desde el editor (botón ▶ Ejecutar).
   Pide los permisos, crea la pestaña y envía un correo de ejemplo.
   Luego puedes borrar la fila de prueba.
   --------------------------------------------------------------------- */
function prueba() {
  const ejemplo = {
    id: "PRUEBA-" + Date.now(),
    fecha: new Date().toISOString(),
    nombre: "Estudiante de Prueba",
    telefono: "0987654321",
    telefonoRep: "0991234567",
    colegio: "U.E. de Prueba",
    curso: "3.º BGU",
    autoriza: "Sí",
    edad15: "Sí",
    promociones: "Sí",
    fechaAutorizacion: new Date().toISOString(),
    codigo: "S-A-I",
    areasPrincipales: "Social, Artístico, Investigador",
    carreras: "Social: Psicología, Educación Inicial, Trabajo Social, Enfermería",
    interesR: 30, interesI: 60, interesA: 70, interesS: 90, interesE: 40, interesC: 20,
    aptitudV: "5/6 (Alto)", aptitudN: "3/6 (Medio)", aptitudL: "2/6 (En desarrollo)"
  };
  const respuesta = doPost({ postData: { contents: JSON.stringify(ejemplo) } });
  console.log(respuesta.getContent());
}

/* ---------------------------------------------------------------------
   PREPARAR LA HOJA (ejecútala una vez desde el editor: ▶ Ejecutar).
   - Agrega al final las columnas "Fecha de respuesta / cambio de permiso" y "Notas".
   - Pone listas desplegables (Sí / No / Pendiente) y colores en las columnas de promociones.
   - Crea la pestaña "Para invitar", que se llena sola con quienes aceptaron invitaciones.
   Se puede volver a ejecutar sin problema.
   --------------------------------------------------------------------- */
const COLUMNAS_EXTRA = ["Fecha de respuesta / cambio de permiso", "Notas (bajas, pedidos, observaciones)"];
const NOMBRE_HOJA_INVITAR = "Para invitar";

function prepararHoja() {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = obtenerHoja();
  const maxFilas = Math.max(hoja.getMaxRows(), 1000);
  if (hoja.getMaxRows() < maxFilas) hoja.insertRowsAfter(hoja.getMaxRows(), maxFilas - hoja.getMaxRows());

  // 1. Columnas extra al final (después de "ID")
  const colExtra = ENCABEZADOS.length + 1;
  if (hoja.getMaxColumns() < colExtra + 1) hoja.insertColumnsAfter(hoja.getMaxColumns(), colExtra + 1 - hoja.getMaxColumns());
  hoja.getRange(1, colExtra, 1, 2).setValues([COLUMNAS_EXTRA])
    .setFontWeight("bold").setBackground("#C8962E").setFontColor("#0B1F4B").setWrap(true);
  hoja.getRange(2, colExtra, maxFilas - 1, 1).setNumberFormat("dd/mm/yyyy")
    .setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).build());

  // 2. Listas desplegables y colores en las columnas de promociones
  const colEst = ENCABEZADOS.indexOf("Promociones estudiante") + 1;
  const colRep = ENCABEZADOS.indexOf("Promociones representante") + 1;
  const rangos = [hoja.getRange(2, colEst, maxFilas - 1, 1), hoja.getRange(2, colRep, maxFilas - 1, 1)];
  const lista = SpreadsheetApp.newDataValidation().requireValueInList(["Sí", "No", "Pendiente"], true).setAllowInvalid(false).build();
  rangos.forEach(function (r) { r.setDataValidation(lista); });
  const reglas = hoja.getConditionalFormatRules().filter(function (regla) {
    return !regla.getRanges().some(function (r) { return r.getColumn() === colEst || r.getColumn() === colRep; });
  });
  reglas.push(
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("Sí").setBackground("#D9F2E3").setFontColor("#13693A").setRanges(rangos).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("No").setBackground("#FDECEA").setFontColor("#9B2C22").setRanges(rangos).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("Pendiente").setBackground("#FBF3E2").setFontColor("#9A6F17").setRanges(rangos).build()
  );
  hoja.setConditionalFormatRules(reglas);

  // 3. Pestaña "Para invitar" (se actualiza sola; no se escribe en ella)
  let inv = libro.getSheetByName(NOMBRE_HOJA_INVITAR);
  if (!inv) inv = libro.insertSheet(NOMBRE_HOJA_INVITAR, 1);
  inv.clear();
  const L = function (n) { return letraColumna(n); };
  const R = "'" + NOMBRE_HOJA + "'!";
  const datos = R + "B2:" + L(ENCABEZADOS.indexOf("Curso") + 1); // B: Nombre ... F: Curso
  inv.getRange("A1").setValue("Estudiantes que aceptan invitaciones");
  inv.getRange("A2:D2").setValues([["Estudiante", "Celular del estudiante", "Colegio", "Curso"]]);
  ponerFormula(inv.getRange("A3"), '=IFERROR(CHOOSECOLS(FILTER(' + datos + ',' + R + L(colEst) + '2:' + L(colEst) + '="Sí"),1,2,4,5),"Todavía nadie")');
  inv.getRange("F1").setValue("Representantes que aceptan invitaciones");
  inv.getRange("F2:I2").setValues([["Estudiante", "Celular del representante", "Colegio", "Curso"]]);
  ponerFormula(inv.getRange("F3"), '=IFERROR(CHOOSECOLS(FILTER(' + datos + ',' + R + L(colRep) + '2:' + L(colRep) + '="Sí"),1,3,4,5),"Todavía nadie")');
  inv.getRange("A1:I1").setFontWeight("bold").setFontSize(12).setFontColor("#0B1F4B");
  [inv.getRange("A2:D2"), inv.getRange("F2:I2")].forEach(function (r) {
    r.setFontWeight("bold").setBackground("#0B1F4B").setFontColor("#FFFFFF");
  });
  inv.getRange("B:B").setNumberFormat("@");
  inv.getRange("G:G").setNumberFormat("@");
  inv.setFrozenRows(2);
  inv.setColumnWidths(1, 9, 170);
  inv.setColumnWidth(5, 30);
  inv.getRange("A1").setNote("Esta pestaña se llena sola con los \"Sí\" de la pestaña Resultados. No escribas aquí.");
  console.log("Hoja preparada.");
}

/* Escribe la fórmula con comas; si la configuración regional de la hoja
   usa punto y coma y sale #ERROR!, la vuelve a escribir con ";". */
function ponerFormula(celda, formula) {
  celda.setFormula(formula);
  SpreadsheetApp.flush();
  if (celda.getDisplayValue() === "#ERROR!") {
    celda.setFormula(formula.replace(/,(?=(?:[^"]*"[^"]*")*[^"]*$)/g, ";"));
    SpreadsheetApp.flush();
  }
}

function letraColumna(n) {
  let s = "";
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

/* ---------------------------------------------------------------------
   Utilidades
   --------------------------------------------------------------------- */
function validar(d) {
  if (!d || typeof d !== "object") return "sin datos";
  if (!d.id || String(d.id).length > 40) return "id";
  if (!d.nombre || String(d.nombre).trim().length < 3) return "nombre";
  if (!/^09\d{8}$/.test(d.telefono)) return "telefono";
  if (!/^09\d{8}$/.test(d.telefonoRep)) return "telefonoRep";
  if (d.autoriza !== "Sí") return "sin autorización";
  if (d.edad15 !== "Sí") return "sin declaración de edad";
  return "";
}

function obtenerHoja() {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  let hoja = libro.getSheetByName(NOMBRE_HOJA);
  if (!hoja) hoja = libro.insertSheet(NOMBRE_HOJA, 0);
  if (hoja.getLastRow() === 0) {
    hoja.appendRow(ENCABEZADOS);
    hoja.getRange(1, 1, 1, ENCABEZADOS.length)
      .setFontWeight("bold").setBackground("#0B1F4B").setFontColor("#FFFFFF").setWrap(true);
    hoja.setFrozenRows(1);
    hoja.setFrozenColumns(2);
    hoja.getRange("C:D").setNumberFormat("@");
  }
  return hoja;
}

function yaRegistrado(hoja, id) {
  if (hoja.getLastRow() < 2) return false;
  const col = ENCABEZADOS.indexOf("ID") + 1;
  return !!hoja.getRange(2, col, hoja.getLastRow() - 1, 1)
    .createTextFinder(String(id)).matchEntireCell(true).findNext();
}

function construirFila(d) {
  const fecha = d.fecha ? new Date(d.fecha) : new Date();
  const fila = [
    isNaN(fecha) ? new Date() : fecha,
    texto(d.nombre), "", "", texto(d.colegio), texto(d.curso),
    texto(d.codigo), texto(d.areasPrincipales)
  ];
  AREAS.forEach(function (a) { fila.push(numero(d["interes" + a[0]])); });
  APTITUDES.forEach(function (a) { fila.push(texto(d["aptitud" + a[0]])); });
  fila.push(texto(d.carreras), "", "", "Sí", "Sí",
            d.promociones === "Sí" ? "Sí" : "No", "Pendiente",
            d.fechaAutorizacion ? new Date(d.fechaAutorizacion) : "", texto(d.id));
  return fila;
}

/* Limpia el texto y evita que algo que empiece con = + - @ se lea como fórmula. */
function texto(v) {
  let t = String(v == null ? "" : v).replace(/[\r\n\t]+/g, " ").trim().slice(0, 400);
  if (/^[=+\-@]/.test(t)) t = "'" + t;
  return t;
}
function numero(v) {
  const n = Number(v);
  return isFinite(n) ? Math.max(0, Math.min(100, Math.round(n))) : "";
}

function enlaceWhatsApp(celular, mensaje) {
  return "https://wa.me/593" + celular.slice(1) + "?text=" + encodeURIComponent(mensaje);
}
function textoConEnlace(etiqueta, url) {
  return SpreadsheetApp.newRichTextValue().setText(etiqueta).setLinkUrl(url).build();
}

/* Mensaje de WhatsApp con el informe (para el estudiante o el representante). */
function mensajeInforme(d, paraRepresentante) {
  const nombre = texto(d.nombre);
  const intereses = AREAS.map(function (a) { return a[1] + " " + numero(d["interes" + a[0]]) + " %"; }).join(", ");
  const aptitudes = APTITUDES.map(function (a) { return a[1] + " " + texto(d["aptitud" + a[0]]); }).join(", ");
  return [
    paraRepresentante
      ? "Buen día 👋 Le saluda el Preuniversitario Equinoccio. Le compartimos el informe del Test Vocacional de " + nombre + ":"
      : "¡Hola, " + nombre.split(" ")[0] + "! 👋 Te saluda el Preuniversitario Equinoccio. Este es el informe de tu Test Vocacional:",
    "",
    "• Código Holland: " + texto(d.codigo) + " (" + texto(d.areasPrincipales) + ")",
    "• Intereses: " + intereses,
    "• Aptitudes: " + aptitudes,
    "• Carreras sugeridas: " + texto(d.carreras),
    "",
    "Este test es orientativo. Para una orientación completa, le invitamos a conocer nuestra OVP + IA.",
    "",
    paraRepresentante
      ? "¿Desea que le avisemos de nuestros simuladores gratuitos y cursos de preparación? Responda SÍ para recibirlos o NO para que no le escribamos más."
      : (d.promociones === "Sí"
          ? "Te avisaremos de nuestros simuladores gratuitos y cursos. Si ya no quieres recibir mensajes, responde NO."
          : "Si quieres que te avisemos de nuestros simuladores gratuitos y cursos, responde SÍ."),
    "Aviso de privacidad y tus derechos: ecequinoccioedu@gmail.com",
    "“Juntos, aseguremos tu futuro” – Pre Equinoccio"
  ].join("\n");
}

function enviarCorreo(d) {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  const esc = function (v) {
    return String(v == null ? "" : v).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  };
  const filaTabla = function (k, v) {
    return '<tr><td style="padding:6px 10px;background:#E8EDF7;font-weight:bold;color:#0B1F4B">' + esc(k) +
           '</td><td style="padding:6px 10px">' + esc(v) + "</td></tr>";
  };
  const boton = function (url, etiqueta) {
    return '<a href="' + esc(url) + '" style="display:inline-block;margin:6px 6px 0 0;padding:10px 16px;background:#1FAF55;color:#fff;border-radius:10px;text-decoration:none;font-weight:bold">' + esc(etiqueta) + "</a>";
  };

  let tabla = filaTabla("Nombre", d.nombre) +
    filaTabla("Celular estudiante", d.telefono) +
    filaTabla("Celular representante", d.telefonoRep) +
    filaTabla("Colegio", d.colegio || "No indicado") +
    filaTabla("Curso", d.curso || "No indicado") +
    filaTabla("Código Holland", d.codigo + " (" + d.areasPrincipales + ")");
  AREAS.forEach(function (a) { tabla += filaTabla("Interés " + a[1], numero(d["interes" + a[0]]) + " %"); });
  APTITUDES.forEach(function (a) { tabla += filaTabla("Aptitud " + a[1], d["aptitud" + a[0]]); });
  tabla += filaTabla("Carreras sugeridas", d.carreras) +
    filaTabla("Acepta aviso de privacidad", "Sí") +
    filaTabla("Promociones estudiante", d.promociones === "Sí" ? "Sí (se le puede invitar)" : "No (solo enviar el informe)") +
    filaTabla("Promociones representante", "Pendiente: se le pregunta en el mensaje del informe");

  const html =
    '<div style="font-family:Arial,sans-serif;color:#3B4660;max-width:640px">' +
    '<h2 style="color:#0B1F4B;margin:0 0 4px">Nuevo resultado del Test Vocacional</h2>' +
    '<p style="margin:0 0 12px">Preuniversitario Equinoccio</p>' +
    '<table style="border-collapse:collapse;width:100%;font-size:14px">' + tabla + "</table>" +
    '<p style="margin:16px 0 4px"><strong>Enviar el informe por WhatsApp:</strong></p>' +
    boton(enlaceWhatsApp(d.telefono, mensajeInforme(d, false)), "📱 Al estudiante") +
    boton(enlaceWhatsApp(d.telefonoRep, mensajeInforme(d, true)), "👨‍👩‍👧 Al representante") +
    '<p style="margin:16px 0 0"><a href="' + esc(libro.getUrl()) + '">Abrir la hoja con todos los resultados</a></p>' +
    "</div>";

  MailApp.sendEmail({
    to: CORREO_AVISO,
    subject: "Test Vocacional · " + texto(d.nombre) + " · " + texto(d.codigo),
    htmlBody: html,
    name: "Test Vocacional Equinoccio"
  });
}

function salida(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

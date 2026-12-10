/**
 * ==============================================================================
 * CAP-SV-DIGITAL - Backend en Google Apps Script
 * Universidad de Oriente · Departamento de Enfermería
 * ==============================================================================
 * 
 * INSTRUCCIONES DE DESPLIEGUE EN GOOGLE SHEETS:
 * 1. Abre tu hoja de cálculo en Google Sheets (la que usas para el estudio).
 * 2. En el menú superior haz clic en: Extensiones > Apps Script.
 * 3. Borra todo el código que haya allí y pega este archivo completo.
 * 4. Haz clic en el botón Guardar (ícono de disco).
 * 5. Haz clic en el botón azul "Implementar" (Deploy) > "Nueva implementación".
 * 6. En el engranaje selecciona: "Aplicación web" (Web App).
 * 7. Configura exactamente lo siguiente:
 *    - Descripción: CAP-SV-DIGITAL API v2
 *    - Ejecutar como: "Yo" (tu correo electrónico / Me)
 *    - Quién tiene acceso: "Cualquier usuario" (Anyone, incluso anónimos)  <-- ¡MUY IMPORTANTE!
 * 8. Haz clic en "Implementar" y autoriza los permisos que te pida Google.
 * 9. Copia la "URL de la aplicación web" (termina en /exec) y asegúrate de que sea la
 *    misma configurada como API_URL en tus archivos HTML.
 * ==============================================================================
 */

var SPREADSHEET_ID = "1zPgr9Y3KnJL6HFB9__au6WHzAx2AsTZp6rztQs0Q5SU";

var HEADERS_PRETEST = [
  'codigo', 'fecha', 'hora',
  'p1', 'p2', 'p3', 'p4a', 'p4b', 'p4c', 'p4', 'p5', 'p6', 'p7', 'p8', 'p9',
  'c1', 'c2', 'c3', 'c4', 'c5', 'c6', 'c7', 'c8', 'c9', 'c10',
  'score_conocimientos', 'nivel_conocimientos',
  'a1', 'a2', 'a3', 'a4', 'a5', 'a6', 'a7', 'a8',
  'score_actitudes', 'nivel_actitudes',
  'pr1', 'pr2', 'pr3', 'pr4', 'pr5', 'pr6a', 'pr6b', 'pr6', 'pr7',
  'score_practicas', 'nivel_practicas',
  'completado'
];

var HEADERS_POSTTEST = [
  'codigo', 'fecha', 'hora',
  'p6_post', 'p8_post', 'p6', 'p7',
  'c1', 'c2', 'c3', 'c4', 'c5', 'c6', 'c7', 'c8', 'c9', 'c10',
  'score_conocimientos', 'nivel_conocimientos',
  'a1', 'a2', 'a3', 'a4', 'a5', 'a6', 'a7', 'a8',
  'score_actitudes', 'nivel_actitudes',
  'pr1', 'pr2', 'pr3', 'pr4', 'pr5', 'pr6a', 'pr6b', 'pr6', 'pr7',
  'score_practicas', 'nivel_practicas',
  'd1', 'd2', 'd3', 'd4', 'd5', 'd6', 'd7', 'd8',
  'completado'
];

function getSpreadsheet() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) return ss;
  } catch(e) {}
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function obtenerOCrearHoja(nombre, headers) {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName(nombre);
  if (!sheet) {
    sheet = ss.insertSheet(nombre);
  }
  if (headers && sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
  } else if (headers && sheet.getLastRow() > 0) {
    // Si la hoja ya existe, comprobar si faltan columnas nuevas y agregarlas al final de la fila 1
    var numCols = sheet.getLastColumn();
    if (numCols > 0) {
      var actuales = sheet.getRange(1, 1, 1, numCols).getValues()[0].map(function(h){ return String(h).toLowerCase().trim(); });
      headers.forEach(function(h) {
        if (actuales.indexOf(String(h).toLowerCase().trim()) === -1) {
          numCols++;
          sheet.getRange(1, numCols).setValue(h).setFontWeight("bold");
          actuales.push(String(h).toLowerCase().trim());
        }
      });
    }
  }
  return sheet;
}

function doGet(e) {
  var params = e ? e.parameter : {};
  var action = params.action || 'getData';
  var callback = params.callback;
  var respuesta = {};

  try {
    if (action === 'checkCodigo') {
      respuesta = handleCheckCodigo(params.codigo);
    } else if (action === 'registrar') {
      respuesta = handleRegistrar(params.codigo, params.modo);
    } else if (action === 'guardar') {
      respuesta = handleGuardar(params.codigo, params.modo, params.datos);
    } else if (action === 'getData' || action === 'getAdminData') {
      respuesta = handleGetData();
    } else if (action === 'getConfig' || action === 'getPostHabilitado') {
      respuesta = handleGetConfig();
    } else if (action === 'setConfig' || action === 'setPostHabilitado') {
      var clave = params.clave || 'post_habilitado';
      var valor = params.valor !== undefined ? params.valor : (params.estado !== undefined ? params.estado : params.habilitado);
      respuesta = handleSetConfig(clave, valor);
    } else if (action === 'getComentarios') {
      respuesta = handleGetComentarios();
    } else if (action === 'guardarComentario') {
      respuesta = handleGuardarComentario(params.datos);
    } else if (action === 'reaccionarComentario') {
      respuesta = handleReaccionarComentario(params.id, params.tipo, params.delta);
    } else if (action === 'getNovedades') {
      respuesta = handleGetNovedades();
    } else {
      respuesta = { ok: false, error: 'Accion no reconocida: ' + action };
    }
  } catch (err) {
    respuesta = { ok: false, error: err.toString() };
  }

  return formatResponse(respuesta, callback);
}

function doPost(e) {
  var params = {};
  var callback = null;

  try {
    if (e.postData && e.postData.contents) {
      try {
        params = JSON.parse(e.postData.contents);
      } catch(ex) {
        params = e.parameter || {};
      }
    } else {
      params = e.parameter || {};
    }
  } catch(err) {
    params = e ? (e.parameter || {}) : {};
  }

  var action = params.action || 'guardar';
  var respuesta = {};

  try {
    if (action === 'checkCodigo') {
      respuesta = handleCheckCodigo(params.codigo);
    } else if (action === 'registrar') {
      respuesta = handleRegistrar(params.codigo, params.modo);
    } else if (action === 'guardar') {
      respuesta = handleGuardar(params.codigo, params.modo, params.datos);
    } else if (action === 'getData') {
      respuesta = handleGetData();
    } else if (action === 'getConfig') {
      respuesta = handleGetConfig();
    } else if (action === 'setConfig') {
      respuesta = handleSetConfig(params.clave, params.valor);
    } else if (action === 'getComentarios') {
      respuesta = handleGetComentarios();
    } else if (action === 'guardarComentario') {
      respuesta = handleGuardarComentario(params.datos);
    } else if (action === 'reaccionarComentario') {
      respuesta = handleReaccionarComentario(params.id, params.tipo, params.delta);
    } else if (action === 'getNovedades') {
      respuesta = handleGetNovedades();
    } else {
      respuesta = { ok: false, error: 'Accion no reconocida: ' + action };
    }
  } catch (err) {
    respuesta = { ok: false, error: err.toString() };
  }

  return formatResponse(respuesta, params.callback);
}

function formatResponse(data, callback) {
  var json = JSON.stringify(data);
  if (callback) {
    var output = callback + '(' + json + ');';
    return ContentService.createTextOutput(output)
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

// -- MANEJADORES DE ACCIONES --------------------------------------------------

function handleCheckCodigo(codigo) {
  if (!codigo) return { ok: false, error: 'Codigo requerido' };
  codigo = String(codigo).trim().toUpperCase();

  var sheetPre = obtenerOCrearHoja('PRETEST', HEADERS_PRETEST);
  var sheetPost = obtenerOCrearHoja('POSTTEST', HEADERS_POSTTEST);

  var dataPre = sheetPre.getDataRange().getValues();
  var dataPost = sheetPost.getDataRange().getValues();

  var existe = false;
  var completadoPre = false;
  var completadoPost = false;

  // Buscar en PRETEST
  if (dataPre.length > 1) {
    var headersPre = dataPre[0].map(function(h){ return String(h).toLowerCase().trim(); });
    var idxCodPre = headersPre.indexOf('codigo');
    var idxCompPre = headersPre.indexOf('completado');
    var idxC10Pre = headersPre.indexOf('c10');
    var idxPr8Pre = headersPre.indexOf('pr8');

    if (idxCodPre !== -1) {
      for (var i = 1; i < dataPre.length; i++) {
        var rowCod = String(dataPre[i][idxCodPre] || '').trim().toUpperCase();
        if (rowCod === codigo) {
          existe = true;
          if (idxCompPre !== -1) {
            var esComp = String(dataPre[i][idxCompPre] || '').trim().toUpperCase() === 'SI';
            // Validar que realmente tenga respuestas: si le faltan preguntas clave (c10, pr8), NO está completado
            var tieneC10 = idxC10Pre !== -1 && String(dataPre[i][idxC10Pre] || '').trim() !== '';
            var tienePr8 = idxPr8Pre !== -1 && String(dataPre[i][idxPr8Pre] || '').trim() !== '';
            completadoPre = esComp && tieneC10 && tienePr8;
          }
          break;
        }
      }
    }
  }

  // Buscar en POSTTEST
  if (dataPost.length > 1) {
    var headersPost = dataPost[0].map(function(h){ return String(h).toLowerCase().trim(); });
    var idxCodPost = headersPost.indexOf('codigo');
    var idxCompPost = headersPost.indexOf('completado');
    var idxD5Post = headersPost.indexOf('d5');
    var idxPr8Post = headersPost.indexOf('pr8');

    if (idxCodPost !== -1) {
      for (var j = 1; j < dataPost.length; j++) {
        var rowCodPost = String(dataPost[j][idxCodPost] || '').trim().toUpperCase();
        if (rowCodPost === codigo) {
          if (idxCompPost !== -1) {
            var esCompPost = String(dataPost[j][idxCompPost] || '').trim().toUpperCase() === 'SI';
            var tieneD5 = idxD5Post !== -1 && String(dataPost[j][idxD5Post] || '').trim() !== '';
            var tienePr8P = idxPr8Post !== -1 && String(dataPost[j][idxPr8Post] || '').trim() !== '';
            completadoPost = esCompPost && tieneD5 && tienePr8P;
          }
          break;
        }
      }
    }
  }

  return {
    ok: true,
    codigo: codigo,
    existe: existe,
    completadoPre: completadoPre,
    completadoPost: completadoPost
  };
}

function handleRegistrar(codigo, modo) {
  if (!codigo) return { ok: false, error: 'Codigo requerido' };
  codigo = String(codigo).trim().toUpperCase();
  modo = (modo || 'pre').toLowerCase();

  var sheetName = (modo === 'post') ? 'POSTTEST' : 'PRETEST';
  var headers = (modo === 'post') ? HEADERS_POSTTEST : HEADERS_PRETEST;
  var sheet = obtenerOCrearHoja(sheetName, headers);

  var data = sheet.getDataRange().getValues();
  var idxCod = data[0].map(function(h){ return String(h).toLowerCase().trim(); }).indexOf('codigo');

  var existeFila = -1;
  if (idxCod !== -1 && data.length > 1) {
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][idxCod] || '').trim().toUpperCase() === codigo) {
        existeFila = i + 1;
        break;
      }
    }
  }

  if (existeFila === -1) {
    var hoy = new Date();
    var fechaStr = Utilities.formatDate(hoy, "America/Caracas", "yyyy-MM-dd");
    var horaStr = Utilities.formatDate(hoy, "America/Caracas", "HH:mm:ss");

    var nuevaFila = headers.map(function(h) {
      if (h === 'codigo') return codigo;
      if (h === 'fecha') return fechaStr;
      if (h === 'hora') return horaStr;
      if (h === 'completado') return 'NO';
      return '';
    });
    sheet.appendRow(nuevaFila);
  }

  return { ok: true, codigo: codigo, modo: modo, registrado: true };
}

function handleGuardar(codigo, modo, datosPayload) {
  if (!codigo) return { ok: false, error: 'Codigo requerido' };
  codigo = String(codigo).trim().toUpperCase();
  modo = (modo || 'pre').toLowerCase();

  var datos = {};
  if (typeof datosPayload === 'string') {
    try { datos = JSON.parse(datosPayload); } catch(e) { datos = {}; }
  } else if (typeof datosPayload === 'object' && datosPayload !== null) {
    datos = datosPayload;
  }

  var sheetName = (modo === 'post') ? 'POSTTEST' : 'PRETEST';
  var headers = (modo === 'post') ? HEADERS_POSTTEST : HEADERS_PRETEST;
  var sheet = obtenerOCrearHoja(sheetName, headers);

  var data = sheet.getDataRange().getValues();
  var sheetHeaders = data[0].map(function(h){ return String(h).toLowerCase().trim(); });
  var idxCod = sheetHeaders.indexOf('codigo');

  var hoy = new Date();
  var fechaStr = datos.fecha || Utilities.formatDate(hoy, "America/Caracas", "yyyy-MM-dd");
  var horaStr = datos.hora || Utilities.formatDate(hoy, "America/Caracas", "HH:mm:ss");

  var esCompletadoFinal = (String(datos.completado || '').trim().toUpperCase() === 'SI');

  var filaValores = sheetHeaders.map(function(h) {
    if (h === 'codigo') return codigo;
    if (h === 'fecha') return fechaStr;
    if (h === 'hora') return horaStr;
    if (h === 'completado') return esCompletadoFinal ? 'SI' : 'NO';
    if ((h === 'score_conocimientos' || h === 'nivel_conocimientos') && !esCompletadoFinal && (datos[h] === undefined || datos[h] === null)) {
      return '';
    }
    return (datos[h] !== undefined && datos[h] !== null) ? datos[h] : '';
  });

  var filaExistente = -1;
  if (idxCod !== -1 && data.length > 1) {
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][idxCod] || '').trim().toUpperCase() === codigo) {
        filaExistente = i + 1;
        break;
      }
    }
  }

  if (filaExistente !== -1) {
    sheet.getRange(filaExistente, 1, 1, filaValores.length).setValues([filaValores]);
  } else {
    sheet.appendRow(filaValores);
  }

  return { ok: true, guardado: true, codigo: codigo, modo: modo };
}

function handleGetData() {
  var sheetPre = obtenerOCrearHoja('PRETEST', HEADERS_PRETEST);
  var sheetPost = obtenerOCrearHoja('POSTTEST', HEADERS_POSTTEST);

  var rowsPre = leerHojaComoObjetos(sheetPre);
  var rowsPost = leerHojaComoObjetos(sheetPost);
  var config = handleGetConfig();

  return {
    ok: true,
    pre: rowsPre,
    post: rowsPost,
    post_habilitado: config.post_habilitado
  };
}

function leerHojaComoObjetos(sheet) {
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];

  var headers = data[0].map(function(h){ return String(h).toLowerCase().trim(); });
  var result = [];

  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var obj = {};
    var tieneDatos = false;
    for (var j = 0; j < headers.length; j++) {
      var val = row[j];
      obj[headers[j]] = val;
      if (val !== '' && val !== null && val !== undefined) {
        tieneDatos = true;
      }
    }
    if (tieneDatos && obj.codigo) {
      result.push(obj);
    }
  }
  return result;
}

function handleGetConfig() {
  var props = PropertiesService.getScriptProperties();
  var habProp = props.getProperty('post_habilitado');

  if (habProp !== null && habProp !== undefined) {
    return { ok: true, post_habilitado: String(habProp).toLowerCase() === 'true' };
  }

  var ss = getSpreadsheet();
  var sheetConfig = ss.getSheetByName('CONFIG');
  if (!sheetConfig) {
    sheetConfig = ss.insertSheet('CONFIG');
    sheetConfig.appendRow(['clave', 'valor']);
    sheetConfig.appendRow(['post_habilitado', 'false']);
    return { ok: true, post_habilitado: false };
  }

  var data = sheetConfig.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === 'post_habilitado') {
      var val = String(data[i][1]).toLowerCase().trim() === 'true';
      return { ok: true, post_habilitado: val };
    }
  }

  return { ok: true, post_habilitado: false };
}

function handleSetConfig(clave, valor) {
  if (!clave) return { ok: false, error: 'Clave requerida' };

  var strVal = String(valor).toLowerCase().trim();
  PropertiesService.getScriptProperties().setProperty(clave, strVal);

  var ss = getSpreadsheet();
  var sheetConfig = ss.getSheetByName('CONFIG');
  if (!sheetConfig) {
    sheetConfig = ss.insertSheet('CONFIG');
    sheetConfig.appendRow(['clave', 'valor']);
  }

  var data = sheetConfig.getDataRange().getValues();
  var encontrada = -1;
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === clave) {
      encontrada = i + 1;
      break;
    }
  }

  if (encontrada !== -1) {
    sheetConfig.getRange(encontrada, 2).setValue(strVal);
  } else {
    sheetConfig.appendRow([clave, strVal]);
  }

  return { ok: true, clave: clave, valor: strVal };
}

// ── MANEJO DE COMENTARIOS DEL MURO BIKER ──────────────────────
function handleGetComentarios() {
  try {
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('Comentarios');
    if (!sheet) {
      return { ok: true, comentarios: [] };
    }
    var rows = sheet.getDataRange().getValues();
    if (rows.length <= 1) {
      return { ok: true, comentarios: [] };
    }

    var headers = rows[0] || [];
    var colLike = 6;     // 0-indexed por defecto (columna 7)
    var colDislike = 7;  // 0-indexed por defecto (columna 8)
    var hasDislikeCol = false;

    // Detectar columnas dinámicamente si los nombres difieren
    for (var h = 0; h < headers.length; h++) {
      var hStr = String(headers[h]).toLowerCase();
      if (hStr.indexOf('like') !== -1 && hStr.indexOf('dislike') === -1) colLike = h;
      if (hStr.indexOf('dislike') !== -1) {
        colDislike = h;
        hasDislikeCol = true;
      }
    }

    var comentarios = [];
    for (var i = rows.length - 1; i >= 1; i--) {
      var r = rows[i];
      if (r[0] || r[3] || r[5]) {
        // Sanitizar y formatear fecha de forma consistente
        var fRaw = r[1];
        var fechaStr = '';
        if (fRaw instanceof Date) {
          fechaStr = Utilities.formatDate(fRaw, "America/Caracas", "dd/MM/yyyy");
        } else if (fRaw) {
          var s = String(fRaw);
          if (s.indexOf('GMT') !== -1 || s.length > 15) {
            var d = new Date(s);
            if (!isNaN(d.getTime())) {
              fechaStr = Utilities.formatDate(d, "America/Caracas", "dd/MM/yyyy");
            } else {
              fechaStr = s;
            }
          } else {
            fechaStr = s;
          }
        }

        comentarios.push({
          id: String(r[0] || ('c_' + i)),
          fecha: fechaStr,
          hora: String(r[2] || ''),
          autor: String(r[3] || 'Biker'),
          rol: String(r[4] || 'mototaxista'),
          texto: String(r[5] || ''),
          reacciones: {
            like: parseInt(r[colLike]) || 0,
            dislike: hasDislikeCol ? (parseInt(r[colDislike]) || 0) : 0
          }
        });
      }
    }
    return { ok: true, comentarios: comentarios };
  } catch(e) {
    return { ok: false, error: e.toString() };
  }
}

function handleGuardarComentario(datosRaw) {
  try {
    var c = typeof datosRaw === 'string' ? JSON.parse(datosRaw) : (datosRaw || {});
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('Comentarios');
    if (!sheet) {
      sheet = ss.insertSheet('Comentarios');
      sheet.appendRow(['id', 'fecha', 'hora', 'autor', 'rol', 'texto', 'reacciones_like', 'reacciones_dislike']);
      sheet.getRange(1, 1, 1, 8).setFontWeight('bold');
    }
    var hoy = new Date();
    var fechaStr = String(c.fecha || Utilities.formatDate(hoy, "America/Caracas", "dd/MM/yyyy"));
    var horaStr = String(c.hora || Utilities.formatDate(hoy, "America/Caracas", "hh:mm a"));
    var idStr = String(c.id || ('c_' + Date.now()));
    var autorStr = String(c.autor || 'Biker Anónimo').substring(0, 40);
    var rolStr = String(c.rol || 'mototaxista');
    var textoStr = String(c.texto || '').substring(0, 250);

    // Reacciones reales: siempre inician en 0 like y 0 dislike
    var rLike = (c.reacciones && c.reacciones.like !== undefined) ? parseInt(c.reacciones.like) : 0;
    var rDislike = (c.reacciones && c.reacciones.dislike !== undefined) ? parseInt(c.reacciones.dislike) : 0;
    if (isNaN(rLike) || rLike < 0) rLike = 0;
    if (isNaN(rDislike) || rDislike < 0) rDislike = 0;

    // Asegurar encabezados reales Like / Dislike si la hoja tenía columnas antiguas
    var hRow = sheet.getRange(1, 1, 1, Math.max(8, sheet.getLastColumn())).getValues()[0];
    if (String(hRow[6] || '').toLowerCase().indexOf('like') === -1 || String(hRow[7] || '').toLowerCase().indexOf('dislike') === -1) {
      limpiarDislikesExistentes();
    }

    sheet.appendRow([
      idStr,
      fechaStr,
      horaStr,
      autorStr,
      rolStr,
      textoStr,
      rLike,
      rDislike
    ]);
    return { ok: true, guardado: true, id: idStr };
  } catch(e) {
    return { ok: false, error: e.toString() };
  }
}

function handleReaccionarComentario(id, tipo, delta) {
  try {
    if (!id || !tipo) return { ok: false, error: 'Parametros faltantes (id o tipo)' };
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('Comentarios');
    if (!sheet) return { ok: false, error: 'Hoja Comentarios no existe' };

    var data = sheet.getDataRange().getValues();
    if (data.length <= 1) return { ok: false, error: 'No hay comentarios' };

    var headers = data[0] || [];
    var colLike = 7;
    var colDislike = 8;
    for (var h = 0; h < headers.length; h++) {
      var hStr = String(headers[h]).toLowerCase();
      if (hStr.indexOf('like') !== -1 && hStr.indexOf('dislike') === -1) colLike = h + 1;
      if (hStr.indexOf('dislike') !== -1) colDislike = h + 1;
    }

    if (String(headers[colDislike - 1] || '').toLowerCase().indexOf('dislike') === -1) {
      limpiarDislikesExistentes();
    }
    var col = (String(tipo).toLowerCase() === 'dislike') ? colDislike : colLike;

    var d = parseInt(delta);
    if (isNaN(d)) d = 1;

    var filaEncontrada = -1;
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === String(id).trim()) {
        filaEncontrada = i + 1;
        break;
      }
    }

    if (filaEncontrada === -1) {
      return { ok: false, error: 'Comentario no encontrado: ' + id };
    }

    var valActual = parseInt(sheet.getRange(filaEncontrada, col).getValue()) || 0;
    var nuevoVal = Math.max(0, valActual + d);
    sheet.getRange(filaEncontrada, col).setValue(nuevoVal);

    return { ok: true, id: id, tipo: tipo, nuevoTotal: nuevoVal };
  } catch(e) {
    return { ok: false, error: e.toString() };
  }
}

// ── MANEJO DINÁMICO DE NOVEDADES (OPCIONAL DESDE SHEETS) ───────
function handleGetNovedades() {
  try {
    var ss = getSpreadsheet();
    var sheet = ss.getSheetByName('Novedades');
    if (!sheet) {
      return { ok: true, novedades: [] };
    }
    var rows = sheet.getDataRange().getValues();
    if (rows.length <= 1) {
      return { ok: true, novedades: [] };
    }
    var novedades = [];
    for (var i = 1; i < rows.length; i++) {
      var r = rows[i];
      if (r[0] || r[1]) {
        novedades.push({
          categoria: String(r[0] || ''),
          titulo: String(r[1] || ''),
          descripcion: String(r[2] || ''),
          emoji: String(r[3] || '📢'),
          chip: String(r[4] || 'Novedad'),
          link: String(r[5] || '#'),
          fuente: String(r[6] || 'Oficial'),
          iconoFuente: String(r[7] || 'fas fa-globe'),
          gradiente: String(r[8] || 'linear-gradient(135deg,#5b6ceb,#7c5cbf)'),
          btnTexto: String(r[9] || 'Ver más')
        });
      }
    }
    return { ok: true, novedades: novedades };
  } catch(e) {
    return { ok: false, error: e.toString() };
  }
}


// ── LIMPIEZA ÚNICA DE DISLIKES LEGACY (MANTIENE LIKES REALES) ──
function limpiarDislikesExistentes() {
  var ss = getSpreadsheet();
  var sheet = ss.getSheetByName('Comentarios');
  if (!sheet) return { ok: false, error: 'No existe hoja Comentarios' };

  var lastRow = sheet.getLastRow();
  sheet.getRange(1, 7).setValue('reacciones_like').setFontWeight('bold');
  sheet.getRange(1, 8).setValue('reacciones_dislike').setFontWeight('bold');

  if (lastRow > 1) {
    var zeros = [];
    for (var i = 2; i <= lastRow; i++) zeros.push([0]);
    sheet.getRange(2, 8, lastRow - 1, 1).setValues(zeros);
  }

  // Si quedaba alguna columna extra antigua (col 9+), limpiarla
  var lastCol = sheet.getLastColumn();
  if (lastCol > 8) {
    sheet.getRange(1, 9, lastRow, lastCol - 8).clearContent();
  }
  return { ok: true, filasLimpiadas: Math.max(0, lastRow - 1) };
}

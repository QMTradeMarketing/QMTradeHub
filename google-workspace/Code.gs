/**
 * QM TRADE HUB — Backend Google Workspace (Google Sheets + Google Drive)
 * Costo adicional: $0 | Sin límite de usuarios externos / clientes
 *
 * INSTRUCCIONES RÁPIDAS:
 * 1. Abra su Hoja de Cálculo: "QM Trade BAse de solicitudes"
 * 2. Vaya a Extensiones > Apps Script (DESDE DENTRO DE ESA HOJA) y pegue este código.
 *    - Si creó el script aparte, pegue el ID de la URL del Sheet en SPREADSHEET_ID abajo.
 * 3. Presione Implementar > Gestionar implementaciones > Editar (lápiz) > Nueva versión > Implementar.
 *    - Ejecutar como: Yo
 *    - Quién tiene acceso: Cualquier usuario
 * 4. Copie la URL terminada en /exec. Al abrir esa URL directo en Chrome debe ver:
 *    {"ok":true,"spreadsheetName":"QM Trade BAse de solicitudes",...}
 */

const CONFIG = {
  SPREADSHEET_ID: "1G7_PLnUQirV0tmgHTGy6rv7sK1IiFeCfMiC5NrtsCQA", // Hoja: QM Trade - Base de Solicitudes
  SHEET_MAIN: "Solicitudes_Trade",
  SHEET_SKUS: "Detalle_SKUs",
  DRIVE_FOLDER: "QM_Trade_Fotos",
  MASTER_KEY: "QMTrade2026*", // Clave para acceder a Data Entry & Reportes (?master=1). Cámbiala por la tuya.
  NOTIFY_EMAIL: "" // OBLIGATORIO para alertas: coloca aquí tu correo Ej. "trademarketing@qm.com.ve"
};

const MAIN_HEADERS = [
  "numeroSolicitud",
  "fechaSolicitud",
  "cargadoPor",
  "fechaHoraCarga",
  "estatus",
  "solicitante",
  "zona",
  "gerenteZona",
  "nombreComercial",
  "rifComercio",
  "canalVenta",
  "direccionExacta",
  "enlaceMaps",
  "contactoTienda",
  "cargoContacto",
  "telefonoContacto",
  "tipoRequerimiento",
  "tipoExhibidor",
  "largoCm",
  "altoCm",
  "profundidadCm",
  "cantidad",
  "ubicacionTienda",
  "popItems",
  "marcas",
  "objetivoImplementacion",
  "skusResumen",
  "skusSheetLink",
  "fechaInstalacion",
  "adjuntaFoto",
  "fotoDriveUrl",
  "moneda",
  "montoPresupuestado",
  "montoPagado",
  "montoPendiente",
  "observacionPuntual",
  "createdAt",
  "sucursalTienda"
];

const SKU_HEADERS = [
  "numeroSolicitud",
  "nombreComercial",
  "zona",
  "marcas",
  "codigo",
  "descripcion",
  "acabado",
  "cantidad"
];

function getTargetSpreadsheet_() {
  let ss = null;
  if (CONFIG.SPREADSHEET_ID) {
    ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID.trim());
  } else {
    ss = SpreadsheetApp.getActiveSpreadsheet();
  }
  if (!ss) {
    throw new Error(
      "No hay Google Sheet vinculado. Abra Apps Script desde Extensiones > Apps Script dentro de 'QM Trade BAse de solicitudes' o configure CONFIG.SPREADSHEET_ID."
    );
  }
  return ss;
}

function getOrCreateSheet_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground("#333333")
      .setFontColor("#FFFFFF")
      .setFontWeight("bold");
    sheet.setFrozenRows(1);
  } else if (sheet.getLastRow() === 1 && sheet.getRange(1, 3).getValue() !== headers[2]) {
    // Si la pestaña solo tenía encabezados vacíos anteriores sin cargadoPor, actualiza la fila 1
    sheet.getRange(1, 1, 1, headers.length)
      .setValues([headers])
      .setBackground("#333333")
      .setFontColor("#FFFFFF")
      .setFontWeight("bold");
    sheet.setFrozenRows(1);
  } else if (sheet.getLastColumn() < headers.length) {
    // Agrega nuevas columnas faltantes al final sin alterar filas existentes
    for (let col = sheet.getLastColumn() + 1; col <= headers.length; col++) {
      sheet.getRange(1, col)
        .setValue(headers[col - 1])
        .setBackground("#333333")
        .setFontColor("#FFFFFF")
        .setFontWeight("bold");
    }
  }
  return sheet;
}

function getOrCreateDriveFolder_(folderName) {
  const folders = DriveApp.getFoldersByName(folderName);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(folderName);
}

function savePhotoToDrive_(base64DataUrl, fileName) {
  if (!base64DataUrl || base64DataUrl.indexOf("base64,") === -1) return "";
  const parts = base64DataUrl.split("base64,");
  const mimeMatch = parts[0].match(/data:(.*?);/);
  const mimeType = mimeMatch ? mimeMatch[1] : "image/jpeg";
  const bytes = Utilities.base64Decode(parts[1]);
  const blob = Utilities.newBlob(bytes, mimeType, fileName + ".jpg");
  const folder = getOrCreateDriveFolder_(CONFIG.DRIVE_FOLDER);
  const file = folder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {
    // Conserva permisos internos si el dominio Workspace restringe enlaces públicos
  }
  return file.getUrl();
}

function formatCellDate_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), "dd/MM/yyyy");
  }
  return val ? String(val) : "";
}

function formatCellDateTime_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");
  }
  return val ? String(val) : "";
}

function ensureUniqueCode_(mainSheet, requestedCode) {
  const lastRow = mainSheet.getLastRow();
  if (lastRow <= 1) return requestedCode || ("QM-TRD-" + new Date().getFullYear() + "-0001");
  const existingCodes = mainSheet.getRange(2, 1, lastRow - 1, 1).getValues().map(function (r) {
    return String(r[0]);
  });
  if (requestedCode && existingCodes.indexOf(requestedCode) === -1) {
    return requestedCode;
  }
  const year = new Date().getFullYear();
  const prefix = "QM-TRD-" + year + "-";
  let maxSeq = 0;
  existingCodes.forEach(function (c) {
    if (c.indexOf(prefix) === 0) {
      const n = parseInt(c.replace(prefix, ""), 10);
      if (!isNaN(n) && n > maxSeq) maxSeq = n;
    }
  });
  return prefix + ("0000" + (maxSeq + 1)).slice(-4);
}

function escapeHtml_(str) {
  return String(str || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function buildOrderPdfBlob_(payload, finalCode, cargadoPor, fechaHoraCarga, fotoUrl) {
  const skusList = Array.isArray(payload.skus) ? payload.skus : [];
  const skusRowsHtml = skusList.length
    ? skusList.map(function (s) {
        return "<tr><td>" + escapeHtml_(s.codigo) + "</td><td>" + escapeHtml_(s.descripcion) +
          "</td><td>" + escapeHtml_(s.acabado) + "</td><td style='text-align:center;'>" + escapeHtml_(s.cantidad) + "</td></tr>";
      }).join("")
    : "";

  const photoHtml = (payload.fotoBase64 && payload.fotoBase64.indexOf("data:image/") === 0)
    ? "<div style='margin-top:12px;'><div style='font-size:10px;font-weight:bold;margin-bottom:4px;'>EVIDENCIA FOTOGRÁFICA DEL ESPACIO EN TIENDA:</div><img src='" + payload.fotoBase64 + "' style='max-width:260px;max-height:180px;border:1px solid #000;' /></div>"
    : (fotoUrl ? "<p style='font-size:10px;'><strong>Foto en Drive:</strong> " + escapeHtml_(fotoUrl) + "</p>" : "");

  const html =
    "<!DOCTYPE html><html><head><meta charset='UTF-8'><style>" +
    "body{font-family:Helvetica,Arial,sans-serif;font-size:10px;color:#222;margin:0;padding:18px;}" +
    ".hdr{background:#000;color:#fff;padding:14px 18px;margin-bottom:14px;}" +
    ".hdr-top{font-size:20px;font-weight:bold;letter-spacing:2px;margin:0;}" +
    ".hdr-sub{font-size:9px;color:#ccc;margin:2px 0 8px;}" +
    ".hdr-title{font-size:13px;font-weight:bold;margin:0;letter-spacing:0.5px;}" +
    ".hdr-meta{font-size:9px;color:#eee;margin-top:3px;}" +
    "table{width:100%;border-collapse:collapse;margin-bottom:10px;}" +
    "th{background:#333;color:#fff;text-align:left;padding:5px 7px;font-size:9.5px;letter-spacing:0.5px;}" +
    "td{border:1px solid #c1c1c1;padding:5px 7px;vertical-align:top;}" +
    ".lbl{width:34%;background:#f7f7f7;font-weight:bold;color:#111;}" +
    ".signs{width:100%;margin-top:26px;border:none;}" +
    ".signs td{border:none;text-align:center;padding-top:26px;font-size:8.5px;color:#555;width:33%;}" +
    ".line{border-top:1px solid #666;margin:0 12px 4px;}" +
    "</style></head><body>" +
    "<div class='hdr'>" +
    "  <div class='hdr-top'>QM <span style='font-size:10px;font-weight:normal;letter-spacing:0.5px;'>100% Acero Inoxidable</span></div>" +
    "  <div class='hdr-sub'>Quality Metal Venezuela &middot; Trade Marketing</div>" +
    "  <div class='hdr-title'>ORDEN DE SOLICITUD TRADE MARKETING</div>" +
    "  <div class='hdr-meta'>Código: <strong>" + escapeHtml_(finalCode) + "</strong> &nbsp;|&nbsp; Estatus: <strong>" + escapeHtml_(payload.estatus || "Pendiente") + "</strong></div>" +
    "</div>" +
    "<table><tr><th colspan='2'>01. DATOS GENERALES</th></tr>" +
    "<tr><td class='lbl'>Número de solicitud</td><td>" + escapeHtml_(finalCode) + "</td></tr>" +
    "<tr><td class='lbl'>Fecha de solicitud</td><td>" + escapeHtml_(payload.fechaSolicitud) + "</td></tr>" +
    "<tr><td class='lbl'>Cargado por / Fecha-Hora</td><td>" + escapeHtml_(cargadoPor) + " | " + escapeHtml_(fechaHoraCarga) + "</td></tr>" +
    "<tr><td class='lbl'>Solicitante</td><td>" + escapeHtml_(payload.solicitante) + "</td></tr>" +
    "<tr><td class='lbl'>Zona / Gerente de zona</td><td>" + escapeHtml_(payload.zona) + " | " + escapeHtml_(payload.gerenteZona) + "</td></tr></table>" +
    "<table><tr><th colspan='2'>02. DATOS DEL PUNTO DE VENTA</th></tr>" +
    "<tr><td class='lbl'>Nombre de tienda / Razón social</td><td>" + escapeHtml_(payload.nombreComercial) + (payload.rifComercio ? " (RIF: " + escapeHtml_(payload.rifComercio) + ")" : "") + "</td></tr>" +
    "<tr><td class='lbl'>Sucursal / Sede</td><td>" + escapeHtml_(payload.sucursalTienda || "N/D") + "</td></tr>" +
    "<tr><td class='lbl'>Dirección exacta</td><td>" + escapeHtml_(payload.direccionExacta) + "</td></tr>" +
    "<tr><td class='lbl'>Contacto en tienda / Cargo</td><td>" + escapeHtml_(payload.contactoTienda) + " (" + escapeHtml_(payload.cargoContacto) + ")</td></tr>" +
    "<tr><td class='lbl'>Teléfono / Canal de venta</td><td>" + escapeHtml_(payload.telefonoContacto) + " | Canal: " + escapeHtml_(payload.canalVenta) + "</td></tr></table>" +
    "<table><tr><th colspan='2'>03. DATOS DEL EXHIBIDOR Y MATERIAL POP</th></tr>" +
    "<tr><td class='lbl'>Requerimiento / Tipo</td><td>" + escapeHtml_(payload.tipoRequerimiento) + " — " + escapeHtml_(payload.tipoExhibidor) + "</td></tr>" +
    "<tr><td class='lbl'>Medidas (L x A x P) y Cantidad</td><td>" + escapeHtml_(payload.largoCm) + " x " + escapeHtml_(payload.altoCm) + " x " + escapeHtml_(payload.profundidadCm) + " cm | Cantidad: " + escapeHtml_(payload.cantidad || 1) + "</td></tr>" +
    "<tr><td class='lbl'>Ubicación en tienda</td><td>" + escapeHtml_(payload.ubicacionTienda) + "</td></tr>" +
    "<tr><td class='lbl'>Material POP complementario</td><td>" + escapeHtml_((payload.popItems || []).join(", ") || "Ninguno") + "</td></tr></table>" +
    "<table><tr><th colspan='2'>04. DATOS COMERCIALES Y ENTREGA</th></tr>" +
    "<tr><td class='lbl'>Marca(s)</td><td>" + escapeHtml_((payload.marcas || []).join(", ")) + "</td></tr>" +
    "<tr><td class='lbl'>Objetivo de implementación</td><td>" + escapeHtml_(payload.objetivoImplementacion) + "</td></tr>" +
    "<tr><td class='lbl'>Fecha requerida instalación</td><td>" + escapeHtml_(payload.fechaInstalacion) + "</td></tr>" +
    "<tr><td class='lbl'>Enlace Sheet SKUs</td><td>" + escapeHtml_(payload.skusSheetLink || "Ver tabla adjunta") + "</td></tr>" +
    "<tr><td class='lbl'>Observación puntual</td><td>" + escapeHtml_(payload.observacionPuntual || "Sin observaciones adicionales") + "</td></tr></table>" +
    (skusRowsHtml
      ? "<table><tr><th style='background:#000;'>Código SKU</th><th style='background:#000;'>Descripción</th><th style='background:#000;'>Acabado</th><th style='background:#000;text-align:center;'>Cant.</th></tr>" + skusRowsHtml + "</table>"
      : "") +
    photoHtml +
    "<table class='signs'><tr>" +
    "<td><div class='line'></div>Solicitante / Mercaderista</td>" +
    "<td><div class='line'></div>Gerente de Zona</td>" +
    "<td><div class='line'></div>Aprobación Trade Marketing QM</td>" +
    "</tr></table>" +
    "</body></html>";

  return Utilities.newBlob(html, "text/html", finalCode + ".html")
    .getAs("application/pdf")
    .setName(finalCode + "_Orden_Trade_QM.pdf");
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const ss = getTargetSpreadsheet_();
    const mainSheet = getOrCreateSheet_(ss, CONFIG.SHEET_MAIN, MAIN_HEADERS);
    const skuSheet = getOrCreateSheet_(ss, CONFIG.SHEET_SKUS, SKU_HEADERS);

    const action = (e && e.parameter && e.parameter.action) || "test";
    const reqKey = (e && e.parameter && e.parameter.key) || "";

    if (action === "testmail") {
      if (reqKey !== CONFIG.MASTER_KEY) {
        return jsonResponse_({ ok: false, error: "Acceso denegado: Clave Master incorrecta." });
      }
      if (!CONFIG.NOTIFY_EMAIL) {
        return jsonResponse_({ ok: false, error: "CONFIG.NOTIFY_EMAIL está vacío en Code.gs." });
      }
      MailApp.sendEmail({
        to: CONFIG.NOTIFY_EMAIL,
        subject: "[QM Trade] Prueba de alerta automática",
        body: "Si recibes este mensaje, las alertas de QM Trade Hub hacia " + CONFIG.NOTIFY_EMAIL + " están activas."
      });
      return jsonResponse_({ ok: true, sentTo: CONFIG.NOTIFY_EMAIL });
    }

    if (action === "lookup") {
      const q = ((e && e.parameter && e.parameter.q) || "").trim().toLowerCase();
      if (q.length < 3) {
        return jsonResponse_({ ok: false, error: "Ingrese al menos 3 caracteres para consultar." });
      }
      const vals = mainSheet.getDataRange().getValues();
      const matches = [];
      for (let i = vals.length - 1; i >= 1; i--) {
        const r = vals[i];
        if (!r[0]) continue;
        const text = [r[0], r[5], r[8], r[37]].join(" ").toLowerCase();
        if (text.indexOf(q) !== -1) {
          matches.push({
            numeroSolicitud: r[0],
            fechaSolicitud: formatCellDate_(r[1]),
            estatus: r[4] || "Pendiente",
            solicitante: r[5] || "",
            zona: r[6] || "",
            nombreComercial: r[8] || "",
            sucursalTienda: r[37] || "",
            direccionExacta: r[11] || "",
            tipoExhibidor: r[17] || "",
            cantidad: Number(r[21]) || 1,
            fechaInstalacion: formatCellDate_(r[28])
          });
          if (matches.length >= 15) break;
        }
      }
      return jsonResponse_({ ok: true, rows: matches });
    }

    if (action !== "list") {
      return jsonResponse_({
        ok: true,
        message: "QM Trade Hub API activa y conectada",
        spreadsheetName: ss.getName(),
        spreadsheetUrl: ss.getUrl(),
        sheets: [CONFIG.SHEET_MAIN, CONFIG.SHEET_SKUS],
        emailConfigured: Boolean(CONFIG.NOTIFY_EMAIL)
      });
    }

    if (reqKey !== CONFIG.MASTER_KEY) {
      return jsonResponse_({ ok: false, error: "Acceso denegado: se requiere Clave Master." });
    }

    const mainValues = mainSheet.getDataRange().getValues();
    const skuValues = skuSheet.getDataRange().getValues();

    const skusByCode = {};
    for (let i = 1; i < skuValues.length; i++) {
      const row = skuValues[i];
      const code = row[0];
      if (!code) continue;
      if (!skusByCode[code]) skusByCode[code] = [];
      skusByCode[code].push({
        codigo: row[4],
        descripcion: row[5],
        acabado: row[6],
        cantidad: row[7]
      });
    }

    const rows = [];
    for (let i = mainValues.length - 1; i >= 1; i--) {
      const r = mainValues[i];
      if (!r[0]) continue;
      rows.push({
        id: r[0],
        numeroSolicitud: r[0],
        fechaSolicitud: formatCellDate_(r[1]),
        cargadoPor: r[2] || "",
        fechaHoraCarga: formatCellDateTime_(r[3]),
        estatus: r[4] || "Pendiente",
        solicitante: r[5],
        zona: r[6],
        gerenteZona: r[7],
        nombreComercial: r[8],
        rifComercio: r[9],
        canalVenta: r[10],
        direccionExacta: r[11],
        enlaceMaps: r[12],
        contactoTienda: r[13],
        cargoContacto: r[14],
        telefonoContacto: r[15],
        tipoRequerimiento: r[16],
        tipoExhibidor: r[17],
        largoCm: Number(r[18]) || 0,
        altoCm: Number(r[19]) || 0,
        profundidadCm: Number(r[20]) || 0,
        cantidad: Number(r[21]) || 1,
        ubicacionTienda: r[22],
        popItems: r[23] ? String(r[23]).split(" | ").filter(Boolean) : [],
        marcas: r[24] ? String(r[24]).split(" | ").filter(Boolean) : [],
        objetivoImplementacion: r[25],
        skus: skusByCode[r[0]] || [],
        skusSheetLink: r[27],
        fechaInstalacion: formatCellDate_(r[28]),
        adjuntaFoto: r[29] || "NO",
        fotoDriveUrl: r[30] || "",
        fotoBase64: "",
        moneda: r[31] || "USD",
        montoPresupuestado: Number(r[32]) || 0,
        montoPagado: Number(r[33]) || 0,
        montoPendiente: Number(r[34]) || 0,
        observacionPuntual: r[35] || "",
        createdAt: r[36] || "",
        sucursalTienda: r[37] || ""
      });
    }

    return jsonResponse_({ ok: true, rows: rows, spreadsheetName: ss.getName() });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    const action = body.action;
    const payload = body.payload || {};
    const ss = getTargetSpreadsheet_();
    const mainSheet = getOrCreateSheet_(ss, CONFIG.SHEET_MAIN, MAIN_HEADERS);
    const skuSheet = getOrCreateSheet_(ss, CONFIG.SHEET_SKUS, SKU_HEADERS);

    if (action === "create") {
      const finalCode = ensureUniqueCode_(mainSheet, payload.numeroSolicitud);
      const serverTimestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");
      const fechaHoraCarga = payload.fechaHoraCarga || serverTimestamp;
      const cargadoPor = payload.cargadoPor || payload.solicitante || "No especificado";

      let fotoUrl = payload.fotoDriveUrl || "";
      if (!fotoUrl && payload.fotoBase64) {
        fotoUrl = savePhotoToDrive_(payload.fotoBase64, finalCode);
      }

      const skusList = Array.isArray(payload.skus) ? payload.skus : [];
      const skusResumen = skusList
        .map((s) => s.codigo + " (" + s.descripcion + " - " + s.acabado + " x" + s.cantidad + ")")
        .join(" ; ");

      mainSheet.appendRow([
        finalCode,
        payload.fechaSolicitud || "",
        cargadoPor,
        fechaHoraCarga,
        payload.estatus || "Pendiente",
        payload.solicitante || "",
        payload.zona || "",
        payload.gerenteZona || "",
        payload.nombreComercial || "",
        payload.rifComercio || "",
        payload.canalVenta || "",
        payload.direccionExacta || "",
        payload.enlaceMaps || "",
        payload.contactoTienda || "",
        payload.cargoContacto || "",
        payload.telefonoContacto || "",
        payload.tipoRequerimiento || "",
        payload.tipoExhibidor || "",
        payload.largoCm || 0,
        payload.altoCm || 0,
        payload.profundidadCm || 0,
        payload.cantidad || 1,
        payload.ubicacionTienda || "",
        (payload.popItems || []).join(" | "),
        (payload.marcas || []).join(" | "),
        payload.objetivoImplementacion || "",
        skusResumen,
        payload.skusSheetLink || "",
        payload.fechaInstalacion || "",
        fotoUrl ? "SÍ" : (payload.adjuntaFoto || "NO"),
        fotoUrl,
        payload.moneda || "USD",
        Number(payload.montoPresupuestado) || 0,
        Number(payload.montoPagado) || 0,
        Number(payload.montoPendiente) || 0,
        payload.observacionPuntual || "",
        payload.createdAt || new Date().toISOString(),
        payload.sucursalTienda || ""
      ]);

      skusList.forEach((s) => {
        skuSheet.appendRow([
          finalCode,
          payload.nombreComercial || "",
          payload.zona || "",
          (payload.marcas || []).join(", "),
          s.codigo || "",
          s.descripcion || "",
          s.acabado || "",
          s.cantidad || 1
        ]);
      });

      let emailSent = false;
      let emailError = "";
      let pdfAttached = false;
      let pdfError = "";
      const targetEmail = String(CONFIG.NOTIFY_EMAIL || "").trim();
      if (targetEmail) {
        try {
          const emailSubject =
            finalCode + " | " +
            (payload.nombreComercial || "") + "/" + (payload.canalVenta || "") +
            " - " +
            (payload.solicitante || "") + "/" + (payload.zona || "");

          const emailBody =
            "Estimado/a equipo de Trade Marketing,\n\n" +
            "¡Qué gusto saludarlos!\n\n" +
            "Por medio de la presente, solicito su apoyo para gestionar la asignación de esta solicitud, con el objetivo de fortalecer la visibilidad y rotación de nuestro portafolio en el punto de venta.\n\n" +
            "El detalle completo de los requerimientos, especificaciones, ubicaciones y compromisos comerciales se encuentra debidamente registrado en el archivo adjunto.\n\n" +
            "Quedo atento/a a su confirmación o comentarios para proceder con los siguientes pasos.";

          const mailOptions = {
            to: targetEmail,
            subject: emailSubject,
            body: emailBody
          };
          try {
            const pdfBlob = buildOrderPdfBlob_(payload, finalCode, cargadoPor, fechaHoraCarga, fotoUrl);
            mailOptions.attachments = [pdfBlob];
            pdfAttached = true;
          } catch (pErr) {
            pdfError = pErr.message;
          }
          MailApp.sendEmail(mailOptions);
          emailSent = true;
        } catch (mailErr) {
          emailError = mailErr.message;
        }
      } else {
        emailError = "NOTIFY_EMAIL está vacío en Code.gs (línea 22).";
      }

      return jsonResponse_({
        ok: true,
        numeroSolicitud: finalCode,
        fotoDriveUrl: fotoUrl,
        spreadsheetName: ss.getName(),
        emailSent: emailSent,
        pdfAttached: pdfAttached,
        pdfError: pdfError,
        emailError: emailError
      });
    }

    if (action === "updateStatus") {
      if (body.key !== CONFIG.MASTER_KEY) {
        return jsonResponse_({ ok: false, error: "Acceso denegado: se requiere Clave Master." });
      }
      const data = mainSheet.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        if (data[i][0] === payload.numeroSolicitud) {
          mainSheet.getRange(i + 1, 5).setValue(payload.estatus || "Pendiente");
          return jsonResponse_({ ok: true });
        }
      }
      return jsonResponse_({ ok: false, error: "Código no encontrado en Sheets" });
    }

    return jsonResponse_({ ok: false, error: "Acción no soportada" });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}

/**
 * Ejecuta esta función manualmente desde el editor de Apps Script (botón Ejecutar)
 * para autorizar el permiso de envío de correos y verificar que llegan a NOTIFY_EMAIL.
 */
function probarCorreoManual() {
  const destino = String(CONFIG.NOTIFY_EMAIL || "").trim();
  if (!destino) {
    throw new Error("Primero escribe tu correo en CONFIG.NOTIFY_EMAIL (línea 22).");
  }
  const pdf = buildOrderPdfBlob_(
    {
      fechaSolicitud: "04/12/2026",
      solicitante: "PRUEBA",
      zona: "Gran Caracas Este",
      gerenteZona: "ANGELICA MALDONADO",
      nombreComercial: "Tienda Prueba QM",
      sucursalTienda: "Las Mercedes",
      direccionExacta: "Av. Principal de Las Mercedes, Caracas",
      contactoTienda: "Contacto Prueba",
      cargoContacto: "Gerente",
      telefonoContacto: "0414-0000000",
      canalVenta: "Showroom",
      tipoRequerimiento: "Exhibidor",
      tipoExhibidor: "Tótem",
      largoCm: 55,
      altoCm: 200,
      profundidadCm: 55,
      cantidad: 1,
      ubicacionTienda: "Vitrina frontal",
      popItems: [],
      marcas: ["Quality Metal"],
      objetivoImplementacion: "Visibilidad",
      fechaInstalacion: "10/12/2026",
      skus: []
    },
    "QM-TRD-PRUEBA",
    "Prueba Manual",
    "04/12/2026 14:30",
    ""
  );
  MailApp.sendEmail({
    to: destino,
    subject: "QM-TRD-PRUEBA | Tienda Prueba QM/Showroom - PRUEBA/Gran Caracas Este",
    body:
      "Estimado/a equipo de Trade Marketing,\n\n" +
      "¡Qué gusto saludarlos!\n\n" +
      "Por medio de la presente, solicito su apoyo para gestionar la asignación de esta solicitud, con el objetivo de fortalecer la visibilidad y rotación de nuestro portafolio en el punto de venta.\n\n" +
      "El detalle completo de los requerimientos, especificaciones, ubicaciones y compromisos comerciales se encuentra debidamente registrado en el archivo adjunto.\n\n" +
      "Quedo atento/a a su confirmación o comentarios para proceder con los siguientes pasos.",
    attachments: [pdf]
  });
  Logger.log("Correo de prueba con PDF enviado correctamente a: " + destino);
}

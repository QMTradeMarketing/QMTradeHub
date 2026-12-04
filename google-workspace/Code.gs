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
  "createdAt"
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
        createdAt: r[36] || ""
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
        payload.createdAt || new Date().toISOString()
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
      if (CONFIG.NOTIFY_EMAIL) {
        try {
          MailApp.sendEmail({
            to: CONFIG.NOTIFY_EMAIL,
            subject: "[QM Trade] Nueva solicitud " + finalCode + " — " + (payload.nombreComercial || ""),
            body:
              "Estimado equipo de Trade Marketing,\n\n" +
              "Se ha registrado una nueva solicitud de exhibidor / material POP:\n\n" +
              "• Código: " + finalCode + "\n" +
              "• Cargado por: " + cargadoPor + " (" + fechaHoraCarga + ")\n" +
              "• Solicitante: " + (payload.solicitante || "") + "\n" +
              "• Zona / Gerente: " + (payload.zona || "") + " (" + (payload.gerenteZona || "") + ")\n" +
              "• Comercio: " + (payload.nombreComercial || "") + " (" + (payload.canalVenta || "") + ")\n" +
              "• Contacto: " + (payload.contactoTienda || "") + " - " + (payload.telefonoContacto || "") + "\n" +
              "• Dirección: " + (payload.direccionExacta || "") + "\n" +
              "• Requerimiento: " + (payload.tipoRequerimiento || "") + " — " + (payload.tipoExhibidor || "") + " (x" + (payload.cantidad || 1) + ")\n" +
              "• Medidas (cm): " + (payload.largoCm || 0) + " x " + (payload.altoCm || 0) + " x " + (payload.profundidadCm || 0) + "\n" +
              "• Marca(s): " + (payload.marcas || []).join(", ") + "\n" +
              "• Objetivo: " + (payload.objetivoImplementacion || "") + "\n" +
              "• SKUs: " + (skusResumen || payload.skusSheetLink || "N/A") + "\n" +
              "• Fecha instalación requerida: " + (payload.fechaInstalacion || "") + "\n" +
              "• Foto en Drive: " + (fotoUrl || "No adjunta") + "\n" +
              "• Observación: " + (payload.observacionPuntual || "Sin observaciones") + "\n\n" +
              "Ver base completa en Google Sheets:\n" + ss.getUrl()
          });
          emailSent = true;
        } catch (mailErr) {
          emailError = mailErr.message;
        }
      } else {
        emailError = "NOTIFY_EMAIL no configurado en Code.gs";
      }

      return jsonResponse_({
        ok: true,
        numeroSolicitud: finalCode,
        fotoDriveUrl: fotoUrl,
        spreadsheetName: ss.getName(),
        emailSent: emailSent,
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

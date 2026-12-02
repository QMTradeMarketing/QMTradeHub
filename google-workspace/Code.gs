/**
 * QM TRADE HUB — Backend Google Workspace (Google Sheets + Google Drive)
 * Costo adicional: $0 | Sin límite de usuarios externos / clientes
 *
 * INSTRUCCIONES RÁPIDAS:
 * 1. Cree una Hoja de Cálculo en Google Sheets llamada: "QM Trade - Solicitudes Exhibidores"
 * 2. Vaya a Extensiones > Apps Script y pegue todo este código.
 * 3. Presione Implementar > Nueva implementación > Tipo: Aplicación web.
 *    - Ejecutar como: Yo (su cuenta de Google Workspace)
 *    - Quién tiene acceso: Cualquier usuario
 * 4. Copie la URL terminada en /exec y péguela en "Configurar Google Workspace" dentro de la Web App.
 */

const CONFIG = {
  SHEET_MAIN: "Solicitudes_Trade",
  SHEET_SKUS: "Detalle_SKUs",
  DRIVE_FOLDER: "QM_Trade_Fotos",
  NOTIFY_EMAIL: "" // Opcional: coloque aquí un correo Ej. "trademarketing@qm.com.ve" para recibir avisos
};

const MAIN_HEADERS = [
  "numeroSolicitud",
  "fechaSolicitud",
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
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getUrl();
}

function formatCellDate_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), "dd/MM/yyyy");
  }
  return val ? String(val) : "";
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) || "list";
    if (action !== "list") {
      return jsonResponse_({ ok: true, message: "QM Trade Hub API activa" });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const mainSheet = getOrCreateSheet_(ss, CONFIG.SHEET_MAIN, MAIN_HEADERS);
    const skuSheet = getOrCreateSheet_(ss, CONFIG.SHEET_SKUS, SKU_HEADERS);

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
        estatus: r[2] || "Pendiente",
        solicitante: r[3],
        zona: r[4],
        gerenteZona: r[5],
        nombreComercial: r[6],
        rifComercio: r[7],
        canalVenta: r[8],
        direccionExacta: r[9],
        enlaceMaps: r[10],
        contactoTienda: r[11],
        cargoContacto: r[12],
        telefonoContacto: r[13],
        tipoRequerimiento: r[14],
        tipoExhibidor: r[15],
        largoCm: Number(r[16]) || 0,
        altoCm: Number(r[17]) || 0,
        profundidadCm: Number(r[18]) || 0,
        cantidad: Number(r[19]) || 1,
        ubicacionTienda: r[20],
        popItems: r[21] ? String(r[21]).split(" | ").filter(Boolean) : [],
        marcas: r[22] ? String(r[22]).split(" | ").filter(Boolean) : [],
        objetivoImplementacion: r[23],
        skus: skusByCode[r[0]] || [],
        skusSheetLink: r[25],
        fechaInstalacion: formatCellDate_(r[26]),
        adjuntaFoto: r[27] || "NO",
        fotoDriveUrl: r[28] || "",
        fotoBase64: "",
        moneda: r[29] || "USD",
        montoPresupuestado: Number(r[30]) || 0,
        montoPagado: Number(r[31]) || 0,
        montoPendiente: Number(r[32]) || 0,
        observacionPuntual: r[33] || "",
        createdAt: r[34] || ""
      });
    }

    return jsonResponse_({ ok: true, rows: rows });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    const action = body.action;
    const payload = body.payload || {};
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const mainSheet = getOrCreateSheet_(ss, CONFIG.SHEET_MAIN, MAIN_HEADERS);
    const skuSheet = getOrCreateSheet_(ss, CONFIG.SHEET_SKUS, SKU_HEADERS);

    if (action === "create") {
      let fotoUrl = "";
      if (payload.fotoBase64) {
        fotoUrl = savePhotoToDrive_(payload.fotoBase64, payload.numeroSolicitud || ("QM_" + Date.now()));
      }

      const skusList = Array.isArray(payload.skus) ? payload.skus : [];
      const skusResumen = skusList
        .map((s) => s.codigo + " (" + s.descripcion + " - " + s.acabado + " x" + s.cantidad + ")")
        .join(" ; ");

      mainSheet.appendRow([
        payload.numeroSolicitud || "",
        payload.fechaSolicitud || "",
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
          payload.numeroSolicitud || "",
          payload.nombreComercial || "",
          payload.zona || "",
          (payload.marcas || []).join(", "),
          s.codigo || "",
          s.descripcion || "",
          s.acabado || "",
          s.cantidad || 1
        ]);
      });

      if (CONFIG.NOTIFY_EMAIL) {
        MailApp.sendEmail({
          to: CONFIG.NOTIFY_EMAIL,
          subject: "[QM Trade] Nueva solicitud " + payload.numeroSolicitud + " — " + payload.nombreComercial,
          body:
            "Se ha registrado una nueva solicitud Trade Marketing:\n\n" +
            "Código: " + payload.numeroSolicitud + "\n" +
            "Comercio: " + payload.nombreComercial + "\n" +
            "Zona: " + payload.zona + "\n" +
            "Exhibidor: " + payload.tipoExhibidor + " (x" + payload.cantidad + ")\n" +
            "Marca(s): " + (payload.marcas || []).join(", ") + "\n" +
            "Foto en Drive: " + (fotoUrl || "No adjunta")
        });
      }

      return jsonResponse_({ ok: true, numeroSolicitud: payload.numeroSolicitud, fotoDriveUrl: fotoUrl });
    }

    if (action === "updateStatus") {
      const data = mainSheet.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        if (data[i][0] === payload.numeroSolicitud) {
          mainSheet.getRange(i + 1, 3).setValue(payload.estatus || "Pendiente");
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

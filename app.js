/* ==========================================================================
   QM TRADE HUB - Lógica de Solicitudes, Exportación Excel/PDF y Google Sync
   ========================================================================== */

(() => {
  "use strict";

  const STORAGE_KEYS = {
    REQUESTS: "qm_trade_requests_v1",
    GAS_URL: "qm_trade_gas_webhook_v1",
    OPERATOR: "qm_trade_operator_v1",
    MASTER_SESSION: "qm_trade_master_key_v1"
  };

  // Mapeo opcional Zona -> Gerente de zona (puede asignarse según estructura regional)
  const ZONE_TO_MANAGER = {};

  // Medidas referenciales estándar en cm según tipo de exhibidor
  const STANDARD_DIMS = {
    "Acanalado": { largo: 120, alto: 200, profundidad: 45 },
    "Tabla ferretera": { largo: 90, alto: 160, profundidad: 35 },
    "Rotativo": { largo: 60, alto: 185, profundidad: 60 },
    "Isla estándar": { largo: 150, alto: 140, profundidad: 90 },
    "Mueble con gaveta": { largo: 120, alto: 210, profundidad: 55 },
    "Tótem": { largo: 55, alto: 200, profundidad: 55 },
    "Panel de pared": { largo: 180, alto: 220, profundidad: 25 },
    "N/A - Solo Material POP": { largo: 0, alto: 0, profundidad: 0 }
  };

  let requests = [];
  let skuDrafts = [];
  let photoDraftBase64 = "";
  let activeDetailId = null;
  let lastSubmittedRecord = null;
  let isMasterMode = false;
  let masterKey = "";

  // Referencias DOM
  const el = {
    tabBtns: document.querySelectorAll(".qm-tab-btn"),
    views: document.querySelectorAll(".qm-view"),
    masterOnlyEls: document.querySelectorAll(".qm-master-only"),
    publicOnlyEls: document.querySelectorAll(".qm-public-only"),
    navCountBadge: document.getElementById("navCountBadge"),
    syncBadge: document.getElementById("syncBadge"),
    pushLocalToSheetsBtn: document.getElementById("pushLocalToSheetsBtn"),
    syncFromSheetsBtn: document.getElementById("syncFromSheetsBtn"),
    logoutMasterBtn: document.getElementById("logoutMasterBtn"),
    openMasterLoginBtn: document.getElementById("openMasterLoginBtn"),

    form: document.getElementById("tradeRequestForm"),
    numeroSolicitud: document.getElementById("numeroSolicitud"),
    fechaSolicitud: document.getElementById("fechaSolicitud"),
    previewCodigoSolicitud: document.getElementById("previewCodigoSolicitud"),
    previewFechaSolicitud: document.getElementById("previewFechaSolicitud"),
    solicitante: document.getElementById("solicitante"),
    solicitanteOtroWrap: document.getElementById("solicitanteOtroWrap"),
    solicitanteOtro: document.getElementById("solicitanteOtro"),
    zona: document.getElementById("zona"),
    gerenteZona: document.getElementById("gerenteZona"),
    registradoPor: document.getElementById("registradoPor"),

    nombreComercial: document.getElementById("nombreComercial"),
    sucursalTienda: document.getElementById("sucursalTienda"),
    rifComercio: document.getElementById("rifComercio"),
    direccionExacta: document.getElementById("direccionExacta"),
    enlaceMaps: document.getElementById("enlaceMaps"),
    contactoTienda: document.getElementById("contactoTienda"),
    cargoContacto: document.getElementById("cargoContacto"),
    telefonoContacto: document.getElementById("telefonoContacto"),
    canalVenta: document.getElementById("canalVenta"),

    tipoRequerimiento: document.getElementById("tipoRequerimiento"),
    tipoExhibidor: document.getElementById("tipoExhibidor"),
    applyStdDimsBtn: document.getElementById("applyStdDimsBtn"),
    largoCm: document.getElementById("largoCm"),
    altoCm: document.getElementById("altoCm"),
    profundidadCm: document.getElementById("profundidadCm"),
    cantidadExhibidor: document.getElementById("cantidadExhibidor"),
    ubicacionTienda: document.getElementById("ubicacionTienda"),
    locationChips: document.querySelectorAll(".qm-chip"),

    objetivoImplementacion: document.getElementById("objetivoImplementacion"),
    skuCodeInput: document.getElementById("skuCodeInput"),
    skuDescInput: document.getElementById("skuDescInput"),
    skuFinishInput: document.getElementById("skuFinishInput"),
    skuQtyInput: document.getElementById("skuQtyInput"),
    addSkuBtn: document.getElementById("addSkuBtn"),
    skuListContainer: document.getElementById("skuListContainer"),
    skusSheetLink: document.getElementById("skusSheetLink"),

    fechaInstalacion: document.getElementById("fechaInstalacion"),
    adjuntaFotoFlag: document.getElementById("adjuntaFotoFlag"),
    fotoEspacioInput: document.getElementById("fotoEspacioInput"),
    photoPreviewWrap: document.getElementById("photoPreviewWrap"),
    photoPreviewImg: document.getElementById("photoPreviewImg"),
    removePhotoBtn: document.getElementById("removePhotoBtn"),
    monedaControl: document.getElementById("monedaControl"),
    montoPresupuestado: document.getElementById("montoPresupuestado"),
    montoPagado: document.getElementById("montoPagado"),
    observacionPuntual: document.getElementById("observacionPuntual"),

    resetFormBtn: document.getElementById("resetFormBtn"),

    successModal: document.getElementById("successModal"),
    successCodeDisplay: document.getElementById("successCodeDisplay"),
    successComercioDisplay: document.getElementById("successComercioDisplay"),
    successEmailStatus: document.getElementById("successEmailStatus"),
    downloadLastPublicPdfBtn: document.getElementById("downloadLastPublicPdfBtn"),

    masterLoginModal: document.getElementById("masterLoginModal"),
    masterKeyInput: document.getElementById("masterKeyInput"),
    submitMasterLoginBtn: document.getElementById("submitMasterLoginBtn"),

    lookupForm: document.getElementById("lookupForm"),
    lookupQueryInput: document.getElementById("lookupQueryInput"),
    lookupResultsContainer: document.getElementById("lookupResultsContainer"),

    kpiTotal: document.getElementById("kpiTotal"),
    kpiPendientes: document.getElementById("kpiPendientes"),
    kpiAprobadas: document.getElementById("kpiAprobadas"),
    kpiUnidades: document.getElementById("kpiUnidades"),

    searchFilter: document.getElementById("searchFilter"),
    zoneFilter: document.getElementById("zoneFilter"),
    brandFilter: document.getElementById("brandFilter"),
    statusFilter: document.getElementById("statusFilter"),
    seedDemoBtn: document.getElementById("seedDemoBtn"),
    requestsTableBody: document.getElementById("requestsTableBody"),

    exportExcelBtn: document.getElementById("exportExcelBtn"),
    exportConsolidatedPdfBtn: document.getElementById("exportConsolidatedPdfBtn"),

    detailModal: document.getElementById("detailModal"),
    modalTitle: document.getElementById("modalTitle"),
    modalBody: document.getElementById("modalBody"),
    modalStatusSelect: document.getElementById("modalStatusSelect"),
    updateStatusBtn: document.getElementById("updateStatusBtn"),
    deleteRecordBtn: document.getElementById("deleteRecordBtn"),
    previewSinglePdfBtn: document.getElementById("previewSinglePdfBtn"),
    downloadSinglePdfBtn: document.getElementById("downloadSinglePdfBtn"),

    openSettingsBtn: document.getElementById("openSettingsBtn"),
    settingsModal: document.getElementById("settingsModal"),
    gasWebhookUrl: document.getElementById("gasWebhookUrl"),
    saveGasUrlBtn: document.getElementById("saveGasUrlBtn"),
    clearGasUrlBtn: document.getElementById("clearGasUrlBtn"),

    toast: document.getElementById("toast")
  };

  /* -------------------- Utilidades -------------------- */

  function showToast(message, duration = 3400) {
    el.toast.textContent = message;
    el.toast.classList.add("is-visible");
    clearTimeout(showToast._timer);
    showToast._timer = setTimeout(() => {
      el.toast.classList.remove("is-visible");
    }, duration);
  }

  function formatDateDDMMYYYY(dateObj) {
    const d = String(dateObj.getDate()).padStart(2, "0");
    const m = String(dateObj.getMonth() + 1).padStart(2, "0");
    const y = dateObj.getFullYear();
    return `${d}/${m}/${y}`;
  }

  function formatDateTimeDDMMYYYYHHMM(dateObj) {
    const hh = String(dateObj.getHours()).padStart(2, "0");
    const mm = String(dateObj.getMinutes()).padStart(2, "0");
    return `${formatDateDDMMYYYY(dateObj)} ${hh}:${mm}`;
  }

  function isoToDDMMYYYY(isoStr) {
    if (!isoStr || !isoStr.includes("-")) return isoStr || "";
    const [y, m, d] = isoStr.split("-");
    return `${d}/${m}/${y}`;
  }

  function generateNextCode() {
    const year = new Date().getFullYear();
    const prefix = `QM-TRD-${year}-`;
    let maxSeq = 0;
    requests.forEach((r) => {
      if (r.numeroSolicitud && r.numeroSolicitud.startsWith(prefix)) {
        const num = parseInt(r.numeroSolicitud.replace(prefix, ""), 10);
        if (!Number.isNaN(num) && num > maxSeq) maxSeq = num;
      }
    });
    return `${prefix}${String(maxSeq + 1).padStart(4, "0")}`;
  }

  function escapeHtml(str) {
    return String(str ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function loadStorage() {
    if (!isMasterMode) {
      requests = [];
      return;
    }
    try {
      const raw = localStorage.getItem(STORAGE_KEYS.REQUESTS);
      requests = raw ? JSON.parse(raw) : [];
    } catch {
      requests = [];
    }
  }

  const DEFAULT_GAS_URL = "https://script.google.com/macros/s/AKfycbyUd51MQmJJI7Zobm_YmXYSt8CFiDHgc9_gtGGHUk0gOetB8oT9IKkq5OP9ES6NXPfO/exec";
  let memoryGasUrl = DEFAULT_GAS_URL;

  function saveStorage() {
    if (!isMasterMode) return;
    try {
      localStorage.setItem(STORAGE_KEYS.REQUESTS, JSON.stringify(requests));
    } catch {
      // Fallback silencioso si el iframe (ej. Google Sites) restringe localStorage
    }
  }

  function applyRoleVisibility() {
    el.masterOnlyEls.forEach((node) => {
      node.classList.toggle("qm-hidden", !isMasterMode);
    });
    el.publicOnlyEls.forEach((node) => {
      node.classList.toggle("qm-hidden", isMasterMode);
    });
    if (el.openMasterLoginBtn) {
      el.openMasterLoginBtn.classList.toggle("qm-hidden", isMasterMode);
    }
    if (!isMasterMode) {
      switchView("formView");
    }
  }

  function getGasUrl() {
    try {
      return (localStorage.getItem(STORAGE_KEYS.GAS_URL) || memoryGasUrl || DEFAULT_GAS_URL).trim();
    } catch {
      return (memoryGasUrl || DEFAULT_GAS_URL).trim();
    }
  }

  function updateSyncStatusUI() {
    const url = getGasUrl();
    if (url) {
      el.syncBadge.textContent = "Conectado a Google Workspace";
      el.syncBadge.classList.remove("qm-sync-local");
      el.syncBadge.classList.add("qm-sync-connected");
      el.syncFromSheetsBtn.classList.remove("qm-hidden");
      el.pushLocalToSheetsBtn.classList.remove("qm-hidden");
    } else {
      el.syncBadge.textContent = "Modo Local (Listo para vincular Google Sheets)";
      el.syncBadge.classList.add("qm-sync-local");
      el.syncBadge.classList.remove("qm-sync-connected");
      el.syncFromSheetsBtn.classList.add("qm-hidden");
      el.pushLocalToSheetsBtn.classList.add("qm-hidden");
    }
  }

  /* -------------------- Inicialización del Formulario -------------------- */

  function refreshAutoIdentifiers() {
    const code = isMasterMode ? generateNextCode() : "Automático al enviar";
    const today = formatDateDDMMYYYY(new Date());
    el.numeroSolicitud.value = isMasterMode ? code : "";
    el.numeroSolicitud.placeholder = "Asignado automáticamente";
    el.fechaSolicitud.value = today;
    el.previewCodigoSolicitud.textContent = code;
    el.previewFechaSolicitud.textContent = `Fecha: ${today}`;
  }

  function populateZoneFilter() {
    const zones = Array.from(el.zona.options)
      .map((o) => o.value)
      .filter(Boolean);
    el.zoneFilter.innerHTML = `<option value="">Todas las zonas</option>`;
    zones.forEach((z) => {
      const opt = document.createElement("option");
      opt.value = z;
      opt.textContent = z;
      el.zoneFilter.appendChild(opt);
    });
  }

  function renderSkuDrafts() {
    if (!skuDrafts.length) {
      el.skuListContainer.innerHTML = `<div class="qm-sku-empty">Aún no ha agregado SKUs en el constructor (puede agregarlos arriba o pegar el enlace de Google Sheet abajo).</div>`;
      return;
    }

    el.skuListContainer.innerHTML = skuDrafts
      .map(
        (item, idx) => `
      <div class="qm-sku-row">
        <div class="qm-sku-meta">
          <span class="qm-sku-badge">${escapeHtml(item.codigo)}</span>
          <strong>${escapeHtml(item.descripcion)}</strong>
          <span>Acabado: ${escapeHtml(item.acabado)}</span>
          <span>Cant: ${escapeHtml(item.cantidad)}</span>
        </div>
        <button type="button" class="qm-btn-outline-sm" data-remove-sku="${idx}">Quitar</button>
      </div>
    `
      )
      .join("");
  }

  function compressImageToBase64(file, maxWidth = 1000, quality = 0.78) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onerror = () => reject(new Error("No se pudo leer la imagen."));
      reader.onload = (ev) => {
        const img = new Image();
        img.onerror = () => reject(new Error("Archivo de imagen inválido."));
        img.onload = () => {
          const scale = Math.min(1, maxWidth / img.width);
          const canvas = document.createElement("canvas");
          canvas.width = Math.round(img.width * scale);
          canvas.height = Math.round(img.height * scale);
          const ctx = canvas.getContext("2d");
          ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
          resolve(canvas.toDataURL("image/jpeg", quality));
        };
        img.src = ev.target.result;
      };
      reader.readAsDataURL(file);
    });
  }

  function resetFormState() {
    el.form.reset();
    skuDrafts = [];
    photoDraftBase64 = "";
    el.photoPreviewWrap.classList.add("qm-hidden");
    el.photoPreviewImg.src = "";
    el.solicitanteOtroWrap.classList.add("qm-hidden");
    el.cantidadExhibidor.value = 1;
    // Mantener Quality Metal marcado por defecto
    const qmBox = el.form.querySelector('input[name="marcas"][value="Quality Metal"]');
    if (qmBox) qmBox.checked = true;
    try {
      const savedOperator = localStorage.getItem(STORAGE_KEYS.OPERATOR) || "";
      if (savedOperator) el.registradoPor.value = savedOperator;
    } catch {}
    renderSkuDrafts();
    refreshAutoIdentifiers();
  }

  /* -------------------- Recolección y Validación -------------------- */

  function collectFormRecord() {
    const solicitanteVal =
      el.solicitante.value === "Otro"
        ? el.solicitanteOtro.value.trim()
        : el.solicitante.value;

    const marcas = Array.from(
      el.form.querySelectorAll('input[name="marcas"]:checked')
    ).map((cb) => cb.value);

    const popItems = Array.from(
      el.form.querySelectorAll('input[name="popItems"]:checked')
    ).map((cb) => cb.value);

    // Validaciones esenciales
    if (!solicitanteVal) throw new Error("Indique el solicitante.");
    if (!el.zona.value) throw new Error("Seleccione la zona.");
    if (!el.gerenteZona.value) throw new Error("Seleccione el gerente de zona.");
    if (!el.registradoPor.value.trim()) throw new Error("Indique quién carga el registro (Control de Gestión).");
    if (!el.nombreComercial.value.trim()) throw new Error("Ingrese el nombre de la tienda / razón social.");
    if (!el.sucursalTienda.value.trim()) throw new Error("Ingrese la sucursal o sede.");
    if (!el.direccionExacta.value.trim()) throw new Error("Ingrese la dirección exacta del punto de venta.");
    if (!el.contactoTienda.value.trim()) throw new Error("Ingrese el contacto en tienda.");
    if (!el.cargoContacto.value) throw new Error("Seleccione el cargo del contacto.");
    if (!el.telefonoContacto.value.trim()) throw new Error("Ingrese el número telefónico.");
    if (!el.canalVenta.value) throw new Error("Seleccione el canal de venta.");
    if (!el.tipoExhibidor.value) throw new Error("Seleccione el tipo de exhibidor.");
    if (el.largoCm.value === "" || el.altoCm.value === "" || el.profundidadCm.value === "") {
      throw new Error("Complete las medidas de Largo, Alto y Profundidad (use 0 si es solo POP).");
    }
    if (!el.ubicacionTienda.value.trim()) throw new Error("Indique la ubicación exacta en tienda.");
    if (!marcas.length) throw new Error("Seleccione al menos una marca (Quality Metal, Mhiler o Bernoti).");
    if (!el.objetivoImplementacion.value) throw new Error("Seleccione el objetivo de la implementación.");
    if (!el.fechaInstalacion.value) throw new Error("Seleccione la fecha requerida de instalación.");

    const cargadoPorVal = el.registradoPor.value.trim();
    try {
      localStorage.setItem(STORAGE_KEYS.OPERATOR, cargadoPorVal);
    } catch {}
    const now = new Date();

    const assignedCode = isMasterMode ? el.numeroSolicitud.value : "";

    return {
      id: assignedCode || ("TMP-" + Date.now()),
      numeroSolicitud: assignedCode,
      fechaSolicitud: el.fechaSolicitud.value,
      cargadoPor: cargadoPorVal,
      fechaHoraCarga: formatDateTimeDDMMYYYYHHMM(now),
      solicitante: solicitanteVal,
      zona: el.zona.value,
      gerenteZona: el.gerenteZona.value,

      nombreComercial: el.nombreComercial.value.trim(),
      sucursalTienda: el.sucursalTienda.value.trim(),
      rifComercio: el.rifComercio.value.trim(),
      direccionExacta: el.direccionExacta.value.trim(),
      enlaceMaps: el.enlaceMaps.value.trim(),
      contactoTienda: el.contactoTienda.value.trim(),
      cargoContacto: el.cargoContacto.value,
      telefonoContacto: el.telefonoContacto.value.trim(),
      canalVenta: el.canalVenta.value,

      tipoRequerimiento: el.tipoRequerimiento.value,
      tipoExhibidor: el.tipoExhibidor.value,
      largoCm: Number(el.largoCm.value),
      altoCm: Number(el.altoCm.value),
      profundidadCm: Number(el.profundidadCm.value),
      cantidad: Number(el.cantidadExhibidor.value) || 1,
      ubicacionTienda: el.ubicacionTienda.value.trim(),
      popItems,

      marcas,
      skus: [...skuDrafts],
      skusSheetLink: el.skusSheetLink.value.trim(),
      objetivoImplementacion: el.objetivoImplementacion.value,

      fechaInstalacion: isoToDDMMYYYY(el.fechaInstalacion.value),
      adjuntaFoto: photoDraftBase64 ? "SÍ" : el.adjuntaFotoFlag.value,
      fotoBase64: photoDraftBase64 || "",
      fotoDriveUrl: "",
      moneda: el.monedaControl.value || "USD",
      montoPresupuestado: Number(el.montoPresupuestado.value) || 0,
      montoPagado: Number(el.montoPagado.value) || 0,
      montoPendiente: Math.max(0, (Number(el.montoPresupuestado.value) || 0) - (Number(el.montoPagado.value) || 0)),
      observacionPuntual: el.observacionPuntual.value.trim(),

      estatus: "Pendiente",
      createdAt: new Date().toISOString()
    };
  }

  /* -------------------- Sincronización Google Apps Script -------------------- */

  async function pushToGoogleWorkspace(action, payload, key = "") {
    const url = getGasUrl();
    if (!url) return { skipped: true };

    const response = await fetch(url, {
      method: "POST",
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      body: JSON.stringify({ action, payload, key: key || masterKey || "" })
    });
    if (!response.ok) {
      throw new Error(`Error HTTP ${response.status} al sincronizar con Google Sheets.`);
    }
    const data = await response.json();
    if (data && data.ok === false) {
      throw new Error(data.error || "Error devuelto por Google Apps Script.");
    }
    return data;
  }

  async function pullFromGoogleWorkspace(silent = false, keyOverride = "") {
    const url = getGasUrl();
    const activeKey = keyOverride || masterKey;
    if (!url || !activeKey) return false;
    try {
      if (!silent) showToast("Sincronizando solicitudes desde Google Sheets...");
      const res = await fetch(`${url}?action=list&key=${encodeURIComponent(activeKey)}`);
      const data = await res.json();
      if (data && data.ok && Array.isArray(data.rows)) {
        const remoteRows = data.rows.map((r) => ({ ...r, syncedToSheets: true }));
        const remoteCodes = new Set(remoteRows.map((r) => r.numeroSolicitud));
        const unsyncedLocals = requests.filter(
          (r) => !r.syncedToSheets && !remoteCodes.has(r.numeroSolicitud)
        );
        requests = [...unsyncedLocals, ...remoteRows];
        saveStorage();
        renderDashboard();
        refreshAutoIdentifiers();
        if (!silent) {
          showToast(`Sincronización completa: ${remoteRows.length} en Sheets, ${unsyncedLocals.length} locales pendientes.`);
        }
        return true;
      } else {
        if (!silent) {
          showToast(data && data.error ? `Error: ${data.error}` : "No se pudieron cargar los registros.");
        }
        return false;
      }
    } catch (err) {
      if (!silent) showToast("Error al leer Google Sheets. Revise la URL y permisos de Apps Script.");
      console.error(err);
      return false;
    }
  }

  async function loginAsMaster(keyValue) {
    const cleanKey = (keyValue || "").trim();
    if (!cleanKey) {
      showToast("Ingrese la Clave Master.");
      return;
    }
    showToast("Verificando Clave Master...");
    const ok = await pullFromGoogleWorkspace(true, cleanKey);
    if (!ok) {
      showToast("Clave Master incorrecta o sin conexión con Apps Script.");
      return;
    }
    masterKey = cleanKey;
    isMasterMode = true;
    try {
      sessionStorage.setItem(STORAGE_KEYS.MASTER_SESSION, cleanKey);
    } catch {}
    applyRoleVisibility();
    loadStorage();
    await pullFromGoogleWorkspace(true, cleanKey);
    el.masterLoginModal.classList.add("qm-hidden");
    el.masterKeyInput.value = "";
    switchView("dashboardView");
    showToast("Acceso Master activado.");
  }

  function logoutMaster() {
    isMasterMode = false;
    masterKey = "";
    requests = [];
    try {
      sessionStorage.removeItem(STORAGE_KEYS.MASTER_SESSION);
    } catch {}
    applyRoleVisibility();
    renderDashboard();
    refreshAutoIdentifiers();
    showToast("Sesión Master cerrada. Vista pública activa.");
  }

  async function pushLocalRecordsToSheets() {
    if (!isMasterMode) return;
    const url = getGasUrl();
    if (!url) {
      showToast("Primero configure la URL de Google Workspace.");
      return;
    }
    const pending = requests.filter((r) => !r.syncedToSheets);
    if (!pending.length) {
      showToast("Todos los registros visibles ya están sincronizados con Google Sheets.");
      return;
    }
    showToast(`Subiendo ${pending.length} registro(s) a Google Sheets...`);
    let okCount = 0;
    let lastError = "";
    for (const rec of pending) {
      try {
        const result = await pushToGoogleWorkspace("create", rec);
        if (result && result.numeroSolicitud) {
          rec.numeroSolicitud = result.numeroSolicitud;
          rec.id = result.numeroSolicitud;
        }
        if (result && result.fotoDriveUrl) rec.fotoDriveUrl = result.fotoDriveUrl;
        rec.syncedToSheets = true;
        okCount += 1;
      } catch (err) {
        lastError = err.message;
        console.error(err);
      }
    }
    saveStorage();
    renderDashboard();
    refreshAutoIdentifiers();
    if (okCount === pending.length) {
      showToast(`${okCount} registro(s) subidos correctamente a Google Sheets.`);
    } else {
      showToast(`Subidos ${okCount}/${pending.length}. Error: ${lastError || "verifique permisos en Apps Script"}`);
    }
  }

  async function saveRecord() {
    let record;
    try {
      record = collectFormRecord();
    } catch (err) {
      showToast(err.message);
      return;
    }

    const submitBtn = document.getElementById("submitFormBtn");
    if (submitBtn) submitBtn.disabled = true;

    const gasUrl = getGasUrl();
    let finalCode = record.numeroSolicitud || "QM-TRD-REGISTRADA";
    let emailInfo = "";

    if (gasUrl) {
      try {
        showToast("Enviando solicitud a Trade Marketing...");
        const result = await pushToGoogleWorkspace("create", record);
        if (result && result.numeroSolicitud) {
          finalCode = result.numeroSolicitud;
          record.numeroSolicitud = finalCode;
          record.id = finalCode;
        }
        if (result && result.fotoDriveUrl) {
          record.fotoDriveUrl = result.fotoDriveUrl;
        }
        record.syncedToSheets = true;
        if (result && result.emailSent) {
          emailInfo = result.pdfAttached
            ? "Se envió notificación automática con el PDF adjunto al correo de Trade Marketing."
            : "Se envió notificación automática al correo de Trade Marketing.";
        } else if (result && result.emailError) {
          emailInfo = `Solicitud guardada en Sheets (aviso correo: ${result.emailError}).`;
        } else {
          emailInfo = "Solicitud guardada en Google Sheets.";
        }
      } catch (err) {
        console.error(err);
        showToast(`Error al enviar a Google Sheets: ${err.message}`);
        if (submitBtn) submitBtn.disabled = false;
        return;
      }
    }

    if (isMasterMode) {
      requests.unshift(record);
      saveStorage();
      renderDashboard();
      showToast(emailInfo ? `${finalCode}: ${emailInfo}` : `Solicitud ${finalCode} guardada en Google Sheets.`, 5000);
      resetFormState();
      switchView("dashboardView");
    } else {
      // Modo público: NO expone tabla ni datos de otros clientes, pero permite descargar el PDF propio
      lastSubmittedRecord = record;
      el.successCodeDisplay.textContent = finalCode;
      el.successComercioDisplay.textContent = record.nombreComercial;
      el.successEmailStatus.textContent = emailInfo;
      el.successModal.classList.remove("qm-hidden");
      resetFormState();
    }

    if (submitBtn) submitBtn.disabled = false;
  }

  /* -------------------- Renderizado Dashboard -------------------- */

  function statusClass(status) {
    switch (status) {
      case "Tramitando":
        return "qm-status-aprobado";
      case "Ejecutado":
        return "qm-status-instalado";
      case "Perdido":
        return "qm-status-rechazado";
      default:
        return "qm-status-pendiente";
    }
  }

  function getFilteredRequests() {
    const q = el.searchFilter.value.trim().toLowerCase();
    const z = el.zoneFilter.value;
    const b = el.brandFilter.value;
    const s = el.statusFilter.value;

    return requests.filter((r) => {
      if (z && r.zona !== z) return false;
      if (b && !(r.marcas || []).includes(b)) return false;
      if (s && r.estatus !== s) return false;
      if (q) {
        const skuText = (r.skus || []).map((x) => `${x.codigo} ${x.descripcion}`).join(" ");
        const haystack = [
          r.numeroSolicitud,
          r.nombreComercial,
          r.sucursalTienda,
          r.contactoTienda,
          r.direccionExacta,
          r.solicitante,
          r.tipoExhibidor,
          skuText
        ]
          .join(" ")
          .toLowerCase();
        if (!haystack.includes(q)) return false;
      }
      return true;
    });
  }

  function renderDashboard() {
    el.navCountBadge.textContent = String(requests.length);

    const pendientes = requests.filter((r) => ["Pendiente", "Tramitando"].includes(r.estatus)).length;
    const ejecutados = requests.filter((r) => r.estatus === "Ejecutado").length;
    const unidades = requests.reduce((acc, r) => acc + (Number(r.cantidad) || 0), 0);
    const totalUsd = requests.reduce((acc, r) => acc + (Number(r.montoPresupuestado) || 0), 0);

    el.kpiTotal.textContent = String(requests.length);
    el.kpiPendientes.textContent = String(pendientes);
    el.kpiAprobadas.textContent = String(ejecutados);
    el.kpiUnidades.textContent = `$${totalUsd.toLocaleString("en-US", { maximumFractionDigits: 0 })} (${unidades})`;

    const rows = getFilteredRequests();

    if (!rows.length) {
      el.requestsTableBody.innerHTML = `
        <tr>
          <td colspan="10" style="text-align:center; padding: 28px; color: #676767;">
            No hay solicitudes registradas con los filtros actuales. Registre una nueva solicitud o presione <strong>Cargar BDEX real (5)</strong> para visualizar los registros de su base actual y probar Excel/PDF.
          </td>
        </tr>
      `;
      return;
    }

    el.requestsTableBody.innerHTML = rows
      .map((r) => {
        const marcasStr = (r.marcas || []).join(", ");
        const hasPhoto = r.adjuntaFoto === "SÍ" || Boolean(r.fotoBase64) || Boolean(r.fotoDriveUrl);
        return `
        <tr>
          <td><strong>${escapeHtml(r.numeroSolicitud)}</strong><span class="qm-subcell">${escapeHtml(r.solicitante)}</span></td>
          <td>${escapeHtml(r.fechaSolicitud)}<span class="qm-subcell">Carga: ${escapeHtml(r.fechaHoraCarga || r.fechaSolicitud)}<br/>Por: ${escapeHtml(r.cargadoPor || r.solicitante || "N/D")}</span></td>
          <td><strong>${escapeHtml(r.nombreComercial)}</strong><span class="qm-subcell">${r.sucursalTienda ? `Sucursal: ${escapeHtml(r.sucursalTienda)} &middot; ` : ""}${escapeHtml(r.direccionExacta)}<br/>${escapeHtml(r.canalVenta)} &middot; ${escapeHtml(r.contactoTienda)}</span></td>
          <td>${escapeHtml(r.zona)}<span class="qm-subcell">${escapeHtml(r.gerenteZona)}</span></td>
          <td><strong>${escapeHtml(r.tipoExhibidor)}</strong> (x${escapeHtml(r.cantidad)})<span class="qm-subcell">${escapeHtml(r.largoCm)} x ${escapeHtml(r.altoCm)} x ${escapeHtml(r.profundidadCm)} cm</span></td>
          <td>${escapeHtml(marcasStr)}<span class="qm-subcell">${escapeHtml(r.objetivoImplementacion)}</span></td>
          <td>${escapeHtml(r.fechaInstalacion)}</td>
          <td>${hasPhoto ? "SÍ" : "NO"}</td>
          <td><span class="qm-status-badge ${statusClass(r.estatus)}">${escapeHtml(r.estatus)}</span></td>
          <td>
            <div style="display:flex; gap:5px; flex-wrap:wrap;">
              <button type="button" class="qm-btn-outline-sm" data-view-id="${escapeHtml(r.id)}">Detalle</button>
              <button type="button" class="qm-btn-outline-sm" data-preview-pdf-id="${escapeHtml(r.id)}">Ver PDF</button>
              <button type="button" class="qm-btn-outline-sm" data-pdf-id="${escapeHtml(r.id)}">Descargar PDF</button>
            </div>
          </td>
        </tr>
      `;
      })
      .join("");
  }

  /* -------------------- Modal Detalle -------------------- */

  function openDetailModal(id) {
    const r = requests.find((item) => item.id === id);
    if (!r) return;
    activeDetailId = id;
    el.modalTitle.textContent = `${r.numeroSolicitud} — ${r.nombreComercial}`;
    el.modalStatusSelect.value = r.estatus || "Pendiente";

    const skusHtml = (r.skus || []).length
      ? `<ul>${r.skus
          .map(
            (s) =>
              `<li><strong>${escapeHtml(s.codigo)}</strong> - ${escapeHtml(s.descripcion)} (${escapeHtml(s.acabado)}) x ${escapeHtml(s.cantidad)}</li>`
          )
          .join("")}</ul>`
      : "<p>Sin SKUs cargados en lista estructurada.</p>";

    const photoHtml = r.fotoBase64
      ? `<img src="${r.fotoBase64}" alt="Foto espacio en tienda" style="max-width:100%; max-height:220px; border:1px solid #000;" />`
      : r.fotoDriveUrl
      ? `<p><a href="${escapeHtml(r.fotoDriveUrl)}" target="_blank" rel="noopener">Ver fotografía en Google Drive</a></p>`
      : "<p>No se adjuntó imagen en el registro.</p>";

    el.modalBody.innerHTML = `
      <div class="qm-detail-grid">
        <div class="qm-detail-box">
          <h4>01. Datos Generales</h4>
          <p><strong>Código:</strong> ${escapeHtml(r.numeroSolicitud)}</p>
          <p><strong>Fecha Solicitud:</strong> ${escapeHtml(r.fechaSolicitud)}</p>
          <p><strong>Cargado por / Fecha-Hora:</strong> ${escapeHtml(r.cargadoPor || "N/D")} (${escapeHtml(r.fechaHoraCarga || "N/D")})</p>
          <p><strong>Solicitante:</strong> ${escapeHtml(r.solicitante)}</p>
          <p><strong>Zona:</strong> ${escapeHtml(r.zona)}</p>
          <p><strong>Gerente de Zona:</strong> ${escapeHtml(r.gerenteZona)}</p>
        </div>
        <div class="qm-detail-box">
          <h4>02. Punto de Venta</h4>
          <p><strong>Tienda / Comercio:</strong> ${escapeHtml(r.nombreComercial)} ${r.rifComercio ? `(${escapeHtml(r.rifComercio)})` : ""}</p>
          <p><strong>Sucursal / Sede:</strong> ${escapeHtml(r.sucursalTienda || "N/D")}</p>
          <p><strong>Canal:</strong> ${escapeHtml(r.canalVenta)}</p>
          <p><strong>Dirección / Ubicación:</strong> ${escapeHtml(r.direccionExacta)}</p>
          <p><strong>Contacto:</strong> ${escapeHtml(r.contactoTienda)} (${escapeHtml(r.cargoContacto)})</p>
          <p><strong>Teléfono:</strong> ${escapeHtml(r.telefonoContacto)}</p>
        </div>
        <div class="qm-detail-box">
          <h4>03. Exhibidor y POP</h4>
          <p><strong>Requerimiento:</strong> ${escapeHtml(r.tipoRequerimiento)}</p>
          <p><strong>Tipo Exhibidor:</strong> ${escapeHtml(r.tipoExhibidor)}</p>
          <p><strong>Medidas (L x A x P):</strong> ${escapeHtml(r.largoCm)} x ${escapeHtml(r.altoCm)} x ${escapeHtml(r.profundidadCm)} cm</p>
          <p><strong>Cantidad:</strong> ${escapeHtml(r.cantidad)}</p>
          <p><strong>Ubicación en tienda:</strong> ${escapeHtml(r.ubicacionTienda)}</p>
          <p><strong>POP Adicional:</strong> ${escapeHtml((r.popItems || []).join(", ") || "Ninguno")}</p>
        </div>
        <div class="qm-detail-box">
          <h4>04. Comercial &amp; Entrega</h4>
          <p><strong>Marca(s):</strong> ${escapeHtml((r.marcas || []).join(", "))}</p>
          <p><strong>Objetivo:</strong> ${escapeHtml(r.objetivoImplementacion)}</p>
          <p><strong>Instalación Requerida:</strong> ${escapeHtml(r.fechaInstalacion)}</p>
          <p><strong>Enlace Sheet SKUs:</strong> ${r.skusSheetLink ? `<a href="${escapeHtml(r.skusSheetLink)}" target="_blank" rel="noopener">Abrir Sheet</a>` : "N/A"}</p>
          <p><strong>Presupuesto / Pagado (${escapeHtml(r.moneda || "USD")}):</strong> $${Number(r.montoPresupuestado || 0).toFixed(2)} / Pagado: $${Number(r.montoPagado || 0).toFixed(2)}</p>
          <p><strong>Observación:</strong> ${escapeHtml(r.observacionPuntual || "Sin observaciones")}</p>
        </div>
        <div class="qm-detail-box">
          <h4>SKU(s) Solicitados</h4>
          ${skusHtml}
        </div>
        <div class="qm-detail-box">
          <h4>Foto del Espacio Asignado (${escapeHtml(r.adjuntaFoto)})</h4>
          ${photoHtml}
        </div>
      </div>
    `;

    el.detailModal.classList.remove("qm-hidden");
  }

  /* -------------------- Exportación a Excel (.xlsx / .csv) -------------------- */

  function exportToExcel() {
    const rows = getFilteredRequests();
    if (!rows.length) {
      showToast("No hay solicitudes para exportar.");
      return;
    }

    const mainData = rows.map((r) => ({
      "Número de Solicitud": r.numeroSolicitud,
      "Fecha de Solicitud": r.fechaSolicitud,
      "Cargado Por (Control)": r.cargadoPor || "",
      "Fecha y Hora de Carga": r.fechaHoraCarga || "",
      "Estatus": r.estatus,
      "Solicitante": r.solicitante,
      "Zona": r.zona,
      "Gerente de Zona": r.gerenteZona,
      "Nombre Comercial": r.nombreComercial,
      "Sucursal / Sede": r.sucursalTienda || "",
      "RIF": r.rifComercio || "",
      "Canal de Venta": r.canalVenta,
      "Dirección Exacta": r.direccionExacta,
      "Google Maps": r.enlaceMaps || "",
      "Contacto en Tienda": r.contactoTienda,
      "Cargo": r.cargoContacto,
      "Teléfono": r.telefonoContacto,
      "Tipo Requerimiento": r.tipoRequerimiento,
      "Tipo de Exhibidor": r.tipoExhibidor,
      "Largo (cm)": r.largoCm,
      "Alto (cm)": r.altoCm,
      "Profundidad (cm)": r.profundidadCm,
      "Cantidad": r.cantidad,
      "Ubicación en Tienda": r.ubicacionTienda,
      "Material POP": (r.popItems || []).join(" | "),
      "Marca(s)": (r.marcas || []).join(" | "),
      "Objetivo Implementación": r.objetivoImplementacion,
      "SKUs Cargados": (r.skus || [])
        .map((s) => `${s.codigo} (${s.descripcion} - ${s.acabado} x${s.cantidad})`)
        .join(" ; "),
      "Enlace Sheet SKUs": r.skusSheetLink || "",
      "Fecha Requerida Instalación": r.fechaInstalacion,
      "Adjunta Foto": r.adjuntaFoto,
      "URL Foto Drive": r.fotoDriveUrl || "",
      "Moneda": r.moneda || "USD",
      "Monto Presupuestado USD": Number(r.montoPresupuestado || 0),
      "Monto Pagado USD": Number(r.montoPagado || 0),
      "Monto Pendiente USD": Number(r.montoPendiente || 0),
      "Observación Puntual": r.observacionPuntual || ""
    }));

    const skuRows = [];
    rows.forEach((r) => {
      (r.skus || []).forEach((s) => {
        skuRows.push({
          "Número de Solicitud": r.numeroSolicitud,
          "Nombre Comercial": r.nombreComercial,
          "Zona": r.zona,
          "Marca(s)": (r.marcas || []).join(", "),
          "Código SKU": s.codigo,
          "Descripción": s.descripcion,
          "Acabado": s.acabado,
          "Cantidad": s.cantidad
        });
      });
    });

    if (window.XLSX) {
      const wb = window.XLSX.utils.book_new();
      const wsMain = window.XLSX.utils.json_to_sheet(mainData);
      window.XLSX.utils.book_append_sheet(wb, wsMain, "Solicitudes Trade");

      if (skuRows.length) {
        const wsSkus = window.XLSX.utils.json_to_sheet(skuRows);
        window.XLSX.utils.book_append_sheet(wb, wsSkus, "Detalle SKUs");
      }

      const stamp = new Date().toISOString().slice(0, 10);
      window.XLSX.writeFile(wb, `QM_Trade_Solicitudes_${stamp}.xlsx`);
      showToast("Archivo Excel (.xlsx) descargado.");
      return;
    }

    // Fallback CSV UTF-8 con BOM si no hay conexión al CDN
    const headers = Object.keys(mainData[0]);
    const csvLines = [
      headers.join(";"),
      ...mainData.map((row) =>
        headers
          .map((h) => `"${String(row[h] ?? "").replace(/"/g, '""')}"`)
          .join(";")
      )
    ];
    const blob = new Blob(["\uFEFF" + csvLines.join("\n")], { type: "text/csv;charset=utf-8;" });
    const link = document.createElement("a");
    link.href = URL.createObjectURL(blob);
    link.download = `QM_Trade_Solicitudes_${new Date().toISOString().slice(0, 10)}.csv`;
    link.click();
    showToast("Descargado en formato CSV compatible con Excel.");
  }

  /* -------------------- Exportación PDF Corporativo (Helvetica + Logo QM) -------------------- */

  function generateSingleRequestPdf(r, previewOnly = false) {
    if (!window.jspdf || !window.jspdf.jsPDF) {
      showToast("Cargando librería PDF. Intente nuevamente con conexión a internet.");
      return;
    }

    const { jsPDF } = window.jspdf;
    const doc = new jsPDF({ orientation: "portrait", unit: "mm", format: "a4" });
    doc.setFont("helvetica", "normal");

    // Banda superior negra QM (#000000)
    doc.setFillColor(0, 0, 0);
    doc.rect(0, 0, 210, 30, "F");

    if (window.QM_LOGO_DATA_URI) {
      try {
        doc.addImage(window.QM_LOGO_DATA_URI, "PNG", 12, 4, 22, 22);
      } catch (e) {
        console.warn("Logo PDF omitido:", e);
      }
    }

    doc.setTextColor(255, 255, 255);
    doc.setFont("helvetica", "bold");
    doc.setFontSize(14);
    doc.text("ORDEN DE SOLICITUD TRADE MARKETING", 40, 13);

    doc.setFont("helvetica", "normal");
    doc.setFontSize(9);
    doc.text("Quality Metal Venezuela · Exhibidores y Material POP", 40, 19);
    doc.text(`Código: ${r.numeroSolicitud}   |   Estatus: ${r.estatus}`, 40, 25);

    let y = 37;

    const addSectionTable = (title, bodyRows) => {
      doc.autoTable({
        startY: y,
        head: [[{ content: title, colSpan: 2 }]],
        body: bodyRows,
        theme: "grid",
        styles: {
          font: "helvetica",
          fontSize: 8.5,
          cellPadding: 2.5,
          textColor: [30, 30, 30],
          lineColor: [193, 193, 193],
          lineWidth: 0.2
        },
        headStyles: {
          fillColor: [51, 51, 51],
          textColor: [255, 255, 255],
          fontStyle: "bold",
          fontSize: 9
        },
        columnStyles: {
          0: { fontStyle: "bold", cellWidth: 55, fillColor: [247, 247, 247] },
          1: { cellWidth: 127 }
        },
        margin: { left: 14, right: 14 }
      });
      y = doc.lastAutoTable.finalY + 4;
    };

    addSectionTable("01. DATOS GENERALES", [
      ["Número de solicitud", r.numeroSolicitud],
      ["Fecha de solicitud", r.fechaSolicitud],
      ["Cargado por / Fecha-Hora carga", `${r.cargadoPor || "N/D"}  |  ${r.fechaHoraCarga || "N/D"}`],
      ["Solicitante", r.solicitante],
      ["Zona / Gerente de zona", `${r.zona}  |  ${r.gerenteZona}`]
    ]);

    addSectionTable("02. DATOS DEL PUNTO DE VENTA", [
      ["Nombre de tienda / Razón social", `${r.nombreComercial}${r.rifComercio ? " (RIF: " + r.rifComercio + ")" : ""}`],
      ["Sucursal / Sede", r.sucursalTienda || "N/D"],
      ["Dirección exacta", r.direccionExacta],
      ["Contacto en tienda / Cargo", `${r.contactoTienda} (${r.cargoContacto})`],
      ["Teléfono / Canal de venta", `${r.telefonoContacto}  |  Canal: ${r.canalVenta}`]
    ]);

    addSectionTable("03. DATOS DEL EXHIBIDOR Y MATERIAL POP", [
      ["Requerimiento / Tipo", `${r.tipoRequerimiento} — ${r.tipoExhibidor}`],
      ["Medidas (L x A x P) y Cantidad", `${r.largoCm} cm x ${r.altoCm} cm x ${r.profundidadCm} cm  |  Cantidad: ${r.cantidad}`],
      ["Ubicación en tienda", r.ubicacionTienda],
      ["Material POP complementario", (r.popItems || []).join(", ") || "Ninguno"]
    ]);

    const commercialRows = [
      ["Marca(s)", (r.marcas || []).join(", ")],
      ["Objetivo de implementación", r.objetivoImplementacion],
      ["Fecha requerida instalación", r.fechaInstalacion],
      ["Enlace Sheet SKUs", r.skusSheetLink || "Lista adjunta abajo"]
    ];
    if (isMasterMode) {
      commercialRows.push([
        "Control Presupuestario",
        `${r.moneda || "USD"} | Presupuesto: $${Number(r.montoPresupuestado || 0).toFixed(2)} | Pagado: $${Number(r.montoPagado || 0).toFixed(2)}`
      ]);
    }
    commercialRows.push(["Observación puntual", r.observacionPuntual || "Sin observaciones adicionales"]);
    addSectionTable("04. DATOS COMERCIALES Y ENTREGA", commercialRows);

    if ((r.skus || []).length) {
      doc.autoTable({
        startY: y,
        head: [["Código SKU", "Descripción del Producto", "Acabado", "Cant."]],
        body: r.skus.map((s) => [s.codigo, s.descripcion, s.acabado, String(s.cantidad)]),
        theme: "grid",
        styles: { font: "helvetica", fontSize: 8, cellPadding: 2.2 },
        headStyles: { fillColor: [0, 0, 0], textColor: [255, 255, 255] },
        margin: { left: 14, right: 14 }
      });
      y = doc.lastAutoTable.finalY + 5;
    }

    // Foto del espacio si existe
    if (r.fotoBase64) {
      if (y > 220) {
        doc.addPage();
        y = 16;
      }
      doc.setFont("helvetica", "bold");
      doc.setFontSize(9);
      doc.setTextColor(0, 0, 0);
      doc.text("EVIDENCIA FOTOGRÁFICA DEL ESPACIO EN TIENDA:", 14, y);
      y += 3;
      try {
        doc.addImage(r.fotoBase64, "JPEG", 14, y, 72, 50);
        y += 55;
      } catch {
        y += 6;
      }
    }

    // Firmas
    if (y > 258) {
      doc.addPage();
      y = 20;
    }
    y = Math.max(y + 6, 258);
    doc.setDrawColor(120, 120, 120);
    doc.line(14, y, 66, y);
    doc.line(78, y, 130, y);
    doc.line(142, y, 196, y);

    doc.setFont("helvetica", "normal");
    doc.setFontSize(7.5);
    doc.setTextColor(80, 80, 80);
    doc.text("Solicitante / Aliado Comercial", 14, y + 4);
    doc.text("Gerente de Zona", 78, y + 4);
    doc.text("Aprobación Trade Marketing QM", 142, y + 4);

    if (previewOnly) {
      const pdfUrl = doc.output("bloburl");
      window.open(pdfUrl, "_blank", "noopener");
      showToast(`Abriendo vista previa PDF de ${r.numeroSolicitud}...`);
    } else {
      doc.save(`${r.numeroSolicitud}_Orden_Trade_QM.pdf`);
      showToast(`PDF ${r.numeroSolicitud} descargado.`);
    }
  }

  function exportConsolidatedPdf() {
    const rows = getFilteredRequests();
    if (!rows.length) {
      showToast("No hay datos para exportar a PDF.");
      return;
    }
    if (!window.jspdf || !window.jspdf.jsPDF) {
      showToast("Librería PDF no disponible sin conexión.");
      return;
    }

    const { jsPDF } = window.jspdf;
    const doc = new jsPDF({ orientation: "landscape", unit: "mm", format: "a4" });
    doc.setFont("helvetica", "normal");

    doc.setFillColor(0, 0, 0);
    doc.rect(0, 0, 297, 24, "F");

    if (window.QM_LOGO_DATA_URI) {
      try {
        doc.addImage(window.QM_LOGO_DATA_URI, "PNG", 10, 3, 18, 18);
      } catch {}
    }

    doc.setTextColor(255, 255, 255);
    doc.setFont("helvetica", "bold");
    doc.setFontSize(13);
    doc.text("REPORTE CONSOLIDADO DE SOLICITUDES TRADE MARKETING", 34, 11);
    doc.setFont("helvetica", "normal");
    doc.setFontSize(8.5);
    doc.text(
      `Quality Metal Venezuela (QM / Mhiler / Bernoti)   |   Generado: ${formatDateDDMMYYYY(new Date())}   |   Registros: ${rows.length}`,
      34,
      18
    );

    doc.autoTable({
      startY: 30,
      head: [[
        "Código",
        "Fecha",
        "Comercio / Canal",
        "Zona",
        "Exhibidor",
        "Medidas (cm)",
        "Cant.",
        "Marca(s)",
        "Objetivo",
        "Instalación",
        "Estatus"
      ]],
      body: rows.map((r) => [
        r.numeroSolicitud,
        r.fechaSolicitud,
        `${r.nombreComercial}\n(${r.canalVenta})`,
        r.zona,
        r.tipoExhibidor,
        `${r.largoCm}x${r.altoCm}x${r.profundidadCm}`,
        String(r.cantidad),
        (r.marcas || []).join(", "),
        r.objetivoImplementacion,
        r.fechaInstalacion,
        r.estatus
      ]),
      theme: "grid",
      styles: { font: "helvetica", fontSize: 7.5, cellPadding: 2, lineColor: [193, 193, 193] },
      headStyles: { fillColor: [51, 51, 51], textColor: [255, 255, 255], fontStyle: "bold" },
      margin: { left: 10, right: 10 }
    });

    doc.save(`QM_Trade_Reporte_Consolidado_${new Date().toISOString().slice(0, 10)}.pdf`);
    showToast("Reporte consolidado PDF descargado.");
  }

  /* -------------------- Registros Reales de BDEX (BBDD-TRADE_MARKETING.xlsm) -------------------- */

  function seedDemoData() {
    if (requests.length > 0 && !confirm("¿Desea importar los 5 registros reales de la hoja BDEX (BBDD-TRADE_MARKETING.xlsm) a la tabla actual?")) {
      return;
    }
    const bdexRealRecords = [
      {
        id: "QM-TRD-2026-0001",
        numeroSolicitud: "QM-TRD-2026-0001",
        fechaSolicitud: "22/04/2026",
        solicitante: "FÉLIX MUÑOZ",
        zona: "Por asignar (Importado de BDEX)",
        gerenteZona: "Por asignar",
        nombreComercial: "PROMY 81.12 CA",
        rifComercio: "",
        direccionExacta: "Por completar en ficha de tienda",
        enlaceMaps: "",
        contactoTienda: "Por completar",
        cargoContacto: "Gerente",
        telefonoContacto: "Por completar",
        canalVenta: "Ferretería",
        tipoRequerimiento: "Exhibidor",
        tipoExhibidor: "Isla estándar",
        largoCm: 80,
        altoCm: 220,
        profundidadCm: 0,
        cantidad: 1,
        ubicacionTienda: "Por definir",
        popItems: [],
        marcas: ["Quality Metal"],
        skus: [],
        skusSheetLink: "",
        objetivoImplementacion: "Visibilidad",
        fechaInstalacion: "25/11/2026",
        adjuntaFoto: "NO",
        fotoBase64: "",
        fotoDriveUrl: "",
        moneda: "USD",
        montoPresupuestado: 800,
        montoPagado: 0,
        montoPendiente: 800,
        observacionPuntual: "Importado de BDEX fila 7 (Duración: 216 días).",
        estatus: "Perdido",
        createdAt: "2026-04-22T12:00:00.000Z"
      },
      {
        id: "QM-TRD-2026-0002",
        numeroSolicitud: "QM-TRD-2026-0002",
        fechaSolicitud: "24/08/2026",
        solicitante: "FÉLIX MUÑOZ",
        zona: "Gran Caracas Este (Chacao / Baruta / El Hatillo)",
        gerenteZona: "ANGELICA MALDONADO",
        nombreComercial: "PROSEIN",
        rifComercio: "",
        direccionExacta: "Por completar en ficha de tienda",
        enlaceMaps: "",
        contactoTienda: "Por completar",
        cargoContacto: "Gerente",
        telefonoContacto: "Por completar",
        canalVenta: "Showroom / Boutique de Diseño",
        tipoRequerimiento: "Exhibidor",
        tipoExhibidor: "Isla estándar",
        largoCm: 80,
        altoCm: 220,
        profundidadCm: 0,
        cantidad: 1,
        ubicacionTienda: "Showroom / Vitrina frontal",
        popItems: [],
        marcas: ["Quality Metal"],
        skus: [],
        skusSheetLink: "",
        objetivoImplementacion: "Visibilidad",
        fechaInstalacion: "29/08/2026",
        adjuntaFoto: "NO",
        fotoBase64: "",
        fotoDriveUrl: "",
        moneda: "USD",
        montoPresupuestado: 4000,
        montoPagado: 4000,
        montoPendiente: 0,
        observacionPuntual: "SOLICITUD PARA LA EXPO (Importado de BDEX fila 8 - 100% pagado).",
        estatus: "Ejecutado",
        createdAt: "2026-08-24T12:00:00.000Z"
      },
      {
        id: "QM-TRD-2026-0003",
        numeroSolicitud: "QM-TRD-2026-0003",
        fechaSolicitud: "28/08/2026",
        solicitante: "EDWARD RODRIGUEZ",
        zona: "Por asignar (Importado de BDEX)",
        gerenteZona: "Por asignar",
        nombreComercial: "CERAMICAS VERONA",
        rifComercio: "",
        direccionExacta: "Por completar en ficha de tienda",
        enlaceMaps: "",
        contactoTienda: "Por completar",
        cargoContacto: "Gerente",
        telefonoContacto: "Por completar",
        canalVenta: "Showroom / Boutique de Diseño",
        tipoRequerimiento: "Exhibidor",
        tipoExhibidor: "Isla estándar",
        largoCm: 86,
        altoCm: 265,
        profundidadCm: 0,
        cantidad: 1,
        ubicacionTienda: "Por definir",
        popItems: [],
        marcas: ["Quality Metal"],
        skus: [],
        skusSheetLink: "",
        objetivoImplementacion: "Incremento de rotación",
        fechaInstalacion: "",
        adjuntaFoto: "NO",
        fotoBase64: "",
        fotoDriveUrl: "",
        moneda: "USD",
        montoPresupuestado: 1817.41,
        montoPagado: 617.92,
        montoPendiente: 1199.49,
        observacionPuntual: "EXHIBIDOR PARA DESAGUES (Importado de BDEX fila 9 - 34% pagado).",
        estatus: "Tramitando",
        createdAt: "2026-08-28T12:00:00.000Z"
      },
      {
        id: "QM-TRD-2026-0004",
        numeroSolicitud: "QM-TRD-2026-0004",
        fechaSolicitud: "11/11/2026",
        solicitante: "FÉLIX MUÑOZ",
        zona: "Por asignar (Importado de BDEX)",
        gerenteZona: "Por asignar",
        nombreComercial: "CERAMICMANIA",
        rifComercio: "",
        direccionExacta: "Por completar en ficha de tienda",
        enlaceMaps: "",
        contactoTienda: "Por completar",
        cargoContacto: "Gerente",
        telefonoContacto: "Por completar",
        canalVenta: "Showroom / Boutique de Diseño",
        tipoRequerimiento: "Exhibidor",
        tipoExhibidor: "Isla estándar",
        largoCm: 319,
        altoCm: 220,
        profundidadCm: 110,
        cantidad: 1,
        ubicacionTienda: "Por definir",
        popItems: [],
        marcas: ["Quality Metal"],
        skus: [],
        skusSheetLink: "",
        objetivoImplementacion: "Visibilidad",
        fechaInstalacion: "",
        adjuntaFoto: "NO",
        fotoBase64: "",
        fotoDriveUrl: "",
        moneda: "USD",
        montoPresupuestado: 0,
        montoPagado: 0,
        montoPendiente: 0,
        observacionPuntual: "NO ESTA CLARA LA SOLICITUD (Importado de BDEX fila 10).",
        estatus: "Tramitando",
        createdAt: "2026-11-11T12:00:00.000Z"
      },
      {
        id: "QM-TRD-2026-0005",
        numeroSolicitud: "QM-TRD-2026-0005",
        fechaSolicitud: "20/11/2026",
        solicitante: "EDWARD RODRIGUEZ",
        zona: "Por asignar (Importado de BDEX)",
        gerenteZona: "Por asignar",
        nombreComercial: "REVESTIMIENTO CASERTA CA",
        rifComercio: "",
        direccionExacta: "Por completar en ficha de tienda",
        enlaceMaps: "",
        contactoTienda: "Por completar",
        cargoContacto: "Gerente",
        telefonoContacto: "Por completar",
        canalVenta: "Showroom / Boutique de Diseño",
        tipoRequerimiento: "Exhibidor",
        tipoExhibidor: "Isla estándar",
        largoCm: 80,
        altoCm: 180,
        profundidadCm: 0,
        cantidad: 1,
        ubicacionTienda: "Por definir",
        popItems: [],
        marcas: ["Quality Metal"],
        skus: [],
        skusSheetLink: "",
        objetivoImplementacion: "Visibilidad",
        fechaInstalacion: "",
        adjuntaFoto: "NO",
        fotoBase64: "",
        fotoDriveUrl: "",
        moneda: "USD",
        montoPresupuestado: 0,
        montoPagado: 0,
        montoPendiente: 0,
        observacionPuntual: "EXHIBIDOR DE DOS CARAS CON FONDO NEGRO (Importado de BDEX fila 11).",
        estatus: "Tramitando",
        createdAt: "2026-11-20T12:00:00.000Z"
      }
    ];

    bdexRealRecords.forEach((d) => {
      if (!requests.some((x) => x.id === d.id)) {
        requests.push(d);
      }
    });
    saveStorage();
    renderDashboard();
    refreshAutoIdentifiers();
    showToast("5 registros reales de BDEX cargados. Ya puede exportar a Excel o PDF.");
  }

  /* -------------------- Navegación y Eventos -------------------- */

  function switchView(viewId) {
    el.tabBtns.forEach((btn) => {
      btn.classList.toggle("is-active", btn.dataset.view === viewId);
    });
    el.views.forEach((v) => {
      v.classList.toggle("is-active", v.id === viewId);
    });
  }

  function bindEvents() {
    el.tabBtns.forEach((btn) => {
      btn.addEventListener("click", () => switchView(btn.dataset.view));
    });

    el.solicitante.addEventListener("change", () => {
      const isOther = el.solicitante.value === "Otro";
      el.solicitanteOtroWrap.classList.toggle("qm-hidden", !isOther);
    });

    // Dependencia Zona -> Gerente de zona
    el.zona.addEventListener("change", () => {
      const suggested = ZONE_TO_MANAGER[el.zona.value];
      if (suggested) el.gerenteZona.value = suggested;
    });

    // Tipo requerimiento Solo POP
    el.tipoRequerimiento.addEventListener("change", () => {
      if (el.tipoRequerimiento.value === "Solo Material POP") {
        el.tipoExhibidor.value = "N/A - Solo Material POP";
        el.largoCm.value = 0;
        el.altoCm.value = 0;
        el.profundidadCm.value = 0;
      }
    });

    el.applyStdDimsBtn.addEventListener("click", () => {
      const std = STANDARD_DIMS[el.tipoExhibidor.value];
      if (!std) {
        showToast("Primero seleccione un Tipo de Exhibidor.");
        return;
      }
      el.largoCm.value = std.largo;
      el.altoCm.value = std.alto;
      el.profundidadCm.value = std.profundidad;
      showToast(`Medidas estándar cargadas para ${el.tipoExhibidor.value}.`);
    });

    el.locationChips.forEach((chip) => {
      chip.addEventListener("click", () => {
        el.ubicacionTienda.value = chip.dataset.loc;
      });
    });

    el.addSkuBtn.addEventListener("click", () => {
      const codigo = el.skuCodeInput.value.trim();
      const descripcion = el.skuDescInput.value.trim();
      const acabado = el.skuFinishInput.value;
      const cantidad = Number(el.skuQtyInput.value) || 1;

      if (!codigo && !descripcion) {
        showToast("Ingrese al menos el código o descripción del SKU.");
        return;
      }

      skuDrafts.push({
        codigo: codigo || "SIN-COD",
        descripcion: descripcion || "Producto QM",
        acabado,
        cantidad
      });

      el.skuCodeInput.value = "";
      el.skuDescInput.value = "";
      el.skuQtyInput.value = 1;
      renderSkuDrafts();
    });

    el.skuListContainer.addEventListener("click", (e) => {
      const idx = e.target.getAttribute("data-remove-sku");
      if (idx !== null) {
        skuDrafts.splice(Number(idx), 1);
        renderSkuDrafts();
      }
    });

    el.fotoEspacioInput.addEventListener("change", async (e) => {
      const file = e.target.files[0];
      if (!file) return;
      try {
        photoDraftBase64 = await compressImageToBase64(file);
        el.photoPreviewImg.src = photoDraftBase64;
        el.photoPreviewWrap.classList.remove("qm-hidden");
        el.adjuntaFotoFlag.value = "SÍ";
        showToast("Fotografía optimizada y lista.");
      } catch (err) {
        showToast(err.message);
      }
    });

    el.removePhotoBtn.addEventListener("click", () => {
      photoDraftBase64 = "";
      el.fotoEspacioInput.value = "";
      el.photoPreviewImg.src = "";
      el.photoPreviewWrap.classList.add("qm-hidden");
      el.adjuntaFotoFlag.value = "NO";
    });

    el.form.addEventListener("submit", (e) => {
      e.preventDefault();
      saveRecord();
    });

    el.resetFormBtn.addEventListener("click", () => {
      resetFormState();
      showToast("Formulario reiniciado.");
    });

    if (el.openMasterLoginBtn) {
      el.openMasterLoginBtn.addEventListener("click", () => {
        el.masterLoginModal.classList.remove("qm-hidden");
        el.masterKeyInput.focus();
      });
    }

    if (el.submitMasterLoginBtn) {
      el.submitMasterLoginBtn.addEventListener("click", () => {
        loginAsMaster(el.masterKeyInput.value);
      });
    }

    if (el.masterKeyInput) {
      el.masterKeyInput.addEventListener("keydown", (e) => {
        if (e.key === "Enter") {
          e.preventDefault();
          loginAsMaster(el.masterKeyInput.value);
        }
      });
    }

    if (el.logoutMasterBtn) {
      el.logoutMasterBtn.addEventListener("click", logoutMaster);
    }

    if (el.downloadLastPublicPdfBtn) {
      el.downloadLastPublicPdfBtn.addEventListener("click", () => {
        if (lastSubmittedRecord) {
          generateSingleRequestPdf(lastSubmittedRecord);
        }
      });
    }

    if (el.lookupForm) {
      el.lookupForm.addEventListener("submit", async (e) => {
        e.preventDefault();
        const q = el.lookupQueryInput.value.trim();
        if (q.length < 3) {
          showToast("Escriba al menos 3 caracteres para consultar.");
          return;
        }
        const url = getGasUrl();
        if (!url) {
          showToast("Sin conexión a Google Sheets.");
          return;
        }
        el.lookupResultsContainer.innerHTML = `<div class="qm-sku-empty">Consultando en Google Sheets...</div>`;
        try {
          const res = await fetch(`${url}?action=lookup&q=${encodeURIComponent(q)}`);
          const data = await res.json();
          if (!data || !data.ok) {
            el.lookupResultsContainer.innerHTML = `<div class="qm-sku-empty">${escapeHtml((data && data.error) || "No se pudo consultar en este momento.")}</div>`;
            return;
          }
          const matches = data.rows || [];
          if (!matches.length) {
            el.lookupResultsContainer.innerHTML = `<div class="qm-sku-empty">No se encontraron solicitudes que coincidan con "${escapeHtml(q)}".</div>`;
            return;
          }
          el.lookupResultsContainer.innerHTML = matches
            .map(
              (item) => `
              <div class="qm-lookup-card">
                <div>
                  <h4>${escapeHtml(item.numeroSolicitud)} &mdash; ${escapeHtml(item.nombreComercial)}${item.sucursalTienda ? ` (${escapeHtml(item.sucursalTienda)})` : ""}</h4>
                  <p><strong>Ubicación:</strong> ${escapeHtml(item.direccionExacta || item.zona || "N/D")}</p>
                  <p><strong>Solicitante:</strong> ${escapeHtml(item.solicitante)} &middot; <strong>Exhibidor:</strong> ${escapeHtml(item.tipoExhibidor)} (x${escapeHtml(item.cantidad)})</p>
                  <p><strong>Fecha solicitud:</strong> ${escapeHtml(item.fechaSolicitud)} &middot; <strong>Instalación req.:</strong> ${escapeHtml(item.fechaInstalacion || "Por definir")}</p>
                </div>
                <div>
                  <span class="qm-status-badge ${statusClass(item.estatus)}">${escapeHtml(item.estatus)}</span>
                </div>
              </div>
            `
            )
            .join("");
        } catch (err) {
          console.error(err);
          el.lookupResultsContainer.innerHTML = `<div class="qm-sku-empty">Error de conexión al consultar Google Sheets.</div>`;
        }
      });
    }

    // Filtros Dashboard
    [el.searchFilter, el.zoneFilter, el.brandFilter, el.statusFilter].forEach((input) => {
      input.addEventListener("input", renderDashboard);
      input.addEventListener("change", renderDashboard);
    });

    el.seedDemoBtn.addEventListener("click", seedDemoData);
    el.exportExcelBtn.addEventListener("click", exportToExcel);
    el.exportConsolidatedPdfBtn.addEventListener("click", exportConsolidatedPdf);
    el.syncFromSheetsBtn.addEventListener("click", () => pullFromGoogleWorkspace(false));
    el.pushLocalToSheetsBtn.addEventListener("click", pushLocalRecordsToSheets);

    el.requestsTableBody.addEventListener("click", (e) => {
      const viewId = e.target.getAttribute("data-view-id");
      const previewPdfId = e.target.getAttribute("data-preview-pdf-id");
      const pdfId = e.target.getAttribute("data-pdf-id");
      if (viewId) openDetailModal(viewId);
      if (previewPdfId) {
        const rec = requests.find((r) => r.id === previewPdfId);
        if (rec) generateSingleRequestPdf(rec, true);
      }
      if (pdfId) {
        const rec = requests.find((r) => r.id === pdfId);
        if (rec) generateSingleRequestPdf(rec, false);
      }
    });

    // Modales
    document.querySelectorAll("[data-close-modal]").forEach((node) => {
      node.addEventListener("click", () => {
        document.getElementById(node.dataset.closeModal).classList.add("qm-hidden");
      });
    });

    el.updateStatusBtn.addEventListener("click", async () => {
      const rec = requests.find((r) => r.id === activeDetailId);
      if (!rec) return;
      rec.estatus = el.modalStatusSelect.value;
      saveStorage();
      renderDashboard();
      if (getGasUrl()) {
        try {
          await pushToGoogleWorkspace("updateStatus", {
            numeroSolicitud: rec.numeroSolicitud,
            estatus: rec.estatus
          });
        } catch (err) {
          console.error(err);
        }
      }
      showToast(`Estatus de ${rec.numeroSolicitud} actualizado a ${rec.estatus}.`);
    });

    el.deleteRecordBtn.addEventListener("click", () => {
      if (!activeDetailId || !confirm("¿Eliminar esta solicitud de la vista local?")) return;
      requests = requests.filter((r) => r.id !== activeDetailId);
      saveStorage();
      renderDashboard();
      el.detailModal.classList.add("qm-hidden");
      showToast("Solicitud eliminada.");
    });

    if (el.previewSinglePdfBtn) {
      el.previewSinglePdfBtn.addEventListener("click", () => {
        const rec = requests.find((r) => r.id === activeDetailId);
        if (rec) generateSingleRequestPdf(rec, true);
      });
    }

    el.downloadSinglePdfBtn.addEventListener("click", () => {
      const rec = requests.find((r) => r.id === activeDetailId);
      if (rec) generateSingleRequestPdf(rec, false);
    });

    // Configuración Google Workspace
    el.openSettingsBtn.addEventListener("click", () => {
      el.gasWebhookUrl.value = getGasUrl();
      el.settingsModal.classList.remove("qm-hidden");
    });

    el.saveGasUrlBtn.addEventListener("click", () => {
      const val = el.gasWebhookUrl.value.trim();
      if (val && !val.startsWith("https://script.google.com/")) {
        showToast("La URL debe comenzar con https://script.google.com/...");
        return;
      }
      memoryGasUrl = val;
      try {
        if (val) {
          localStorage.setItem(STORAGE_KEYS.GAS_URL, val);
        } else {
          localStorage.removeItem(STORAGE_KEYS.GAS_URL);
        }
      } catch {}
      updateSyncStatusUI();
      el.settingsModal.classList.add("qm-hidden");
      showToast("Configuración de Google Workspace guardada.");
      if (val) {
        pullFromGoogleWorkspace(true);
      }
    });

    el.clearGasUrlBtn.addEventListener("click", () => {
      memoryGasUrl = "";
      try {
        localStorage.removeItem(STORAGE_KEYS.GAS_URL);
      } catch {}
      el.gasWebhookUrl.value = "";
      updateSyncStatusUI();
      el.settingsModal.classList.add("qm-hidden");
      showToast("Desvinculado de Google Workspace (Modo local activo).");
    });
  }

  /* -------------------- Arranque -------------------- */

  async function init() {
    populateZoneFilter();
    try {
      const savedOperator = localStorage.getItem(STORAGE_KEYS.OPERATOR) || "";
      if (savedOperator) el.registradoPor.value = savedOperator;
    } catch {}
    renderSkuDrafts();
    updateSyncStatusUI();
    bindEvents();

    // Verificar si ya hay sesión Master activa en esta pestaña o si entró por ?master=1
    let savedMasterKey = "";
    try {
      savedMasterKey = sessionStorage.getItem(STORAGE_KEYS.MASTER_SESSION) || "";
    } catch {}

    if (savedMasterKey) {
      const ok = await pullFromGoogleWorkspace(true, savedMasterKey);
      if (ok) {
        masterKey = savedMasterKey;
        isMasterMode = true;
      }
    }

    applyRoleVisibility();
    loadStorage();
    renderDashboard();
    refreshAutoIdentifiers();

    const params = new URLSearchParams(window.location.search);
    if (!isMasterMode && params.get("master") === "1") {
      el.masterLoginModal.classList.remove("qm-hidden");
      el.masterKeyInput.focus();
    }
  }

  init();
})();

const DB_NAME = "mga-mobile-db";
const DB_VERSION = 3;
const APP_VERSION = "2.3";
const MECHANIC_NAME_KEY = "mga_mechanic_name";
const PHOTO_MAX_SIDE = 1280;
const PHOTO_QUALITY = 0.72;
const FOLIO_PREFIX = {
  horometro: "HH",
  manguera: "MH",
  aceite: "AC",
  llanta: "LL",
  refaccion: "RF"
};
const KIND_VIEW = {
  horometro: "metersView",
  manguera: "hosesView",
  aceite: "oilsView",
  llanta: "tiresView",
  refaccion: "partsView"
};

const fallbackEquipment = [
  { code: "ST-36", name: "Scooptram R1300" },
  { code: "ST-039", name: "Scooptram ST1030" },
  { code: "JA-007", name: "Jumbo anclador" },
  { code: "JL-025", name: "Jumbo lineal" },
  { code: "RET-009", name: "Retroexcavadora 416E" },
  { code: "CBP-001", name: "Camion bajo perfil" }
];
let db;
let equipment = [...fallbackEquipment];
let partCatalog = [];
let pendingRows = [];
let sentRows = [];
let cloudConfig = { cloudUrl: "", apiKey: "" };
let hoseRowCounter = 1;
let oilRowCounter = 1;
let activeMechanicName = "";

const $ = (id) => document.getElementById(id);

function cleanPersonName(value) {
  return String(value || "").trim().replace(/\s+/g, " ");
}

function storedMechanicName() {
  try {
    return cleanPersonName(localStorage.getItem(MECHANIC_NAME_KEY));
  } catch (_error) {
    return "";
  }
}

function currentMechanicName() {
  return cleanPersonName(activeMechanicName || storedMechanicName());
}

function saveMechanicName(name) {
  activeMechanicName = cleanPersonName(name);
  try {
    localStorage.setItem(MECHANIC_NAME_KEY, activeMechanicName);
  } catch (_error) {
    // Si Android bloquea localStorage, la sesion actual conserva el nombre.
  }
}

function setMechanicGateVisible(visible) {
  $("mechanicGate")?.classList.toggle("hidden", !visible);
  document.body.classList.toggle("access-locked", visible);
  if (visible) {
    window.setTimeout(() => $("mechanicAccessName")?.focus(), 80);
  }
}

function applyMechanicNameToApp() {
  const mechanic = currentMechanicName();
  if ($("activeMechanicLabel")) $("activeMechanicLabel").textContent = mechanic || "Sin acceso";
  if ($("mechanicAccessName")) $("mechanicAccessName").value = mechanic;
  if ($("userName")) $("userName").value = mechanic;
  document.querySelectorAll('input[name="mechanic"]').forEach((input) => {
    input.value = mechanic;
    input.readOnly = true;
    input.classList.add("readonly-field");
    input.placeholder = "Se toma del acceso";
    input.setAttribute("aria-readonly", "true");
  });
}

function openMechanicGate() {
  applyMechanicNameToApp();
  setMechanicGateVisible(true);
}

function setupMechanicAccess() {
  activeMechanicName = storedMechanicName();
  applyMechanicNameToApp();
  setMechanicGateVisible(true);
  $("mechanicGateForm")?.addEventListener("submit", (event) => {
    event.preventDefault();
    const name = cleanPersonName($("mechanicAccessName")?.value);
    if (!name) {
      alert("Captura el nombre del mecanico para entrar.");
      return;
    }
    saveMechanicName(name);
    applyMechanicNameToApp();
    setMechanicGateVisible(false);
    updateHeader();
  });
  $("changeMechanicBtn")?.addEventListener("click", openMechanicGate);
  $("changeMechanicQueueBtn")?.addEventListener("click", openMechanicGate);
}

function today() {
  return new Date().toISOString().slice(0, 10);
}

function openDb() {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, DB_VERSION);
    request.onupgradeneeded = () => {
      const database = request.result;
      if (!database.objectStoreNames.contains("records")) {
        database.createObjectStore("records", { keyPath: "mobile_id" });
      }
      if (!database.objectStoreNames.contains("sent_records")) {
        database.createObjectStore("sent_records", { keyPath: "mobile_id" });
      }
      if (!database.objectStoreNames.contains("meta")) {
        database.createObjectStore("meta", { keyPath: "key" });
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

function tx(store, mode = "readonly") {
  return db.transaction(store, mode).objectStore(store);
}

function put(store, value) {
  return new Promise((resolve, reject) => {
    const request = tx(store, "readwrite").put(value);
    request.onsuccess = () => resolve();
    request.onerror = () => reject(request.error);
  });
}

function del(store, key) {
  return new Promise((resolve, reject) => {
    const request = tx(store, "readwrite").delete(key);
    request.onsuccess = () => resolve();
    request.onerror = () => reject(request.error);
  });
}

function get(store, key) {
  return new Promise((resolve, reject) => {
    const request = tx(store).get(key);
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

function getAll(store) {
  return new Promise((resolve, reject) => {
    const request = tx(store).getAll();
    request.onsuccess = () => resolve(request.result || []);
    request.onerror = () => reject(request.error);
  });
}

function queue() {
  return pendingRows;
}

async function loadRowsFromDb() {
  pendingRows = await getAll("records");
  sentRows = await getAll("sent_records");
}

async function savePendingRecord(row) {
  pendingRows = [row, ...pendingRows.filter((item) => item.mobile_id !== row.mobile_id)];
  await put("records", row);
}

async function deletePendingRecord(mobileId) {
  pendingRows = pendingRows.filter((row) => row.mobile_id !== mobileId);
  await del("records", mobileId);
}

async function saveSentRecord(row) {
  sentRows = [row, ...sentRows.filter((item) => item.mobile_id !== row.mobile_id)].slice(0, 80);
  await put("sent_records", row);
}

async function nextFolio(kind) {
  const stamp = today().replace(/-/g, "");
  const key = `folio_${stamp}`;
  const current = await get("meta", key);
  const next = normalizeNumber(current?.value) + 1;
  await put("meta", { key, value: next });
  return `MGA-${FOLIO_PREFIX[kind] || "CAP"}-${stamp}-${String(next).padStart(3, "0")}`;
}

function normalizeBaseUrl(value) {
  const v = String(value || "").trim().replace(/\/+$/, "");
  return /^https?:\/\//.test(v) ? v : "";
}

function isCloudEndpoint(value) {
  return Boolean(normalizeBaseUrl(value));
}

function apiUrl(path) {
  const base = normalizeBaseUrl($("serverUrl")?.value || cloudConfig.cloudUrl);
  return `${base}${path}`;
}

function apiHeaders(withJson = false) {
  const headers = {};
  if (withJson) headers["Content-Type"] = "application/json";
  if (cloudConfig.apiKey && isCloudEndpoint($("serverUrl")?.value || cloudConfig.cloudUrl)) {
    headers["X-MGA-API-Key"] = cloudConfig.apiKey;
  }
  return headers;
}

async function loadCloudConfig() {
  try {
    const response = await fetch("./cloud_config.json", { cache: "no-store" });
    if (!response.ok) return;
    const payload = await response.json();
    cloudConfig = {
      cloudUrl: normalizeBaseUrl(payload.cloudUrl || payload.cloud_url || ""),
      apiKey: String(payload.apiKey || payload.api_key || "").trim()
    };
    if (cloudConfig.cloudUrl && $("serverUrl")) {
      $("serverUrl").value = cloudConfig.cloudUrl;
    }
  } catch (_error) {
    cloudConfig = { cloudUrl: "", apiKey: "" };
  }
}

function normalizeNumber(value) {
  const number = Number(value);
  return Number.isFinite(number) ? number : 0;
}

function hasText(value) {
  return String(value ?? "").trim() !== "";
}

function escapeHtml(value) {
  return String(value ?? "").replace(/[&<>"']/g, (character) => ({
    "&": "&amp;",
    "<": "&lt;",
    ">": "&gt;",
    "\"": "&quot;",
    "'": "&#39;"
  }[character]));
}

function kindLabel(kind) {
  return {
    horometro: "Horometro",
    manguera: "Manguera",
    aceite: "Aceite",
    llanta: "Llanta",
    refaccion: "Refaccion"
  }[kind] || "Captura";
}

function viewForKind(kind) {
  return KIND_VIEW[kind] || "queueView";
}

function statusClass(status) {
  const clean = normalizeText(status);
  if (clean.includes("ERROR")) return "error";
  if (clean.includes("ENVIANDO")) return "sending";
  if (clean.includes("NUBE") || clean.includes("IMPORTADA")) return "sent";
  return "pending";
}

function formatDateTime(value) {
  if (!value) return "";
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return "";
  return date.toLocaleString("es-MX", {
    day: "2-digit",
    month: "2-digit",
    hour: "2-digit",
    minute: "2-digit"
  });
}

function activeEquipment() {
  const visible = document.querySelector(".view:not(.hidden)");
  const select = visible && visible.querySelector(".equipment-select");
  return select ? select.value : equipment[0].code;
}

function updateHeader() {
  const rows = queue();
  const photos = rows.reduce((sum, row) => sum + (Array.isArray(row.photos) ? row.photos.length : (row.photo ? 1 : 0)), 0);
  const mechanic = currentMechanicName();
  if ($("selectedEco")) $("selectedEco").textContent = activeEquipment();
  if ($("activeMechanicLabel")) $("activeMechanicLabel").textContent = mechanic || "Sin acceso";
  if ($("pendingTotal")) $("pendingTotal").textContent = String(rows.length);
  if ($("photoTotal")) $("photoTotal").textContent = String(photos);
  const cloudReady = Boolean(normalizeBaseUrl($("serverUrl")?.value || cloudConfig.cloudUrl));
  const baseStatus = rows.length
    ? `${cloudReady ? "Nube lista" : "Offline"} | ${rows.length} pendiente(s)`
    : (cloudReady ? "Nube configurada" : "Offline listo");
  $("statusLine").textContent = mechanic ? `v${APP_VERSION} | ${mechanic} | ${baseStatus}` : `v${APP_VERSION} | ${baseStatus}`;
  $("queueBreakdown").textContent = `${rows.length} registro(s)`;
  if ($("sentBreakdown")) $("sentBreakdown").textContent = `${sentRows.length} registro(s)`;
  if ($("heroEco")) $("heroEco").textContent = activeEquipment();
  if ($("heroSyncState")) $("heroSyncState").textContent = cloudReady ? "Nube lista" : "Offline";
  if ($("heroPending")) $("heroPending").textContent = `${rows.length} pendiente(s)`;
}

function fillEquipmentSelects() {
  document.querySelectorAll(".equipment-select").forEach((select) => {
    select.innerHTML = equipment
      .map((item) => `<option value="${item.code}">${item.code} - ${item.name}</option>`)
      .join("");
    select.addEventListener("change", updateHeader);
  });
  const hoseKpiEquipment = $("hoseKpiEquipment");
  if (hoseKpiEquipment) {
    const current = hoseKpiEquipment.value;
    hoseKpiEquipment.innerHTML = equipment
      .map((item) => `<option value="${item.code}">${item.code} - ${item.name}</option>`)
      .join("");
    if (current && Array.from(hoseKpiEquipment.options).some((option) => option.value === current)) {
      hoseKpiEquipment.value = current;
    }
  }
}

function monthStart() {
  return `${today().slice(0, 8)}01`;
}

function initHoseKpiFilters() {
  if ($("hoseKpiStart")) $("hoseKpiStart").value = monthStart();
  if ($("hoseKpiEnd")) $("hoseKpiEnd").value = today();
  const selectedEquipment = document.querySelector('#hosesView .equipment-select')?.value || equipment[0]?.code || "";
  if ($("hoseKpiEquipment") && selectedEquipment) $("hoseKpiEquipment").value = selectedEquipment;
}

function normalizeText(value) {
  return String(value || "")
    .trim()
    .toUpperCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/\s+/g, " ");
}

function stockState(item) {
  if (item.available === null || item.available === undefined || item.available === "") return "unknown";
  return normalizeNumber(item.shortage) > 0 ? "shortage" : "available";
}

async function loadPartCatalog() {
  const fallback = [
    { part_number: "P550935", description: "FILTRO DE ACEITE MOTOR", quantity: 1, unit: "PZA", equipment_code: "ST-36", service_interval: "250H", item_type: "Filtro", available: 2, shortage: 0 },
    { part_number: "P551808", description: "FILTRO HIDRAULICO", quantity: 2, unit: "PZA", equipment_code: "ST-36", service_interval: "500H", item_type: "Filtro", available: 0, shortage: 2 },
    { part_number: "MANG-3/4-5000PSI", description: "MANGUERA HIDRAULICA 4 MALLAS", quantity: 1, unit: "PZA", equipment_code: "ST-36", service_interval: "Correctivo", item_type: "Manguera", available: null, shortage: 1 },
    { part_number: "JIC-3/4-90", description: "CONEXION JIC 3/4 CODO 90", quantity: 2, unit: "PZA", equipment_code: "ST-36", service_interval: "Correctivo", item_type: "Conexion", available: 4, shortage: 0 }
  ];
  try {
    const response = await fetch("./catalog_seed.json", { cache: "no-store" });
    const data = await response.json();
    if (Array.isArray(data.equipment) && data.equipment.length) {
      equipment = data.equipment.map((eq) => ({
        code: eq.code || "",
        name: eq.description || eq.family || "Equipo",
        components: eq.components || []
      })).filter((eq) => eq.code);
    }
    const rows = [];
    for (const eq of data.equipment || []) {
      for (const item of eq.filters || []) {
        const part = item.part_number || item.donaldson_part || item.matched_part || "";
        if (!part && !item.description) continue;
        rows.push({
          part_number: part,
          description: item.description || item.item_type || "Refaccion",
          quantity: normalizeNumber(item.quantity) || 1,
          unit: item.unit || "PZA",
          equipment_code: eq.code || "",
          equipment_name: eq.description || eq.family || "",
          service_interval: item.service_interval || "",
          item_type: item.item_type || "",
          available: item.available,
          shortage: item.shortage,
          inventory_status: item.inventory_status || "",
          matched_part: item.matched_part || "",
          stock_part: item.stock_part || ""
        });
      }
    }
    partCatalog = rows.length ? [...fallback, ...rows] : fallback;
  } catch (_error) {
    partCatalog = fallback;
  }
}

function partSearchText(item) {
  return normalizeText([
    item.part_number,
    item.matched_part,
    item.stock_part,
    item.description,
    item.item_type,
    item.service_interval,
    item.equipment_code,
    item.equipment_name
  ].join(" "));
}

function lookupMatches(query, item, selectedEquipment) {
  const needle = normalizeText(query);
  const sameEquipment = !selectedEquipment || item.equipment_code === selectedEquipment;
  if (!needle) return sameEquipment;
  return sameEquipment && partSearchText(item).includes(needle);
}

function fillPartRow(index, item) {
  const form = document.querySelector('#partsView form[data-kind="refaccion"]');
  if (!form) return;
  const fields = {
    [`part_${index}_number`]: item.part_number || item.matched_part || item.stock_part || "",
    [`part_${index}_quantity`]: item.quantity || 1,
    [`part_${index}_unit`]: item.unit || "PZA",
    [`part_${index}_description`]: item.description || item.item_type || ""
  };
  Object.entries(fields).forEach(([key, value]) => {
    if (form.elements[key]) form.elements[key].value = value;
  });
}

function renderPartLookup() {
  const search = document.getElementById("partLookupSearch");
  const results = document.getElementById("partLookupResults");
  if (!search || !results) return;
  const selectedEquipment = document.querySelector('#partsView .equipment-select')?.value || "";
  const rows = partCatalog
    .filter((item) => lookupMatches(search.value, item, selectedEquipment))
    .sort((a, b) => {
      const rank = { shortage: 0, unknown: 1, available: 2 };
      return (rank[stockState(a)] || 9) - (rank[stockState(b)] || 9) || String(a.part_number).localeCompare(String(b.part_number));
    })
    .slice(0, 5);
  if (!rows.length) {
    results.innerHTML = '<div class="lookup-empty">Sin resultados para ese equipo o busqueda.</div>';
    return;
  }
  results.innerHTML = rows.map((item, rowIndex) => {
    const state = stockState(item);
    const stock = state === "unknown" ? "Sin inventario" : `Exist. ${item.available ?? 0} ${item.unit || "PZA"}`;
    const shortage = normalizeNumber(item.shortage) > 0 ? ` | Faltan ${item.shortage}` : "";
    return `
      <article class="lookup-card ${state}">
        <div>
          <strong>${escapeHtml(item.part_number || item.matched_part || "Sin clave")} - ${escapeHtml(item.description || "Producto")}</strong>
          <span>${escapeHtml(item.equipment_code || "")} | ${escapeHtml(item.service_interval || "Sin intervalo")} | ${escapeHtml(item.item_type || "Refaccion")} | ${escapeHtml(stock)}${escapeHtml(shortage)}</span>
        </div>
        <div class="lookup-actions">
          <button type="button" data-result="${rowIndex}" data-fill-part="1">1</button>
          <button type="button" data-result="${rowIndex}" data-fill-part="2">2</button>
          <button type="button" data-result="${rowIndex}" data-fill-part="3">3</button>
        </div>
      </article>
    `;
  }).join("");
  results.querySelectorAll("[data-fill-part]").forEach((button) => {
    button.addEventListener("click", () => {
      const item = rows[Number(button.dataset.result)];
      fillPartRow(Number(button.dataset.fillPart), item);
    });
  });
}

function initDates() {
  document.querySelectorAll('input[type="date"]').forEach((input) => {
    input.value = today();
  });
}

function fileToDataUrl(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result || ""));
    reader.onerror = () => reject(reader.error);
    reader.readAsDataURL(file);
  });
}

function imageFromDataUrl(dataUrl) {
  return new Promise((resolve, reject) => {
    const image = new Image();
    image.onload = () => resolve(image);
    image.onerror = reject;
    image.src = dataUrl;
  });
}

async function compressImageFile(file) {
  const original = await fileToDataUrl(file);
  if (!String(file.type || "").startsWith("image/")) {
    return { data: original, mimeType: file.type || "application/octet-stream" };
  }
  const image = await imageFromDataUrl(original);
  const scale = Math.min(1, PHOTO_MAX_SIDE / Math.max(image.width, image.height));
  const width = Math.max(1, Math.round(image.width * scale));
  const height = Math.max(1, Math.round(image.height * scale));
  const canvas = document.createElement("canvas");
  canvas.width = width;
  canvas.height = height;
  const context = canvas.getContext("2d");
  context.drawImage(image, 0, 0, width, height);
  return { data: canvas.toDataURL("image/jpeg", PHOTO_QUALITY), mimeType: "image/jpeg" };
}

async function readPhotos(input) {
  const photos = [];
  for (const file of Array.from((input && input.files) || [])) {
    try {
      const compressed = await compressImageFile(file);
      photos.push({
        name: file.name,
        mime_type: compressed.mimeType,
        captured_at: new Date().toISOString(),
        data: compressed.data
      });
    } catch (_error) {
      // Si una foto falla, se conserva la captura sin detener al mecanico en campo.
    }
  }
  return photos;
}

function hoseRowHtml(index, removable = true) {
  return `
    <div class="repeat-row hose-row" data-index="${index}">
      <label>Tipo conexion<select name="hose_${index}_connection_type"><option>JIC hembra</option><option>JIC macho</option><option>ORFS hembra</option><option>ORFS macho</option><option>BSP hembra</option><option>BSP macho</option><option>NPT macho</option><option>Brida SAE</option><option>Banjo</option><option>Otro</option></select></label>
      <label>No. conexion<input name="hose_${index}_connection_number" placeholder="3/4 JIC, #12, M22"></label>
      <label>Longitud m<input name="hose_${index}_length" type="number" inputmode="decimal" step="0.1" placeholder="1.8"></label>
      <label>Tipo malla<select name="hose_${index}_layers"><option>2 mallas</option><option>4 mallas</option></select></label>
      ${removable ? '<button class="mini-danger remove-row" type="button">Quitar</button>' : ""}
    </div>
  `;
}

function oilRowHtml(index, removable = true) {
  return `
    <div class="repeat-row oil-row" data-index="${index}">
      <label>Lubricante<select name="oil_${index}_lubricant"><option>Motor 15W40</option><option>HCO ISO 68</option><option>SAE 30</option><option>SAE 50</option><option>85W140</option><option>ALMO</option><option>Refrigerante</option></select></label>
      <label>Litros<input name="oil_${index}_liters" type="number" inputmode="decimal" step="0.1" placeholder="5"></label>
      <label>Componente<input name="oil_${index}_component" placeholder="Motor"></label>
      <label>Motivo<select name="oil_${index}_reason"><option>Relleno operativo</option><option>Servicio preventivo</option><option>Fuga corregida</option><option>Cambio componente</option></select></label>
      ${removable ? '<button class="mini-danger remove-row" type="button">Quitar</button>' : ""}
    </div>
  `;
}

function fillNamedFields(form, fields) {
  Object.entries(fields).forEach(([key, value]) => {
    if (form && form.elements[key]) form.elements[key].value = value;
  });
}

function addHoseRow(values = {}) {
  hoseRowCounter += 1;
  const index = hoseRowCounter;
  $("hoseRows")?.insertAdjacentHTML("beforeend", hoseRowHtml(index));
  const form = document.querySelector('#hosesView form[data-kind="manguera"]');
  fillNamedFields(form, {
    [`hose_${index}_connection_type`]: values.connection_type || "JIC hembra",
    [`hose_${index}_connection_number`]: values.connection_number || "",
    [`hose_${index}_length`]: values.length || "",
    [`hose_${index}_layers`]: values.hose_layers || "2 mallas"
  });
}

function addOilRow(values = {}) {
  oilRowCounter += 1;
  const index = oilRowCounter;
  $("oilRows")?.insertAdjacentHTML("beforeend", oilRowHtml(index));
  const form = document.querySelector('#oilsView form[data-kind="aceite"]');
  fillNamedFields(form, {
    [`oil_${index}_lubricant`]: values.lubricant || "Motor 15W40",
    [`oil_${index}_liters`]: values.liters || "",
    [`oil_${index}_component`]: values.component || "",
    [`oil_${index}_reason`]: values.reason || "Relleno operativo"
  });
}

function resetHoseRows() {
  hoseRowCounter = 1;
  if ($("hoseRows")) $("hoseRows").innerHTML = hoseRowHtml(1, false);
}

function resetOilRows() {
  oilRowCounter = 1;
  if ($("oilRows")) $("oilRows").innerHTML = oilRowHtml(1, false);
}

function resetDynamicRows() {
  resetHoseRows();
  resetOilRows();
}

function resetRowsForKind(kind) {
  if (kind === "manguera") resetHoseRows();
  if (kind === "aceite") resetOilRows();
}

function resetFormForNew(form) {
  if (!form) return;
  const kind = form.dataset.kind;
  form.reset();
  resetRowsForKind(kind);
  form.querySelectorAll('input[type="date"]').forEach((input) => {
    input.value = today();
  });
  form.querySelectorAll('input[type="file"]').forEach((input) => {
    input.value = "";
  });
  applyMechanicNameToApp();
}

function setupDynamicRows() {
  $("addHoseBtn")?.addEventListener("click", () => addHoseRow());
  $("addOilBtn")?.addEventListener("click", () => addOilRow());
  document.addEventListener("click", (event) => {
    if (!event.target.classList.contains("remove-row")) return;
    event.target.closest(".repeat-row")?.remove();
  });
}

function setupHoseKpiEvents() {
  ["hoseKpiEquipment", "hoseKpiStart", "hoseKpiEnd", "hoseKpiSystem", "hoseKpiType"].forEach((id) => {
    $(id)?.addEventListener("change", renderHoseKpi);
  });
  $("refreshHoseKpiBtn")?.addEventListener("click", renderHoseKpi);
  document.querySelector('#hosesView .equipment-select')?.addEventListener("change", (event) => {
    if ($("hoseKpiEquipment")) $("hoseKpiEquipment").value = event.target.value;
    renderHoseKpi();
  });
}

function formData(form) {
  const data = {};
  new FormData(form).forEach((value, key) => {
    if (value instanceof File) return;
    data[key] = value;
  });
  for (const key of ["hi", "hf", "mp_hours", "mc_hours", "pressure", "tread", "liters", "quantity", "length", "meter", "downtime_hours"]) {
    if (key in data) data[key] = normalizeNumber(data[key]);
  }
  if (form.dataset.kind === "llanta") data.tires = collectTires(data);
  if (form.dataset.kind === "manguera") data.hoses = collectHoses(data);
  if (form.dataset.kind === "aceite") {
    data.oils = collectOils(data);
    applyOilTotals(data);
  }
  if (form.dataset.kind === "refaccion") data.parts = collectParts(data);
  if (data.component && !data.component_name) data.component_name = data.component;
  return data;
}

function applyOilTotals(data) {
  const totals = {
    oil_motor_15w40: 0,
    oil_hco_iso68: 0,
    oil_trans_sae30: 0,
    oil_sae50: 0,
    oil_85w140: 0,
    almo_liters: 0,
    coolant_liters: 0
  };
  for (const item of data.oils || []) {
    const label = normalizeText(item.lubricant);
    const liters = normalizeNumber(item.liters);
    if (label.includes("REFRIG")) totals.coolant_liters += liters;
    else if (label.includes("15W40") || label.includes("MOTOR")) totals.oil_motor_15w40 += liters;
    else if (label.includes("ISO 68") || label.includes("HCO") || label.includes("HIDRAUL")) totals.oil_hco_iso68 += liters;
    else if (label.includes("SAE 30")) totals.oil_trans_sae30 += liters;
    else if (label.includes("SAE 50")) totals.oil_sae50 += liters;
    else if (label.includes("85W140")) totals.oil_85w140 += liters;
    else if (label.includes("ALMO")) totals.almo_liters += liters;
  }
  Object.assign(data, totals);
  data.oil_liters = totals.oil_motor_15w40 + totals.oil_hco_iso68 + totals.oil_trans_sae30 + totals.oil_sae50 + totals.oil_85w140 + totals.almo_liters;
  const firstComponent = (data.oils || []).find((item) => hasText(item.component));
  data.component_name = firstComponent ? firstComponent.component : "MOTOR";
}

function collectTires(data) {
  const tires = [];
  for (let index = 1; index <= 6; index += 1) {
    const code = data[`tire_${index}_code`];
    const pressure = normalizeNumber(data[`tire_${index}_pressure`]);
    const tread = normalizeNumber(data[`tire_${index}_tread`]);
    if (!hasText(code) && pressure <= 0 && tread <= 0 && index > 4) continue;
    tires.push({
      position: data[`tire_${index}_position`] || "",
      tire_code: code || "",
      pressure,
      tread,
      condition: data[`tire_${index}_condition`] || "",
      action: data[`tire_${index}_action`] || ""
    });
  }
  return tires;
}

function collectHoses(data) {
  const hoses = [];
  for (let index = 1; index <= 20; index += 1) {
    const connectionType = data[`hose_${index}_connection_type`];
    const connectionNumber = data[`hose_${index}_connection_number`];
    const length = normalizeNumber(data[`hose_${index}_length`]);
    const layers = data[`hose_${index}_layers`];
    if (!hasText(connectionNumber) && length <= 0) continue;
    hoses.push({
      connection_type: connectionType || "",
      connection_number: connectionNumber || "",
      length,
      hose_layers: layers || ""
    });
  }
  return hoses;
}

function collectOils(data) {
  const oils = [];
  for (let index = 1; index <= 20; index += 1) {
    const liters = normalizeNumber(data[`oil_${index}_liters`]);
    const lubricant = data[`oil_${index}_lubricant`];
    const component = data[`oil_${index}_component`];
    const reason = data[`oil_${index}_reason`];
    if (liters <= 0 && !hasText(component)) continue;
    oils.push({
      lubricant: lubricant || "",
      liters,
      component: component || "",
      reason: reason || ""
    });
  }
  return oils;
}

function collectParts(data) {
  const parts = [];
  for (let index = 1; index <= 3; index += 1) {
    const partNumber = data[`part_${index}_number`];
    const quantity = normalizeNumber(data[`part_${index}_quantity`]);
    const description = data[`part_${index}_description`];
    if (!hasText(partNumber) && !hasText(description) && quantity <= 0) continue;
    parts.push({
      part_number: partNumber || "",
      quantity: quantity || 1,
      unit: data[`part_${index}_unit`] || "PZA",
      description: description || ""
    });
  }
  return parts;
}

function uniqueLocalRows() {
  const rows = [...pendingRows, ...sentRows];
  const byId = new Map();
  for (const row of rows) {
    if (!row || !row.mobile_id) continue;
    byId.set(row.mobile_id, row);
  }
  return Array.from(byId.values());
}

function dateInRange(workDate, start, end) {
  const value = String(workDate || "");
  if (!value) return false;
  if (start && value < start) return false;
  if (end && value > end) return false;
  return true;
}

function hoseRowsForKpi() {
  const selectedEquipment = $("hoseKpiEquipment")?.value || "";
  const start = $("hoseKpiStart")?.value || "";
  const end = $("hoseKpiEnd")?.value || "";
  const system = $("hoseKpiSystem")?.value || "";
  const type = $("hoseKpiType")?.value || "";
  return uniqueLocalRows()
    .filter((row) => row.kind === "manguera")
    .filter((row) => !selectedEquipment || row.equipment_code === selectedEquipment)
    .filter((row) => dateInRange(row.work_date, start, end))
    .filter((row) => !system || row.system === system)
    .filter((row) => !type || row.work_type === type);
}

function hoseTotals(row) {
  const hoses = Array.isArray(row.hoses) ? row.hoses : [];
  const meters = hoses.reduce((sum, item) => sum + normalizeNumber(item.length), 0);
  return { count: hoses.length, meters };
}

function addBreakdown(map, key, count, meters) {
  const label = key || "Sin clasificar";
  const current = map.get(label) || { count: 0, meters: 0 };
  current.count += count;
  current.meters += meters;
  map.set(label, current);
}

function periodEquipmentHours(equipmentCode, start, end) {
  return uniqueLocalRows()
    .filter((row) => row.kind === "horometro")
    .filter((row) => !equipmentCode || row.equipment_code === equipmentCode)
    .filter((row) => dateInRange(row.work_date, start, end))
    .reduce((sum, row) => {
      const explicit = normalizeNumber(row.worked_hours);
      if (explicit > 0) return sum + explicit;
      const hi = normalizeNumber(row.hi);
      const hf = normalizeNumber(row.hf);
      return hf >= hi ? sum + Math.max(0, hf - hi) : sum;
    }, 0);
}

function renderBreakdown(containerId, map) {
  const container = $(containerId);
  if (!container) return;
  const rows = Array.from(map.entries())
    .sort((a, b) => b[1].count - a[1].count || b[1].meters - a[1].meters)
    .slice(0, 6);
  if (!rows.length) {
    container.innerHTML = '<div class="empty compact">Sin datos.</div>';
    return;
  }
  container.innerHTML = rows.map(([label, value]) => `
    <div class="breakdown-row">
      <span>${escapeHtml(label)}</span>
      <strong>${value.count} pza | ${value.meters.toFixed(1)} m</strong>
    </div>
  `).join("");
}

function renderHoseKpi() {
  if (!$("hoseKpiHistory")) return;
  const rows = hoseRowsForKpi();
  const start = $("hoseKpiStart")?.value || "";
  const end = $("hoseKpiEnd")?.value || "";
  const equipmentCode = $("hoseKpiEquipment")?.value || "";
  const totals = rows.reduce((acc, row) => {
    const itemTotals = hoseTotals(row);
    acc.count += itemTotals.count;
    acc.meters += itemTotals.meters;
    acc.corrective += normalizeText(row.work_type || "").includes("CORRECT") ? itemTotals.count : 0;
    acc.downtime += normalizeNumber(row.downtime_hours);
    addBreakdown(acc.systems, row.system, itemTotals.count, itemTotals.meters);
    for (const hose of row.hoses || []) {
      addBreakdown(acc.layers, hose.hose_layers || "Sin malla", 1, normalizeNumber(hose.length));
    }
    return acc;
  }, { count: 0, meters: 0, corrective: 0, downtime: 0, systems: new Map(), layers: new Map() });
  const hours = periodEquipmentHours(equipmentCode, start, end);
  const correctivePercent = totals.count ? (totals.corrective / totals.count) * 100 : 0;
  $("hoseKpiCount").textContent = String(totals.count);
  $("hoseKpiMeters").textContent = totals.meters.toFixed(1);
  $("hoseKpiCorrective").textContent = `${correctivePercent.toFixed(0)}%`;
  $("hoseKpiDowntime").textContent = totals.downtime.toFixed(1);
  $("hoseKpiPer100h").textContent = hours > 0 ? ((totals.count / hours) * 100).toFixed(1) : "0.0";
  $("hoseKpiMetersPer100h").textContent = hours > 0 ? ((totals.meters / hours) * 100).toFixed(1) : "0.0";
  if ($("hoseKpiRangeLabel")) $("hoseKpiRangeLabel").textContent = `${start || "inicio"} a ${end || "hoy"} | ${hours.toFixed(1)} h`;
  if ($("hoseKpiRowsLabel")) $("hoseKpiRowsLabel").textContent = `${rows.length} registro(s)`;
  renderBreakdown("hoseSystemBreakdown", totals.systems);
  renderBreakdown("hoseLayerBreakdown", totals.layers);
  renderHoseHistory(rows);
}

function renderHoseHistory(rows) {
  const container = $("hoseKpiHistory");
  if (!container) return;
  if (!rows.length) {
    container.innerHTML = '<div class="empty">Sin capturas de mangueras para los filtros seleccionados.</div>';
    return;
  }
  const ordered = [...rows].sort((a, b) => String(b.work_date || "").localeCompare(String(a.work_date || "")));
  container.innerHTML = ordered.map((row) => {
    const totals = hoseTotals(row);
    const hoses = (row.hoses || []).map((hose, index) => {
      return `${index + 1}. ${hose.connection_type || "Conexion"} ${hose.connection_number || "S/N"} | ${normalizeNumber(hose.length).toFixed(1)} m | ${hose.hose_layers || "S/M"}`;
    }).join(" | ");
    return `
      <article class="kpi-history-row">
        <div class="history-main">
          <strong>${escapeHtml(row.work_date || "")} | ${escapeHtml(row.equipment_code || "")}</strong>
          <span>${escapeHtml(row.system || "")} | ${escapeHtml(row.location || "")}</span>
          <span>${escapeHtml(hoses || "Sin detalle de mangueras")}</span>
        </div>
        <div class="history-tags">
          <span>${escapeHtml(row.work_type || "Correctivo")}</span>
          <span>${escapeHtml(row.failure_reason || "Sin motivo")}</span>
          ${normalizeNumber(row.meter) > 0 ? `<span>H consulta ${normalizeNumber(row.meter).toFixed(1)}</span>` : ""}
          <span>${totals.count} pza</span>
          <span>${totals.meters.toFixed(1)} m</span>
          <span>${normalizeNumber(row.downtime_hours).toFixed(1)} h paro</span>
          <span>Mec: ${escapeHtml(row.mechanic || "")}</span>
        </div>
      </article>
    `;
  }).join("");
}

function validatePayload(payload) {
  const missing = [];
  const problems = [];
  const requireText = (field, label) => {
    if (!hasText(payload[field])) missing.push(label);
  };

  requireText("work_date", "fecha");
  requireText("equipment_code", "equipo");
  requireText("supervisor", "supervisor");
  requireText("mechanic", "mecanico");
  if (!currentMechanicName()) problems.push("Debes entrar con nombre de mecanico antes de guardar.");

  if (payload.kind === "horometro") {
    if (normalizeNumber(payload.hi) <= 0 && normalizeNumber(payload.hf) <= 0) {
      missing.push("HI o HF");
    }
    if (normalizeNumber(payload.hi) > 0 && normalizeNumber(payload.hf) > 0 && normalizeNumber(payload.hf) < normalizeNumber(payload.hi)) {
      problems.push("HF no puede ser menor que HI.");
    }
  }

  if (payload.kind === "manguera") {
    requireText("system", "sistema");
    requireText("location", "ubicacion");
    if (!Array.isArray(payload.hoses) || !payload.hoses.length) {
      missing.push("manguera con numero de conexion o longitud");
    }
  }

  if (payload.kind === "aceite" && (!Array.isArray(payload.oils) || !payload.oils.some((item) => normalizeNumber(item.liters) > 0))) {
    missing.push("aceite con litros");
  }

  if (payload.kind === "llanta" && (!Array.isArray(payload.tires) || payload.tires.length < 4)) {
    missing.push("al menos 4 llantas");
  }

  if (payload.kind === "refaccion" && (!Array.isArray(payload.parts) || !payload.parts.length)) {
    missing.push("refaccion para requisitar");
  }

  if (missing.length || problems.length) {
    alert([
      missing.length ? `Falta capturar: ${missing.join(", ")}.` : "",
      ...problems
    ].filter(Boolean).join("\n"));
    return false;
  }
  return true;
}

function setEditMode(form, row) {
  if (!form || !row) return;
  const submit = form.querySelector('button[type="submit"]');
  if (submit && !submit.dataset.defaultText) {
    submit.dataset.defaultText = submit.textContent;
  }
  let banner = form.querySelector(".edit-banner");
  if (!banner) {
    banner = document.createElement("div");
    banner.className = "edit-banner wide";
    banner.innerHTML = '<span></span><button class="secondary cancel-edit" type="button">Cancelar edicion</button>';
    const head = form.querySelector(".panel-head");
    if (head) head.insertAdjacentElement("afterend", banner);
    else form.prepend(banner);
    banner.querySelector(".cancel-edit").addEventListener("click", () => {
      clearEditMode(form, true);
    });
  }
  form.dataset.editingId = row.mobile_id;
  form.classList.add("is-editing");
  banner.classList.remove("hidden");
  banner.querySelector("span").textContent = `Editando ${row.capture_folio || row.mobile_id}`;
  if (submit) submit.textContent = `Actualizar ${kindLabel(row.kind).toLowerCase()}`;
}

function clearEditMode(form, reset = false) {
  if (!form) return;
  delete form.dataset.editingId;
  form.classList.remove("is-editing");
  const banner = form.querySelector(".edit-banner");
  if (banner) banner.classList.add("hidden");
  const submit = form.querySelector('button[type="submit"]');
  if (submit && submit.dataset.defaultText) {
    submit.textContent = submit.dataset.defaultText;
  }
  if (reset) resetFormForNew(form);
}

function clearEditModeForRecord(mobileId) {
  document.querySelectorAll("form[data-kind]").forEach((form) => {
    if (form.dataset.editingId === mobileId) clearEditMode(form, true);
  });
}

function titleFor(row) {
  if (row.kind === "horometro") return `${row.equipment_code} | HI ${row.hi || 0} HF ${row.hf || 0}`;
  if (row.kind === "llanta") return `${row.equipment_code} | Revision ${Array.isArray(row.tires) ? row.tires.length : 0} llantas`;
  if (row.kind === "manguera") return `${row.equipment_code} | ${row.hoses ? row.hoses.length : 0} manguera(s)`;
  if (row.kind === "aceite") {
    const total = (row.oils || []).reduce((sum, item) => sum + normalizeNumber(item.liters), 0);
    return `${row.equipment_code} | ${row.oils ? row.oils.length : 0} aceite(s) | ${total} L`;
  }
  return `${row.equipment_code} | ${row.parts ? row.parts.length : 0} partida(s) requisicion`;
}

function detailFor(row) {
  const mechanic = row.mechanic ? `Mec: ${row.mechanic} | ` : "";
  if (row.kind === "horometro") return `${mechanic}${row.work_date} | ${row.shift || ""} | ${row.component || ""} | ${row.status || ""} | ${row.details || ""}`;
  if (row.kind === "llanta") {
    const tires = (row.tires || []).map((item) => `${item.position}: ${item.tire_code || "S/C"} ${item.pressure || 0} PSI ${item.tread || 0} mm ${item.condition || ""}`);
    return `${mechanic}${row.work_date} | ${tires.join(" | ")}`;
  }
  if (row.kind === "manguera") {
    const hoses = (row.hoses || []).map((item, index) => {
      return `${index + 1}. ${item.connection_type || "Conexion"} ${item.connection_number || "S/N"} | ${item.length || 0} m | ${item.hose_layers || "Malla S/D"}`;
    });
    const meter = normalizeNumber(row.meter) > 0 ? `H consulta ${normalizeNumber(row.meter).toFixed(1)} | ` : "";
    return `${mechanic}${row.work_date} | ${meter}${row.work_type || ""} | ${row.failure_reason || ""} | ${row.system || ""} | ${row.location || ""} | ${normalizeNumber(row.downtime_hours).toFixed(1)} h paro | ${hoses.join(" | ")} | ${row.details || ""}`;
  }
  if (row.kind === "aceite") {
    const oils = (row.oils || []).map((item) => `${item.lubricant} ${item.liters || 0} L ${item.component || ""}`);
    return `${mechanic}${row.work_date} | ${oils.join(" | ")} | ${row.details || ""}`;
  }
  const parts = (row.parts || []).map((item) => `${item.part_number || "S/N"} ${item.quantity || 0} ${item.unit || "PZA"} ${item.description || ""}`);
  return `${mechanic}${row.work_date} | ${row.priority || ""} | ${parts.join(" | ")} | ${row.details || ""}`;
}

function renderQueue() {
  const rows = queue();
  const list = $("queueList");
  list.innerHTML = "";
  if (!rows.length) {
    list.innerHTML = '<div class="empty">Sin registros pendientes.</div>';
    updateHeader();
    renderSent();
    renderHoseKpi();
    return;
  }
  for (const row of rows) {
    const card = document.createElement("article");
    card.className = `queue-card ${row.kind}`;
    const photoCount = Array.isArray(row.photos) ? row.photos.length : (row.photo ? 1 : 0);
    const status = row.sync_status || "Pendiente";
    const attempt = row.last_sync_attempt ? ` | Ultimo intento: ${formatDateTime(row.last_sync_attempt)}` : "";
    card.innerHTML = `
      <div class="queue-title">
        <span>${escapeHtml(titleFor(row))}</span>
        <span>${escapeHtml(kindLabel(row.kind))}</span>
      </div>
      <div class="queue-meta">
        <span class="folio-pill">${escapeHtml(row.capture_folio || row.mobile_id)}</span>
        <span class="status-badge ${statusClass(status)}">${escapeHtml(status)}</span>
      </div>
      <div class="queue-detail">${escapeHtml(detailFor(row))}${photoCount ? ` | Foto(s): ${photoCount}` : ""}${attempt}${row.last_error ? ` | Error: ${escapeHtml(row.last_error)}` : ""}</div>
      <div class="queue-actions">
        <button class="secondary" type="button" data-edit="${row.mobile_id}">Editar</button>
        <button type="button" data-copy="${row.mobile_id}">Duplicar</button>
        <button class="danger" type="button" data-delete="${row.mobile_id}">Eliminar</button>
      </div>
    `;
    list.appendChild(card);
  }
  list.querySelectorAll("[data-delete]").forEach((button) => {
    button.addEventListener("click", async () => {
      const row = queue().find((item) => item.mobile_id === button.dataset.delete);
      const label = row?.capture_folio || row?.mobile_id || "esta captura";
      if (!confirm(`Eliminar ${label} de pendientes?`)) return;
      clearEditModeForRecord(button.dataset.delete);
      await deletePendingRecord(button.dataset.delete);
      renderQueue();
    });
  });
  list.querySelectorAll("[data-edit]").forEach((button) => {
    button.addEventListener("click", () => editPendingRecord(button.dataset.edit));
  });
  list.querySelectorAll("[data-copy]").forEach((button) => {
    button.addEventListener("click", async () => {
      const source = queue().find((row) => row.mobile_id === button.dataset.copy);
      if (!source) return;
      const copy = {
        ...source,
        mobile_id: `${source.kind}-${Date.now()}-${Math.random().toString(16).slice(2)}`,
        capture_folio: await nextFolio(source.kind),
        created_at: new Date().toISOString(),
        sync_status: "Pendiente",
        last_error: "",
        last_sync_attempt: "",
        synced_at: "",
        cloud_capture_id: "",
        desktop_imported: false,
        desktop_imported_at: ""
      };
      await savePendingRecord(copy);
      renderQueue();
    });
  });
  updateHeader();
  renderSent();
  renderHoseKpi();
}

function editPendingRecord(mobileId) {
  const source = queue().find((row) => row.mobile_id === mobileId);
  if (!source) return;
  const viewId = viewForKind(source.kind);
  if (!$(viewId)) {
    alert("Esta captura pertenece a un modulo que ya no esta activo en la APK.");
    return;
  }
  const form = document.querySelector(`form[data-kind="${source.kind}"]`);
  if (!form) {
    alert("No se encontro el formulario para editar esta captura.");
    return;
  }
  showView(viewId);
  resetFormForNew(form);
  fillFormFromRow(source);
  setEditMode(form, source);
  window.scrollTo({ top: 0, behavior: "smooth" });
}

function renderSent() {
  const list = $("sentList");
  if (!list) return;
  list.innerHTML = "";
  if (!sentRows.length) {
    list.innerHTML = '<div class="empty">Sin registros enviados desde esta app.</div>';
    updateHeader();
    return;
  }
  for (const row of sentRows.slice(0, 20)) {
    const card = document.createElement("article");
    card.className = `queue-card ${row.kind || ""}`;
    const state = row.desktop_imported ? "Importada en PC" : (row.sync_status || "En nube");
    card.innerHTML = `
      <div class="queue-title">
        <span>${escapeHtml(titleFor(row))}</span>
        <span>${escapeHtml(kindLabel(row.kind))}</span>
      </div>
      <div class="queue-meta">
        <span class="folio-pill">${escapeHtml(row.capture_folio || row.mobile_id)}</span>
        <span class="status-badge ${statusClass(state)}">${escapeHtml(state)}</span>
      </div>
      <div class="queue-detail">${escapeHtml(detailFor(row))}${row.synced_at ? ` | Enviado: ${formatDateTime(row.synced_at)}` : ""}</div>
    `;
    list.appendChild(card);
  }
  updateHeader();
  renderHoseKpi();
}

function demoHoseRow() {
  return {
    kind: "manguera",
    mobile_id: `demo-manguera-${Date.now()}`,
    created_at: new Date().toISOString(),
    work_date: today(),
    equipment_code: "ST-36",
    system: "Hidraulico implementos",
    work_type: "Correctivo",
    failure_reason: "Fuga",
    meter: 8921.0,
    downtime_hours: 1.5,
    location: "Cilindro de levante lado derecho",
    supervisor: "SUPERVISOR",
    mechanic: currentMechanicName() || "MECANICO",
    hoses: [
      { connection_type: "JIC hembra", connection_number: "3/4 JIC #12", length: 1.8, hose_layers: "4 mallas" },
      { connection_type: "ORFS hembra", connection_number: "M22", length: 1.2, hose_layers: "2 mallas" }
    ],
    details: "Se registran mangueras cambiadas en la misma ubicacion del equipo.",
    photo: ""
  };
}

function demoTireRow() {
  return {
    kind: "llanta",
    mobile_id: `demo-llanta-${Date.now()}`,
    created_at: new Date().toISOString(),
    work_date: today(),
    equipment_code: "ST-36",
    mechanic: currentMechanicName() || "MECANICO",
    tires: [
      { position: "Del. Izq.", tire_code: "LL-ST36-01", pressure: 95, tread: 38, condition: "OK", action: "Seguimiento" },
      { position: "Del. Der.", tire_code: "LL-ST36-02", pressure: 94, tread: 36, condition: "OK", action: "Seguimiento" },
      { position: "Tras. Izq.", tire_code: "LL-ST36-03", pressure: 92, tread: 28, condition: "Proxima", action: "Rotar" },
      { position: "Tras. Der.", tire_code: "LL-ST36-04", pressure: 93, tread: 34, condition: "OK", action: "Seguimiento" },
      { position: "Int. Izq.", tire_code: "LL-ST36-05", pressure: 90, tread: 26, condition: "Proxima", action: "Reparar" },
      { position: "Int. Der.", tire_code: "LL-ST36-06", pressure: 91, tread: 32, condition: "OK", action: "Seguimiento" }
    ],
    details: "Revision completa por equipo."
  };
}

function demoOilRow() {
  return {
    kind: "aceite",
    mobile_id: `demo-aceite-${Date.now()}`,
    created_at: new Date().toISOString(),
    work_date: today(),
    equipment_code: "ST-36",
    mechanic: currentMechanicName() || "MECANICO",
    oils: [
      { lubricant: "Motor 15W40", liters: 5, component: "Motor", reason: "Relleno operativo" },
      { lubricant: "HCO ISO 68", liters: 12, component: "Hidraulico", reason: "Fuga corregida" },
      { lubricant: "ALMO", liters: 2, component: "Lubricador", reason: "Servicio preventivo" }
    ],
    details: "Consumo capturado en una sola revision del equipo."
  };
}

function demoPartRow() {
  return {
    kind: "refaccion",
    mobile_id: `demo-refaccion-${Date.now()}`,
    created_at: new Date().toISOString(),
    work_date: today(),
    equipment_code: "ST-36",
    mechanic: currentMechanicName() || "MECANICO",
    priority: "Alta",
    area: "Mantenimiento",
    parts: [
      { part_number: "P550935", quantity: 1, unit: "PZA", description: "Filtro de aceite motor" },
      { part_number: "P551808", quantity: 2, unit: "PZA", description: "Filtro hidraulico" },
      { part_number: "MANG-3/4-5000PSI", quantity: 1, unit: "PZA", description: "Manguera hidraulica 4 mallas" }
    ],
    details: "Partidas para requisicion por equipo."
  };
}

function fillFormFromRow(row) {
  const form = document.querySelector(`form[data-kind="${row.kind}"]`);
  if (!form) return;
  Object.entries(row).forEach(([key, value]) => {
    const field = form.elements[key];
    if (field && typeof field.value !== "undefined" && !Array.isArray(value)) field.value = value;
  });
  if (row.kind === "llanta") {
    row.tires.forEach((item, idx) => {
      const index = idx + 1;
      fillNamedFields(form, {
        [`tire_${index}_position`]: item.position,
        [`tire_${index}_code`]: item.tire_code,
        [`tire_${index}_pressure`]: item.pressure,
        [`tire_${index}_tread`]: item.tread,
        [`tire_${index}_condition`]: item.condition,
        [`tire_${index}_action`]: item.action
      });
    });
  }
  if (row.kind === "manguera") {
    if ($("hoseKpiEquipment") && row.equipment_code) $("hoseKpiEquipment").value = row.equipment_code;
    resetHoseRows();
    (row.hoses || []).forEach((item, idx) => {
      if (idx > 0) addHoseRow(item);
      const index = idx + 1;
      fillNamedFields(form, {
        [`hose_${index}_connection_type`]: item.connection_type,
        [`hose_${index}_connection_number`]: item.connection_number,
        [`hose_${index}_length`]: item.length,
        [`hose_${index}_layers`]: item.hose_layers
      });
    });
  }
  if (row.kind === "aceite") {
    resetOilRows();
    row.oils.forEach((item, idx) => {
      if (idx > 0) addOilRow(item);
      const index = idx + 1;
      fillNamedFields(form, {
        [`oil_${index}_lubricant`]: item.lubricant,
        [`oil_${index}_liters`]: item.liters,
        [`oil_${index}_component`]: item.component,
        [`oil_${index}_reason`]: item.reason
      });
    });
  }
  if (row.kind === "refaccion") {
    row.parts.forEach((item, idx) => {
      const index = idx + 1;
      fillNamedFields(form, {
        [`part_${index}_number`]: item.part_number,
        [`part_${index}_quantity`]: item.quantity,
        [`part_${index}_unit`]: item.unit,
        [`part_${index}_description`]: item.description
      });
    });
  }
  applyMechanicNameToApp();
}

async function applyDemoParams() {
  const params = new URLSearchParams(window.location.search);
  const searchValue = params.get("partq");
  if (searchValue) {
    const search = document.getElementById("partLookupSearch");
    if (search) search.value = searchValue;
  }
  const demo = params.get("demo");
  const demoRows = {
    manguera: demoHoseRow,
    llantas: demoTireRow,
    aceites: demoOilRow,
    refacciones: demoPartRow,
    multi: () => [demoTireRow(), demoOilRow(), demoPartRow(), demoHoseRow()]
  };
  if (!demoRows[demo]) return params;
  const result = demoRows[demo]();
  const rows = Array.isArray(result) ? result : [result];
  for (const row of rows) {
    if (!row.capture_folio) row.capture_folio = await nextFolio(row.kind);
    row.sync_status = row.sync_status || "Pendiente";
    await savePendingRecord(row);
  }
  rows.forEach(fillFormFromRow);
  return params;
}

async function saveForm(event) {
  try {
  event.preventDefault();
  const form = event.currentTarget;
  const editingId = form.dataset.editingId || "";
  const existing = editingId ? queue().find((row) => row.mobile_id === editingId) : null;
  const payload = formData(form);
  const mechanicName = currentMechanicName();
  if (!mechanicName) {
    alert("Captura el nombre del mecanico para entrar.");
    openMechanicGate();
    return;
  }
  payload.kind = form.dataset.kind;
  payload.mechanic = mechanicName;
  payload.user_name = mechanicName;
  if (!validatePayload(payload)) {
    return;
  }
  payload.mobile_id = existing?.mobile_id || `${payload.kind}-${Date.now()}-${Math.random().toString(16).slice(2)}`;
  payload.capture_folio = existing?.capture_folio || await nextFolio(payload.kind);
  payload.created_at = existing?.created_at || new Date().toISOString();
  payload.updated_at = existing ? new Date().toISOString() : "";
  payload.sync_status = "Pendiente";
  payload.last_error = "";
  payload.last_sync_attempt = "";
  payload.synced_at = "";
  payload.cloud_capture_id = "";
  payload.desktop_imported = false;
  payload.desktop_imported_at = "";
  const photoInput = form.querySelector('input[type="file"]');
  const newPhotos = await readPhotos(photoInput);
  const existingPhotos = Array.isArray(existing?.photos) ? existing.photos : [];
  payload.photos = newPhotos.length ? [...existingPhotos, ...newPhotos] : existingPhotos;
  await savePendingRecord(payload);
  clearEditMode(form);
  resetFormForNew(form);
  renderQueue();
  showView("queueView");
  } catch (e) {
    console.error("Error al guardar:", e);
    alert("Error al guardar: " + (e.message || "Desconocido"));
  }
}

function showView(viewId) {
  document.body.dataset.view = viewId;
  document.querySelectorAll(".view").forEach((view) => {
    view.classList.toggle("hidden", view.id !== viewId);
  });
  document.querySelectorAll(".tab").forEach((button) => {
    button.classList.toggle("active", button.dataset.view === viewId);
  });
  updateHeader();
  if (viewId === "hosesView") {
    const formEquipment = document.querySelector('#hosesView .equipment-select')?.value || "";
    if ($("hoseKpiEquipment") && formEquipment) $("hoseKpiEquipment").value = formEquipment;
    renderHoseKpi();
  }
  if (viewId === "partsView") renderPartLookup();
  window.scrollTo({ top: 0, behavior: "smooth" });
}

function setupExitConfirmation() {
  window.addEventListener("beforeunload", (event) => {
    event.preventDefault();
    event.returnValue = "Deseas salir de la app?";
  });
  const appPlugin = window.Capacitor?.Plugins?.App;
  if (!appPlugin?.addListener) return;
  appPlugin.addListener("backButton", ({ canGoBack }) => {
    if (canGoBack && window.history.length > 1) {
      window.history.back();
      return;
    }
    if (confirm("Deseas salir de la app?")) {
      appPlugin.exitApp();
    }
  });
}

function syncSummary(rows) {
  const counts = rows.reduce((acc, row) => {
    acc[row.kind] = (acc[row.kind] || 0) + 1;
    return acc;
  }, {});
  return [
    "Se enviaran a la nube:",
    `Horometros: ${counts.horometro || 0}`,
    `Mangueras: ${counts.manguera || 0}`,
    `Aceites: ${counts.aceite || 0}`,
    `Otros pendientes anteriores: ${(counts.llanta || 0) + (counts.refaccion || 0)}`
  ].join("\n");
}

function recordSyncErrorMessage(error) {
  const detail = error && error.message ? `\n\nDetalle: ${error.message}` : "";
  return `No se pudo sincronizar con la nube. Los registros siguen guardados como pendientes en el APK.${detail}`;
}

async function syncPending() {
  const rows = queue();
  if (!rows.length) {
    alert("No hay registros pendientes.");
    return;
  }
  if (!normalizeBaseUrl($("serverUrl")?.value || cloudConfig.cloudUrl)) {
    alert("No hay URL de nube configurada en la app.");
    return;
  }
  if (!confirm(syncSummary(rows))) return;
  $("syncBtn").disabled = true;
  $("syncBtn").textContent = "Enviando";
  try {
    for (const row of rows) {
      row.sync_status = "Enviando";
      row.last_error = "";
      row.last_sync_attempt = new Date().toISOString();
      await put("records", row);
    }
    renderQueue();
    const response = await fetch(apiUrl("/api/sync"), {
      method: "POST",
      headers: apiHeaders(true),
      body: JSON.stringify({
        device: navigator.userAgent,
        user: currentMechanicName(),
        records: rows
      })
    });
    const contentType = response.headers.get("content-type") || "";
    const result = contentType.includes("application/json") ? await response.json() : { detail: await response.text() };
    if (!response.ok) throw new Error(result?.detail || result?.error || "No se pudo sincronizar.");
    let stored = 0;
    for (const item of result.results || []) {
      const record = rows.find((row) => row.mobile_id === item.mobile_id);
      if (!record) continue;
      if (item.stored || item.created || item.capture_id) {
        record.sync_status = item.desktop_imported ? "Importada PC" : "En nube";
        record.synced_at = new Date().toISOString();
        record.cloud_capture_id = item.capture_id || "";
        record.desktop_imported = Boolean(item.desktop_imported);
        record.desktop_imported_at = item.desktop_imported_at || "";
        await saveSentRecord(record);
        await deletePendingRecord(record.mobile_id);
        stored += 1;
      } else if (item.error) {
        record.sync_status = "Error";
        record.last_error = item.error;
        record.last_sync_attempt = new Date().toISOString();
        await put("records", record);
      }
    }
    await loadRowsFromDb();
    renderQueue();
    await refreshSentStatuses(false);
    alert(`${stored} registro(s) alojado(s) en la nube.`);
  } catch (error) {
    for (const row of rows) {
      row.sync_status = "Error";
      row.last_error = "No se pudo alojar en la nube.";
      row.last_sync_attempt = new Date().toISOString();
      await put("records", row);
    }
    await loadRowsFromDb();
    renderQueue();
    alert(recordSyncErrorMessage(error));
  } finally {
    $("syncBtn").disabled = false;
    $("syncBtn").textContent = "Sincronizar";
    updateHeader();
  }
}

async function refreshSentStatuses(showAlert = true) {
  if (!sentRows.length || !normalizeBaseUrl($("serverUrl")?.value || cloudConfig.cloudUrl)) {
    if (showAlert) alert("No hay registros enviados para consultar.");
    return;
  }
  try {
    const response = await fetch(apiUrl("/api/mobile/status"), {
      method: "POST",
      headers: apiHeaders(true),
      body: JSON.stringify({ mobile_ids: sentRows.map((row) => row.mobile_id) })
    });
    const result = await response.json();
    if (!response.ok) throw new Error(result.detail || result.error || "No se pudo consultar el estado.");
    const statuses = new Map((result.statuses || []).map((item) => [item.mobile_id, item]));
    for (const row of sentRows) {
      const status = statuses.get(row.mobile_id);
      if (!status) continue;
      row.desktop_imported = Boolean(status.desktop_imported);
      row.desktop_imported_at = status.desktop_imported_at || row.desktop_imported_at || "";
      row.cloud_capture_id = status.capture_id || row.cloud_capture_id || "";
      row.sync_status = row.desktop_imported ? "Importada PC" : (status.uploaded ? "En nube" : "No encontrada");
      await put("sent_records", row);
    }
    await loadRowsFromDb();
    renderSent();
    if (showAlert) alert("Estado actualizado.");
  } catch (error) {
    if (showAlert) alert(recordSyncErrorMessage(error));
  }
}

async function init() {
  db = await openDb();
  document.body.dataset.view = "metersView";
  await loadCloudConfig();
  await loadRowsFromDb();
  await loadPartCatalog();
  fillEquipmentSelects();
  initDates();
  initHoseKpiFilters();
  setupMechanicAccess();
  const params = await applyDemoParams();
  document.querySelectorAll(".tab").forEach((button) => {
    button.addEventListener("click", () => showView(button.dataset.view));
  });
  document.querySelectorAll("form[data-kind]").forEach((form) => {
    form.addEventListener("submit", saveForm);
  });
  setupDynamicRows();
  setupHoseKpiEvents();
  setupExitConfirmation();
  document.getElementById("partLookupSearch")?.addEventListener("input", renderPartLookup);
  document.querySelector('#partsView .equipment-select')?.addEventListener("change", renderPartLookup);
  $("syncBtn").addEventListener("click", syncPending);
  $("refreshSentBtn")?.addEventListener("click", () => refreshSentStatuses(true));
  if ("serviceWorker" in navigator) {
    navigator.serviceWorker.register("./sw.js").catch(err => console.error("SW registration failed:", err));
  }
  renderPartLookup();
  renderQueue();
  renderHoseKpi();
  const requestedView = params.get("view");
  if (requestedView && $(requestedView)) {
    showView(requestedView);
  }
}

init().catch((error) => {
  console.error(error);
  alert("No se pudo iniciar la app movil.");
});

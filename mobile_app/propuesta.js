const STORAGE_KEY = "mga_campo_demo_queue";
const equipment = [
  { code: "ST-36", name: "Scooptram R1300" },
  { code: "ST-039", name: "Scooptram ST1030" },
  { code: "JA-007", name: "Jumbo anclador" },
  { code: "JL-025", name: "Jumbo lineal" },
  { code: "RET-009", name: "Retroexcavadora 416E" },
  { code: "CBP-001", name: "Camion bajo perfil" }
];
let partCatalog = [];
let hoseRowCounter = 1;
let oilRowCounter = 1;

const $ = (id) => document.getElementById(id);

function today() {
  return new Date().toISOString().slice(0, 10);
}

function queue() {
  try {
    return JSON.parse(localStorage.getItem(STORAGE_KEY) || "[]");
  } catch (_error) {
    return [];
  }
}

function saveQueue(rows) {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(rows));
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

function activeEquipment() {
  const visible = document.querySelector(".view:not(.hidden)");
  const select = visible && visible.querySelector(".equipment-select");
  return select ? select.value : equipment[0].code;
}

function updateHeader() {
  const rows = queue();
  const photos = rows.reduce((sum, row) => sum + (row.photo ? 1 : 0), 0);
  $("selectedEco").textContent = activeEquipment();
  $("pendingTotal").textContent = String(rows.length);
  $("photoTotal").textContent = String(photos);
  $("statusLine").textContent = rows.length ? `Offline | ${rows.length} pendiente(s)` : "Offline listo";
  $("queueBreakdown").textContent = `${rows.length} registro(s)`;
}

function fillEquipmentSelects() {
  document.querySelectorAll(".equipment-select").forEach((select) => {
    select.innerHTML = equipment
      .map((item) => `<option value="${item.code}">${item.code} - ${item.name}</option>`)
      .join("");
    select.addEventListener("change", updateHeader);
  });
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
      <label>Lubricante<select name="oil_${index}_lubricant"><option>Motor 15W40</option><option>HCO ISO 68</option><option>SAE 30</option><option>SAE 50</option><option>85W140</option><option>Refrigerante</option></select></label>
      <label>Litros<input name="oil_${index}_liters" type="number" inputmode="decimal" step="0.1" placeholder="5"></label>
      <label>Componente<input name="oil_${index}_component" placeholder="Motor"></label>
      <label>Motivo<select name="oil_${index}_reason"><option>Relleno operativo</option><option>Servicio preventivo</option><option>Fuga corregida</option><option>Cambio componente</option></select></label>
      ${removable ? '<button class="mini-danger remove-row" type="button">Quitar</button>' : ""}
    </div>
  `;
}

function fillNamedFields(form, fields) {
  Object.entries(fields).forEach(([key, value]) => {
    if (form.elements[key]) form.elements[key].value = value;
  });
}

function addHoseRow(values = {}) {
  hoseRowCounter += 1;
  const index = hoseRowCounter;
  $("hoseRows").insertAdjacentHTML("beforeend", hoseRowHtml(index));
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
  $("oilRows").insertAdjacentHTML("beforeend", oilRowHtml(index));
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

function setupDynamicRows() {
  $("addHoseBtn")?.addEventListener("click", () => addHoseRow());
  $("addOilBtn")?.addEventListener("click", () => addOilRow());
  document.addEventListener("click", (event) => {
    if (!event.target.classList.contains("remove-row")) return;
    event.target.closest(".repeat-row")?.remove();
  });
}

function readPhoto(input) {
  return new Promise((resolve) => {
    const file = input && input.files && input.files[0];
    if (!file) {
      resolve("");
      return;
    }
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result || ""));
    reader.onerror = () => resolve("");
    reader.readAsDataURL(file);
  });
}

function formData(form) {
  const data = {};
  new FormData(form).forEach((value, key) => {
    if (value instanceof File) return;
    data[key] = value;
  });
  for (const key of ["hi", "hf", "mp_hours", "mc_hours", "pressure", "tread", "liters", "quantity", "length"]) {
    if (key in data) data[key] = normalizeNumber(data[key]);
  }
  if (form.dataset.kind === "llanta") data.tires = collectTires(data);
  if (form.dataset.kind === "manguera") data.hoses = collectHoses(data);
  if (form.dataset.kind === "aceite") data.oils = collectOils(data);
  if (form.dataset.kind === "refaccion") data.parts = collectParts(data);
  return data;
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
  if (row.kind === "horometro") return `${row.work_date} | ${row.shift || ""} | ${row.component || ""} | ${row.status || ""} | ${row.details || ""}`;
  if (row.kind === "llanta") {
    const tires = (row.tires || []).map((item) => `${item.position}: ${item.tire_code || "S/C"} ${item.pressure || 0} PSI ${item.tread || 0} mm ${item.condition || ""}`);
    return `${row.work_date} | ${tires.join(" | ")}`;
  }
  if (row.kind === "manguera") {
    const hoses = (row.hoses || []).map((item, index) => {
      return `${index + 1}. ${item.connection_type || "Conexion"} ${item.connection_number || "S/N"} | ${item.length || 0} m | ${item.hose_layers || "Malla S/D"}`;
    });
    return `${row.work_date} | ${row.system || ""} | ${row.location || ""} | ${hoses.join(" | ")} | ${row.details || ""}`;
  }
  if (row.kind === "aceite") {
    const oils = (row.oils || []).map((item) => `${item.lubricant} ${item.liters || 0} L ${item.component || ""}`);
    return `${row.work_date} | ${oils.join(" | ")} | ${row.details || ""}`;
  }
  const parts = (row.parts || []).map((item) => `${item.part_number || "S/N"} ${item.quantity || 0} ${item.unit || "PZA"} ${item.description || ""}`);
  return `${row.work_date} | ${row.priority || ""} | ${parts.join(" | ")} | ${row.details || ""}`;
}

function renderQueue() {
  const rows = queue();
  const list = $("queueList");
  list.innerHTML = "";
  if (!rows.length) {
    list.innerHTML = '<div class="empty">Sin registros pendientes.</div>';
    updateHeader();
    return;
  }
  for (const row of rows.slice().reverse()) {
    const card = document.createElement("article");
    card.className = `queue-card ${row.kind}`;
    card.innerHTML = `
      <div class="queue-title">
        <span>${escapeHtml(titleFor(row))}</span>
        <span>${escapeHtml(row.kind)}</span>
      </div>
      <div class="queue-detail">${escapeHtml(detailFor(row))}${row.photo ? " | Foto: si" : ""}</div>
      <div class="queue-actions">
        <button type="button" data-copy="${row.mobile_id}">Duplicar</button>
        <button class="danger" type="button" data-delete="${row.mobile_id}">Eliminar</button>
      </div>
    `;
    list.appendChild(card);
  }
  list.querySelectorAll("[data-delete]").forEach((button) => {
    button.addEventListener("click", () => {
      saveQueue(queue().filter((row) => row.mobile_id !== button.dataset.delete));
      renderQueue();
    });
  });
  list.querySelectorAll("[data-copy]").forEach((button) => {
    button.addEventListener("click", () => {
      const source = queue().find((row) => row.mobile_id === button.dataset.copy);
      if (!source) return;
      const rows = queue();
      rows.push({ ...source, mobile_id: `${Date.now()}-${Math.random().toString(16).slice(2)}`, created_at: new Date().toISOString() });
      saveQueue(rows);
      renderQueue();
    });
  });
  updateHeader();
}

function demoHoseRow() {
  return {
    kind: "manguera",
    mobile_id: `demo-manguera-${Date.now()}`,
    created_at: new Date().toISOString(),
    work_date: today(),
    equipment_code: "ST-36",
    system: "Hidraulico implementos",
    location: "Cilindro de levante lado derecho",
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
    oils: [
      { lubricant: "Motor 15W40", liters: 5, component: "Motor", reason: "Relleno operativo" },
      { lubricant: "HCO ISO 68", liters: 12, component: "Hidraulico", reason: "Fuga corregida" },
      { lubricant: "85W140", liters: 2, component: "Diferencial", reason: "Servicio preventivo" }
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
}

function applyDemoParams() {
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
  const row = rows[0];
  saveQueue([row]);
  if (Array.isArray(result)) saveQueue(result);
  rows.forEach(fillFormFromRow);
  return params;
}

async function saveForm(event) {
  event.preventDefault();
  const form = event.currentTarget;
  const payload = formData(form);
  payload.kind = form.dataset.kind;
  payload.mobile_id = `${payload.kind}-${Date.now()}-${Math.random().toString(16).slice(2)}`;
  payload.created_at = new Date().toISOString();
  const photoInput = form.querySelector('input[type="file"]');
  payload.photo = await readPhoto(photoInput);
  const rows = queue();
  rows.push(payload);
  saveQueue(rows);
  form.reset();
  resetDynamicRows();
  form.querySelectorAll('input[type="date"]').forEach((input) => {
    input.value = today();
  });
  if (photoInput) photoInput.value = "";
  renderQueue();
  showView("queueView");
}

function showView(viewId) {
  document.querySelectorAll(".view").forEach((view) => {
    view.classList.toggle("hidden", view.id !== viewId);
  });
  document.querySelectorAll(".tab").forEach((button) => {
    button.classList.toggle("active", button.dataset.view === viewId);
  });
  updateHeader();
  if (viewId === "partsView") renderPartLookup();
  window.scrollTo({ top: 0, behavior: "smooth" });
}

function syncDemo() {
  const rows = queue();
  if (!rows.length) {
    alert("No hay registros pendientes.");
    return;
  }
  const counts = rows.reduce((acc, row) => {
    acc[row.kind] = (acc[row.kind] || 0) + 1;
    return acc;
  }, {});
  alert(`Paquete listo para Render:\nHorometros: ${counts.horometro || 0}\nLlantas: ${counts.llanta || 0}\nMangueras: ${counts.manguera || 0}\nAceites: ${counts.aceite || 0}\nRefacciones: ${counts.refaccion || 0}`);
}

function init() {
  fillEquipmentSelects();
  initDates();
  setupDynamicRows();
  const params = applyDemoParams();
  document.querySelectorAll(".tab").forEach((button) => {
    button.addEventListener("click", () => showView(button.dataset.view));
  });
  document.querySelectorAll("form[data-kind]").forEach((form) => {
    form.addEventListener("submit", saveForm);
  });
  document.getElementById("partLookupSearch")?.addEventListener("input", renderPartLookup);
  document.querySelector('#partsView .equipment-select')?.addEventListener("change", renderPartLookup);
  $("syncBtn").addEventListener("click", syncDemo);
  loadPartCatalog().then(() => {
    renderPartLookup();
    renderQueue();
    const requestedView = params.get("view");
    if (requestedView && $(requestedView)) {
      showView(requestedView);
    }
  });
}

init();

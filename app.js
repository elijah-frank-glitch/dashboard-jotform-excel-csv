const STORAGE_KEY = "jotform-dashboard-records-v1";
const LAST_UPDATE_KEY = "jotform-dashboard-last-update-v1";
const BASE_FILE = "datos_prueba-1.xlsx";

const headers = [
  "Submission Date",
  "Nombres",
  "Apellidos",
  "¿A qué BOX perteneció durante el taller?",
  "Ingrese el código generado que dirige hacia su asistente de IA",
  "Terms and Conditions",
  "Número de Cédula",
];

const labels = {
  "Submission Date": "Fecha",
  Nombres: "Nombres",
  Apellidos: "Apellidos",
  "¿A qué BOX perteneció durante el taller?": "BOX",
  "Ingrese el código generado que dirige hacia su asistente de IA": "Código IA",
  "Terms and Conditions": "Términos",
  "Número de Cédula": "Cédula",
};

const cedulaKey = "Número de Cédula";
const boxKey = "¿A qué BOX perteneció durante el taller?";
const codeKey = "Ingrese el código generado que dirige hacia su asistente de IA";
const termsKey = "Terms and Conditions";

const state = {
  records: [],
  query: "",
  box: "",
  lastModifiedAt: localStorage.getItem(LAST_UPDATE_KEY) || "",
};

const elements = {
  fileInput: document.querySelector("#fileInput"),
  exportCsvBtn: document.querySelector("#exportCsvBtn"),
  exportXlsxBtn: document.querySelector("#exportXlsxBtn"),
  resetBtn: document.querySelector("#resetBtn"),
  clearDataBtn: document.querySelector("#clearDataBtn"),
  statusText: document.querySelector("#statusText"),
  lastModifiedText: document.querySelector("#lastModifiedText"),
  totalMetric: document.querySelector("#totalMetric"),
  boxMetric: document.querySelector("#boxMetric"),
  codeMetric: document.querySelector("#codeMetric"),
  missingMetric: document.querySelector("#missingMetric"),
  chartCount: document.querySelector("#chartCount"),
  boxChart: document.querySelector("#boxChart"),
  qualityScore: document.querySelector("#qualityScore"),
  uniqueCedulas: document.querySelector("#uniqueCedulas"),
  termsAccepted: document.querySelector("#termsAccepted"),
  duplicateCodes: document.querySelector("#duplicateCodes"),
  visibleCount: document.querySelector("#visibleCount"),
  searchInput: document.querySelector("#searchInput"),
  boxFilter: document.querySelector("#boxFilter"),
  addRowBtn: document.querySelector("#addRowBtn"),
  tableHead: document.querySelector("#tableHead"),
  tableBody: document.querySelector("#tableBody"),
};

function cleanValue(value) {
  if (value === null || value === undefined) return "";
  return String(value).trim();
}

function normalizeBox(value) {
  const text = cleanValue(value);
  if (!text) return "Sin BOX";
  const match = text.match(/\d+/);
  return match ? `BOX ${match[0]}` : text;
}

function hasValidCode(value) {
  const text = cleanValue(value);
  return text !== "" && text !== "0";
}

function hasDeliverable(record) {
  return normalizeBox(record[boxKey]) !== "BOX 0" && hasValidCode(record[codeKey]);
}

function applyBusinessRules(record) {
  record[termsKey] = hasDeliverable(record) ? "Aceptado" : "No Aceptado";
  return record;
}

function normalizeRecord(record) {
  const output = {};
  headers.forEach((header) => {
    output[header] = cleanValue(record[header]);
  });
  output.__updatedAt = record.__updatedAt || new Date().toISOString();
  return applyBusinessRules(output);
}

function saveRecords() {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(state.records));
}

function formatTimestamp(date = new Date()) {
  return date.toLocaleString("es-EC", {
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
    hour: "2-digit",
    minute: "2-digit",
    second: "2-digit",
  });
}

function markModified() {
  state.lastModifiedAt = formatTimestamp();
  localStorage.setItem(LAST_UPDATE_KEY, state.lastModifiedAt);
  renderLastModified();
}

function renderLastModified() {
  elements.lastModifiedText.textContent = state.lastModifiedAt
    ? `Última modificación: ${state.lastModifiedAt}`
    : "Última modificación: sin cambios registrados";
}

function setStatus(message) {
  elements.statusText.textContent = message;
}

function mergeRecords(incoming) {
  const current = new Map();
  state.records.forEach((record) => current.set(cleanValue(record[cedulaKey]), record));

  let inserted = 0;
  let updated = 0;
  incoming.map(normalizeRecord).forEach((record) => {
    const cedula = cleanValue(record[cedulaKey]);
    if (!cedula) return;
    if (current.has(cedula)) updated += 1;
    else inserted += 1;
    current.set(cedula, applyBusinessRules({ ...record, __updatedAt: new Date().toISOString() }));
  });

  state.records = Array.from(current.values()).sort((a, b) =>
    cleanValue(a[cedulaKey]).localeCompare(cleanValue(b[cedulaKey]), "es", { numeric: true })
  );
  saveRecords();
  markModified();
  render();
  setStatus(`${incoming.length} filas importadas. ${inserted} nuevas, ${updated} actualizadas por cédula.`);
}

function getFilteredRecords() {
  const query = state.query.toLowerCase();
  return state.records.filter((record) => {
    const matchesBox = !state.box || normalizeBox(record[boxKey]) === state.box;
    const matchesQuery =
      !query ||
      headers.some((header) => cleanValue(record[header]).toLowerCase().includes(query));
    return matchesBox && matchesQuery;
  });
}

function getBoxCounts(records = state.records) {
  return records.reduce((acc, record) => {
    const box = normalizeBox(record[boxKey]);
    acc.set(box, (acc.get(box) || 0) + 1);
    return acc;
  }, new Map());
}

function getDuplicateCodeCount() {
  const codes = new Map();
  state.records.forEach((record) => {
    const code = cleanValue(record[codeKey]);
    if (hasValidCode(code)) codes.set(code, (codes.get(code) || 0) + 1);
  });
  return Array.from(codes.values()).filter((count) => count > 1).length;
}

function renderMetrics() {
  const total = state.records.length;
  const boxCounts = getBoxCounts();
  const codeCount = state.records.filter((record) => hasValidCode(record[codeKey])).length;
  const missingCount = total - codeCount;
  const uniqueCedulas = new Set(state.records.map((record) => cleanValue(record[cedulaKey])).filter(Boolean)).size;
  const termsAccepted = state.records.filter((record) =>
    cleanValue(record[termsKey]).toLowerCase() === "aceptado"
  ).length;
  const quality = total ? Math.round(((uniqueCedulas + codeCount + termsAccepted) / (total * 3)) * 100) : 0;

  elements.totalMetric.textContent = total;
  elements.boxMetric.textContent = boxCounts.size;
  elements.codeMetric.textContent = codeCount;
  elements.missingMetric.textContent = missingCount;
  elements.uniqueCedulas.textContent = uniqueCedulas;
  elements.termsAccepted.textContent = termsAccepted;
  elements.duplicateCodes.textContent = getDuplicateCodeCount();
  elements.qualityScore.textContent = `${quality}%`;
}

function renderChart() {
  const palette = ["#e4574f", "#2f80ed", "#f2a93b", "#15a676", "#8b5cf6", "#e56b9f", "#0f9aa7", "#6b7280"];
  const counts = Array.from(getBoxCounts().entries()).sort((a, b) =>
    a[0].localeCompare(b[0], "es", { numeric: true })
  );
  const total = Math.max(1, counts.reduce((sum, [, count]) => sum + count, 0));
  elements.chartCount.textContent = `${counts.length} grupos`;
  elements.boxChart.innerHTML = counts
    .map(([box, count], index) => {
      const percent = Math.round((count / total) * 100);
      const width = Math.max(3, percent);
      const color = palette[index % palette.length];
      return `
        <div class="bar-row" title="${escapeHtml(box)}: ${count} de ${total} registros (${percent}%)">
          <span class="bar-label"><span class="box-swatch" style="background:${color}"></span>${escapeHtml(box)}</span>
          <span class="bar-track">
            <span class="bar-fill" style="width:${width}%; background:${color}"></span>
          </span>
          <span class="bar-value" style="color:${color}">
            <strong>${count}</strong>
            <small>${percent}%</small>
          </span>
        </div>
      `;
    })
    .join("");
}

function renderFilterOptions() {
  const current = state.box;
  const boxes = Array.from(getBoxCounts().keys()).sort((a, b) =>
    a.localeCompare(b, "es", { numeric: true })
  );
  elements.boxFilter.innerHTML = `<option value="">Todos los BOX</option>${boxes
    .map((box) => `<option value="${escapeHtml(box)}">${escapeHtml(box)}</option>`)
    .join("")}`;
  elements.boxFilter.value = current;
}

function renderTable() {
  const visible = getFilteredRecords();
  elements.visibleCount.textContent = `${visible.length} registros visibles`;
  elements.tableHead.innerHTML =
    headers.map((header) => `<th>${escapeHtml(labels[header] || header)}</th>`).join("") + "<th></th>";

  if (!visible.length) {
    elements.tableBody.innerHTML = `<tr><td class="empty-state" colspan="${headers.length + 1}">No hay registros para mostrar</td></tr>`;
    return;
  }

  elements.tableBody.innerHTML = visible
    .map((record) => {
      const rowIndex = state.records.indexOf(record);
      const cells = headers
        .map((header) => {
          const warning = (header === cedulaKey && !cleanValue(record[header])) || (header === codeKey && !hasValidCode(record[header]));
          return `
            <td class="${warning ? "cell-warning" : ""}">
              <input data-row="${rowIndex}" data-field="${escapeHtml(header)}" value="${escapeAttribute(record[header])}" />
            </td>
          `;
        })
        .join("");
      return `<tr>${cells}<td class="row-actions"><button class="delete-row" data-delete="${rowIndex}" type="button">Eliminar</button></td></tr>`;
    })
    .join("");
}

function render() {
  renderLastModified();
  renderMetrics();
  renderChart();
  renderFilterOptions();
  renderTable();
}

function escapeHtml(value) {
  return cleanValue(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}

function escapeAttribute(value) {
  return escapeHtml(value).replaceAll("\n", " ");
}

function parseCsv(text) {
  const rows = [];
  let row = [];
  let cell = "";
  let quoted = false;

  for (let index = 0; index < text.length; index += 1) {
    const char = text[index];
    const next = text[index + 1];
    if (char === '"' && quoted && next === '"') {
      cell += '"';
      index += 1;
    } else if (char === '"') {
      quoted = !quoted;
    } else if (char === "," && !quoted) {
      row.push(cell);
      cell = "";
    } else if ((char === "\n" || char === "\r") && !quoted) {
      if (char === "\r" && next === "\n") index += 1;
      row.push(cell);
      if (row.some((value) => value !== "")) rows.push(row);
      row = [];
      cell = "";
    } else {
      cell += char;
    }
  }

  row.push(cell);
  if (row.some((value) => value !== "")) rows.push(row);
  if (!rows.length) return [];
  const csvHeaders = rows.shift().map(cleanValue);
  return rows.map((values) => {
    const record = {};
    csvHeaders.forEach((header, index) => {
      record[header] = values[index] || "";
    });
    return record;
  });
}

async function parseFile(file) {
  const extension = file.name.split(".").pop().toLowerCase();
  if (extension === "csv") {
    return parseCsv(await file.text());
  }

  if (!window.XLSX) {
    throw new Error("No se pudo cargar la librería de Excel.");
  }
  const arrayBuffer = await file.arrayBuffer();
  return parseWorkbook(arrayBuffer);
}

function parseWorkbook(arrayBuffer) {
  const workbook = XLSX.read(arrayBuffer, { type: "array", cellDates: false });
  const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
  return XLSX.utils.sheet_to_json(firstSheet, { defval: "" });
}

function toExportRows() {
  return state.records.map((record) => {
    const output = {};
    headers.forEach((header) => {
      output[header] = cleanValue(record[header]);
    });
    return output;
  });
}

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = filename;
  link.click();
  URL.revokeObjectURL(url);
}

function exportCsv() {
  const rows = toExportRows();
  const csv = [
    headers.map(csvEscape).join(","),
    ...rows.map((record) => headers.map((header) => csvEscape(record[header])).join(",")),
  ].join("\n");
  downloadBlob(new Blob([csv], { type: "text/csv;charset=utf-8" }), "dashboard-jotform.csv");
}

function csvEscape(value) {
  const text = cleanValue(value);
  return /[",\n\r]/.test(text) ? `"${text.replaceAll('"', '""')}"` : text;
}

function exportXlsx() {
  if (!window.XLSX) {
    exportCsv();
    setStatus("Excel no está disponible; se exportó CSV.");
    return;
  }
  const worksheet = XLSX.utils.json_to_sheet(toExportRows(), { header: headers });
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, "Datos");
  XLSX.writeFile(workbook, "dashboard-jotform.xlsx");
}

function addEmptyRow() {
  const record = normalizeRecord({
    "Submission Date": new Date().toLocaleDateString("en-US", {
      year: "numeric",
      month: "long",
      day: "numeric",
    }),
    Nombres: "",
    Apellidos: "",
    [boxKey]: "",
    [codeKey]: "",
    [termsKey]: "Aceptado",
    [cedulaKey]: "",
  });
  state.records.unshift(record);
  saveRecords();
  markModified();
  render();
  setStatus("Fila nueva agregada.");
}

function clearData() {
  const confirmed = window.confirm("Esto eliminará los datos cargados en este navegador. ¿Quieres continuar?");
  if (!confirmed) return;

  state.records = [];
  state.query = "";
  state.box = "";
  state.lastModifiedAt = "";
  localStorage.removeItem(STORAGE_KEY);
  localStorage.removeItem(LAST_UPDATE_KEY);
  elements.searchInput.value = "";
  elements.boxFilter.value = "";
  render();
  setStatus("Datos eliminados. Importa un nuevo Excel/CSV para empezar sin mezclar archivos.");
}

async function loadBaseFile({ force = false } = {}) {
  const stored = localStorage.getItem(STORAGE_KEY);
  if (stored && !force) {
    state.records = JSON.parse(stored).map(normalizeRecord);
    saveRecords();
    render();
    setStatus(`${state.records.length} registros cargados desde almacenamiento local.`);
    return;
  }

  try {
    const response = await fetch(BASE_FILE);
    if (!response.ok) throw new Error("Archivo base no encontrado");
    const arrayBuffer = await response.arrayBuffer();
    state.records = parseWorkbook(arrayBuffer).map(normalizeRecord);
    saveRecords();
    if (force) markModified();
    render();
    setStatus(`${state.records.length} registros cargados desde ${BASE_FILE}.`);
  } catch (error) {
    state.records = [];
    render();
    setStatus("Abre esta app desde el servidor local o importa manualmente el Excel/CSV.");
  }
}

elements.fileInput.addEventListener("change", async (event) => {
  const file = event.target.files[0];
  if (!file) return;
  try {
    const records = await parseFile(file);
    mergeRecords(records);
  } catch (error) {
    setStatus(`No se pudo importar: ${error.message}`);
  } finally {
    elements.fileInput.value = "";
  }
});

elements.exportCsvBtn.addEventListener("click", exportCsv);
elements.exportXlsxBtn.addEventListener("click", exportXlsx);
elements.addRowBtn.addEventListener("click", addEmptyRow);
elements.resetBtn.addEventListener("click", () => loadBaseFile({ force: true }));
elements.clearDataBtn.addEventListener("click", clearData);

elements.searchInput.addEventListener("input", (event) => {
  state.query = event.target.value;
  renderTable();
});

elements.boxFilter.addEventListener("change", (event) => {
  state.box = event.target.value;
  renderTable();
});

elements.tableBody.addEventListener("input", (event) => {
  const input = event.target.closest("input[data-row]");
  if (!input) return;
  const row = Number(input.dataset.row);
  const field = input.dataset.field;
  state.records[row][field] = input.value;
  state.records[row].__updatedAt = new Date().toISOString();
  applyBusinessRules(state.records[row]);
  const termsInput = elements.tableBody.querySelector(`input[data-row="${row}"][data-field="${CSS.escape(termsKey)}"]`);
  if (termsInput) termsInput.value = state.records[row][termsKey];
  saveRecords();
  markModified();
  renderMetrics();
  renderChart();
  renderFilterOptions();
});

elements.tableBody.addEventListener("click", (event) => {
  const button = event.target.closest("button[data-delete]");
  if (!button) return;
  const row = Number(button.dataset.delete);
  state.records.splice(row, 1);
  saveRecords();
  markModified();
  render();
  setStatus("Fila eliminada.");
});

loadBaseFile();

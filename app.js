// Planificador de Viaje Europa (PWA offline)
// Datos guardados en localStorage (un solo archivo lógico).
// Excel import/export usando SheetJS (XLSX).

const STORAGE_KEY = "viaje_europa_plan_v1";

const cols = [
  "Correlativo","ID_Plan","Ciudad","Fecha","Hora","Lugar","Link","Tipo","Costo","Notas_Previas","Notas_Post"
];

function nowISODate() {
  const d = new Date();
  const yyyy = d.getFullYear();
  const mm = String(d.getMonth()+1).padStart(2,"0");
  const dd = String(d.getDate()).padStart(2,"0");
  return `${yyyy}-${mm}-${dd}`;
}

function defaultTime() { return "09:00"; }

function loadData() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return [];
    const data = JSON.parse(raw);
    if (!Array.isArray(data)) return [];
    return data;
  } catch { return []; }
}

function saveData(data) {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(data));
}

function nextCorrelativo(data) {
  if (!data.length) return 1;
  return Math.max(...data.map(r => Number(r.Correlativo) || 0)) + 1;
}

function lastRecord(data) {
  if (!data.length) return null;
  // last by correlativo
  return [...data].sort((a,b)=> (a.Correlativo||0) - (b.Correlativo||0)).at(-1);
}

function mapsSearchLink(ciudad, lugar) {
  const q = [lugar, ciudad].filter(Boolean).join(", ");
  return `https://www.google.com/maps/search/?api=1&query=${encodeURIComponent(q)}`;
}

function fmtMoney(v) {
  const n = Number(v);
  if (Number.isNaN(n) || v === "" || v === null || v === undefined) return "";
  return n.toFixed(2);
}

function el(id) { return document.getElementById(id); }

const form = el("placeForm");
const formTitle = el("formTitle");
const correlativoBadge = el("correlativoBadge");

const fCorrelativo = el("Correlativo");
const fID_Plan = el("ID_Plan");
const fCiudad = el("Ciudad");
const fFecha = el("Fecha");
const fHora = el("Hora");
const fLugar = el("Lugar");
const fLink = el("Link");
const fTipo = el("Tipo");
const fCosto = el("Costo");
const fNotasPrev = el("Notas_Previas");
const fNotasPost = el("Notas_Post");

const tableBody = el("tableBody");

let data = loadData();
let mode = "create"; // create | edit
let editCorrelativo = null;

function setCorrelativoUI(value) {
  const n = Number(value);
  if (!Number.isFinite(n) || n <= 0) {
    correlativoBadge.textContent = "#—";
    return;
  }
  correlativoBadge.textContent = `#${n}`;
}

function applySuggestionsFromLast() {
  const last = lastRecord(data);
  // Defaults
  const next = nextCorrelativo(data);
  if (!fCorrelativo.value) fCorrelativo.value = String(next);
  setCorrelativoUI(fCorrelativo.value);

  if (last) {
    fID_Plan.value = last.ID_Plan || fID_Plan.value;
    fCiudad.value = last.Ciudad || fCiudad.value;
    fFecha.value = last.Fecha || fFecha.value;
    fHora.value = last.Hora || fHora.value;
    fTipo.value = last.Tipo || fTipo.value;
  } else {
    // reasonable initial defaults for first use
    fID_Plan.value = fID_Plan.value || "EUROPA_2026";
    fCiudad.value = fCiudad.value || "";
    fFecha.value = fFecha.value || nowISODate();
    fHora.value = fHora.value || defaultTime();
    fTipo.value = fTipo.value || "Sitio Turístico";
  }
}

function setModeCreate() {
  mode = "create";
  editCorrelativo = null;
  formTitle.textContent = "Nuevo registro";
  el("btnSave").textContent = "Guardar";
  const next = nextCorrelativo(data);
  fCorrelativo.value = String(next);
  setCorrelativoUI(next);
}

function setModeEdit(cor) {
  mode = "edit";
  editCorrelativo = cor;
  formTitle.textContent = `Editar registro #${cor}`;
  el("btnSave").textContent = "Guardar cambios";
  fCorrelativo.value = String(cor);
  setCorrelativoUI(cor);
}

function clearForm(keepSuggestions=true) {
  fLugar.value = "";
  fLink.value = "";
  fCosto.value = "";
  fNotasPrev.value = "";
  fNotasPost.value = "";
  if (!keepSuggestions) {
    fID_Plan.value = "";
    fCiudad.value = "";
    fFecha.value = "";
    fHora.value = "";
    fTipo.value = "Sitio Turístico";
  }
  setModeCreate();
  applySuggestionsFromLast();
}

function fillFormFromRecord(r) {
  fCorrelativo.value = r.Correlativo ?? "";
  setCorrelativoUI(fCorrelativo.value);

  fID_Plan.value = r.ID_Plan ?? "";
  fCiudad.value = r.Ciudad ?? "";
  fFecha.value = r.Fecha ?? "";
  fHora.value = r.Hora ?? "";
  fLugar.value = r.Lugar ?? "";
  fLink.value = r.Link ?? "";
  fTipo.value = r.Tipo ?? "Sitio Turístico";
  fCosto.value = (r.Costo ?? "") === "" ? "" : Number(r.Costo);
  fNotasPrev.value = r.Notas_Previas ?? "";
  fNotasPost.value = r.Notas_Post ?? "";
}

function chosenCorrelativo() {
  const raw = String(fCorrelativo.value || "").trim();
  const n = Number(raw);
  if (!raw || !Number.isFinite(n) || n <= 0) return null;
  return Math.floor(n);
}

function isCorrelativoTaken(cor, ignoreCor=null) {
  return data.some(r => Number(r.Correlativo) === Number(cor) && Number(r.Correlativo) !== Number(ignoreCor));
}

function getFormRecord() {
  const cor = chosenCorrelativo();
  const rec = {
    Correlativo: cor,
    ID_Plan: fID_Plan.value.trim(),
    Ciudad: fCiudad.value.trim(),
    Fecha: fFecha.value,
    Hora: fHora.value,
    Lugar: fLugar.value.trim(),
    Link: fLink.value.trim(),
    Tipo: fTipo.value,
    Costo: fCosto.value === "" ? "" : Number(fCosto.value),
    Notas_Previas: fNotasPrev.value,
    Notas_Post: fNotasPost.value,
  };
  // Auto-suggest link if empty
  if (!rec.Link && (rec.Lugar || rec.Ciudad)) {
    rec.Link = mapsSearchLink(rec.Ciudad, rec.Lugar);
  }
  return rec;
}

function renderTable() {
  const q = (el("searchBox").value || "").trim().toLowerCase();
  const filtered = q
    ? data.filter(r => [r.Ciudad, r.Lugar, r.Tipo, r.ID_Plan].some(x => String(x||"").toLowerCase().includes(q)))
    : data;

  const rows = [...filtered].sort((a,b)=> (a.Correlativo||0) - (b.Correlativo||0));

  tableBody.innerHTML = "";
  for (const r of rows) {
    const tr = document.createElement("tr");
    tr.style.cursor = "pointer";
    tr.innerHTML = `
      <td class="mono">${r.Correlativo ?? ""}</td>
      <td>${escapeHtml(r.ID_Plan ?? "")}</td>
      <td>${escapeHtml(r.Ciudad ?? "")}</td>
      <td class="mono">${escapeHtml(r.Fecha ?? "")}</td>
      <td class="mono">${escapeHtml(r.Hora ?? "")}</td>
      <td>${escapeHtml(r.Lugar ?? "")}</td>
      <td>${escapeHtml(r.Tipo ?? "")}</td>
      <td class="text-end mono">${escapeHtml(fmtMoney(r.Costo))}</td>
      <td><button class="btn btn-sm btn-outline-success">Maps</button></td>
    `;
    // Row click: preview in form (no guarda si el correlativo ya existe)
    tr.addEventListener("click", (e) => {
      if (e.target && e.target.tagName === "BUTTON") return;
      fillFormFromRecord(r);
      formTitle.textContent = `Vista de registro #${r.Correlativo}`;
      el("btnSave").textContent = "Guardar";
      mode = "create";
      editCorrelativo = null;
    });
    // Maps button
    tr.querySelector("button").addEventListener("click", (e) => {
      e.stopPropagation();
      const link = (r.Link || mapsSearchLink(r.Ciudad, r.Lugar));
      window.open(link, "_blank");
    });
    tableBody.appendChild(tr);
  }
}

function escapeHtml(str) {
  return String(str).replace(/[&<>"']/g, s => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[s]));
}

// --- Events ---
fCorrelativo.addEventListener("input", () => setCorrelativoUI(fCorrelativo.value));

// Auto-suggest link as user types Lugar
let linkSuggestTimer = null;
fLugar.addEventListener("input", () => {
  clearTimeout(linkSuggestTimer);
  linkSuggestTimer = setTimeout(() => {
    const ciudad = fCiudad.value.trim();
    const lugar = fLugar.value.trim();
    if (lugar || ciudad) {
      fLink.value = mapsSearchLink(ciudad, lugar);
    }
  }, 250);
});

el("btnSuggestLink").addEventListener("click", () => {
  const ciudad = fCiudad.value.trim();
  const lugar = fLugar.value.trim();
  if (!ciudad && !lugar) {
    alert("Escribe Ciudad y/o Lugar para sugerir el link.");
    return;
  }
  fLink.value = mapsSearchLink(ciudad, lugar);
});

el("btnOpenMaps").addEventListener("click", () => {
  const link = fLink.value.trim() || mapsSearchLink(fCiudad.value.trim(), fLugar.value.trim());
  if (!link) { alert("No hay link para abrir."); return; }
  window.open(link, "_blank");
});

el("btnReset").addEventListener("click", () => clearForm(true));

form.addEventListener("submit", (e) => {
  e.preventDefault();
  const rec = getFormRecord();

  if (!rec.Correlativo) {
    alert("Ingresa un correlativo válido (número entero mayor que 0).");
    return;
  }

  if (!rec.ID_Plan || !rec.Ciudad || !rec.Fecha || !rec.Hora || !rec.Lugar) {
    alert("Completa ID_Plan, Ciudad, Fecha, Hora y Lugar.");
    return;
  }

  if (mode === "edit") {
    // Validate correlativo uniqueness allowing keeping same
    if (isCorrelativoTaken(rec.Correlativo, editCorrelativo)) {
      alert("Ese correlativo ya existe. Elige otro.");
      return;
    }
    const idx = data.findIndex(r => Number(r.Correlativo) === Number(editCorrelativo));
    if (idx === -1) { alert("No se encontró el correlativo para editar."); return; }
    data[idx] = rec;
  } else {
    // create: correlativo must be unique
    if (isCorrelativoTaken(rec.Correlativo, null)) {
      alert("Ese correlativo ya existe. Si quieres modificarlo, usa 'Editar (por correlativo)'.");
      return;
    }
    data.push(rec);
  }

  saveData(data);
  clearForm(true);
  renderTable();
});

el("btnEditById").addEventListener("click", () => {
  const cor = prompt("Ingresa el correlativo (#) a editar:");
  if (!cor) return;
  const r = data.find(x => Number(x.Correlativo) === Number(cor));
  if (!r) { alert("No se encontró ese correlativo."); return; }
  fillFormFromRecord(r);
  setModeEdit(Number(cor));
});

el("btnDeleteById").addEventListener("click", () => {
  const cor = prompt("Ingresa el correlativo (#) a eliminar:");
  if (!cor) return;
  const r = data.find(x => Number(x.Correlativo) === Number(cor));
  if (!r) { alert("No se encontró ese correlativo."); return; }
  const ok = confirm(`¿Seguro que deseas eliminar el registro #${cor}?`);
  if (!ok) return;
  data = data.filter(x => Number(x.Correlativo) !== Number(cor));
  saveData(data);
  clearForm(true);
  renderTable();
});

// Search
el("searchBox").addEventListener("input", renderTable);
el("btnClearSearch").addEventListener("click", () => { el("searchBox").value = ""; renderTable(); });

// --- Excel export/import ---
el("btnExport").addEventListener("click", () => exportExcel());
el("fileImport").addEventListener("change", (e) => importExcel(e.target.files?.[0]));

function exportExcel() {
  const rows = [...data].sort((a,b)=> (a.Correlativo||0) - (b.Correlativo||0)).map(r => {
    const o = {};
    for (const c of cols) o[c] = (r[c] ?? "");
    return o;
  });
  const ws = XLSX.utils.json_to_sheet(rows, { header: cols });
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Plan");
  XLSX.writeFile(wb, "viaje_europa.xlsx");
}

async function importExcel(file) {
  if (!file) return;
  try {
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: "array" });
    const sheetName = wb.SheetNames[0];
    const ws = wb.Sheets[sheetName];
    const json = XLSX.utils.sheet_to_json(ws, { defval: "" });

    // Normalize & validate
    const imported = [];
    for (const row of json) {
      const rec = {};
      for (const c of cols) rec[c] = row[c] ?? "";
      // Coercions
      rec.Correlativo = Number(rec.Correlativo) || "";
      rec.Costo = rec.Costo === "" ? "" : Number(rec.Costo);
      imported.push(rec);
    }

    // If correlativos missing, reassign
    const hasAll = imported.every(r => r.Correlativo !== "");
    if (!hasAll) {
      imported.forEach((r,i)=> r.Correlativo = i+1);
    } else {
      // Ensure unique & sort
      imported.sort((a,b)=> (a.Correlativo||0) - (b.Correlativo||0));
      const seen = new Set();
      for (const r of imported) {
        if (seen.has(r.Correlativo)) {
          // reassign if duplicates
          r.Correlativo = "";
        }
        seen.add(r.Correlativo);
      }
      if (imported.some(r => r.Correlativo === "")) {
        imported.forEach((r,i)=> r.Correlativo = i+1);
      }
    }

    const ok = confirm("Esto reemplazará los datos actuales en el dispositivo. ¿Continuar?");
    if (!ok) return;

    data = imported.map(r => ({
      Correlativo: Number(r.Correlativo),
      ID_Plan: String(r.ID_Plan || "").trim(),
      Ciudad: String(r.Ciudad || "").trim(),
      Fecha: String(r.Fecha || ""),
      Hora: String(r.Hora || ""),
      Lugar: String(r.Lugar || "").trim(),
      Link: String(r.Link || "").trim(),
      Tipo: String(r.Tipo || "Sitio Turístico"),
      Costo: r.Costo === "" ? "" : Number(r.Costo),
      Notas_Previas: String(r.Notas_Previas || ""),
      Notas_Post: String(r.Notas_Post || "")
    }));

    saveData(data);
    clearForm(true);
    renderTable();
    alert("Excel cargado correctamente.");
    el("fileImport").value = "";
  } catch (err) {
    console.error(err);
    alert("No pude cargar ese Excel. Verifica el formato/columnas.");
  }
}

// --- Init ---
applySuggestionsFromLast();
renderTable();

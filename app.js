const SHEET_WIDTH_MM = 210;
const SHEET_HEIGHT_MM = 297;
const SHEET_PX_W = 595;
const MM_TO_PX = SHEET_PX_W / SHEET_WIDTH_MM;

const IMAGE_EXTENSIONS = new Set([".jpg", ".jpeg", ".png", ".webp", ".bmp", ".gif"]);
const EXCEL_EXTENSIONS = new Set([".xlsx", ".xls", ".csv"]);

const PHOTO_ID_CANDIDATES = [
  "photo no",
  "photo number",
  "photo_no",
  "sl no",
  "sl. no",
  "s.no",
  "photo id",
  "photo",
];

const NAME_CANDIDATES = ["full name", "name", "student name", "candidate name"];

const TECHNICAL_COLUMNS = new Set([
  "timestamp",
  "photo no",
  "photo number",
  "sl no",
  "s.no",
  "google drive photo name",
  "drive photo name",
  "photo link",
]);

const STORAGE_KEY = "photo_to_word_template_v1";
const MAX_HISTORY = 40;

const state = {
  headers: [],
  rows: [],
  matchColumn: "__auto__",
  photosByName: new Map(),
  photosByStem: new Map(),
  rowPhotoOverrides: new Map(),
  items: [],
  nextId: 1,
  selectedItemId: null,
  previewRowIndex: -1,
  showGrid: false,
  entryFilter: "",
  generated: [],
  history: [],
  historyIndex: -1,
};

const processedPhotoCache = new Map();
let activeRenderToken = 0;

const els = {
  excelDropZone: document.getElementById("excelDropZone"),
  photosDropZone: document.getElementById("photosDropZone"),
  excelInput: document.getElementById("excelInput"),
  photosInput: document.getElementById("photosInput"),
  folderInput: document.getElementById("folderInput"),
  folderBtn: document.getElementById("folderBtn"),
  saveTemplateBtn: document.getElementById("saveTemplateBtn"),
  loadTemplateBtn: document.getElementById("loadTemplateBtn"),
  templateInput: document.getElementById("templateInput"),
  loadSampleBtn: document.getElementById("loadSampleBtn"),
  excelStatus: document.getElementById("excelStatus"),
  photosStatus: document.getElementById("photosStatus"),
  matchColSelect: document.getElementById("matchColSelect"),
  horizontalMode: document.getElementById("horizontalMode"),
  columnPalette: document.getElementById("columnPalette"),
  autoLayoutBtn: document.getElementById("autoLayoutBtn"),
  placeAllFieldsBtn: document.getElementById("placeAllFieldsBtn"),
  paletteBody: document.getElementById("paletteBody"),
  previewSelect: document.getElementById("previewSelect"),
  prevPreviewBtn: document.getElementById("prevPreviewBtn"),
  nextPreviewBtn: document.getElementById("nextPreviewBtn"),
  showGridCheck: document.getElementById("showGridCheck"),
  undoBtn: document.getElementById("undoBtn"),
  redoBtn: document.getElementById("redoBtn"),
  clearSheetBtn: document.getElementById("clearSheetBtn"),
  noSelectionHint: document.getElementById("noSelectionHint"),
  itemControls: document.getElementById("itemControls"),
  centerItemBtn: document.getElementById("centerItemBtn"),
  itemFontFamily: document.getElementById("itemFontFamily"),
  itemFontSize: document.getElementById("itemFontSize"),
  itemAlignSelect: document.getElementById("itemAlignSelect"),
  itemBoldBtn: document.getElementById("itemBoldBtn"),
  itemItalicBtn: document.getElementById("itemItalicBtn"),
  itemUnderlineBtn: document.getElementById("itemUnderlineBtn"),
  itemColorInput: document.getElementById("itemColorInput"),
  itemLabelWrap: document.getElementById("itemLabelWrap"),
  itemShowLabel: document.getElementById("itemShowLabel"),
  itemBorderWrap: document.getElementById("itemBorderWrap"),
  itemShowBorder: document.getElementById("itemShowBorder"),
  itemTextInput: document.getElementById("itemTextInput"),
  itemGeometryHint: document.getElementById("itemGeometryHint"),
  duplicateItemBtn: document.getElementById("duplicateItemBtn"),
  deleteItemBtn: document.getElementById("deleteItemBtn"),
  a4Sheet: document.getElementById("a4Sheet"),
  sheetMarginGuide: document.getElementById("sheetMarginGuide"),
  centerGuide: document.getElementById("centerGuide"),
  sheetEmptyHint: document.getElementById("sheetEmptyHint"),
  entryCount: document.getElementById("entryCount"),
  matchSummary: document.getElementById("matchSummary"),
  generateBtn: document.getElementById("generateBtn"),
  downloadZipBtn: document.getElementById("downloadZipBtn"),
  downloadCombinedBtn: document.getElementById("downloadCombinedBtn"),
  statusMsg: document.getElementById("statusMsg"),
  entriesFilterWrap: document.getElementById("entriesFilterWrap"),
  entriesFilterInput: document.getElementById("entriesFilterInput"),
  entriesList: document.getElementById("entriesList"),
};

function getExt(filename) {
  const idx = filename.lastIndexOf(".");
  return idx >= 0 ? filename.slice(idx).toLowerCase() : "";
}

function getStem(filename) {
  const idx = filename.lastIndexOf(".");
  return idx >= 0 ? filename.slice(0, idx) : filename;
}

function sanitizeFilename(text) {
  const cleaned = String(text || "").replace(/[^\w\s-]/g, "").trim().replace(/[-\s]+/g, "_");
  return cleaned || "profile";
}

function escapeXml(text) {
  return String(text)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function normalizeIdToken(value) {
  if (value === null || value === undefined) return null;
  const text = String(value).trim();
  if (!text) return null;
  if (/^\d+\.0+$/.test(text)) return text.split(".")[0];
  return text;
}

function clamp(val, min, max) {
  return Math.max(min, Math.min(max, val));
}

function mmToPx(mm) {
  return mm * MM_TO_PX;
}

function pxToMm(px) {
  return px / MM_TO_PX;
}

function mmToPt(mm) {
  return Math.round((mm / 25.4) * 72 * 10) / 10;
}

function mmToEmu(mm) {
  return Math.round(mm * 36000);
}

function updateGenerateState() {
  const ready = state.rows.length > 0 && state.items.length > 0;
  els.generateBtn.disabled = !ready;
}

function invalidateGenerated(statusText) {
  if (state.generated.length > 0) {
    state.generated = [];
    els.downloadZipBtn.disabled = true;
    els.downloadCombinedBtn.disabled = true;
    renderEntriesList();
  } else {
    els.downloadZipBtn.disabled = true;
    els.downloadCombinedBtn.disabled = true;
  }
  if (statusText) {
    els.statusMsg.textContent = statusText;
  }
}

function saveLayoutToStorage() {
  try {
    localStorage.setItem(
      STORAGE_KEY,
      JSON.stringify({
        version: 1,
        horizontalMode: els.horizontalMode.value,
        showGrid: state.showGrid,
        items: state.items,
      })
    );
  } catch (err) {
  }
}

function sanitizeImportedItems(rawItems) {
  if (!Array.isArray(rawItems)) return [];
  const cleaned = [];
  let maxId = 0;
  for (const raw of rawItems) {
    if (!raw || (raw.kind !== "photo" && raw.kind !== "text" && raw.kind !== "field")) continue;
    const id = Number.isInteger(raw.id) && raw.id > 0 ? raw.id : maxId + 1;
    maxId = Math.max(maxId, id);
    const wMm = clamp(Number(raw.wMm) || (raw.kind === "photo" ? 35 : 120), 18, SHEET_WIDTH_MM - 4);
    const minH = raw.kind === "photo" ? 20 : 8;
    const hMm = clamp(Number(raw.hMm) || (raw.kind === "photo" ? 45 : 12), minH, SHEET_HEIGHT_MM - 4);
    const xMm = clamp(Number(raw.xMm) || 10, 2, SHEET_WIDTH_MM - wMm - 2);
    const yMm = clamp(Number(raw.yMm) || 10, 2, SHEET_HEIGHT_MM - hMm - 2);
    cleaned.push({
      id,
      kind: raw.kind,
      column: String(raw.column || ""),
      label: String(raw.label || raw.column || ""),
      text: String(raw.text ?? "Custom Text"),
      xMm: Math.round(xMm * 10) / 10,
      yMm: Math.round(yMm * 10) / 10,
      wMm: Math.round(wMm * 10) / 10,
      hMm: Math.round(hMm * 10) / 10,
      fontFamily: String(raw.fontFamily || "Calibri"),
      fontSize: clamp(Number(raw.fontSize) || 12, 8, 48),
      bold: Boolean(raw.bold),
      italic: Boolean(raw.italic),
      underline: Boolean(raw.underline),
      color: /^#[0-9a-fA-F]{6}$/.test(String(raw.color || "")) ? String(raw.color) : "#111111",
      align: ["left", "center", "right", "justify"].includes(raw.align) ? raw.align : "left",
      showLabel: raw.kind === "field" ? Boolean(raw.showLabel) : false,
      showBorder: raw.kind === "photo" ? raw.showBorder !== false : false,
    });
  }
  state.nextId = maxId + 1;
  return cleaned;
}

function updateUndoRedoButtons() {
  els.undoBtn.disabled = state.historyIndex <= 0;
  els.redoBtn.disabled = state.historyIndex >= state.history.length - 1;
}

function pushHistory() {
  const snapshot = JSON.stringify(state.items);
  if (state.historyIndex >= 0 && state.history[state.historyIndex] === snapshot) {
    saveLayoutToStorage();
    return;
  }
  state.history = state.history.slice(0, state.historyIndex + 1);
  state.history.push(snapshot);
  if (state.history.length > MAX_HISTORY) {
    state.history.shift();
  }
  state.historyIndex = state.history.length - 1;
  updateUndoRedoButtons();
  saveLayoutToStorage();
}

function applyHistorySnapshot(index) {
  if (index < 0 || index >= state.history.length) return;
  state.historyIndex = index;
  state.items = sanitizeImportedItems(JSON.parse(state.history[index]));
  if (!getSelectedItem()) state.selectedItemId = null;
  updateUndoRedoButtons();
  updateGenerateState();
  invalidateGenerated();
  saveLayoutToStorage();
  renderItemToolbar();
  renderSheet();
}

function undo() {
  if (state.historyIndex > 0) applyHistorySnapshot(state.historyIndex - 1);
}

function redo() {
  if (state.historyIndex < state.history.length - 1) applyHistorySnapshot(state.historyIndex + 1);
}

function applyGridVisibility() {
  els.showGridCheck.checked = state.showGrid;
  els.a4Sheet.classList.toggle("show-grid", state.showGrid);
  els.sheetMarginGuide.classList.toggle("hidden", !state.showGrid);
}

function restoreLayoutFromStorage() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return;
    const parsed = JSON.parse(raw);
    if (parsed.horizontalMode && [...els.horizontalMode.options].some((o) => o.value === parsed.horizontalMode)) {
      els.horizontalMode.value = parsed.horizontalMode;
    }
    state.showGrid = Boolean(parsed.showGrid);
    state.items = sanitizeImportedItems(parsed.items);
  } catch (err) {
  }
}

function parseWorkbookBuffer(arrayBuffer) {
  const wb = XLSX.read(arrayBuffer, { type: "array" });
  const sheetName = wb.SheetNames[0];
  const sheet = wb.Sheets[sheetName];
  const rawRows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });

  if (!rawRows.length) {
    state.headers = [];
    state.rows = [];
    renderExcelColumns();
    renderEntriesList();
    return;
  }

  const headers = rawRows[0].map((h, i) => {
    const label = String(h || "").trim();
    return label || `Column_${i + 1}`;
  });

  const rows = [];
  for (let r = 1; r < rawRows.length; r++) {
    const values = rawRows[r];
    const hasData = values.some((v) => String(v ?? "").trim() !== "");
    if (!hasData) continue;
    const record = {};
    for (let c = 0; c < headers.length; c++) {
      record[headers[c]] = values[c] ?? "";
    }
    rows.push(record);
  }

  state.headers = headers;
  state.rows = rows;
  state.rowPhotoOverrides.clear();
  state.generated = [];
  els.downloadZipBtn.disabled = true;
  els.downloadCombinedBtn.disabled = true;

  let detectedMatch = "__auto__";
  for (const h of headers) {
    if (PHOTO_ID_CANDIDATES.includes(h.trim().toLowerCase())) {
      detectedMatch = h;
      break;
    }
  }
  state.matchColumn = detectedMatch;

  renderMatchOptions();
  renderExcelColumns();
  renderPreviewSelect();
  renderEntriesList();
  updateGenerateState();
}

function renderMatchOptions() {
  els.matchColSelect.innerHTML = "";
  const autoOpt = document.createElement("option");
  autoOpt.value = "__auto__";
  autoOpt.textContent = "Auto (ID, Drive name, or 1..n)";
  els.matchColSelect.appendChild(autoOpt);

  const rowOpt = document.createElement("option");
  rowOpt.value = "__row__";
  rowOpt.textContent = "Row number (1..n)";
  els.matchColSelect.appendChild(rowOpt);

  for (const h of state.headers) {
    const opt = document.createElement("option");
    opt.value = h;
    opt.textContent = h;
    els.matchColSelect.appendChild(opt);
  }
  els.matchColSelect.value = state.matchColumn;
}

function renderExcelColumns() {
  els.columnPalette.innerHTML = "";
  const hasHeaders = state.headers.length > 0;
  els.placeAllFieldsBtn.classList.toggle("hidden", !hasHeaders);
  els.autoLayoutBtn.classList.toggle("hidden", !hasHeaders);

  if (!hasHeaders) {
    const p = document.createElement("p");
    p.className = "hint";
    p.textContent = "Load an Excel file to see its columns here.";
    els.columnPalette.appendChild(p);
    return;
  }

  for (const h of state.headers) {
    const div = document.createElement("div");
    div.className = "palette-item";
    div.draggable = true;
    div.dataset.kind = "field";
    div.dataset.column = h;
    div.dataset.label = h;
    div.textContent = h;
    els.columnPalette.appendChild(div);
  }
}

function renderPreviewSelect() {
  els.previewSelect.innerHTML = "";
  const tplOpt = document.createElement("option");
  tplOpt.value = "-1";
  tplOpt.textContent = "Template design";
  els.previewSelect.appendChild(tplOpt);

  state.rows.forEach((row, idx) => {
    const opt = document.createElement("option");
    opt.value = String(idx);
    opt.textContent = `${idx + 1}. ${findEntryLabel(row, idx + 1)}`;
    els.previewSelect.appendChild(opt);
  });

  if (state.previewRowIndex >= state.rows.length) {
    state.previewRowIndex = -1;
  }
  els.previewSelect.value = String(state.previewRowIndex);
  updatePreviewNavButtons();
}

function updatePreviewNavButtons() {
  const count = state.rows.length;
  els.prevPreviewBtn.disabled = count === 0;
  els.nextPreviewBtn.disabled = count === 0;
}

function findEntryLabel(row, rowIndex) {
  for (const h of state.headers) {
    if (NAME_CANDIDATES.includes(h.trim().toLowerCase())) {
      const val = String(row[h] ?? "").trim();
      if (val) return val;
    }
  }
  for (const h of state.headers) {
    if (TECHNICAL_COLUMNS.has(h.trim().toLowerCase())) continue;
    const val = String(row[h] ?? "").trim();
    if (val) return val;
  }
  return `Entry ${rowIndex}`;
}

function indexPhotoFiles(fileList) {
  state.photosByName.clear();
  state.photosByStem.clear();
  processedPhotoCache.clear();

  for (const file of fileList) {
    const ext = getExt(file.name);
    if (!IMAGE_EXTENSIONS.has(ext)) continue;
    const lowerName = file.name.toLowerCase();
    const lowerStem = getStem(file.name).toLowerCase();
    state.photosByName.set(lowerName, file);
    if (!state.photosByStem.has(lowerStem)) {
      state.photosByStem.set(lowerStem, file);
    }
  }

  const count = state.photosByName.size;
  els.photosStatus.textContent = count > 0 ? `${count} photo(s) loaded` : "No valid image files found";
  state.generated = [];
  els.downloadZipBtn.disabled = true;
  els.downloadCombinedBtn.disabled = true;
  renderEntriesList();
  renderSheet();
}

async function readAllEntryFiles(entry, collector) {
  if (entry.isFile) {
    const file = await new Promise((resolve, reject) => entry.file(resolve, reject));
    collector.push(file);
    return;
  }
  if (entry.isDirectory) {
    const reader = entry.createReader();
    while (true) {
      const batch = await new Promise((resolve, reject) => reader.readEntries(resolve, reject));
      if (!batch.length) break;
      for (const child of batch) {
        await readAllEntryFiles(child, collector);
      }
    }
  }
}

async function extractDroppedFiles(dataTransfer) {
  const items = dataTransfer.items;
  if (items && items.length && typeof items[0].webkitGetAsEntry === "function") {
    const entries = [];
    for (const item of items) {
      const entry = item.webkitGetAsEntry();
      if (entry) entries.push(entry);
    }
    const collected = [];
    for (const entry of entries) {
      await readAllEntryFiles(entry, collected);
    }
    return collected;
  }
  return Array.from(dataTransfer.files || []);
}

function matchFromCellText(text) {
  const raw = String(text ?? "").trim();
  if (!raw) return null;

  const parenMatch = raw.match(/\(([^()]+\.[a-zA-Z0-9]+)\)/);
  const token = normalizeIdToken(parenMatch ? parenMatch[1] : raw);
  if (!token) return null;

  const lower = token.toLowerCase();
  if (state.photosByName.has(lower)) return state.photosByName.get(lower);
  if (state.photosByStem.has(lower)) return state.photosByStem.get(lower);

  const stem = getStem(lower);
  if (state.photosByStem.has(stem)) return state.photosByStem.get(stem);

  if (/^\d+$/.test(token)) {
    const stripped = String(parseInt(token, 10));
    if (state.photosByStem.has(stripped)) return state.photosByStem.get(stripped);
  }
  return null;
}

function findMatchingPhoto(row, rowIndex) {
  if (state.rowPhotoOverrides.has(rowIndex)) {
    return state.rowPhotoOverrides.get(rowIndex);
  }

  if (state.matchColumn === "__row__") {
    return state.photosByStem.get(String(rowIndex)) || null;
  }

  if (state.matchColumn !== "__auto__") {
    return matchFromCellText(row[state.matchColumn]) || state.photosByStem.get(String(rowIndex)) || null;
  }

  const lowered = new Map();
  for (const [k, v] of Object.entries(row)) {
    lowered.set(k.trim().toLowerCase(), v);
  }

  for (const col of PHOTO_ID_CANDIDATES) {
    const hit = matchFromCellText(lowered.get(col));
    if (hit) return hit;
  }

  for (const val of Object.values(row)) {
    const text = String(val ?? "").trim();
    if (text.toLowerCase().includes("drive.google.com")) {
      const hit = matchFromCellText(text);
      if (hit) return hit;
    }
  }

  return state.photosByStem.get(String(rowIndex)) || null;
}

async function loadOrientedSource(file) {
  if (typeof createImageBitmap === "function") {
    try {
      const bitmap = await createImageBitmap(file, { imageOrientation: "from-image" });
      return {
        drawable: bitmap,
        width: bitmap.width,
        height: bitmap.height,
        cleanup: () => bitmap.close(),
      };
    } catch (err) {
    }
  }

  const url = URL.createObjectURL(file);
  const img = await new Promise((resolve, reject) => {
    const el = new Image();
    el.onload = () => resolve(el);
    el.onerror = reject;
    el.src = url;
  });
  return {
    drawable: img,
    width: img.naturalWidth,
    height: img.naturalHeight,
    cleanup: () => URL.revokeObjectURL(url),
  };
}

async function processPassportImage(file, widthMm, heightMm, horizontalMode) {
  const dpi = 300;
  const targetW = Math.max(100, Math.round((widthMm / 25.4) * dpi));
  const targetH = Math.max(100, Math.round((heightMm / 25.4) * dpi));

  const src = await loadOrientedSource(file);

  const stageCanvas = document.createElement("canvas");
  const stageCtx = stageCanvas.getContext("2d");

  const isLandscape = src.width > src.height;
  let workingW = src.width;
  let workingH = src.height;

  if (isLandscape && (horizontalMode === "rotate_cw" || horizontalMode === "rotate_ccw")) {
    workingW = src.height;
    workingH = src.width;
    stageCanvas.width = workingW;
    stageCanvas.height = workingH;
    stageCtx.fillStyle = "#ffffff";
    stageCtx.fillRect(0, 0, workingW, workingH);
    stageCtx.save();
    if (horizontalMode === "rotate_cw") {
      stageCtx.translate(workingW, 0);
      stageCtx.rotate(Math.PI / 2);
    } else {
      stageCtx.translate(0, workingH);
      stageCtx.rotate(-Math.PI / 2);
    }
    stageCtx.drawImage(src.drawable, 0, 0);
    stageCtx.restore();
  } else {
    stageCanvas.width = workingW;
    stageCanvas.height = workingH;
    stageCtx.fillStyle = "#ffffff";
    stageCtx.fillRect(0, 0, workingW, workingH);
    stageCtx.drawImage(src.drawable, 0, 0);
  }

  src.cleanup();

  const outCanvas = document.createElement("canvas");
  outCanvas.width = targetW;
  outCanvas.height = targetH;
  const outCtx = outCanvas.getContext("2d");
  outCtx.fillStyle = "#ffffff";
  outCtx.fillRect(0, 0, targetW, targetH);

  if (horizontalMode === "contain") {
    const scale = Math.min(targetW / workingW, targetH / workingH);
    const drawW = Math.round(workingW * scale);
    const drawH = Math.round(workingH * scale);
    const dx = Math.round((targetW - drawW) / 2);
    const dy = Math.round((targetH - drawH) / 2);
    outCtx.drawImage(stageCanvas, 0, 0, workingW, workingH, dx, dy, drawW, drawH);
  } else {
    const targetAspect = targetW / targetH;
    const srcAspect = workingW / workingH;
    let sx = 0;
    let sy = 0;
    let sW = workingW;
    let sH = workingH;

    if (srcAspect > targetAspect) {
      sW = Math.round(workingH * targetAspect);
      sx = Math.round((workingW - sW) / 2);
    } else if (srcAspect < targetAspect) {
      sH = Math.round(workingW / targetAspect);
      sy = Math.round((workingH - sH) * 0.35);
    }
    outCtx.drawImage(stageCanvas, sx, sy, sW, sH, 0, 0, targetW, targetH);
  }

  const dataUrl = outCanvas.toDataURL("image/png");
  const blob = await new Promise((resolve) => outCanvas.toBlob(resolve, "image/png"));
  const pngBytes = new Uint8Array(await blob.arrayBuffer());
  return { dataUrl, pngBytes };
}

async function getProcessedPhoto(file, widthMm, heightMm, horizontalMode) {
  const key = [
    file.name,
    file.size,
    file.lastModified || 0,
    Math.round(widthMm * 10),
    Math.round(heightMm * 10),
    horizontalMode,
  ].join("|");
  if (processedPhotoCache.has(key)) {
    return processedPhotoCache.get(key);
  }
  const result = await processPassportImage(file, widthMm, heightMm, horizontalMode);
  processedPhotoCache.set(key, result);
  return result;
}

function buildItemDefaults({ kind, column = "", label = "", xMm, yMm, centerBox = false }) {
  let wMm = 140;
  let hMm = 12;
  let fontFamily = "Calibri";
  let fontSize = 12;
  let bold = false;
  let italic = false;
  let underline = false;
  let color = "#111111";
  let align = "left";
  let showLabel = true;
  let showBorder = false;
  let text = "Custom Text";

  if (kind === "photo") {
    wMm = 35;
    hMm = 45;
    showBorder = true;
  } else if (kind === "text") {
    wMm = 120;
    hMm = 12;
    fontSize = 16;
    bold = true;
    align = "center";
    showLabel = false;
    showBorder = false;
  } else if (kind === "field") {
    const isName = NAME_CANDIDATES.includes(column.trim().toLowerCase());
    const maxSampleLen = state.rows.reduce(
      (max, r) => Math.max(max, String(r[column] ?? "").length),
      0
    );
    const isLongField = maxSampleLen > 45;
    wMm = 140;
    hMm = isName ? 13 : isLongField ? 22 : 11;
    fontSize = isName ? 18 : 11.5;
    bold = isName;
    align = isName ? "center" : "left";
    showLabel = !isName;
    showBorder = false;
  }

  const rawX = centerBox ? (SHEET_WIDTH_MM - wMm) / 2 : xMm - wMm / 2;
  const rawY = centerBox ? yMm : yMm - hMm / 2;
  const clampedX = clamp(rawX, 5, SHEET_WIDTH_MM - wMm - 5);
  const clampedY = clamp(rawY, 5, SHEET_HEIGHT_MM - hMm - 5);

  return {
    id: state.nextId++,
    kind,
    column,
    label,
    text,
    xMm: Math.round(clampedX * 10) / 10,
    yMm: Math.round(clampedY * 10) / 10,
    wMm,
    hMm,
    fontFamily,
    fontSize,
    bold,
    italic,
    underline,
    color,
    align,
    showLabel,
    showBorder,
  };
}

function createSheetItem(options) {
  const item = buildItemDefaults(options);
  state.items.push(item);
  state.selectedItemId = item.id;
  invalidateGenerated();
  updateGenerateState();
  pushHistory();
  renderItemToolbar();
  renderSheet();
}

function getEligibleFieldHeaders() {
  const firstRow = state.rows[0] || {};
  return state.headers.filter((h) => {
    const lower = h.trim().toLowerCase();
    const firstVal = String(firstRow[h] ?? "").toLowerCase();
    return !TECHNICAL_COLUMNS.has(lower) && !firstVal.includes("drive.google.com");
  });
}

function placeAllExcelFields() {
  if (!state.headers.length) return;
  const existingColumns = new Set(
    state.items.filter((it) => it.kind === "field").map((it) => it.column)
  );

  let nextY = 25;
  for (const it of state.items) {
    nextY = Math.max(nextY, it.yMm + it.hMm + 6);
  }

  for (const h of getEligibleFieldHeaders()) {
    if (existingColumns.has(h)) continue;

    if (nextY > SHEET_HEIGHT_MM - 20) nextY = 25;
    const item = buildItemDefaults({
      kind: "field",
      column: h,
      label: h,
      xMm: SHEET_WIDTH_MM / 2,
      yMm: nextY,
      centerBox: true,
    });
    state.items.push(item);
    state.selectedItemId = item.id;
    nextY += item.hMm + 5;
  }

  invalidateGenerated();
  updateGenerateState();
  pushHistory();
  renderItemToolbar();
  renderSheet();
}

function autoArrangeStarterLayout() {
  if (!state.headers.length) return;
  state.items = [];

  const photo = buildItemDefaults({
    kind: "photo",
    label: "Photo",
    xMm: SHEET_WIDTH_MM / 2,
    yMm: 22,
    centerBox: true,
  });
  state.items.push(photo);

  const fields = getEligibleFieldHeaders();
  const nameField = fields.find((h) => NAME_CANDIDATES.includes(h.trim().toLowerCase()));
  const orderedFields = nameField
    ? [nameField, ...fields.filter((h) => h !== nameField)]
    : fields;

  let nextY = photo.yMm + photo.hMm + 10;
  for (const h of orderedFields) {
    if (nextY > SHEET_HEIGHT_MM - 20) break;
    const item = buildItemDefaults({
      kind: "field",
      column: h,
      label: h,
      xMm: SHEET_WIDTH_MM / 2,
      yMm: nextY,
      centerBox: true,
    });
    state.items.push(item);
    state.selectedItemId = item.id;
    nextY += item.hMm + (h === nameField ? 8 : 5);
  }

  invalidateGenerated("Starter layout created. Adjust boxes or generate Word docs.");
  updateGenerateState();
  pushHistory();
  renderItemToolbar();
  renderSheet();
}

function duplicateSelectedItem() {
  const item = getSelectedItem();
  if (!item) return;
  const copy = {
    ...item,
    id: state.nextId++,
    xMm: Math.round(clamp(item.xMm + 4, 2, SHEET_WIDTH_MM - item.wMm - 2) * 10) / 10,
    yMm: Math.round(clamp(item.yMm + 4, 2, SHEET_HEIGHT_MM - item.hMm - 2) * 10) / 10,
  };
  state.items.push(copy);
  state.selectedItemId = copy.id;
  invalidateGenerated();
  updateGenerateState();
  pushHistory();
  renderItemToolbar();
  renderSheet();
}

function deleteSelectedItem() {
  if (state.selectedItemId === null) return;
  state.items = state.items.filter((it) => it.id !== state.selectedItemId);
  state.selectedItemId = null;
  invalidateGenerated();
  updateGenerateState();
  pushHistory();
  renderItemToolbar();
  renderSheet();
}

function formatGeometryHint(item) {
  return `${item.xMm},${item.yMm} · ${item.wMm}×${item.hMm} mm`;
}

function getSelectedItem() {
  return state.items.find((it) => it.id === state.selectedItemId) || null;
}

function renderItemToolbar() {
  const item = getSelectedItem();
  if (!item) {
    els.noSelectionHint.classList.remove("hidden");
    els.itemControls.classList.add("hidden");
    return;
  }

  els.noSelectionHint.classList.add("hidden");
  els.itemControls.classList.remove("hidden");

  const isPhoto = item.kind === "photo";
  const isField = item.kind === "field";
  const isText = item.kind === "text";

  els.itemFontFamily.classList.toggle("hidden", isPhoto);
  els.itemFontSize.classList.toggle("hidden", isPhoto);
  els.itemAlignSelect.classList.toggle("hidden", isPhoto);
  els.itemBoldBtn.classList.toggle("hidden", isPhoto);
  els.itemItalicBtn.classList.toggle("hidden", isPhoto);
  els.itemUnderlineBtn.classList.toggle("hidden", isPhoto);
  els.itemColorInput.classList.toggle("hidden", isPhoto);
  els.itemLabelWrap.classList.toggle("hidden", !isField);
  els.itemBorderWrap.classList.toggle("hidden", !isPhoto);
  els.itemTextInput.classList.toggle("hidden", !isText);

  els.itemFontFamily.value = item.fontFamily;
  els.itemFontSize.value = String(item.fontSize);
  els.itemAlignSelect.value = item.align;
  els.itemBoldBtn.classList.toggle("active-toggle", item.bold);
  els.itemItalicBtn.classList.toggle("active-toggle", item.italic);
  els.itemUnderlineBtn.classList.toggle("active-toggle", item.underline);
  els.itemColorInput.value = item.color;
  els.itemShowLabel.checked = item.showLabel;
  els.itemShowBorder.checked = item.showBorder;
  els.itemGeometryHint.textContent = formatGeometryHint(item);
  if (isText) els.itemTextInput.value = item.text;
}

async function renderSheet() {
  const token = ++activeRenderToken;

  const activeRow =
    state.previewRowIndex >= 0 && state.rows[state.previewRowIndex]
      ? state.rows[state.previewRowIndex]
      : null;

  const photoPreviews = new Map();
  if (activeRow) {
    const photoFile = findMatchingPhoto(activeRow, state.previewRowIndex + 1);
    if (photoFile) {
      for (const item of state.items) {
        if (item.kind !== "photo") continue;
        const processed = await getProcessedPhoto(
          photoFile,
          item.wMm,
          item.hMm,
          els.horizontalMode.value
        );
        if (token !== activeRenderToken) return;
        photoPreviews.set(item.id, processed.dataUrl);
      }
    }
  }

  if (token !== activeRenderToken) return;

  const existing = els.a4Sheet.querySelectorAll(".sheet-item");
  existing.forEach((node) => node.remove());

  els.sheetEmptyHint.classList.toggle("hidden", state.items.length > 0);

  for (const item of state.items) {
    const el = document.createElement("div");
    el.className = "sheet-item";
    if (item.id === state.selectedItemId) el.classList.add("selected");
    if (item.kind === "photo" && item.showBorder) el.classList.add("with-border");

    el.style.left = `${mmToPx(item.xMm)}px`;
    el.style.top = `${mmToPx(item.yMm)}px`;
    el.style.width = `${mmToPx(item.wMm)}px`;
    el.style.height = `${mmToPx(item.hMm)}px`;

    if (item.kind === "photo") {
      const box = document.createElement("div");
      box.className = "sheet-photo-content";
      const previewUrl = photoPreviews.get(item.id);
      if (activeRow && previewUrl) {
        const img = document.createElement("img");
        img.src = previewUrl;
        img.alt = "Photo";
        box.appendChild(img);
      } else {
        const ph = document.createElement("div");
        ph.className = "sheet-photo-placeholder";
        ph.textContent = activeRow ? "Photo Missing" : `Photo\n${Math.round(item.wMm) / 10} × ${Math.round(item.hMm) / 10} cm`;
        box.appendChild(ph);
      }
      el.appendChild(box);
    } else {
      const textBox = document.createElement("div");
      textBox.className = "sheet-text-content";
      textBox.style.fontFamily = `"${item.fontFamily}", sans-serif`;
      textBox.style.textAlign = item.align;
      textBox.style.fontSize = `${item.fontSize}pt`;
      textBox.style.fontWeight = item.bold ? "700" : "400";
      textBox.style.fontStyle = item.italic ? "italic" : "normal";
      textBox.style.textDecoration = item.underline ? "underline" : "none";
      textBox.style.color = item.color;

      const inner = document.createElement("div");
      if (item.kind === "text") {
        inner.textContent = item.text;
      } else {
        const valueText = activeRow
          ? String(activeRow[item.column] ?? "").trim() || "-"
          : `{${item.column}}`;
        if (item.showLabel) {
          const lblSpan = document.createElement("span");
          lblSpan.className = "sheet-field-label";
          lblSpan.style.color = item.color;
          lblSpan.textContent = `${item.column}: `;
          const valSpan = document.createElement("span");
          valSpan.textContent = valueText;
          inner.appendChild(lblSpan);
          inner.appendChild(valSpan);
        } else {
          inner.textContent = valueText;
        }
      }
      textBox.appendChild(inner);
      el.appendChild(textBox);
    }

    const resizeHandle = document.createElement("div");
    resizeHandle.className = "resize-handle";
    resizeHandle.addEventListener("pointerdown", (e) => startResizeItem(e, item, el));
    el.appendChild(resizeHandle);

    el.addEventListener("pointerdown", (e) => {
      if (e.target === resizeHandle) return;
      startMoveItem(e, item, el);
    });

    els.a4Sheet.appendChild(el);
  }
}

function startMoveItem(e, item, domEl) {
  e.preventDefault();
  e.stopPropagation();
  state.selectedItemId = item.id;
  renderItemToolbar();

  for (const node of els.a4Sheet.querySelectorAll(".sheet-item")) {
    node.classList.toggle("selected", node === domEl);
  }

  const startX = e.clientX;
  const startY = e.clientY;
  const origX = item.xMm;
  const origY = item.yMm;
  let moved = false;

  function onMove(ev) {
    const dxMm = pxToMm(ev.clientX - startX);
    const dyMm = pxToMm(ev.clientY - startY);
    let nextX = clamp(origX + dxMm, 2, SHEET_WIDTH_MM - item.wMm - 2);
    const nextY = clamp(origY + dyMm, 2, SHEET_HEIGHT_MM - item.hMm - 2);

    const centerTarget = (SHEET_WIDTH_MM - item.wMm) / 2;
    if (Math.abs(nextX - centerTarget) < 3.5) {
      nextX = centerTarget;
      els.centerGuide.classList.remove("hidden");
    } else {
      els.centerGuide.classList.add("hidden");
    }

    item.xMm = Math.round(nextX * 10) / 10;
    item.yMm = Math.round(nextY * 10) / 10;
    if (item.xMm !== origX || item.yMm !== origY) moved = true;
    domEl.style.left = `${mmToPx(item.xMm)}px`;
    domEl.style.top = `${mmToPx(item.yMm)}px`;
    els.itemGeometryHint.textContent = formatGeometryHint(item);
  }

  function onUp() {
    window.removeEventListener("pointermove", onMove);
    window.removeEventListener("pointerup", onUp);
    els.centerGuide.classList.add("hidden");
    if (moved) {
      invalidateGenerated();
      pushHistory();
    }
  }

  window.addEventListener("pointermove", onMove);
  window.addEventListener("pointerup", onUp);
}

function startResizeItem(e, item, domEl) {
  e.preventDefault();
  e.stopPropagation();

  const startX = e.clientX;
  const startY = e.clientY;
  const origW = item.wMm;
  const origH = item.hMm;
  let resized = false;

  function onMove(ev) {
    const dw = pxToMm(ev.clientX - startX);
    const dh = pxToMm(ev.clientY - startY);
    item.wMm = Math.round(clamp(origW + dw, 18, SHEET_WIDTH_MM - item.xMm - 4) * 10) / 10;
    const minH = item.kind === "photo" ? 20 : 8;
    item.hMm = Math.round(clamp(origH + dh, minH, SHEET_HEIGHT_MM - item.yMm - 4) * 10) / 10;
    if (item.wMm !== origW || item.hMm !== origH) resized = true;

    domEl.style.width = `${mmToPx(item.wMm)}px`;
    domEl.style.height = `${mmToPx(item.hMm)}px`;
    els.itemGeometryHint.textContent = formatGeometryHint(item);

    const ph = domEl.querySelector(".sheet-photo-placeholder");
    if (ph && state.previewRowIndex < 0) {
      ph.textContent = `Photo\n${Math.round(item.wMm) / 10} × ${Math.round(item.hMm) / 10} cm`;
    }
  }

  function onUp() {
    window.removeEventListener("pointermove", onMove);
    window.removeEventListener("pointerup", onUp);
    if (resized) {
      invalidateGenerated();
      pushHistory();
      renderSheet();
    }
  }

  window.addEventListener("pointermove", onMove);
  window.addEventListener("pointerup", onUp);
}

function toWordAlign(align) {
  return align === "justify" ? "both" : align;
}

function buildTextBoxParagraphsXml(item, row) {
  const jcVal = toWordAlign(item.align);
  const szHalfPt = Math.round(item.fontSize * 2);
  const fontName = escapeXml(item.fontFamily || "Calibri");
  const colorHex = escapeXml(String(item.color || "#111111").replace("#", "").toUpperCase());
  const boldTag = item.bold ? "<w:b/>" : "";
  const italicTag = item.italic ? "<w:i/>" : "";
  const underlineTag = item.underline ? '<w:u w:val="single"/>' : "";
  const fontXml = `<w:rFonts w:ascii="${fontName}" w:hAnsi="${fontName}"/>`;

  const makeParagraph = (runsXml) =>
    `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="${jcVal}"/></w:pPr>${runsXml}</w:p>`;

  if (item.kind === "text") {
    const lines = String(item.text ?? "").split(/\r?\n/);
    return lines
      .map((line) =>
        makeParagraph(
          `<w:r><w:rPr>${fontXml}${boldTag}${italicTag}${underlineTag}<w:color w:val="${colorHex}"/><w:sz w:val="${szHalfPt}"/></w:rPr><w:t xml:space="preserve">${escapeXml(line)}</w:t></w:r>`
        )
      )
      .join("");
  }

  const val = String(row[item.column] ?? "").trim() || "-";
  const lines = val.split(/\r?\n/);
  return lines
    .map((line, idx) => {
      const labelRun =
        idx === 0 && item.showLabel
          ? `<w:r><w:rPr>${fontXml}<w:b/>${italicTag}${underlineTag}<w:color w:val="${colorHex}"/><w:sz w:val="${szHalfPt}"/></w:rPr><w:t xml:space="preserve">${escapeXml(item.column + ": ")}</w:t></w:r>`
          : "";
      const valRun = `<w:r><w:rPr>${fontXml}${boldTag}${italicTag}${underlineTag}<w:color w:val="${colorHex}"/><w:sz w:val="${szHalfPt}"/></w:rPr><w:t xml:space="preserve">${escapeXml(line)}</w:t></w:r>`;
      return makeParagraph(labelRun + valRun);
    })
    .join("");
}

function buildTextBoxXml(item, txbxParagraphsXml, shapeId) {
  const xEmu = mmToEmu(item.xMm);
  const yEmu = mmToEmu(item.yMm);
  const wEmu = mmToEmu(item.wMm);
  const hEmu = mmToEmu(item.hMm);

  const xPt = mmToPt(item.xMm);
  const yPt = mmToPt(item.yMm);
  const wPt = mmToPt(item.wMm);
  const hPt = mmToPt(item.hMm);

  // Never emit borders for text boxes in generated Word documents.
  const lineXml = `<a:ln w="0"><a:noFill/></a:ln>`;
  const vmlStrokeAttr = `stroked="f" strokeweight="0pt"`;
  const vmlStrokeChild = `<v:stroke on="f"/>`;

  return `<w:p>
    <w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>
    <w:r>
      <mc:AlternateContent>
        <mc:Choice Requires="wps">
          <w:drawing>
            <wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${251658240 + shapeId}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
              <wp:simplePos x="0" y="0"/>
              <wp:positionH relativeFrom="page"><wp:posOffset>${xEmu}</wp:posOffset></wp:positionH>
              <wp:positionV relativeFrom="page"><wp:posOffset>${yEmu}</wp:posOffset></wp:positionV>
              <wp:extent cx="${wEmu}" cy="${hEmu}"/>
              <wp:effectExtent l="0" t="0" r="0" b="0"/>
              <wp:wrapNone/>
              <wp:docPr id="${shapeId}" name="TextBox_${shapeId}"/>
              <wp:cNvGraphicFramePr><a:graphicFrameLocks/></wp:cNvGraphicFramePr>
              <a:graphic>
                <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                  <wps:wsp>
                    <wps:cNvSpPr txBox="1"/>
                    <wps:spPr>
                      <a:xfrm><a:off x="0" y="0"/><a:ext cx="${wEmu}" cy="${hEmu}"/></a:xfrm>
                      <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                      <a:noFill/>
                      ${lineXml}
                    </wps:spPr>
                    <wps:txbx>
                      <w:txbxContent>
                        ${txbxParagraphsXml}
                      </w:txbxContent>
                    </wps:txbx>
                    <wps:bodyPr rot="0" vert="horz" wrap="square" lIns="76200" tIns="50800" rIns="76200" bIns="50800" anchor="ctr">
                      <a:spAutoFit/>
                    </wps:bodyPr>
                  </wps:wsp>
                </a:graphicData>
              </a:graphic>
            </wp:anchor>
          </w:drawing>
        </mc:Choice>
        <mc:Fallback>
          <w:pict>
            <v:rect style="position:absolute;margin-left:${xPt}pt;margin-top:${yPt}pt;width:${wPt}pt;height:${hPt}pt;z-index:${shapeId}" filled="f" ${vmlStrokeAttr}>
              ${vmlStrokeChild}
              <v:textbox inset="6pt,4pt,6pt,4pt">
                <w:txbxContent>
                  ${txbxParagraphsXml}
                </w:txbxContent>
              </v:textbox>
            </v:rect>
          </w:pict>
        </mc:Fallback>
      </mc:AlternateContent>
    </w:r>
  </w:p>`;
}

async function buildEntryBodyXml(row, rowIndex, horizontalMode, counters, images) {
  const paragraphsXml = [];

  for (const item of state.items) {
    if (item.kind === "photo") {
      const photoFile = findMatchingPhoto(row, rowIndex);
      if (photoFile) {
        const processed = await getProcessedPhoto(photoFile, item.wMm, item.hMm, horizontalMode);
        const imgNum = counters.image++;
        const relId = `rId${imgNum}`;
        const mediaPath = `media/image${imgNum}.png`;
        images.push({ relId, mediaPath, bytes: processed.pngBytes });

        const shapeId = counters.shape++;
        const xEmu = mmToEmu(item.xMm);
        const yEmu = mmToEmu(item.yMm);
        const wEmu = mmToEmu(item.wMm);
        const hEmu = mmToEmu(item.hMm);
        const photoLineXml = item.showBorder
          ? `<a:ln w="9525"><a:solidFill><a:srgbClr val="BDBDBD"/></a:solidFill></a:ln>`
          : `<a:ln w="0"><a:noFill/></a:ln>`;

        paragraphsXml.push(`<w:p>
          <w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>
          <w:r>
            <w:drawing>
              <wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${251658240 + shapeId}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
                <wp:simplePos x="0" y="0"/>
                <wp:positionH relativeFrom="page"><wp:posOffset>${xEmu}</wp:posOffset></wp:positionH>
                <wp:positionV relativeFrom="page"><wp:posOffset>${yEmu}</wp:posOffset></wp:positionV>
                <wp:extent cx="${wEmu}" cy="${hEmu}"/>
                <wp:effectExtent l="0" t="0" r="0" b="0"/>
                <wp:wrapNone/>
                <wp:docPr id="${shapeId}" name="Photo_${shapeId}"/>
                <wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>
                <a:graphic>
                  <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                    <pic:pic>
                      <pic:nvPicPr>
                        <pic:cNvPr id="0" name="image${imgNum}.png"/>
                        <pic:cNvPicPr/>
                      </pic:nvPicPr>
                      <pic:blipFill>
                        <a:blip r:embed="${relId}"/>
                        <a:stretch><a:fillRect/></a:stretch>
                      </pic:blipFill>
                      <pic:spPr>
                        <a:xfrm><a:off x="0" y="0"/><a:ext cx="${wEmu}" cy="${hEmu}"/></a:xfrm>
                        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                        ${photoLineXml}
                      </pic:spPr>
                    </pic:pic>
                  </a:graphicData>
                </a:graphic>
              </wp:anchor>
            </w:drawing>
          </w:r>
        </w:p>`);
      } else {
        const shapeId = counters.shape++;
        const missingParagraph = `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:color w:val="B91C1C"/><w:sz w:val="20"/></w:rPr><w:t>Photo Missing</w:t></w:r></w:p>`;
        paragraphsXml.push(buildTextBoxXml({ ...item, align: "center" }, missingParagraph, shapeId));
      }
      continue;
    }

    const shapeId = counters.shape++;
    const txbxParagraphsXml = buildTextBoxParagraphsXml(item, row);
    paragraphsXml.push(buildTextBoxXml(item, txbxParagraphsXml, shapeId));
  }

  return paragraphsXml.join("\n");
}

function assembleDocxZip(bodyXml, images) {
  const zip = new JSZip();

  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`
  );

  zip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`
  );

  const imageRelsXml = images
    .map(
      (img) =>
        `<Relationship Id="${img.relId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${img.mediaPath}"/>`
    )
    .join("\n  ");

  zip.file(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${imageRelsXml}
</Relationships>`
  );

  for (const img of images) {
    zip.file(`word/${img.mediaPath}`, img.bytes);
  }

  zip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
  xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:v="urn:schemas-microsoft-com:vml"
  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
  xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  mc:Ignorable="wps">
  <w:body>
    ${bodyXml}
    <w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p>
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134"/>
    </w:sectPr>
  </w:body>
</w:document>`
  );

  return zip.generateAsync({
    type: "blob",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });
}

async function buildTemplateDocxBlob(row, rowIndex, horizontalMode) {
  const images = [];
  const counters = { image: 1, shape: 1 };
  const bodyXml = await buildEntryBodyXml(row, rowIndex, horizontalMode, counters, images);
  return assembleDocxZip(bodyXml, images);
}

async function buildCombinedDocxBlob(horizontalMode) {
  const images = [];
  const counters = { image: 1, shape: 1 };
  const sections = [];

  for (let i = 0; i < state.rows.length; i++) {
    if (i > 0) {
      sections.push(
        `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>`
      );
    }
    const entryXml = await buildEntryBodyXml(state.rows[i], i + 1, horizontalMode, counters, images);
    sections.push(entryXml);
  }

  return assembleDocxZip(sections.join("\n"), images);
}

function triggerDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function renderEntriesList() {
  els.entryCount.textContent = String(state.rows.length);
  els.entriesList.innerHTML = "";
  els.entriesFilterWrap.classList.toggle("hidden", state.rows.length === 0);

  if (!state.rows.length) {
    els.matchSummary.textContent = "";
    const p = document.createElement("p");
    p.className = "hint empty-entries";
    p.textContent = "No Excel rows loaded yet.";
    els.entriesList.appendChild(p);
    return;
  }

  let matchedCount = 0;
  const query = state.entryFilter.trim().toLowerCase();
  let visibleCount = 0;

  state.rows.forEach((row, idx) => {
    const rowIndex = idx + 1;
    const title = findEntryLabel(row, rowIndex);
    const photoFile = findMatchingPhoto(row, rowIndex);
    if (photoFile) matchedCount++;

    const photoName = photoFile ? photoFile.name : "";
    if (
      query &&
      !title.toLowerCase().includes(query) &&
      !photoName.toLowerCase().includes(query) &&
      !String(rowIndex).includes(query)
    ) {
      return;
    }
    visibleCount++;

    const genItem = state.generated[idx];

    const rowEl = document.createElement("div");
    rowEl.className = "entry-row";
    if (state.previewRowIndex === idx) rowEl.classList.add("active");

    const meta = document.createElement("div");
    meta.className = "entry-meta";

    const titleEl = document.createElement("div");
    titleEl.className = "entry-title";
    titleEl.textContent = `${rowIndex}. ${title}`;

    const photoEl = document.createElement("div");
    photoEl.className = photoFile ? "entry-photo" : "entry-photo missing";
    photoEl.textContent = photoFile ? photoFile.name : "Missing (drop photo here)";

    meta.appendChild(titleEl);
    meta.appendChild(photoEl);
    rowEl.appendChild(meta);

    if (genItem) {
      const dlBtn = document.createElement("button");
      dlBtn.type = "button";
      dlBtn.className = "btn btn-secondary btn-small";
      dlBtn.textContent = ".docx";
      dlBtn.addEventListener("click", (e) => {
        e.stopPropagation();
        triggerDownload(genItem.docxBlob, genItem.docFilename);
      });
      rowEl.appendChild(dlBtn);
    }

    rowEl.addEventListener("click", () => {
      state.previewRowIndex = idx;
      els.previewSelect.value = String(idx);
      renderEntriesList();
      renderSheet();
    });

    rowEl.addEventListener("dragover", (e) => {
      if (e.dataTransfer.types.includes("Files")) {
        e.preventDefault();
        rowEl.classList.add("row-drop-target");
      }
    });

    rowEl.addEventListener("dragleave", () => {
      rowEl.classList.remove("row-drop-target");
    });

    rowEl.addEventListener("drop", async (e) => {
      if (!e.dataTransfer.files || !e.dataTransfer.files.length) return;
      e.preventDefault();
      rowEl.classList.remove("row-drop-target");
      const file = Array.from(e.dataTransfer.files).find((f) => IMAGE_EXTENSIONS.has(getExt(f.name)));
      if (!file) return;
      state.rowPhotoOverrides.set(rowIndex, file);
      if (state.generated.length > 0) {
        await generateAllDocs();
      } else {
        renderEntriesList();
        renderSheet();
      }
    });

    els.entriesList.appendChild(rowEl);
  });

  els.matchSummary.textContent = `${matchedCount}/${state.rows.length} matched`;

  if (visibleCount === 0) {
    const p = document.createElement("p");
    p.className = "hint empty-entries";
    p.textContent = "No matching entries.";
    els.entriesList.appendChild(p);
  }
}

async function generateAllDocs() {
  if (!state.rows.length || !state.items.length) return;

  const horizontalMode = els.horizontalMode.value;
  els.generateBtn.disabled = true;
  els.downloadZipBtn.disabled = true;
  els.downloadCombinedBtn.disabled = true;
  els.statusMsg.textContent = "Generating Word documents...";

  const results = [];
  for (let i = 0; i < state.rows.length; i++) {
    const rowIndex = i + 1;
    const row = state.rows[i];
    const label = findEntryLabel(row, rowIndex);
    const docxBlob = await buildTemplateDocxBlob(row, rowIndex, horizontalMode);
    results.push({
      rowIndex,
      docFilename: `${rowIndex}_${sanitizeFilename(label)}.docx`,
      docxBlob,
    });
  }

  state.generated = results;
  els.generateBtn.disabled = false;
  els.downloadZipBtn.disabled = results.length === 0;
  els.downloadCombinedBtn.disabled = results.length === 0;
  els.statusMsg.textContent = `${results.length} Word document(s) generated from your template.`;
  renderEntriesList();
}

async function downloadAllZip() {
  if (!state.generated.length) return;
  const zip = new JSZip();
  for (const item of state.generated) {
    zip.file(item.docFilename, item.docxBlob);
  }
  const blob = await zip.generateAsync({ type: "blob" });
  triggerDownload(blob, "word_documents.zip");
}

async function downloadCombinedDocx() {
  if (!state.rows.length || !state.items.length) return;
  els.downloadCombinedBtn.disabled = true;
  els.statusMsg.textContent = "Building combined Word document...";
  try {
    const blob = await buildCombinedDocxBlob(els.horizontalMode.value);
    triggerDownload(blob, "all_entries_combined.docx");
    els.statusMsg.textContent = `Combined .docx downloaded (${state.rows.length} pages).`;
  } finally {
    els.downloadCombinedBtn.disabled = state.generated.length === 0;
  }
}

function saveTemplateFile() {
  const payload = {
    version: 1,
    horizontalMode: els.horizontalMode.value,
    showGrid: state.showGrid,
    items: state.items,
  };
  const blob = new Blob([JSON.stringify(payload, null, 2)], { type: "application/json" });
  triggerDownload(blob, "photo_to_word_layout.json");
  els.statusMsg.textContent = "Layout saved to photo_to_word_layout.json.";
}

async function loadTemplateFile(file) {
  if (!file) return;
  try {
    const parsed = JSON.parse(await file.text());
    const imported = sanitizeImportedItems(parsed.items);
    if (!imported.length && (!Array.isArray(parsed.items) || parsed.items.length > 0)) {
      els.statusMsg.textContent = "Invalid layout file.";
      return;
    }
    if (parsed.horizontalMode && [...els.horizontalMode.options].some((o) => o.value === parsed.horizontalMode)) {
      els.horizontalMode.value = parsed.horizontalMode;
    }
    if (typeof parsed.showGrid === "boolean") {
      state.showGrid = parsed.showGrid;
      applyGridVisibility();
    }
    state.items = imported;
    state.selectedItemId = null;
    invalidateGenerated("Layout loaded from file.");
    updateGenerateState();
    pushHistory();
    renderItemToolbar();
    renderSheet();
  } catch (err) {
    els.statusMsg.textContent = "Could not parse layout JSON file.";
  }
}

function stepPreview(delta) {
  if (!state.rows.length) return;
  let next = state.previewRowIndex + delta;
  if (next < -1) next = state.rows.length - 1;
  if (next >= state.rows.length) next = -1;
  state.previewRowIndex = next;
  els.previewSelect.value = String(next);
  renderEntriesList();
  renderSheet();
}

async function handleExcelFile(file) {
  if (!file) return;
  const ext = getExt(file.name);
  if (!EXCEL_EXTENSIONS.has(ext)) {
    els.excelStatus.textContent = "Unsupported file type. Use .xlsx, .xls, or .csv.";
    return;
  }
  const buf = await file.arrayBuffer();
  parseWorkbookBuffer(buf);
  els.excelStatus.textContent = `${file.name} (${state.rows.length} rows)`;
}

async function loadSampleData() {
  els.statusMsg.textContent = "Loading sample data...";
  try {
    const excelResp = await fetch("responses.xlsx");
    if (!excelResp.ok) throw new Error("Could not fetch responses.xlsx");
    const excelBuf = await excelResp.arrayBuffer();
    parseWorkbookBuffer(excelBuf);
    els.excelStatus.textContent = `responses.xlsx (${state.rows.length} rows)`;

    const sampleNames = ["1.jpg", "2.jpg", "3.jpg", "4.jpg", "5.png", "6.jpg"];
    const files = [];
    for (const name of sampleNames) {
      const resp = await fetch(`photos/${name}`);
      if (!resp.ok) continue;
      const blob = await resp.blob();
      files.push(new File([blob], name, { type: blob.type || "image/jpeg" }));
    }

    indexPhotoFiles(files);
    els.statusMsg.textContent = "Sample files loaded. Drag Photo and field text boxes onto the sheet.";
  } catch (err) {
    els.statusMsg.textContent = "Sample loading requires GitHub Pages or a local server; drop your files above.";
  }
}

function setupDropZone(zone, inputEl, onFiles) {
  zone.addEventListener("click", (e) => {
    if (e.target === els.folderBtn) return;
    inputEl.click();
  });

  zone.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      inputEl.click();
    }
  });

  zone.addEventListener("dragover", (e) => {
    e.preventDefault();
    zone.classList.add("drag-over");
  });

  zone.addEventListener("dragleave", () => {
    zone.classList.remove("drag-over");
  });

  zone.addEventListener("drop", async (e) => {
    e.preventDefault();
    zone.classList.remove("drag-over");
    const files = await extractDroppedFiles(e.dataTransfer);
    if (files.length) onFiles(files);
  });
}

setupDropZone(els.excelDropZone, els.excelInput, async (files) => {
  const excelFile = files.find((f) => EXCEL_EXTENSIONS.has(getExt(f.name))) || files[0];
  await handleExcelFile(excelFile);
});

setupDropZone(els.photosDropZone, els.photosInput, (files) => {
  indexPhotoFiles(files);
});

els.excelInput.addEventListener("change", async (e) => {
  await handleExcelFile(e.target.files[0]);
});

els.photosInput.addEventListener("change", (e) => {
  indexPhotoFiles(e.target.files);
});

els.folderBtn.addEventListener("click", (e) => {
  e.stopPropagation();
  els.folderInput.click();
});

els.folderInput.addEventListener("change", (e) => {
  indexPhotoFiles(e.target.files);
});

els.paletteBody.addEventListener("dragstart", (e) => {
  const item = e.target.closest(".palette-item");
  if (!item) return;
  const payload = {
    kind: item.dataset.kind,
    column: item.dataset.column || "",
    label: item.dataset.label || "",
  };
  e.dataTransfer.setData("application/x-sheet-component", JSON.stringify(payload));
  e.dataTransfer.effectAllowed = "copy";
});

els.a4Sheet.addEventListener("dragover", (e) => {
  if (e.dataTransfer.types.includes("application/x-sheet-component")) {
    e.preventDefault();
    els.a4Sheet.classList.add("sheet-drag-over");
  }
});

els.a4Sheet.addEventListener("dragleave", () => {
  els.a4Sheet.classList.remove("sheet-drag-over");
});

els.a4Sheet.addEventListener("drop", (e) => {
  const raw = e.dataTransfer.getData("application/x-sheet-component");
  if (!raw) return;
  e.preventDefault();
  els.a4Sheet.classList.remove("sheet-drag-over");
  const payload = JSON.parse(raw);
  const rect = els.a4Sheet.getBoundingClientRect();
  const xMm = pxToMm(e.clientX - rect.left);
  const yMm = pxToMm(e.clientY - rect.top);
  createSheetItem({ ...payload, xMm, yMm });
});

els.a4Sheet.addEventListener("pointerdown", (e) => {
  if (e.target === els.a4Sheet || e.target === els.sheetEmptyHint) {
    state.selectedItemId = null;
    renderItemToolbar();
    renderSheet();
  }
});

els.centerItemBtn.addEventListener("click", () => {
  const item = getSelectedItem();
  if (!item) return;
  item.xMm = Math.round(((SHEET_WIDTH_MM - item.wMm) / 2) * 10) / 10;
  invalidateGenerated();
  pushHistory();
  renderItemToolbar();
  renderSheet();
});

els.itemFontFamily.addEventListener("change", () => {
  const item = getSelectedItem();
  if (!item) return;
  item.fontFamily = els.itemFontFamily.value;
  invalidateGenerated();
  pushHistory();
  renderSheet();
});

els.itemFontSize.addEventListener("change", () => {
  const item = getSelectedItem();
  if (!item) return;
  item.fontSize = clamp(parseInt(els.itemFontSize.value, 10) || 12, 8, 48);
  invalidateGenerated();
  pushHistory();
  renderSheet();
});

els.itemAlignSelect.addEventListener("change", () => {
  const item = getSelectedItem();
  if (!item) return;
  item.align = els.itemAlignSelect.value;
  invalidateGenerated();
  pushHistory();
  renderSheet();
});

els.itemBoldBtn.addEventListener("click", () => {
  const item = getSelectedItem();
  if (!item) return;
  item.bold = !item.bold;
  invalidateGenerated();
  pushHistory();
  renderItemToolbar();
  renderSheet();
});

els.itemItalicBtn.addEventListener("click", () => {
  const item = getSelectedItem();
  if (!item) return;
  item.italic = !item.italic;
  invalidateGenerated();
  pushHistory();
  renderItemToolbar();
  renderSheet();
});

els.itemUnderlineBtn.addEventListener("click", () => {
  const item = getSelectedItem();
  if (!item) return;
  item.underline = !item.underline;
  invalidateGenerated();
  pushHistory();
  renderItemToolbar();
  renderSheet();
});

els.itemColorInput.addEventListener("input", () => {
  const item = getSelectedItem();
  if (!item) return;
  item.color = els.itemColorInput.value;
  invalidateGenerated();
  saveLayoutToStorage();
  renderSheet();
});

els.itemColorInput.addEventListener("change", () => {
  if (getSelectedItem()) pushHistory();
});

els.itemShowLabel.addEventListener("change", () => {
  const item = getSelectedItem();
  if (!item) return;
  item.showLabel = els.itemShowLabel.checked;
  invalidateGenerated();
  pushHistory();
  renderSheet();
});

els.itemShowBorder.addEventListener("change", () => {
  const item = getSelectedItem();
  if (!item) return;
  item.showBorder = els.itemShowBorder.checked;
  invalidateGenerated();
  pushHistory();
  renderSheet();
});

els.itemTextInput.addEventListener("input", () => {
  const item = getSelectedItem();
  if (!item) return;
  item.text = els.itemTextInput.value;
  invalidateGenerated();
  saveLayoutToStorage();
  renderSheet();
});

els.itemTextInput.addEventListener("change", () => {
  if (getSelectedItem()) pushHistory();
});

els.duplicateItemBtn.addEventListener("click", duplicateSelectedItem);
els.deleteItemBtn.addEventListener("click", deleteSelectedItem);

els.clearSheetBtn.addEventListener("click", () => {
  if (!state.items.length) return;
  state.items = [];
  state.selectedItemId = null;
  invalidateGenerated();
  updateGenerateState();
  pushHistory();
  renderItemToolbar();
  renderSheet();
  renderEntriesList();
});

els.placeAllFieldsBtn.addEventListener("click", placeAllExcelFields);
els.autoLayoutBtn.addEventListener("click", autoArrangeStarterLayout);

els.previewSelect.addEventListener("change", () => {
  state.previewRowIndex = parseInt(els.previewSelect.value, 10);
  renderEntriesList();
  renderSheet();
});

els.prevPreviewBtn.addEventListener("click", () => stepPreview(-1));
els.nextPreviewBtn.addEventListener("click", () => stepPreview(1));

els.showGridCheck.addEventListener("change", () => {
  state.showGrid = els.showGridCheck.checked;
  applyGridVisibility();
  saveLayoutToStorage();
});

els.undoBtn.addEventListener("click", undo);
els.redoBtn.addEventListener("click", redo);

els.matchColSelect.addEventListener("change", () => {
  state.matchColumn = els.matchColSelect.value;
  invalidateGenerated();
  renderEntriesList();
  renderSheet();
});

els.horizontalMode.addEventListener("change", () => {
  invalidateGenerated();
  saveLayoutToStorage();
  renderSheet();
});

els.entriesFilterInput.addEventListener("input", () => {
  state.entryFilter = els.entriesFilterInput.value;
  renderEntriesList();
});

els.saveTemplateBtn.addEventListener("click", saveTemplateFile);
els.loadTemplateBtn.addEventListener("click", () => els.templateInput.click());
els.templateInput.addEventListener("change", async (e) => {
  await loadTemplateFile(e.target.files[0]);
  els.templateInput.value = "";
});

els.generateBtn.addEventListener("click", generateAllDocs);
els.downloadZipBtn.addEventListener("click", downloadAllZip);
els.downloadCombinedBtn.addEventListener("click", downloadCombinedDocx);
els.loadSampleBtn.addEventListener("click", loadSampleData);

document.addEventListener("keydown", (e) => {
  const activeTag = document.activeElement ? document.activeElement.tagName : "";
  const isTyping = activeTag === "INPUT" || activeTag === "TEXTAREA" || activeTag === "SELECT";

  if (e.key === "Escape") {
    if (isTyping) document.activeElement.blur();
    if (state.selectedItemId !== null) {
      state.selectedItemId = null;
      renderItemToolbar();
      renderSheet();
    }
    return;
  }

  if (isTyping) return;

  const mod = e.ctrlKey || e.metaKey;
  if (mod && e.key.toLowerCase() === "z") {
    e.preventDefault();
    if (e.shiftKey) redo();
    else undo();
    return;
  }
  if (mod && e.key.toLowerCase() === "y") {
    e.preventDefault();
    redo();
    return;
  }
  if (mod && e.key.toLowerCase() === "d") {
    if (getSelectedItem()) {
      e.preventDefault();
      duplicateSelectedItem();
    }
    return;
  }

  const item = getSelectedItem();
  if (!item) return;

  if (e.key === "Delete" || e.key === "Backspace") {
    e.preventDefault();
    deleteSelectedItem();
    return;
  }

  const step = e.shiftKey ? 2 : 0.5;
  let dx = 0;
  let dy = 0;
  if (e.key === "ArrowLeft") dx = -step;
  else if (e.key === "ArrowRight") dx = step;
  else if (e.key === "ArrowUp") dy = -step;
  else if (e.key === "ArrowDown") dy = step;

  if (dx !== 0 || dy !== 0) {
    e.preventDefault();
    item.xMm = Math.round(clamp(item.xMm + dx, 2, SHEET_WIDTH_MM - item.wMm - 2) * 10) / 10;
    item.yMm = Math.round(clamp(item.yMm + dy, 2, SHEET_HEIGHT_MM - item.hMm - 2) * 10) / 10;
    invalidateGenerated();
    pushHistory();
    renderItemToolbar();
    renderSheet();
  }
});

restoreLayoutFromStorage();
applyGridVisibility();
pushHistory();
updateGenerateState();
renderItemToolbar();
renderSheet();

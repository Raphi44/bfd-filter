const COLUMNS_TO_REMOVE = [
  "address",
  "alarm name",
  "effected customers",
  "node",
  "console status",
  "ticket number",
  "user update",
  "cellcom customers",
  "hot customers",
  "ibc customers",
  "alarm number",
  "asset number",
  "family status",
  "parent alarm",
  "severity",
  "supression end time",
  "suppression end time",
  "alarm status",
  "acknowledge",
  "can be reopened",
  "ibc customers breakdown",
  "service alarm end time",
  "suppress comments",
];

const NEW_COLUMNS = ["הערות נוק", "הערות הנדסה"];
const ENTITY_TYPE_HEADER = "entity type";

const dropzone = document.getElementById("dropzone");
const fileInput = document.getElementById("fileInput");
const fileInfo = document.getElementById("fileInfo");
const fileNameEl = document.getElementById("fileName");
const clearBtn = document.getElementById("clearBtn");
const preview = document.getElementById("preview");
const processBtn = document.getElementById("processBtn");
const statusEl = document.getElementById("status");
const exportNameEl = document.getElementById("exportName");

let selectedFile = null;
let parsedWorkbook = null;

exportNameEl.textContent = `${getExportFileName()}.xlsx`;

function normalizeHeader(value) {
  return String(value ?? "")
    .trim()
    .toLowerCase()
    .replace(/\s+/g, " ");
}

function getExportFileName() {
  const yesterday = new Date();
  yesterday.setDate(yesterday.getDate() - 1);

  const dd = String(yesterday.getDate()).padStart(2, "0");
  const mm = String(yesterday.getMonth() + 1).padStart(2, "0");
  const yy = String(yesterday.getFullYear()).slice(-2);

  return `BFD ${dd}-${mm}-${yy}`;
}

function setStatus(message, type = "") {
  statusEl.textContent = message;
  statusEl.className = `status${type ? ` ${type}` : ""}`;
}

function findHeaderRowIndex(rows) {
  for (let i = 0; i < Math.min(rows.length, 10); i++) {
    const row = rows[i];
    if (!row) continue;

    const normalized = row.map(normalizeHeader);
    if (normalized.includes(ENTITY_TYPE_HEADER)) {
      return i;
    }
  }

  return 0;
}

function sheetToRows(sheet) {
  return XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    raw: false,
    defval: "",
  });
}

function rowsToObjects(rows, headerRowIndex) {
  const headers = rows[headerRowIndex].map((cell) => String(cell ?? "").trim());
  const dataRows = rows.slice(headerRowIndex + 1).filter((row) => {
    return row.some((cell) => String(cell ?? "").trim() !== "");
  });

  return dataRows.map((row) => {
    const obj = {};
    headers.forEach((header, index) => {
      if (header) {
        obj[header] = row[index] ?? "";
      }
    });
    return obj;
  });
}

function findEntityTypeKey(headers) {
  return headers.find((header) => normalizeHeader(header) === ENTITY_TYPE_HEADER);
}

function shouldKeepRow(row, entityTypeKey) {
  const entityType = String(row[entityTypeKey] ?? "").toUpperCase();
  if (entityType.includes("ISIS") || entityType.includes("BGP")) {
    return false;
  }
  return entityType.includes("BFD");
}

function processData(rows, headerRowIndex) {
  const headers = rows[headerRowIndex].map((cell) => String(cell ?? "").trim());
  const entityTypeKey = findEntityTypeKey(headers);

  if (!entityTypeKey) {
    throw new Error('לא נמצאה עמודת "Entity Type" בקובץ');
  }

  const objects = rowsToObjects(rows, headerRowIndex);
  const sourceCount = objects.length;

  const filtered = objects.filter((row) => shouldKeepRow(row, entityTypeKey));

  const removeSet = new Set(COLUMNS_TO_REMOVE);
  const keptHeaders = headers.filter((header) => {
    return header && !removeSet.has(normalizeHeader(header));
  });

  const outputRows = filtered.map((row) => {
    const out = {};
    keptHeaders.forEach((header) => {
      out[header] = row[header] ?? "";
    });
    NEW_COLUMNS.forEach((col) => {
      out[col] = "";
    });
    return out;
  });

  const outputHeaders = [...keptHeaders, ...NEW_COLUMNS];

  return {
    sourceCount,
    bfdCount: filtered.length,
    outputHeaders,
    outputRows,
  };
}

const THIN_BORDER = {
  top: { style: "thin", color: { rgb: "000000" } },
  bottom: { style: "thin", color: { rgb: "000000" } },
  left: { style: "thin", color: { rgb: "000000" } },
  right: { style: "thin", color: { rgb: "000000" } },
};

const HEADER_CELL_STYLE = {
  font: { bold: true },
  fill: { fgColor: { rgb: "FFFF00" }, patternType: "solid" },
  border: THIN_BORDER,
};

const DATA_CELL_STYLE = {
  border: THIN_BORDER,
};

function applySheetStyles(sheet) {
  const range = XLSX.utils.decode_range(sheet["!ref"]);

  for (let row = range.s.r; row <= range.e.r; row++) {
    for (let col = range.s.c; col <= range.e.c; col++) {
      const address = XLSX.utils.encode_cell({ r: row, c: col });

      if (!sheet[address]) {
        sheet[address] = { t: "s", v: "" };
      }

      sheet[address].s = row === range.s.r ? HEADER_CELL_STYLE : DATA_CELL_STYLE;
    }
  }
}

function objectsToSheet(headers, rows) {
  const aoa = [headers, ...rows.map((row) => headers.map((header) => row[header] ?? ""))];
  const sheet = XLSX.utils.aoa_to_sheet(aoa);
  applySheetStyles(sheet);
  return sheet;
}

function readFile(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();

    reader.onload = (event) => {
      try {
        const data = new Uint8Array(event.target.result);
        const workbook = XLSX.read(data, { type: "array", cellDates: true });
        resolve(workbook);
      } catch (error) {
        reject(error);
      }
    };

    reader.onerror = () => reject(new Error("שגיאה בקריאת הקובץ"));
    reader.readAsArrayBuffer(file);
  });
}

function updatePreview(workbook) {
  const sheetName = workbook.SheetNames[0];
  const sheet = workbook.Sheets[sheetName];
  const rows = sheetToRows(sheet);
  const headerRowIndex = findHeaderRowIndex(rows);
  const result = processData(rows, headerRowIndex);

  document.getElementById("statSource").textContent = result.sourceCount;
  document.getElementById("statBfd").textContent = result.bfdCount;
  document.getElementById("statCols").textContent = result.outputHeaders.length;

  preview.classList.remove("hidden");
}

async function handleFile(file) {
  if (!file) return;

  const validExt = /\.(xlsx|xls|csv)$/i.test(file.name);
  if (!validExt) {
    setStatus("יש להעלות קובץ Excel (.xlsx, .xls) או CSV", "error");
    return;
  }

  selectedFile = file;
  fileNameEl.textContent = file.name;
  fileInfo.classList.remove("hidden");
  processBtn.disabled = false;
  setStatus("");

  try {
    parsedWorkbook = await readFile(file);
    updatePreview(parsedWorkbook);
  } catch (error) {
    setStatus(`שגיאה בטעינת הקובץ: ${error.message}`, "error");
    processBtn.disabled = true;
  }
}

function clearFile() {
  selectedFile = null;
  parsedWorkbook = null;
  fileInput.value = "";
  fileInfo.classList.add("hidden");
  preview.classList.add("hidden");
  processBtn.disabled = true;
  setStatus("");
}

async function processAndExport() {
  if (!parsedWorkbook) return;

  processBtn.disabled = true;
  setStatus("מעבד...");

  try {
    const sheetName = parsedWorkbook.SheetNames[0];
    const sheet = parsedWorkbook.Sheets[sheetName];
    const rows = sheetToRows(sheet);
    const headerRowIndex = findHeaderRowIndex(rows);
    const result = processData(rows, headerRowIndex);

    if (result.bfdCount === 0) {
      setStatus("לא נמצאו שורות BFD בקובץ", "error");
      processBtn.disabled = false;
      return;
    }

    const outputSheet = objectsToSheet(result.outputHeaders, result.outputRows);
    const outputWorkbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(outputWorkbook, outputSheet, "BFD");

    const fileName = `${getExportFileName()}.xlsx`;
    XLSX.writeFile(outputWorkbook, fileName);

    setStatus(`הקובץ "${fileName}" ירד בהצלחה (${result.bfdCount} שורות)`, "success");
  } catch (error) {
    setStatus(`שגיאה בעיבוד: ${error.message}`, "error");
  } finally {
    processBtn.disabled = false;
  }
}

dropzone.addEventListener("click", () => fileInput.click());
dropzone.addEventListener("keydown", (event) => {
  if (event.key === "Enter" || event.key === " ") {
    event.preventDefault();
    fileInput.click();
  }
});

dropzone.addEventListener("dragover", (event) => {
  event.preventDefault();
  dropzone.classList.add("dragover");
});

dropzone.addEventListener("dragleave", () => {
  dropzone.classList.remove("dragover");
});

dropzone.addEventListener("drop", (event) => {
  event.preventDefault();
  dropzone.classList.remove("dragover");
  const file = event.dataTransfer.files[0];
  handleFile(file);
});

fileInput.addEventListener("change", (event) => {
  handleFile(event.target.files[0]);
});

clearBtn.addEventListener("click", clearFile);
processBtn.addEventListener("click", processAndExport);

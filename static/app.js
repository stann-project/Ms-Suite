const form = document.getElementById("generator-form");
const formatSelect = document.getElementById("format");
const wordLocation = document.getElementById("word-location");
const statusMessage = document.getElementById("status-message");
const downloadButton = document.getElementById("download-button");

const wordPlacement = document.getElementById("word-placement");
const excelPlacement = document.getElementById("excel-placement");
const pdfPlacement = document.getElementById("pdf-placement");

const wordPreview = document.getElementById("word-preview");
const excelPreview = document.getElementById("excel-preview");
const pdfPreview = document.getElementById("pdf-preview");

const metaFormat = document.getElementById("meta-format");
const metaPlacement = document.getElementById("meta-placement");

const pageOnlyFields = document.querySelectorAll(".page-only");
const tableOnlyFields = document.querySelectorAll(".table-only");
const apiBase =
  window.location.protocol === "file:" ? "http://127.0.0.1:5000" : window.location.origin;
const backendBanner = document.getElementById("backend-banner");
const backendBannerTitle = document.getElementById("backend-banner-title");
const backendBannerText = document.getElementById("backend-banner-text");
const saveExcelEntryButton = document.getElementById("save-excel-entry");
const clearExcelEntriesButton = document.getElementById("clear-excel-entries");
const excelEntryList = document.getElementById("excel-entry-list");
const excelAdvanceMode = document.getElementById("excel-advance-mode");
let backendReady = window.location.protocol !== "file:";
let excelEntries = [];

function columnNumberToLetter(number) {
  let value = Number(number);
  let result = "";

  while (value > 0) {
    const remainder = (value - 1) % 26;
    result = String.fromCharCode(65 + remainder) + result;
    value = Math.floor((value - 1) / 26);
  }

  return result || "A";
}

function columnLetterToNumber(letters) {
  return String(letters)
    .toUpperCase()
    .split("")
    .reduce((total, char) => total * 26 + char.charCodeAt(0) - 64, 0);
}

function previewText() {
  const text = document.getElementById("text").value.trim();
  return text || "Your text will appear here.";
}

function toggleVisible(element, visible) {
  element.classList.toggle("hidden", !visible);
}

function setBackendState(online, message) {
  backendReady = online;
  downloadButton.disabled = !online;

  if (online) {
    backendBanner.classList.remove("hidden");
    backendBanner.classList.add("is-online");
    backendBannerTitle.textContent = "Backend connected";
    backendBannerText.textContent = message || "The Python server is reachable and downloads are ready.";
    statusMessage.textContent = "Ready to generate.";
    return;
  }

  backendBanner.classList.remove("hidden");
  backendBanner.classList.remove("is-online");
  backendBannerTitle.textContent = "Backend offline";
  backendBannerText.innerHTML =
    'Start the Python server with <code>python app.py</code>, then refresh this page.';
  statusMessage.textContent =
    message || "Downloads are unavailable until the Python backend is running.";
}

function syncPlacementPanels() {
  const format = formatSelect.value;
  toggleVisible(wordPlacement, format === "docx");
  toggleVisible(excelPlacement, format === "xlsx");
  toggleVisible(pdfPlacement, format === "pdf");

  const isSpecificPage = wordLocation.value === "specific_page";
  const isTableCell = wordLocation.value === "table_cell";

  pageOnlyFields.forEach((element) => toggleVisible(element, isSpecificPage));
  tableOnlyFields.forEach((element) => toggleVisible(element, isTableCell));
}

function syncExcelCoordinates(source) {
  const rowInput = document.getElementById("excel-row");
  const colInput = document.getElementById("excel-col");
  const cellInput = document.getElementById("excel-cell");

  if (source === "cell") {
    const match = cellInput.value.trim().toUpperCase().match(/^([A-Z]+)(\d+)$/);
    if (!match) {
      return;
    }

    colInput.value = columnLetterToNumber(match[1]);
    rowInput.value = Number(match[2]);
    return;
  }

  const row = Math.max(1, Number(rowInput.value || 1));
  const col = Math.max(1, Number(colInput.value || 1));
  cellInput.value = `${columnNumberToLetter(col)}${row}`;
}

function getCurrentExcelEntry(requireText = false) {
  const text = document.getElementById("text").value.trim();
  if (requireText && !text) {
    statusMessage.textContent = "Add text before saving an Excel cell.";
    return null;
  }

  const row = Math.max(1, Number(document.getElementById("excel-row").value || 1));
  const column = Math.max(1, Number(document.getElementById("excel-col").value || 1));
  const typedCell = document.getElementById("excel-cell").value.trim().toUpperCase();
  const cellMatch = typedCell.match(/^([A-Z]+)(\d+)$/);
  const cell = cellMatch ? typedCell : `${columnNumberToLetter(column)}${row}`;

  return {
    sheetName: document.getElementById("sheet-name").value.trim() || "Sheet1",
    cell,
    row,
    column,
    text,
  };
}

function renderExcelEntryList() {
  if (!excelEntries.length) {
    excelEntryList.innerHTML =
      '<p class="empty-state">No saved cells yet. Save one, then move to the next row or column.</p>';
    toggleVisible(clearExcelEntriesButton, false);
    return;
  }

  excelEntryList.innerHTML = excelEntries
    .map(
      (entry, index) => `
        <div class="entry-item">
          <div>
            <strong>${entry.sheetName}!${entry.cell}</strong>
            <p>${entry.text}</p>
          </div>
          <button type="button" class="secondary entry-remove" data-entry-index="${index}">
            Remove
          </button>
        </div>
      `
    )
    .join("");

  toggleVisible(clearExcelEntriesButton, true);
}

function saveCurrentExcelEntry() {
  const entry = getCurrentExcelEntry(true);
  if (!entry) {
    return;
  }

  const existingIndex = excelEntries.findIndex(
    (savedEntry) =>
      savedEntry.sheetName.toLowerCase() === entry.sheetName.toLowerCase() &&
      savedEntry.cell === entry.cell
  );

  if (existingIndex >= 0) {
    excelEntries[existingIndex] = entry;
  } else {
    excelEntries.push(entry);
  }

  renderExcelEntryList();
  const nextCell = advanceExcelPointer();
  statusMessage.textContent = existingIndex >= 0
    ? `Updated ${entry.sheetName}!${entry.cell}.${nextCell ? ` Next: ${nextCell}.` : ""}`
    : `Saved ${entry.sheetName}!${entry.cell}.${nextCell ? ` Next: ${nextCell}.` : ""}`;
  renderPreview();
}

function advanceExcelPointer() {
  const rowInput = document.getElementById("excel-row");
  const colInput = document.getElementById("excel-col");
  const mode = excelAdvanceMode.value;
  const textInput = document.getElementById("text");

  if (mode === "stay") {
    textInput.focus();
    textInput.select();
    return "";
  }

  const currentRow = Math.max(1, Number(rowInput.value || 1));
  const currentCol = Math.max(1, Number(colInput.value || 1));

  if (mode === "column") {
    colInput.value = currentCol + 1;
  } else {
    rowInput.value = currentRow + 1;
  }

  syncExcelCoordinates("grid");
  textInput.focus();
  textInput.select();
  return document.getElementById("excel-cell").value.toUpperCase();
}

function applyStylePreview(elements) {
  const fontFamily = document.getElementById("font-family").value;
  const fontSize = Number(document.getElementById("font-size").value || 14);
  const color = document.getElementById("color").value;
  const alignment = document.getElementById("alignment").value;
  const bold = document.getElementById("bold").checked;
  const italic = document.getElementById("italic").checked;

  elements.forEach((element) => {
    element.style.fontFamily = fontFamily;
    element.style.fontSize = `${Math.max(12, fontSize)}px`;
    element.style.color = color;
    element.style.textAlign = alignment === "justify" ? "left" : alignment;
    element.style.fontWeight = bold ? "700" : "400";
    element.style.fontStyle = italic ? "italic" : "normal";
  });
}

function renderWordTable() {
  const table = document.getElementById("word-table");
  const rows = Math.max(1, Number(document.getElementById("table-rows").value || 1));
  const cols = Math.max(1, Number(document.getElementById("table-cols").value || 1));
  const targetRow = Math.max(1, Number(document.getElementById("table-row").value || 1));
  const targetCol = Math.max(1, Number(document.getElementById("table-col").value || 1));

  table.innerHTML = "";
  table.style.gridTemplateColumns = `repeat(${cols}, minmax(0, 1fr))`;

  for (let row = 1; row <= rows; row += 1) {
    for (let col = 1; col <= cols; col += 1) {
      const cell = document.createElement("div");
      const active = row === targetRow && col === targetCol;
      cell.className = `word-table-cell${active ? " active" : ""}`;
      cell.textContent = active ? previewText() : "";
      table.appendChild(cell);
    }
  }

  applyStylePreview(Array.from(table.querySelectorAll(".word-table-cell.active")));
}

function renderExcelPreview() {
  const grid = document.getElementById("excel-grid");
  const sheetName = document.getElementById("sheet-name").value || "Sheet1";
  const cellRef = document.getElementById("excel-cell").value.toUpperCase() || "A1";
  const currentEntry = getCurrentExcelEntry(false);
  const visibleEntries = new Map();

  document.getElementById("excel-sheet-preview").textContent = sheetName;
  document.getElementById("excel-cell-preview").textContent = cellRef;

  excelEntries
    .filter(
      (entry) =>
        entry.sheetName.toLowerCase() === sheetName.toLowerCase() &&
        entry.row <= 6 &&
        entry.column <= 6
    )
    .forEach((entry) => {
      visibleEntries.set(`${entry.row}-${entry.column}`, {
        text: entry.text,
        className: " queued",
      });
    });

  if (
    currentEntry &&
    currentEntry.sheetName.toLowerCase() === sheetName.toLowerCase() &&
    currentEntry.row <= 6 &&
    currentEntry.column <= 6 &&
    !visibleEntries.has(`${currentEntry.row}-${currentEntry.column}`)
  ) {
    visibleEntries.set(`${currentEntry.row}-${currentEntry.column}`, {
      text: currentEntry.text || "Current cell",
      className: " draft",
    });
  }

  grid.innerHTML = "";
  grid.appendChild(makeGridBlock("", "excel-axis"));

  for (let currentCol = 1; currentCol <= 6; currentCol += 1) {
    grid.appendChild(makeGridBlock(columnNumberToLetter(currentCol), "excel-axis"));
  }

  for (let currentRow = 1; currentRow <= 6; currentRow += 1) {
    grid.appendChild(makeGridBlock(String(currentRow), "excel-axis"));
    for (let currentCol = 1; currentCol <= 6; currentCol += 1) {
      const entry = visibleEntries.get(`${currentRow}-${currentCol}`);
      const active = Boolean(entry);
      grid.appendChild(
        makeGridBlock(
          active ? entry.text : "",
          `excel-cell${active ? ` active${entry.className}` : ""}`
        )
      );
    }
  }

  applyStylePreview(Array.from(grid.querySelectorAll(".excel-cell.active")));
}

function makeGridBlock(content, className) {
  const element = document.createElement("div");
  element.className = className;
  element.textContent = content;
  return element;
}

function renderPreview() {
  const format = formatSelect.value;
  const location = wordLocation.value;

  metaFormat.textContent =
    format === "docx" ? "MS Word" : format === "xlsx" ? "MS Excel" : "PDF";

  toggleVisible(wordPreview, format === "docx");
  toggleVisible(excelPreview, format === "xlsx");
  toggleVisible(pdfPreview, format === "pdf");

  if (format === "docx") {
    const body = document.getElementById("word-body");
    const header = document.getElementById("word-header");
    const footer = document.getElementById("word-footer");
    const pill = document.getElementById("word-page-pill");
    const table = document.getElementById("word-table");

    metaPlacement.textContent = location.replace("_", " ");
    header.textContent = location === "header" ? previewText() : "Header";
    footer.textContent = location === "footer" ? previewText() : "Footer";
    body.textContent = location === "table_cell" ? "Table cell preview is active." : previewText();
    body.style.opacity = location === "header" || location === "footer" ? "0.35" : "1";

    toggleVisible(pill, location === "specific_page");
    toggleVisible(table, location === "table_cell");
    if (location === "specific_page") {
      pill.textContent = `Page ${document.getElementById("word-page").value || 1}`;
    }
    if (location === "table_cell") {
      renderWordTable();
    }

    applyStylePreview([header, body, footer]);
  }

  if (format === "xlsx") {
    const currentTarget = `${document.getElementById("sheet-name").value || "Sheet1"}!${
      document.getElementById("excel-cell").value.toUpperCase() || "A1"
    }`;
    metaPlacement.textContent = excelEntries.length
      ? `${excelEntries.length} saved cell${excelEntries.length === 1 ? "" : "s"}, next: ${currentTarget}`
      : currentTarget;
    renderExcelPreview();
  }

  if (format === "pdf") {
    const page = document.getElementById("pdf-page").value || 1;
    const x = Number(document.getElementById("pdf-x").value || 24);
    const y = Number(document.getElementById("pdf-y").value || 30);
    const width = Number(document.getElementById("pdf-width").value || 150);
    const box = document.getElementById("pdf-box");

    metaPlacement.textContent = `Page ${page}, ${x}mm x ${y}mm`;
    document.getElementById("pdf-page-pill").textContent = `Page ${page}`;
    box.textContent = previewText();
    box.style.left = `${Math.min(74, Math.max(4, (x / 170) * 100))}%`;
    box.style.top = `${Math.min(82, Math.max(4, (y / 250) * 100))}%`;
    box.style.width = `${Math.min(84, Math.max(18, (width / 180) * 100))}%`;
    applyStylePreview([box]);
  }
}

function payload() {
  return {
    text: document.getElementById("text").value,
    format: formatSelect.value,
    filename: document.getElementById("filename").value,
    style: {
      fontFamily: document.getElementById("font-family").value,
      fontSize: Number(document.getElementById("font-size").value || 14),
      color: document.getElementById("color").value,
      alignment: document.getElementById("alignment").value,
      bold: document.getElementById("bold").checked,
      italic: document.getElementById("italic").checked,
    },
    placement: {
      location: wordLocation.value,
      pageNumber: Number(document.getElementById("word-page").value || 1),
      tableRows: Number(document.getElementById("table-rows").value || 3),
      tableCols: Number(document.getElementById("table-cols").value || 3),
      tableRow: Number(document.getElementById("table-row").value || 1),
      tableCol: Number(document.getElementById("table-col").value || 1),
      sheetName: document.getElementById("sheet-name").value,
      row: Number(document.getElementById("excel-row").value || 1),
      column: Number(document.getElementById("excel-col").value || 1),
      cell: document.getElementById("excel-cell").value,
      entries: excelEntries,
      x: Number(document.getElementById("pdf-x").value || 24),
      y: Number(document.getElementById("pdf-y").value || 30),
      boxWidth: Number(document.getElementById("pdf-width").value || 150),
    },
  };
}

async function onSubmit(event) {
  event.preventDefault();

  if (!backendReady) {
    setBackendState(false);
    return;
  }

  statusMessage.textContent = "Generating document...";
  downloadButton.disabled = true;

  try {
    const requestBody = payload();
    const response = await fetch(`${apiBase}/api/generate`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(requestBody),
    });

    if (!response.ok) {
      const error = await response.json().catch(() => ({
        error: "Document generation failed.",
      }));
      throw new Error(error.error || "Document generation failed.");
    }

    const blob = await response.blob();
    const filename = `${(requestBody.filename || "generated-document").trim() || "generated-document"}.${
      requestBody.format
    }`;
    const url = window.URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = filename;
    document.body.appendChild(link);
    link.click();
    link.remove();
    window.URL.revokeObjectURL(url);
    statusMessage.textContent = "Download started.";
  } catch (error) {
    setBackendState(false, error.message);
  } finally {
    downloadButton.disabled = !backendReady;
  }
}

async function checkBackend() {
  if (window.location.protocol !== "file:") {
    backendBanner.classList.add("hidden");
    return;
  }

  setBackendState(false, "Checking for the local Python backend...");

  try {
    const response = await fetch(`${apiBase}/health`);
    if (response.ok) {
      setBackendState(true, "Connected to the local Python backend.");
    } else {
      setBackendState(false);
    }
  } catch (error) {
    setBackendState(false);
  }
}

document.getElementById("excel-row").addEventListener("input", () => {
  syncExcelCoordinates("grid");
  renderPreview();
});
document.getElementById("excel-col").addEventListener("input", () => {
  syncExcelCoordinates("grid");
  renderPreview();
});
document.getElementById("excel-cell").addEventListener("input", () => {
  syncExcelCoordinates("cell");
  renderPreview();
});
saveExcelEntryButton.addEventListener("click", () => {
  saveCurrentExcelEntry();
});
clearExcelEntriesButton.addEventListener("click", () => {
  excelEntries = [];
  renderExcelEntryList();
  renderPreview();
  statusMessage.textContent = "Cleared saved Excel cells.";
});
excelEntryList.addEventListener("click", (event) => {
  const removeButton = event.target.closest("[data-entry-index]");
  if (!removeButton) {
    return;
  }

  const index = Number(removeButton.dataset.entryIndex);
  excelEntries.splice(index, 1);
  renderExcelEntryList();
  renderPreview();
  statusMessage.textContent = "Removed saved Excel cell.";
});

form.addEventListener("input", () => {
  syncPlacementPanels();
  renderPreview();
});
form.addEventListener("submit", onSubmit);

syncPlacementPanels();
syncExcelCoordinates("grid");
renderExcelEntryList();
renderPreview();
checkBackend();

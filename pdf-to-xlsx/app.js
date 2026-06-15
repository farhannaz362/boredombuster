// PDF → XLSX converter — fully client-side, offline.
// PDF.js extracts positioned text; we reconstruct rows/columns and SheetJS writes the workbook.
// Loaded as classic scripts (no ES modules) so the page works when opened directly via file://.

const pdfjsLib = window.pdfjsLib;
pdfjsLib.GlobalWorkerOptions.workerSrc = "./vendor/pdf.worker.min.js";

// ---- DOM ----
const $ = (id) => document.getElementById(id);
const dropZone = $("dropZone");
const fileInput = $("fileInput");
const browseBtn = $("browseBtn");
const modeSelect = $("modeSelect");
const sheetSelect = $("sheetSelect");
const sensitivity = $("sensitivity");
const sensVal = $("sensVal");
const sensitivityWrap = $("sensitivityWrap");
const statusArea = $("statusArea");
const statusText = $("statusText");
const barFill = $("barFill");
const result = $("result");
const resultName = $("resultName");
const resultMeta = $("resultMeta");
const downloadBtn = $("downloadBtn");
const resetBtn = $("resetBtn");
const previewTabs = $("previewTabs");
const previewTable = $("previewTable");
const offlineBadge = $("offlineBadge");

// ---- State ----
let lastWorkbook = null;      // SheetJS workbook
let lastSheets = [];          // [{ name, rows: string[][] }]
let lastFileBase = "document";

// ---- Reflect online/offline (purely informational; app works either way) ----
function updateOfflineBadge() {
  if (navigator.onLine) {
    offlineBadge.textContent = "● Online — still 100% local";
    offlineBadge.classList.remove("warn");
  } else {
    offlineBadge.textContent = "● Offline — working perfectly";
    offlineBadge.classList.remove("warn");
  }
}
window.addEventListener("online", updateOfflineBadge);
window.addEventListener("offline", updateOfflineBadge);
updateOfflineBadge();

// ---- UI wiring ----
sensVal.textContent = sensitivity.value;
sensitivity.addEventListener("input", () => (sensVal.textContent = sensitivity.value));
modeSelect.addEventListener("change", () => {
  sensitivityWrap.style.display = modeSelect.value === "table" ? "" : "none";
});

browseBtn.addEventListener("click", (e) => { e.stopPropagation(); fileInput.click(); });
dropZone.addEventListener("click", () => fileInput.click());
dropZone.addEventListener("keydown", (e) => {
  if (e.key === "Enter" || e.key === " ") { e.preventDefault(); fileInput.click(); }
});

["dragenter", "dragover"].forEach((ev) =>
  dropZone.addEventListener(ev, (e) => { e.preventDefault(); dropZone.classList.add("dragover"); })
);
["dragleave", "drop"].forEach((ev) =>
  dropZone.addEventListener(ev, (e) => { e.preventDefault(); dropZone.classList.remove("dragover"); })
);
dropZone.addEventListener("drop", (e) => {
  const file = e.dataTransfer?.files?.[0];
  if (file) handleFile(file);
});
fileInput.addEventListener("change", () => {
  if (fileInput.files[0]) handleFile(fileInput.files[0]);
});

resetBtn.addEventListener("click", () => {
  result.classList.add("hidden");
  fileInput.value = "";
  lastWorkbook = null;
  lastSheets = [];
});
downloadBtn.addEventListener("click", downloadXlsx);

// ---- Main flow ----
async function handleFile(file) {
  if (!file.name.toLowerCase().endsWith(".pdf") && file.type !== "application/pdf") {
    return showToast("Please choose a PDF file.", true);
  }
  result.classList.add("hidden");
  statusArea.classList.remove("hidden");
  setProgress(2, "Reading file…");
  lastFileBase = file.name.replace(/\.pdf$/i, "") || "document";

  try {
    const buffer = await file.arrayBuffer();
    setProgress(8, "Opening PDF…");
    const pdf = await pdfjsLib.getDocument({ data: buffer }).promise;

    const mode = modeSelect.value;
    const tol = parseInt(sensitivity.value, 10);
    const pages = [];

    for (let p = 1; p <= pdf.numPages; p++) {
      setProgress(8 + (p / pdf.numPages) * 78, `Extracting page ${p} of ${pdf.numPages}…`);
      const page = await pdf.getPage(p);
      const content = await page.getTextContent();
      const items = normalizeItems(content.items, page.getViewport({ scale: 1 }).height);
      const rows = mode === "table" ? buildTable(items, tol) : buildLines(items);
      pages.push(rows);
    }

    setProgress(90, "Building spreadsheet…");
    lastSheets = assembleSheets(pages, sheetSelect.value);

    if (lastSheets.every((s) => s.rows.length === 0)) {
      statusArea.classList.add("hidden");
      return showToast("No selectable text found. This looks like a scanned/image PDF.", true);
    }

    lastWorkbook = XLSX.utils.book_new();
    lastSheets.forEach((s) => {
      const typed = s.rows.map((row) => row.map(coerceValue));
      const ws = XLSX.utils.aoa_to_sheet(typed);
      ws["!cols"] = computeColWidths(s.rows);
      XLSX.utils.book_append_sheet(lastWorkbook, ws, s.name);
    });

    setProgress(100, "Done!");
    showResult(pdf.numPages);
  } catch (err) {
    console.error(err);
    statusArea.classList.add("hidden");
    showToast("Could not convert this PDF: " + (err?.message || err), true);
  }
}

// Convert pdf.js text items to {text, x, y, w} with y measured from the top.
function normalizeItems(items, pageHeight) {
  const out = [];
  for (const it of items) {
    const str = it.str;
    if (!str || !str.trim()) continue;
    const x = it.transform[4];
    const yTop = pageHeight - it.transform[5]; // flip so smaller = higher on page
    out.push({ text: str, x, y: yTop, w: it.width || 0 });
  }
  return out;
}

// Group items into visual lines by y, then return sorted-by-x items per line.
function groupIntoLines(items) {
  if (!items.length) return [];
  const sorted = [...items].sort((a, b) => a.y - b.y || a.x - b.x);
  const lineTol = estimateLineTolerance(sorted);
  const lines = [];
  let current = [sorted[0]];
  let refY = sorted[0].y;
  for (let i = 1; i < sorted.length; i++) {
    if (Math.abs(sorted[i].y - refY) <= lineTol) {
      current.push(sorted[i]);
    } else {
      lines.push(current);
      current = [sorted[i]];
      refY = sorted[i].y;
    }
  }
  lines.push(current);
  lines.forEach((l) => l.sort((a, b) => a.x - b.x));
  return lines;
}

function estimateLineTolerance(sorted) {
  const diffs = [];
  for (let i = 1; i < sorted.length; i++) {
    const d = Math.abs(sorted[i].y - sorted[i - 1].y);
    if (d > 0.5) diffs.push(d);
  }
  if (!diffs.length) return 3;
  diffs.sort((a, b) => a - b);
  const median = diffs[Math.floor(diffs.length / 2)];
  return Math.max(2, median * 0.6);
}

// Plain-text mode: each visual line becomes a single-cell row.
function buildLines(items) {
  return groupIntoLines(items).map((line) => [line.map((i) => i.text).join(" ").trim()]);
}

// Table mode: detect global column boundaries, then place each line's items into columns.
function buildTable(items, tol) {
  const lines = groupIntoLines(items);
  if (!lines.length) return [];

  // Candidate column left-edges from every item's x start, clustered by tolerance.
  const starts = [];
  lines.forEach((line) => line.forEach((it) => starts.push(it.x)));
  starts.sort((a, b) => a - b);

  const cols = [];
  for (const x of starts) {
    if (!cols.length || x - cols[cols.length - 1].sum / cols[cols.length - 1].n > tol) {
      cols.push({ sum: x, n: 1 });
    } else {
      const c = cols[cols.length - 1];
      c.sum += x; c.n += 1;
    }
  }
  const colEdges = cols.map((c) => c.sum / c.n);

  const assignCol = (x) => {
    let best = 0, bestD = Infinity;
    for (let i = 0; i < colEdges.length; i++) {
      const d = Math.abs(x - colEdges[i]);
      if (d < bestD) { bestD = d; best = i; }
    }
    return best;
  };

  const rows = [];
  for (const line of lines) {
    const row = new Array(colEdges.length).fill("");
    for (const it of line) {
      const c = assignCol(it.x);
      row[c] = row[c] ? row[c] + " " + it.text : it.text;
    }
    // Trim trailing empties for tidiness.
    let end = row.length;
    while (end > 0 && row[end - 1] === "") end--;
    rows.push(row.slice(0, end).map((s) => s.trim()));
  }
  return rows;
}

function assembleSheets(pages, mode) {
  if (mode === "single") {
    const all = [];
    pages.forEach((rows, idx) => {
      if (idx > 0 && rows.length) all.push([]); // blank separator row
      rows.forEach((r) => all.push(r));
    });
    return [{ name: "Sheet1", rows: all }];
  }
  return pages.map((rows, idx) => ({ name: `Page ${idx + 1}`, rows }));
}

// Turn numeric-looking strings into real numbers so Excel can sum/sort them.
// Conservative: keeps leading-zero values, long digit runs (IDs), and phone-like
// strings as text so nothing is silently mangled.
function coerceValue(cell) {
  if (typeof cell !== "string") return cell;
  const s = cell.trim();
  if (!s) return "";
  const cleaned = s.replace(/,/g, "");
  if (!/^-?\d*\.?\d+$/.test(cleaned)) return cell;          // not a plain number
  if (/^-?0\d+/.test(cleaned)) return cell;                  // leading zero -> keep as text
  const digits = cleaned.replace(/[^0-9]/g, "");
  if (digits.length > 15) return cell;                       // too long to be a real number (IDs)
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : cell;
}

function computeColWidths(rows) {
  const widths = [];
  for (const row of rows) {
    row.forEach((cell, i) => {
      const len = (cell ? String(cell).length : 0);
      widths[i] = Math.max(widths[i] || 8, Math.min(60, len + 2));
    });
  }
  return widths.map((w) => ({ wch: w }));
}

// ---- Result + preview ----
function showResult(numPages) {
  statusArea.classList.add("hidden");
  result.classList.remove("hidden");
  resultName.textContent = lastFileBase + ".xlsx";
  const totalRows = lastSheets.reduce((n, s) => n + s.rows.length, 0);
  resultMeta.textContent =
    `${numPages} page${numPages === 1 ? "" : "s"} • ${lastSheets.length} sheet${lastSheets.length === 1 ? "" : "s"} • ${totalRows} rows`;
  renderTabs(0);
  renderPreview(0);
  result.scrollIntoView({ behavior: "smooth", block: "start" });
}

function renderTabs(active) {
  previewTabs.innerHTML = "";
  lastSheets.forEach((s, i) => {
    const b = document.createElement("button");
    b.className = "tab" + (i === active ? " active" : "");
    b.textContent = s.name;
    b.addEventListener("click", () => { renderTabs(i); renderPreview(i); });
    previewTabs.appendChild(b);
  });
}

function renderPreview(idx) {
  const rows = lastSheets[idx].rows.slice(0, 50);
  const maxCols = Math.min(30, rows.reduce((m, r) => Math.max(m, r.length), 0));
  let html = "<thead><tr><th class='rowhead'>#</th>";
  for (let c = 0; c < maxCols; c++) html += `<th>${colLabel(c)}</th>`;
  html += "</tr></thead><tbody>";
  rows.forEach((r, ri) => {
    html += `<tr><td class='rowhead'>${ri + 1}</td>`;
    for (let c = 0; c < maxCols; c++) html += `<td>${escapeHtml(r[c] ?? "")}</td>`;
    html += "</tr>";
  });
  html += "</tbody>";
  previewTable.innerHTML = html;
}

function colLabel(n) {
  let s = "";
  n += 1;
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

function downloadXlsx() {
  if (!lastWorkbook) return;
  XLSX.writeFile(lastWorkbook, lastFileBase + ".xlsx", { compression: true });
}

// ---- helpers ----
function setProgress(pct, text) {
  barFill.style.width = Math.min(100, pct) + "%";
  if (text) statusText.textContent = text;
}
function escapeHtml(s) {
  return String(s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
}
let toastTimer = null;
function showToast(msg, isError) {
  let el = document.querySelector(".toast");
  if (!el) { el = document.createElement("div"); document.body.appendChild(el); }
  el.className = "toast" + (isError ? " error" : "");
  el.textContent = msg;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => el.remove(), 5000);
}

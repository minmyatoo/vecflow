"use strict";

// ============================================================================
//  SVG → VSDX Converter  —  Pure client-side (vanilla JS + JSZip)
// ============================================================================

const PX_PER_INCH = 96;
const VISIO_NS = "http://schemas.microsoft.com/office/visio/2012/main";
const RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
const ORELS_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const VT_NS = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";
const CP_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
const DC_NS = "http://purl.org/dc/elements/1.1/";
const DCTERMS_NS = "http://purl.org/dc/terms/";

// ── DOM references ──────────────────────────────────────────────────────────

const $ = (s) => document.querySelector(s);
const uploadZone       = $("#uploadZone");
const fileInput        = $("#fileInput");
const fileInfo         = $("#fileInfo");
const fileListEl       = $("#fileList");
const fileCountBadge   = $("#fileCountBadge");
const clearAllBtn      = $("#clearAll");
const previewPanel     = $("#previewPanel");
const previewContainer = $("#previewContainer");
const previewCanvas    = $("#previewCanvas");
const previewFilename  = $("#previewFilename");
const shapeStats       = $("#shapeStats");
const carouselNav      = $("#carouselNav");
const carouselPrev     = $("#carouselPrev");
const carouselNext     = $("#carouselNext");
const carouselLabel    = $("#carouselLabel");
const zoomResetBtn     = $("#zoomResetBtn");
const optionsPanel     = $("#optionsPanel");
const actions          = $("#actions");
const convertBtn       = $("#convertBtn");
const convertLabel     = $("#convertLabel");
const convertCount     = $("#convertCount");
const copyXmlBtn       = $("#copyXmlBtn");
const logPanel         = $("#logPanel");
const logOutput        = $("#logOutput");
const logStatus        = $("#logStatus");
const historyPanel     = $("#historyPanel");
const historyList      = $("#historyList");
const clearHistoryBtn  = $("#clearHistory");
const orientPortrait   = $("#orientPortrait");
const orientLandscape  = $("#orientLandscape");

function getFormat() {
    return ($("#fmtDrawio") && $("#fmtDrawio").checked) ? "drawio" : "vsdx";
}

// ── File queue (batch state) ────────────────────────────────────────────────
let fileQueue = [];

// ── Preview carousel state ──────────────────────────────────────────────────
let previewIndex = 0;

// ── Download history ────────────────────────────────────────────────────────
// Each entry: { name, blob, time }
let downloadHistory = [];

// ── Zoom/pan state ──────────────────────────────────────────────────────────
let zoom = 1;
let panX = 0;
let panY = 0;
let isPanning = false;
let panStartX = 0;
let panStartY = 0;
let panOriginX = 0;
let panOriginY = 0;

function applyZoomPan() {
    previewCanvas.style.transform = `translate(${panX}px, ${panY}px) scale(${zoom})`;
}

function resetZoomPan() {
    zoom = 1; panX = 0; panY = 0;
    applyZoomPan();
}

// Scroll to zoom
previewContainer.addEventListener("wheel", (e) => {
    e.preventDefault();
    const delta = e.deltaY < 0 ? 1.1 : 0.9;
    const newZoom = Math.min(Math.max(zoom * delta, 0.2), 10);
    // Zoom toward cursor position
    const rect = previewContainer.getBoundingClientRect();
    const cx = e.clientX - rect.left;
    const cy = e.clientY - rect.top;
    panX = cx - (cx - panX) * (newZoom / zoom);
    panY = cy - (cy - panY) * (newZoom / zoom);
    zoom = newZoom;
    applyZoomPan();
}, { passive: false });

// Drag to pan
previewContainer.addEventListener("mousedown", (e) => {
    if (e.button !== 0) return;
    isPanning = true;
    panStartX = e.clientX;
    panStartY = e.clientY;
    panOriginX = panX;
    panOriginY = panY;
    previewContainer.classList.add("panning");
});
window.addEventListener("mousemove", (e) => {
    if (!isPanning) return;
    panX = panOriginX + (e.clientX - panStartX);
    panY = panOriginY + (e.clientY - panStartY);
    applyZoomPan();
});
window.addEventListener("mouseup", () => {
    isPanning = false;
    previewContainer.classList.remove("panning");
});

// Double-click to reset
previewContainer.addEventListener("dblclick", resetZoomPan);
zoomResetBtn.addEventListener("click", resetZoomPan);

// ── Resolution presets ──────────────────────────────────────────────────────

const RES_PRESETS = {
    letter:  [8.5,  11],
    legal:   [8.5,  14],
    a4:      [8.27, 11.69],
    a3:      [11.69, 16.54],
    tabloid: [11,   17],
    hd:      [16.67, 9.38],
    "4k":    [33.33, 18.75],
    square:  [10,   10],
};

$("#resPreset").addEventListener("change", (e) => {
    const preset = RES_PRESETS[e.target.value];
    if (preset) {
        // Apply respecting current orientation
        const isLandscape = orientLandscape.classList.contains("orient-btn--active");
        $("#pageWidth").value  = isLandscape ? Math.max(preset[0], preset[1]) : preset[0];
        $("#pageHeight").value = isLandscape ? Math.min(preset[0], preset[1]) : preset[1];
    }
});

$("#pageWidth").addEventListener("change", () => { $("#resPreset").value = "custom"; });
$("#pageHeight").addEventListener("change", () => { $("#resPreset").value = "custom"; });

// ── Orientation toggle ──────────────────────────────────────────────────────

function setOrientation(landscape) {
    const w = parseFloat($("#pageWidth").value);
    const h = parseFloat($("#pageHeight").value);
    if (landscape) {
        orientLandscape.classList.add("orient-btn--active");
        orientPortrait.classList.remove("orient-btn--active");
        if (w < h) { $("#pageWidth").value = h; $("#pageHeight").value = w; }
    } else {
        orientPortrait.classList.add("orient-btn--active");
        orientLandscape.classList.remove("orient-btn--active");
        if (w > h) { $("#pageWidth").value = h; $("#pageHeight").value = w; }
    }
}

orientPortrait.addEventListener("click", () => setOrientation(false));
orientLandscape.addEventListener("click", () => setOrientation(true));

// ── Plain color ─────────────────────────────────────────────────────────────

$("#plainColorToggle").addEventListener("change", (e) => {
    const row = $("#plainColorRow");
    if (row) row.style.display = e.target.checked ? "" : "none";
});

function getPlainColorOptions() {
    const toggle = $("#plainColorToggle");
    return toggle && toggle.checked;
}

// ── Copy XML button (draw.io only) ──────────────────────────────────────────

copyXmlBtn.addEventListener("click", async () => {
    const ready = fileQueue.filter(e => e.status === "ready" || e.status === "ok");
    if (!ready.length) return;
    const pageW   = parseFloat($("#pageWidth").value)  || 8.5;
    const pageH   = parseFloat($("#pageHeight").value) || 11;
    const scaleFit = $("#scaleFit").checked;
    const plain    = getPlainColorOptions();

    try {
        const entry = ready[previewIndex] || ready[0];
        const result = parseSvg(entry.doc, pageW, pageH, scaleFit);
        if (plain) applyPlainColors(result.shapes);
        const xml = buildDrawioXml(result.shapes, result.pageW, result.pageH);
        await navigator.clipboard.writeText(xml);
        const origText = copyXmlBtn.querySelector("span").textContent;
        copyXmlBtn.classList.add("copied");
        copyXmlBtn.querySelector("span").textContent = "Copied!";
        setTimeout(() => {
            copyXmlBtn.classList.remove("copied");
            copyXmlBtn.querySelector("span").textContent = origText;
        }, 1800);
    } catch (err) {
        alert("Copy failed: " + err.message);
    }
});

// ── Format toggle — show/hide copy button ───────────────────────────────────

function updateFormatUI() {
    const fmt = getFormat();
    const isDio = fmt === "drawio";
    convertLabel.textContent = isDio ? "Export draw.io" : "Export VSDX";
    const ht = $("#headerTarget");
    if (ht) ht.textContent = isDio ? "draw.io" : "VSDX";
    copyXmlBtn.hidden = !isDio || fileQueue.filter(e => e.status === "ready" || e.status === "ok").length === 0;
}

$("#fmtVsdx").addEventListener("change", updateFormatUI);
$("#fmtDrawio").addEventListener("change", updateFormatUI);

// ── Logging ─────────────────────────────────────────────────────────────────

function log(msg, level = "info") {
    logPanel.hidden = false;
    const span = document.createElement("span");
    span.className = `log-${level}`;
    span.textContent = msg + "\n";
    logOutput.appendChild(span);
    logOutput.scrollTop = logOutput.scrollHeight;
    if (logStatus) {
        if (level === "err") { logStatus.textContent = "✗ Error"; logStatus.style.color = "var(--danger)"; }
        else if (level === "ok") { logStatus.textContent = "✓ Done"; logStatus.style.color = "var(--success)"; }
        else if (level === "info") { logStatus.textContent = "Running…"; logStatus.style.color = "var(--info)"; }
    }
}

// ── Download history ────────────────────────────────────────────────────────

function addToHistory(blob, name) {
    const entry = { blob, name, time: new Date() };
    downloadHistory.unshift(entry);
    renderHistory();
    historyPanel.hidden = false;
}

function renderHistory() {
    historyList.innerHTML = "";
    for (const entry of downloadHistory) {
        const li = document.createElement("li");
        li.className = "history-item";
        const timeStr = entry.time.toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });
        const icon = `<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/></svg>`;
        const dlIcon = `<svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><polyline points="8 17 12 21 16 17"/><line x1="12" y1="3" x2="12" y2="21"/></svg>`;
        li.innerHTML = `
            <span class="history-icon">${icon}</span>
            <span class="history-name">${escHtml(entry.name)}</span>
            <span class="history-time">${timeStr}</span>
            <button class="history-dl-btn">${dlIcon} Re-download</button>`;
        li.querySelector(".history-dl-btn").addEventListener("click", () => {
            downloadBlob(entry.blob, entry.name);
        });
        historyList.appendChild(li);
    }
}

clearHistoryBtn.addEventListener("click", () => {
    downloadHistory = [];
    historyList.innerHTML = "";
    historyPanel.hidden = true;
});

// ── File upload / drag-drop ─────────────────────────────────────────────────

uploadZone.addEventListener("click", () => fileInput.click());
fileInput.addEventListener("change", (e) => handleFiles(e.target.files));

uploadZone.addEventListener("dragover", (e) => {
    e.preventDefault();
    uploadZone.classList.add("drag-over");
});
uploadZone.addEventListener("dragleave", () => uploadZone.classList.remove("drag-over"));
uploadZone.addEventListener("drop", (e) => {
    e.preventDefault();
    uploadZone.classList.remove("drag-over");
    if (e.dataTransfer.files.length) handleFiles(e.dataTransfer.files);
});

clearAllBtn.addEventListener("click", resetUI);

function resetUI() {
    fileQueue = [];
    previewIndex = 0;
    fileInput.value = "";
    fileInfo.hidden = true;
    fileListEl.innerHTML = "";
    fileCountBadge.hidden = true;
    previewPanel.hidden = true;
    optionsPanel.hidden = true;
    actions.hidden = true;
    logPanel.hidden = true;
    logOutput.innerHTML = "";
    previewCanvas.innerHTML = "";
    previewFilename.classList.remove("visible");
    shapeStats.textContent = "";
    convertCount.hidden = true;
    carouselNav.hidden = true;
    resetZoomPan();
}

function handleFiles(fileList) {
    const svgFiles = Array.from(fileList).filter(f => {
        const n = f.name.toLowerCase();
        return n.endsWith(".svg") || f.type === "image/svg+xml";
    });
    if (!svgFiles.length) { alert("Please select SVG file(s)."); return; }

    const existing = new Set(fileQueue.map(e => e.name));
    const toAdd = svgFiles.filter(f => !existing.has(f.name));
    if (!toAdd.length) return;

    let loaded = 0;
    for (const file of toAdd) {
        const entry = { name: file.name, text: null, doc: null, status: "pending" };
        fileQueue.push(entry);
        const reader = new FileReader();
        reader.onload = (ev) => {
            entry.text = ev.target.result;
            const parser = new DOMParser();
            const doc = parser.parseFromString(entry.text, "image/svg+xml");
            if (doc.querySelector("parsererror")) {
                entry.status = "skip";
            } else {
                entry.doc = doc;
                entry.status = "ready";
            }
            loaded++;
            if (loaded === toAdd.length) onQueueReady();
        };
        reader.readAsText(file);
    }
}

function onQueueReady() {
    const ready = fileQueue.filter(e => e.status === "ready");
    if (!ready.length) { alert("No valid SVG files found."); return; }

    renderFileList();
    showPreviewAt(0);
    optionsPanel.hidden = false;
    actions.hidden = false;
    updateFormatUI();
    updateBatchCount();
}

// ── Preview ─────────────────────────────────────────────────────────────────

function showPreviewAt(idx) {
    const ready = fileQueue.filter(e => e.status === "ready" || e.status === "ok");
    if (!ready.length) return;
    idx = Math.max(0, Math.min(idx, ready.length - 1));
    previewIndex = idx;

    const entry = ready[idx];
    previewCanvas.innerHTML = "";
    const svgClone = entry.doc.documentElement.cloneNode(true);
    previewCanvas.appendChild(document.importNode(svgClone, true));
    previewPanel.hidden = false;
    resetZoomPan();

    const stats = analyzeSvg(entry.doc);
    shapeStats.textContent =
        `${stats.total} el · ${stats.rects}r ${stats.circles}c ${stats.paths}p ${stats.texts}t`;

    previewFilename.textContent = entry.name;
    previewFilename.classList.add("visible");

    // Carousel
    if (ready.length > 1) {
        carouselNav.hidden = false;
        carouselLabel.textContent = `${idx + 1} / ${ready.length}`;
        carouselPrev.disabled = idx === 0;
        carouselNext.disabled = idx === ready.length - 1;
    } else {
        carouselNav.hidden = true;
    }

    // Highlight active row in file list
    fileListEl.querySelectorAll(".file-list-item").forEach(li => {
        const liIdx = parseInt(li.dataset.queueIdx);
        const globalEntry = fileQueue[liIdx];
        li.classList.toggle("preview-active", globalEntry === entry);
    });
}

carouselPrev.addEventListener("click", () => {
    showPreviewAt(previewIndex - 1);
});
carouselNext.addEventListener("click", () => {
    showPreviewAt(previewIndex + 1);
});

// ── File list render + drag-to-reorder ──────────────────────────────────────

let dragSrcIdx = null;

function renderFileList() {
    fileListEl.innerHTML = "";
    for (let i = 0; i < fileQueue.length; i++) {
        const entry = fileQueue[i];
        const li = document.createElement("li");
        li.className = "file-list-item";
        li.dataset.queueIdx = i;
        li.draggable = true;

        const icon = `<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/></svg>`;
        const dragIcon = `<svg width="10" height="10" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><line x1="8" y1="6" x2="16" y2="6"/><line x1="8" y1="12" x2="16" y2="12"/><line x1="8" y1="18" x2="16" y2="18"/></svg>`;
        const statusCls = entry.status === "ok" ? "status-ok" : entry.status === "err" ? "status-err" : entry.status === "skip" ? "status-skip" : "status-ready";
        const statusLabel = entry.status === "ok" ? "Done" : entry.status === "err" ? "Error" : entry.status === "skip" ? "Invalid" : "Ready";

        li.innerHTML = `
            <span class="drag-handle" title="Drag to reorder">${dragIcon}</span>
            <span class="file-list-icon">${icon}</span>
            <span class="file-list-name">${escHtml(entry.name)}</span>
            <span class="file-list-status ${statusCls}">${statusLabel}</span>
            <button class="file-list-remove" data-idx="${i}" title="Remove">×</button>`;

        // Click row → switch preview (but not on the remove button)
        li.addEventListener("click", (e) => {
            if (e.target.closest(".file-list-remove") || e.target.closest(".drag-handle")) return;
            const ready = fileQueue.filter(e2 => e2.status === "ready" || e2.status === "ok");
            const readyIdx = ready.indexOf(entry);
            if (readyIdx >= 0) showPreviewAt(readyIdx);
        });

        // Remove button
        li.querySelector(".file-list-remove").addEventListener("click", (e) => {
            e.stopPropagation();
            const idx = parseInt(e.currentTarget.dataset.idx);
            fileQueue.splice(idx, 1);
            if (!fileQueue.length) { resetUI(); return; }
            const ready = fileQueue.filter(e2 => e2.status === "ready" || e2.status === "ok");
            if (previewIndex >= ready.length) previewIndex = Math.max(0, ready.length - 1);
            renderFileList();
            updateBatchCount();
            if (ready.length) showPreviewAt(previewIndex);
        });

        // Drag-to-reorder events
        li.addEventListener("dragstart", (e) => {
            dragSrcIdx = i;
            li.classList.add("dragging");
            e.dataTransfer.effectAllowed = "move";
        });
        li.addEventListener("dragend", () => {
            li.classList.remove("dragging");
            fileListEl.querySelectorAll(".file-list-item").forEach(el => {
                el.classList.remove("drag-over-top", "drag-over-bottom");
            });
        });
        li.addEventListener("dragover", (e) => {
            e.preventDefault();
            if (dragSrcIdx === null || dragSrcIdx === i) return;
            const rect = li.getBoundingClientRect();
            const mid = rect.top + rect.height / 2;
            fileListEl.querySelectorAll(".file-list-item").forEach(el => {
                el.classList.remove("drag-over-top", "drag-over-bottom");
            });
            li.classList.add(e.clientY < mid ? "drag-over-top" : "drag-over-bottom");
        });
        li.addEventListener("dragleave", () => {
            li.classList.remove("drag-over-top", "drag-over-bottom");
        });
        li.addEventListener("drop", (e) => {
            e.preventDefault();
            if (dragSrcIdx === null || dragSrcIdx === i) return;
            const rect = li.getBoundingClientRect();
            const mid = rect.top + rect.height / 2;
            const insertBefore = e.clientY < mid;
            const moved = fileQueue.splice(dragSrcIdx, 1)[0];
            let targetIdx = fileQueue.indexOf(fileQueue[i > dragSrcIdx ? i - 1 : i]);
            const newIdx = fileQueue.indexOf(entry);
            fileQueue.splice(insertBefore ? newIdx : newIdx + 1, 0, moved);
            dragSrcIdx = null;
            renderFileList();
            updateBatchCount();
            const ready = fileQueue.filter(e2 => e2.status === "ready" || e2.status === "ok");
            showPreviewAt(Math.min(previewIndex, ready.length - 1));
        });

        fileListEl.appendChild(li);
    }

    fileInfo.hidden = false;
    const count = fileQueue.filter(e => e.status === "ready" || e.status === "ok").length;
    fileCountBadge.textContent = `${count} file${count !== 1 ? "s" : ""}`;
    fileCountBadge.hidden = false;
}

function updateBatchCount() {
    const count = fileQueue.filter(e => e.status === "ready" || e.status === "ok").length;
    if (count > 1) {
        convertCount.textContent = count;
        convertCount.hidden = false;
    } else {
        convertCount.hidden = true;
    }
    fileCountBadge.textContent = `${count} file${count !== 1 ? "s" : ""}`;
    // Show/hide copy XML button
    updateFormatUI();
}

function escHtml(s) {
    return s.replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;");
}

function analyzeSvg(doc) {
    const root = doc.documentElement;
    const q = (tag) => {
        const all = root.querySelectorAll(tag);
        let count = 0;
        for (const el of all) {
            let parent = el.parentElement;
            let inDefsOrSymbol = false;
            while (parent) {
                if (parent.localName === "defs" || parent.localName === "symbol") {
                    inDefsOrSymbol = true; break;
                }
                parent = parent.parentElement;
            }
            if (!inDefsOrSymbol) count++;
        }
        return count;
    };
    return {
        rects: q("rect"),
        circles: q("circle") + q("ellipse"),
        lines: q("line") + q("polyline") + q("polygon"),
        paths: q("path"),
        texts: q("text"),
        total: q("rect") + q("circle") + q("ellipse") + q("line") + q("polyline") + q("polygon") + q("path") + q("text"),
    };
}

// ── Convert button ──────────────────────────────────────────────────────────

convertBtn.addEventListener("click", async () => {
    const ready = fileQueue.filter(e => e.status === "ready" || e.status === "ok");
    if (!ready.length) return;
    const spinner = convertBtn.querySelector(".btn-spinner");
    convertBtn.disabled = true;
    const origLabel = convertLabel.textContent;
    convertLabel.textContent = "Converting…";
    convertCount.hidden = true;
    spinner.hidden = false;
    logOutput.innerHTML = "";
    logPanel.hidden = false;
    if (logStatus) { logStatus.textContent = ""; logStatus.style.color = ""; }

    try {
        await convertBatch(ready);
    } catch (err) {
        log(`FATAL: ${err.message}`, "err");
        console.error(err);
    } finally {
        convertBtn.disabled = false;
        convertLabel.textContent = origLabel;
        updateBatchCount();
        spinner.hidden = true;
        renderFileList();
        // Refresh preview highlight
        const readyNow = fileQueue.filter(e => e.status === "ready" || e.status === "ok");
        if (readyNow.length) showPreviewAt(Math.min(previewIndex, readyNow.length - 1));
    }
});

// Keyboard shortcut: Ctrl/Cmd + Enter → Export
document.addEventListener("keydown", (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key === "Enter" && !convertBtn.disabled && !actions.hidden) {
        e.preventDefault();
        convertBtn.click();
    }
});

// ============================================================================
//  PLAIN COLOR OVERRIDE
// ============================================================================

function applyPlainColors(shapes) {
    for (const s of shapes) {
        if (!s.style) s.style = {};
        if (s.kind === "text") { s.style.fill = "#000000"; continue; }
        s.style.fill   = "none";
        s.style.stroke = "#000000";
        s.style.strokeWidth = s.style.strokeWidth || "1";
        delete s.style.fillOpacity;
        delete s.style.strokeOpacity;
        delete s.style.opacity;
    }
}

// ============================================================================
//  CONVERSION PIPELINE
// ============================================================================

async function convertOne(entry, pageW, pageH, scaleFit, format, plainColors) {
    const baseName = entry.name.replace(/\.svg$/i, "");

    log(`[${entry.name}] Parsing SVG…`, "info");
    const result = parseSvg(entry.doc, pageW, pageH, scaleFit);
    const shapes = result.shapes;
    const pw = result.pageW, ph = result.pageH;
    log(`[${entry.name}] ${shapes.length} shape(s), page ${pw.toFixed(1)}×${ph.toFixed(1)} in`, "ok");

    await resolveImageShapes(shapes);

    if (plainColors) applyPlainColors(shapes);

    resolveConnectors(shapes);
    const connectors = shapes.filter(s => s.kind === "line" && (s.beginTarget || s.endTarget));
    log(`[${entry.name}] ${shapes.filter(s=>s.kind==="box").length} box(es), ${connectors.length} connector(s)`, "ok");

    if (format === "drawio") {
        const xml = buildDrawioXml(shapes, pw, ph);
        return { name: baseName + ".drawio", blob: new Blob([xml], { type: "application/xml" }) };
    } else {
        const xmlParts = buildVsdxXml(shapes, pw, ph);
        const blob = await packageVsdx(xmlParts);
        return { name: baseName + ".vsdx", blob };
    }
}

async function convertBatch(entries) {
    const pageW    = parseFloat($("#pageWidth").value)  || 8.5;
    const pageH    = parseFloat($("#pageHeight").value) || 11;
    const scaleFit = $("#scaleFit").checked;
    const format   = getFormat();
    const plain    = getPlainColorOptions();

    const results = [];
    for (const entry of entries) {
        try {
            entry.status = "converting";
            renderFileList();
            const out = await convertOne(entry, pageW, pageH, scaleFit, format, plain);
            results.push(out);
            entry.status = "ok";
        } catch (err) {
            log(`[${entry.name}] ERROR: ${err.message}`, "err");
            entry.status = "err";
        }
    }

    const succeeded = results.filter(Boolean);
    if (!succeeded.length) { log("No files converted.", "err"); return; }

    if (succeeded.length === 1) {
        downloadBlob(succeeded[0].blob, succeeded[0].name);
        addToHistory(succeeded[0].blob, succeeded[0].name);
        log(`Export complete — ${succeeded[0].name}`, "ok");
    } else {
        log("Packaging all outputs into ZIP…", "info");
        const outerZip = new JSZip();
        for (const r of succeeded) outerZip.file(r.name, r.blob);
        const zipBlob = await outerZip.generateAsync({ type: "blob", mimeType: "application/zip" });
        const zipName = `converted_${succeeded.length}_files.zip`;
        downloadBlob(zipBlob, zipName);
        addToHistory(zipBlob, zipName);
        // Also add individual files to history for granular re-download
        for (const r of succeeded) addToHistory(r.blob, r.name);
        log(`Export complete — ${succeeded.length} files in ZIP.`, "ok");
    }
}

// ============================================================================
//  SVG PARSER
// ============================================================================

function parseSvg(doc, pageW, pageH, scaleFit) {
    const root = doc.documentElement;
    const vb = parseViewBox(root);

    const svgAspect = vb.w / vb.h;

    if (scaleFit) {
        const pageAspect = pageW / pageH;
        if (svgAspect > pageAspect) {
            pageH = pageW / svgAspect;
        } else {
            pageW = pageH * svgAspect;
        }
    }

    const margin = scaleFit ? 0.5 : 0;
    const usableW = pageW - margin * 2;
    const usableH = pageH - margin * 2;
    const upiX = vb.w / usableW;
    const upiY = vb.h / usableH;
    const upi = Math.max(upiX, upiY);

    const drawnW = vb.w / upi;
    const drawnH = vb.h / upi;
    const offsetX = (pageW - drawnW) / 2;
    const offsetY = (pageH - drawnH) / 2;

    const ctx = { vb, upi, offsetX, offsetY, pageW, pageH, idCounter: 1, doc };
    const shapes = [];

    walkElements(root, shapes, ctx, null, IDENTITY);
    return { shapes, pageW, pageH };
}

function parseViewBox(el) {
    const vb = el.getAttribute("viewBox");
    if (vb) {
        const [x, y, w, h] = vb.split(/[\s,]+/).map(Number);
        return { x: x || 0, y: y || 0, w: w || 800, h: h || 600 };
    }
    const w = parseLength(el.getAttribute("width"), 800);
    const h = parseLength(el.getAttribute("height"), 600);
    return { x: 0, y: 0, w, h };
}

function parseLength(attr, fallback) {
    if (!attr) return fallback;
    const n = parseFloat(attr);
    if (isNaN(n)) return fallback;
    if (attr.includes("pt")) return n * (PX_PER_INCH / 72);
    if (attr.includes("pc")) return n * (PX_PER_INCH / 6);
    if (attr.includes("mm")) return n * (PX_PER_INCH / 25.4);
    if (attr.includes("cm")) return n * (PX_PER_INCH / 2.54);
    if (attr.includes("in")) return n * PX_PER_INCH;
    return n;
}

function walkElements(el, shapes, ctx, parentStyle, parentMatrix) {
    const pm = parentMatrix || IDENTITY;
    for (const child of el.children) {
        const tag = child.localName;
        const style = mergeStyle(parentStyle, extractStyle(child));

        const skip = ["defs", "symbol", "clipPath", "mask", "pattern", "marker",
            "linearGradient", "radialGradient", "filter", "title", "desc", "metadata", "style"];
        if (skip.includes(tag)) continue;
        if (style.display === "none" || style.visibility === "hidden") continue;

        const mtx = matMultiply(pm, parseTransform(child.getAttribute("transform")));

        if (tag === "use") { resolveUse(child, shapes, ctx, style, mtx); continue; }
        if (tag === "g" || tag === "svg" || tag === "a") { walkElements(child, shapes, ctx, style, mtx); continue; }

        try {
            const shape = convertElement(child, tag, style, ctx, mtx);
            if (shape) shapes.push(shape);
        } catch (err) {
            log(`Error converting <${tag}>: ${err.message}`, "warn");
        }
    }
}

function resolveUse(useEl, shapes, ctx, style, mtx) {
    const href = useEl.getAttribute("href") || useEl.getAttribute("xlink:href");
    if (!href || !href.startsWith("#")) return;
    const refId = href.slice(1);
    const ref = ctx.doc.getElementById(refId) || ctx.doc.querySelector(`[id="${refId.replace(/"/g, '\\"')}"]`);
    if (!ref) { log(`<use> target ${href} not found`, "warn"); return; }
    const ux = n(useEl, "x"), uy = n(useEl, "y");
    let m = matMultiply(mtx, { a: 1, b: 0, c: 0, d: 1, e: ux, f: uy });
    m = matMultiply(m, parseTransform(ref.getAttribute("transform")));
    const refTag = ref.localName;
    const refStyle = mergeStyle(style, extractStyle(ref));
    if (refTag === "g" || refTag === "svg" || refTag === "symbol" || refTag === "a") {
        walkElements(ref, shapes, ctx, refStyle, m); return;
    }
    try {
        const shape = convertElement(ref, refTag, refStyle, ctx, m);
        if (shape) shapes.push(shape);
    } catch (err) {
        log(`Error converting <use> → <${refTag}>: ${err.message}`, "warn");
    }
}

function extractStyle(el) {
    const s = {};
    const attrs = ["fill","stroke","stroke-width","opacity","fill-opacity","stroke-opacity",
        "font-size","font-family","text-anchor","transform","stroke-dasharray",
        "marker-start","marker-end","display","visibility"];
    for (const attr of attrs) {
        const val = el.getAttribute(attr);
        if (val !== null) {
            const camel = attr.replace(/-([a-z])/g, (_, c) => c.toUpperCase());
            s[camel] = val;
        }
    }
    const styleAttr = el.getAttribute("style");
    if (styleAttr) {
        for (const decl of styleAttr.split(";")) {
            const [prop, val] = decl.split(":").map((x) => x.trim());
            if (!prop || !val) continue;
            const camel = prop.replace(/-([a-z])/g, (_, c) => c.toUpperCase());
            s[camel] = val;
        }
    }
    return s;
}

function mergeStyle(parent, child) {
    return Object.assign({}, parent || {}, child);
}

const IDENTITY = { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 };

function matMultiply(m1, m2) {
    return {
        a: m1.a * m2.a + m1.c * m2.b,
        b: m1.b * m2.a + m1.d * m2.b,
        c: m1.a * m2.c + m1.c * m2.d,
        d: m1.b * m2.c + m1.d * m2.d,
        e: m1.a * m2.e + m1.c * m2.f + m1.e,
        f: m1.b * m2.e + m1.d * m2.f + m1.f,
    };
}

function applyMat(m, x, y) {
    return [m.a * x + m.c * y + m.e, m.b * x + m.d * y + m.f];
}

function parseTransform(str) {
    let m = IDENTITY;
    if (!str) return m;
    const re = /(matrix|translate|scale|rotate|skewX|skewY)\s*\(([^)]*)\)/g;
    let match;
    while ((match = re.exec(str))) {
        const fn = match[1];
        const args = match[2].split(/[\s,]+/).filter(Boolean).map(Number);
        let t = IDENTITY;
        switch (fn) {
            case "matrix":
                if (args.length === 6) t = { a: args[0], b: args[1], c: args[2], d: args[3], e: args[4], f: args[5] };
                break;
            case "translate":
                t = { a: 1, b: 0, c: 0, d: 1, e: args[0] || 0, f: args[1] || 0 };
                break;
            case "scale":
                t = { a: isFinite(args[0]) ? args[0] : 1, b: 0, c: 0, d: args.length > 1 ? args[1] : (isFinite(args[0]) ? args[0] : 1), e: 0, f: 0 };
                break;
            case "rotate": {
                const rad = (args[0] || 0) * Math.PI / 180;
                const cos = Math.cos(rad), sin = Math.sin(rad);
                let rot = { a: cos, b: sin, c: -sin, d: cos, e: 0, f: 0 };
                if (args.length >= 3) {
                    const tcx = args[1], tcy = args[2];
                    rot = matMultiply(matMultiply({ a: 1, b: 0, c: 0, d: 1, e: tcx, f: tcy }, rot), { a: 1, b: 0, c: 0, d: 1, e: -tcx, f: -tcy });
                }
                t = rot;
                break;
            }
            case "skewX":
                t = { a: 1, b: 0, c: Math.tan((args[0] || 0) * Math.PI / 180), d: 1, e: 0, f: 0 };
                break;
            case "skewY":
                t = { a: 1, b: Math.tan((args[0] || 0) * Math.PI / 180), c: 0, d: 1, e: 0, f: 0 };
                break;
        }
        m = matMultiply(m, t);
    }
    return m;
}

let _colorCtx = null;
function cssColorToHex(color) {
    if (!color || color === "none" || color === "transparent") return null;
    color = String(color).trim();
    if (/^#[0-9a-fA-F]{6}$/.test(color)) return color.toUpperCase();
    if (/^#[0-9a-fA-F]{3}$/.test(color)) {
        return ("#" + color[1] + color[1] + color[2] + color[2] + color[3] + color[3]).toUpperCase();
    }
    if (color.startsWith("url(")) return null;
    try {
        if (!_colorCtx) _colorCtx = document.createElement("canvas").getContext("2d");
        _colorCtx.fillStyle = "#000000";
        _colorCtx.fillStyle = color;
        const v = _colorCtx.fillStyle;
        if (/^#[0-9a-fA-F]{6}$/.test(v)) return v.toUpperCase();
        const m = v.match(/^rgba?\((\d+)[,\s]+(\d+)[,\s]+(\d+)/);
        if (m) return ("#" + [m[1], m[2], m[3]].map((c) => (+c).toString(16).padStart(2, "0")).join("")).toUpperCase();
    } catch (_) { /* fall through */ }
    return null;
}

function convertElement(el, tag, style, ctx, mtx) {
    const m = mtx || IDENTITY;
    switch (tag) {
        case "rect":     return convertRect(el, style, ctx, m);
        case "circle":   return convertCircle(el, style, ctx, m);
        case "ellipse":  return convertEllipse(el, style, ctx, m);
        case "line":     return convertLine(el, style, ctx, m);
        case "polyline": return convertPolyline(el, style, ctx, m);
        case "polygon":  return convertPolygon(el, style, ctx, m);
        case "path":     return convertPath(el, style, ctx, m);
        case "text":     return convertText(el, style, ctx, m);
        case "image":    return convertImageEl(el, style, ctx, m);
        default:
            log(`Skipping unsupported element <${tag}>`, "warn");
            return null;
    }
}

function n(el, attr) { return parseFloat(el.getAttribute(attr)) || 0; }
function toInch(vu, ctx) { return vu / ctx.upi; }

function toVisioCoords(xVu, yVu, ctx) {
    const xi = (xVu - ctx.vb.x) / ctx.upi + ctx.offsetX;
    const yi = ctx.pageH - ((yVu - ctx.vb.y) / ctx.upi + ctx.offsetY);
    return { x: xi, y: yi };
}

function makeShape(id, pinX, pinY, width, height, geometryRows, style, textContent, upi, kind) {
    return { id, pinX, pinY, width, height, locPinX: width / 2, locPinY: height / 2, geometryRows, style, textContent, _upi: upi || 0, kind: kind || "path" };
}

function convertRect(el, style, ctx, mtx) {
    const id = ctx.idCounter++;
    const x = n(el, "x"), y = n(el, "y");
    const w = n(el, "width"), h = n(el, "height");
    if (w <= 0 || h <= 0) return null;
    const corners = [[x, y], [x + w, y], [x + w, y + h], [x, y + h]].map((p) => applyMat(mtx, p[0], p[1]));
    const shape = convertLineLike(id, corners, true, style, ctx, "box");
    const rx = Math.abs(n(el, "rx") || n(el, "ry"));
    if (shape && rx > 0) {
        const scale = Math.sqrt(Math.abs(mtx.a * mtx.d - mtx.b * mtx.c)) || 1;
        shape.rounding = toInch(rx * scale, ctx);
    }
    return shape;
}

function convertCircle(el, style, ctx, mtx) {
    const id = ctx.idCounter++;
    const cx = n(el, "cx"), cy = n(el, "cy"), r = n(el, "r");
    const [tcx, tcy] = applyMat(mtx, cx, cy);
    const sx = Math.hypot(mtx.a, mtx.b) || 1, sy = Math.hypot(mtx.c, mtx.d) || 1;
    const wIn = toInch(r * 2 * sx, ctx), hIn = toInch(r * 2 * sy, ctx);
    const center = toVisioCoords(tcx, tcy, ctx);
    const rows = [{ t: "Ellipse", cx: 0.5, cy: 0.5, ax: 1, ay: 0.5, bx: 0.5, by: 1 }];
    return makeShape(id, center.x, center.y, wIn, hIn, rows, style, null, ctx.upi, "box");
}

function convertEllipse(el, style, ctx, mtx) {
    const id = ctx.idCounter++;
    const cx = n(el, "cx"), cy = n(el, "cy");
    const rx = n(el, "rx"), ry = n(el, "ry");
    const [tcx, tcy] = applyMat(mtx, cx, cy);
    const sx = Math.hypot(mtx.a, mtx.b) || 1, sy = Math.hypot(mtx.c, mtx.d) || 1;
    const wIn = toInch(rx * 2 * sx, ctx), hIn = toInch(ry * 2 * sy, ctx);
    const center = toVisioCoords(tcx, tcy, ctx);
    const rows = [{ t: "Ellipse", cx: 0.5, cy: 0.5, ax: 1, ay: 0.5, bx: 0.5, by: 1 }];
    return makeShape(id, center.x, center.y, wIn, hIn, rows, style, null, ctx.upi, "box");
}

function convertLine(el, style, ctx, mtx) {
    const id = ctx.idCounter++;
    const p1 = applyMat(mtx, n(el, "x1"), n(el, "y1"));
    const p2 = applyMat(mtx, n(el, "x2"), n(el, "y2"));
    return convertLineLike(id, [p1, p2], false, style, ctx, "line");
}

function convertPolyline(el, style, ctx, mtx) {
    const id = ctx.idCounter++;
    const pts = parsePoints(el.getAttribute("points") || "").map((p) => applyMat(mtx, p[0], p[1]));
    if (pts.length < 2) return null;
    return convertLineLike(id, pts, false, style, ctx, "line");
}

function convertPolygon(el, style, ctx, mtx) {
    const id = ctx.idCounter++;
    const pts = parsePoints(el.getAttribute("points") || "").map((p) => applyMat(mtx, p[0], p[1]));
    if (pts.length < 2) return null;
    return convertLineLike(id, pts, true, style, ctx, "box");
}

function parsePoints(str) {
    const nums = str.trim().split(/[\s,]+/).map(Number);
    const pts = [];
    for (let i = 0; i + 1 < nums.length; i += 2) pts.push([nums[i], nums[i + 1]]);
    return pts;
}

function convertLineLike(id, pts, closed, style, ctx, kind) {
    let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
    for (const [px, py] of pts) {
        minX = Math.min(minX, px); minY = Math.min(minY, py);
        maxX = Math.max(maxX, px); maxY = Math.max(maxY, py);
    }
    let w = maxX - minX || 1;
    let h = maxY - minY || 1;
    const wIn = toInch(w, ctx), hIn = toInch(h, ctx);
    const center = toVisioCoords(minX + w / 2, minY + h / 2, ctx);

    const rows = pts.map((pt, i) => ({
        t: i === 0 ? "RelMoveTo" : "RelLineTo",
        x: (pt[0] - minX) / w,
        y: 1 - (pt[1] - minY) / h,
    }));
    if (closed && pts.length > 0) {
        rows.push({ t: "RelLineTo", x: (pts[0][0] - minX) / w, y: 1 - (pts[0][1] - minY) / h });
    }
    const shape = makeShape(id, center.x, center.y, wIn, hIn, rows, style, null, ctx.upi, kind || "path");

    if (kind === "line") {
        const first = pts[0], last = pts[pts.length - 1];
        shape.beginPt = toVisioCoords(first[0], first[1], ctx);
        shape.endPt = toVisioCoords(last[0], last[1], ctx);
    }
    return shape;
}

function convertText(el, style, ctx, mtx) {
    const id = ctx.idCounter++;
    const [x, y] = applyMat(mtx, n(el, "x"), n(el, "y"));
    const text = el.textContent.replace(/\s+/g, " ").trim();
    if (!text) return null;

    const scaleY = Math.hypot(mtx.c, mtx.d) || 1;
    const fontSize = (parseFloat(style.fontSize) || 14) * scaleY;
    const charW = fontSize * 0.62;
    const approxW = Math.max(text.length * charW, fontSize * 2);
    const approxH = fontSize * 1.5;
    const wIn = toInch(approxW, ctx) || 1;
    const hIn = toInch(approxH, ctx) || 0.25;

    let anchorX = x;
    if (style.textAnchor === "middle") anchorX = x - approxW / 2;
    else if (style.textAnchor === "end") anchorX = x - approxW;
    const center = toVisioCoords(anchorX + approxW / 2, y - approxH * 0.35, ctx);

    const rows = [
        { t: "RelMoveTo", x: 0, y: 0 }, { t: "RelLineTo", x: 1, y: 0 },
        { t: "RelLineTo", x: 1, y: 1 }, { t: "RelLineTo", x: 0, y: 1 },
        { t: "RelLineTo", x: 0, y: 0 },
    ];
    const textStyle = Object.assign({}, style);
    if (!textStyle.fill || textStyle.fill === "none") textStyle.fill = "none";
    if (!textStyle.stroke) textStyle.stroke = "none";
    textStyle.fontSize = String(fontSize);

    return makeShape(id, center.x, center.y, wIn, hIn, rows, textStyle, text, ctx.upi, "text");
}

function convertImageEl(el, style, ctx, mtx) {
    const id = ctx.idCounter++;
    const x = n(el, "x"), y = n(el, "y");
    const w = n(el, "width") || 100, h = n(el, "height") || 100;

    const corners = [[x,y],[x+w,y],[x+w,y+h],[x,y+h]].map(p => applyMat(mtx, p[0], p[1]));
    let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
    for (const [px,py] of corners) {
        minX = Math.min(minX,px); minY = Math.min(minY,py);
        maxX = Math.max(maxX,px); maxY = Math.max(maxY,py);
    }
    const wIn = toInch(maxX - minX || 1, ctx);
    const hIn = toInch(maxY - minY || 1, ctx);
    const center = toVisioCoords(minX + (maxX-minX)/2, minY + (maxY-minY)/2, ctx);

    const href = el.getAttribute("href") ||
                 el.getAttributeNS("http://www.w3.org/1999/xlink", "href") || "";

    const rows = [
        { t:"RelMoveTo", x:0, y:0 }, { t:"RelLineTo", x:1, y:0 },
        { t:"RelLineTo", x:1, y:1 }, { t:"RelLineTo", x:0, y:1 },
        { t:"RelLineTo", x:0, y:0 },
    ];
    const shape = makeShape(id, center.x, center.y, wIn, hIn, rows, style, null, ctx.upi, "image");
    shape.imageHref = href;
    shape.imageDataUri = null;
    return shape;
}

async function resolveImageShapes(shapes) {
    const images = shapes.filter(s => s.kind === "image" && s.imageHref);
    if (!images.length) return;
    await Promise.all(images.map(async s => {
        const href = s.imageHref;
        try {
            if (href.startsWith("data:")) { s.imageDataUri = href; }
            else {
                const resp = await fetch(href);
                if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
                const blob = await resp.blob();
                s.imageDataUri = await blobToDataUri(blob);
            }
        } catch (e) {
            log(`Image ${href.slice(0,60)}: fetch failed (${e.message}), using placeholder`, "warn");
            s.imageDataUri = null;
        }
    }));
}

function blobToDataUri(blob) {
    return new Promise((resolve, reject) => {
        const r = new FileReader();
        r.onload = () => resolve(r.result);
        r.onerror = reject;
        r.readAsDataURL(blob);
    });
}

function splitDataUri(dataUri) {
    const m = dataUri.match(/^data:([^;]+);base64,(.+)$/s);
    if (!m) return null;
    return { mime: m[1], b64: m[2] };
}

function convertPath(el, style, ctx, mtx) {
    const id = ctx.idCounter++;
    const d = el.getAttribute("d");
    if (!d) return null;

    let points = pathToPoints(d).map((p) => applyMat(mtx, p[0], p[1]));
    if (points.length > 1000) {
        const stride = Math.ceil(points.length / 1000);
        points = points.filter((_, idx) => idx % stride === 0 || idx === points.length - 1);
        log(`Path id=${el.id || id}: dense geometry decimated to ${points.length} points.`, "warn");
    }
    if (points.length < 2) {
        log(`Path id=${el.id || id} too simple, using bounding-box approach.`, "warn");
        return null;
    }

    let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
    for (const [px, py] of points) {
        if (isFinite(px) && isFinite(py)) {
            minX = Math.min(minX, px); minY = Math.min(minY, py);
            maxX = Math.max(maxX, px); maxY = Math.max(maxY, py);
        }
    }
    if (!isFinite(minX)) return null;

    let w = maxX - minX || 1;
    let h = maxY - minY || 1;
    const wIn = toInch(w, ctx);
    const hIn = toInch(h, ctx);
    const center = toVisioCoords(minX + w / 2, minY + h / 2, ctx);

    const rows = points.map((pt, i) => ({
        t: i === 0 ? "RelMoveTo" : "RelLineTo",
        x: clamp01((pt[0] - minX) / w),
        y: clamp01(1 - (pt[1] - minY) / h),
    }));

    return makeShape(id, center.x, center.y, wIn, hIn, rows, style, null, ctx.upi, "path");
}

function clamp01(v) { return Math.max(0, Math.min(1, v)); }

const CURVE_STEPS = 8;

function sampleCubic(pts, x0, y0, x1, y1, x2, y2, x3, y3) {
    for (let s = 1; s <= CURVE_STEPS; s++) {
        const t = s / CURVE_STEPS, u = 1 - t;
        pts.push([
            u*u*u*x0 + 3*u*u*t*x1 + 3*u*t*t*x2 + t*t*t*x3,
            u*u*u*y0 + 3*u*u*t*y1 + 3*u*t*t*y2 + t*t*t*y3,
        ]);
    }
}

function sampleQuad(pts, x0, y0, x1, y1, x2, y2) {
    for (let s = 1; s <= CURVE_STEPS; s++) {
        const t = s / CURVE_STEPS, u = 1 - t;
        pts.push([u*u*x0 + 2*u*t*x1 + t*t*x2, u*u*y0 + 2*u*t*y1 + t*t*y2]);
    }
}

function sampleArc(pts, x0, y0, rx, ry, xRotDeg, largeArc, sweep, x1, y1) {
    rx = Math.abs(rx); ry = Math.abs(ry);
    if (rx === 0 || ry === 0 || (x0 === x1 && y0 === y1)) { pts.push([x1, y1]); return; }
    const phi = xRotDeg * Math.PI / 180;
    const cosP = Math.cos(phi), sinP = Math.sin(phi);
    const dx = (x0 - x1) / 2, dy = (y0 - y1) / 2;
    const x1p = cosP * dx + sinP * dy;
    const y1p = -sinP * dx + cosP * dy;
    const lam = (x1p * x1p) / (rx * rx) + (y1p * y1p) / (ry * ry);
    if (lam > 1) { const s = Math.sqrt(lam); rx *= s; ry *= s; }
    const num = rx*rx*ry*ry - rx*rx*y1p*y1p - ry*ry*x1p*x1p;
    const den = rx*rx*y1p*y1p + ry*ry*x1p*x1p;
    let coef = Math.sqrt(Math.max(0, num / den));
    if (largeArc === sweep) coef = -coef;
    const cxp = coef * rx * y1p / ry;
    const cyp = -coef * ry * x1p / rx;
    const cx = cosP * cxp - sinP * cyp + (x0 + x1) / 2;
    const cy = sinP * cxp + cosP * cyp + (y0 + y1) / 2;
    const ang = (ux, uy, vx, vy) => {
        const dot = ux * vx + uy * vy;
        const len = Math.hypot(ux, uy) * Math.hypot(vx, vy) || 1;
        let a = Math.acos(Math.max(-1, Math.min(1, dot / len)));
        if (ux * vy - uy * vx < 0) a = -a;
        return a;
    };
    const theta1 = ang(1, 0, (x1p - cxp) / rx, (y1p - cyp) / ry);
    let dTheta = ang((x1p - cxp) / rx, (y1p - cyp) / ry, (-x1p - cxp) / rx, (-y1p - cyp) / ry);
    if (!sweep && dTheta > 0) dTheta -= 2 * Math.PI;
    if (sweep && dTheta < 0) dTheta += 2 * Math.PI;
    const steps = Math.max(CURVE_STEPS, Math.ceil(Math.abs(dTheta) / (Math.PI / 8)));
    for (let s = 1; s <= steps; s++) {
        const th = theta1 + dTheta * (s / steps);
        pts.push([
            cx + rx * Math.cos(th) * cosP - ry * Math.sin(th) * sinP,
            cy + rx * Math.cos(th) * sinP + ry * Math.sin(th) * cosP,
        ]);
    }
}

function pathToPoints(d) {
    const tokens = d.match(/[a-zA-Z]|[-+]?[0-9]*\.?[0-9]+([eE][-+]?[0-9]+)?/g);
    if (!tokens) return [];
    const pts = [];
    let cx = 0, cy = 0, sx = 0, sy = 0;
    let pcx = 0, pcy = 0;
    let prevType = null;
    let cmd = "M";
    let i = 0;

    function nextNum() { return i < tokens.length ? parseFloat(tokens[i++]) : 0; }

    while (i < tokens.length) {
        const t = tokens[i];
        if (/^[a-zA-Z]$/.test(t)) { cmd = t; i++; }
        const rel = cmd === cmd.toLowerCase();
        const C = cmd.toUpperCase();
        let nType = null;

        switch (C) {
            case "M": { let x = nextNum(), y = nextNum(); if (rel) { x += cx; y += cy; } cx = x; cy = y; sx = cx; sy = cy; pts.push([cx, cy]); cmd = rel ? "l" : "L"; break; }
            case "L": { let x = nextNum(), y = nextNum(); if (rel) { x += cx; y += cy; } cx = x; cy = y; pts.push([cx, cy]); break; }
            case "H": { let x = nextNum(); if (rel) x += cx; cx = x; pts.push([cx, cy]); break; }
            case "V": { let y = nextNum(); if (rel) y += cy; cy = y; pts.push([cx, cy]); break; }
            case "C": {
                let x1 = nextNum(), y1 = nextNum(), x2 = nextNum(), y2 = nextNum(), x = nextNum(), y = nextNum();
                if (rel) { x1 += cx; y1 += cy; x2 += cx; y2 += cy; x += cx; y += cy; }
                sampleCubic(pts, cx, cy, x1, y1, x2, y2, x, y);
                pcx = x2; pcy = y2; nType = "C"; cx = x; cy = y; break;
            }
            case "S": {
                let x2 = nextNum(), y2 = nextNum(), x = nextNum(), y = nextNum();
                if (rel) { x2 += cx; y2 += cy; x += cx; y += cy; }
                const x1s = prevType === "C" ? 2 * cx - pcx : cx;
                const y1s = prevType === "C" ? 2 * cy - pcy : cy;
                sampleCubic(pts, cx, cy, x1s, y1s, x2, y2, x, y);
                pcx = x2; pcy = y2; nType = "C"; cx = x; cy = y; break;
            }
            case "Q": {
                let x1 = nextNum(), y1 = nextNum(), x = nextNum(), y = nextNum();
                if (rel) { x1 += cx; y1 += cy; x += cx; y += cy; }
                sampleQuad(pts, cx, cy, x1, y1, x, y);
                pcx = x1; pcy = y1; nType = "Q"; cx = x; cy = y; break;
            }
            case "T": {
                let x = nextNum(), y = nextNum();
                if (rel) { x += cx; y += cy; }
                const x1t = prevType === "Q" ? 2 * cx - pcx : cx;
                const y1t = prevType === "Q" ? 2 * cy - pcy : cy;
                sampleQuad(pts, cx, cy, x1t, y1t, x, y);
                pcx = x1t; pcy = y1t; nType = "Q"; cx = x; cy = y; break;
            }
            case "A": {
                const rx = nextNum(), ry = nextNum(), rot = nextNum(), laf = nextNum(), swf = nextNum();
                let x = nextNum(), y = nextNum();
                if (rel) { x += cx; y += cy; }
                sampleArc(pts, cx, cy, rx, ry, rot, !!laf, !!swf, x, y);
                cx = x; cy = y; break;
            }
            case "Z": { cx = sx; cy = sy; pts.push([cx, cy]); break; }
            default: { i++; break; }
        }
        prevType = nType;
    }
    return pts;
}

// ============================================================================
//  CONNECTOR RESOLUTION
// ============================================================================

function resolveConnectors(shapes) {
    const boxes = shapes.filter(s => s.kind === "box");
    const lines = shapes.filter(s => s.kind === "line" && s.beginPt && s.endPt);
    for (const line of lines) {
        line.beginTarget = findNearestBox(line.beginPt, boxes, line.id);
        line.endTarget = findNearestBox(line.endPt, boxes, line.id);
    }
}

function findNearestBox(pt, boxes, excludeId) {
    const TOLERANCE = 0.15;
    let best = null, bestDist = TOLERANCE;
    for (const box of boxes) {
        if (box.id === excludeId) continue;
        const left = box.pinX - box.locPinX, right = box.pinX + box.locPinX;
        const bottom = box.pinY - box.locPinY, top = box.pinY + box.locPinY;
        const dx = Math.max(0, left - TOLERANCE - pt.x, pt.x - right - TOLERANCE);
        const dy = Math.max(0, bottom - TOLERANCE - pt.y, pt.y - top - TOLERANCE);
        if (dx <= 0 && dy <= 0) {
            const dist = Math.hypot(pt.x - box.pinX, pt.y - box.pinY);
            if (dist < bestDist || !best) { best = box; bestDist = dist; }
        }
    }
    return best;
}

// ============================================================================
//  VSDX XML GENERATION
// ============================================================================

function buildVsdxXml(shapes, pageW, pageH) {
    const imageShapes = shapes.filter(s => s.kind === "image" && s.imageDataUri);
    const imageRelMap = new Map();
    imageShapes.forEach((s, i) => {
        const parts = splitDataUri(s.imageDataUri);
        if (!parts) return;
        const ext = parts.mime.split("/")[1]?.replace("jpeg","jpg").replace("svg+xml","svg") || "png";
        imageRelMap.set(s.id, { relId: `rImg${i+1}`, fileName: `image${i+1}.${ext}`, mime: parts.mime, b64: parts.b64 });
    });

    return {
        contentTypes: buildContentTypes(imageRelMap),
        rootRels: buildRootRels(),
        documentXml: buildDocumentXml(),
        documentRels: buildDocumentRels(),
        pagesXml: buildPagesXml(pageW, pageH),
        pagesRels: buildPagesRels(),
        page1Xml: buildPageXml(shapes, imageRelMap),
        page1Rels: buildPage1Rels(imageRelMap),
        windowsXml: buildWindowsXml(pageW, pageH),
        appXml: buildAppXml(),
        coreXml: buildCoreXml(),
        imageRelMap,
    };
}

function xmlHeader() { return '<?xml version="1.0" encoding="utf-8"?>\n'; }

function buildContentTypes(imageRelMap) {
    const mimesSeen = new Set();
    let imageDefaults = "";
    if (imageRelMap) {
        for (const info of imageRelMap.values()) {
            const ext = info.fileName.split(".").pop();
            if (!mimesSeen.has(ext)) {
                mimesSeen.add(ext);
                imageDefaults += `\n  <Default Extension="${ext}" ContentType="${info.mime}"/>`;
            }
        }
    }
    return xmlHeader() +
`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>${imageDefaults}
  <Override PartName="/visio/document.xml" ContentType="application/vnd.ms-visio.drawing.main+xml"/>
  <Override PartName="/visio/pages/pages.xml" ContentType="application/vnd.ms-visio.pages+xml"/>
  <Override PartName="/visio/pages/page1.xml" ContentType="application/vnd.ms-visio.page+xml"/>
  <Override PartName="/visio/windows.xml" ContentType="application/vnd.ms-visio.windows+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>`;
}

function buildRootRels() {
    return xmlHeader() +
`<Relationships xmlns="${RELS_NS}">
  <Relationship Id="rId1" Type="http://schemas.microsoft.com/visio/2010/relationships/document" Target="visio/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`;
}

function buildDocumentXml() {
    return xmlHeader() +
`<VisioDocument xmlns="${VISIO_NS}" xmlns:r="${ORELS_NS}" xml:space="preserve">
  <DocumentSettings TopPage="0" DefaultTextStyle="0" DefaultLineStyle="0" DefaultFillStyle="0" DefaultGuideStyle="4">
    <GlueSettings>9</GlueSettings>
    <SnapSettings>65847</SnapSettings>
    <SnapExtensions>34</SnapExtensions>
    <DynamicGridEnabled>1</DynamicGridEnabled>
  </DocumentSettings>
  <Colors>
    <ColorEntry IX="0" RGB="#000000"/>
    <ColorEntry IX="1" RGB="#FFFFFF"/>
    <ColorEntry IX="2" RGB="#FF0000"/>
    <ColorEntry IX="3" RGB="#00FF00"/>
    <ColorEntry IX="4" RGB="#0000FF"/>
    <ColorEntry IX="5" RGB="#FFFF00"/>
    <ColorEntry IX="6" RGB="#FF00FF"/>
    <ColorEntry IX="7" RGB="#00FFFF"/>
  </Colors>
  <FaceNames>
    <FaceName ID="0" Name="Calibri" UnicodeRanges="-1 -1 0 0" CharSets="536871423" Panos="2 15 5 2 2 2 4 3 2 4" Flags="325"/>
  </FaceNames>
  <StyleSheets>
    <StyleSheet ID="0" NameU="No Style" Name="No Style">
      <Cell N="EnableLineProps" V="1"/>
      <Cell N="EnableFillProps" V="1"/>
      <Cell N="EnableTextProps" V="1"/>
      <Cell N="LineWeight" V="0.01041666666666667"/>
      <Cell N="LineColor" V="#000000"/>
      <Cell N="LinePattern" V="1"/>
      <Cell N="FillForegnd" V="#FFFFFF"/>
      <Cell N="FillPattern" V="1"/>
      <Cell N="VerticalAlign" V="1"/>
      <Section N="Character">
        <Row IX="0">
          <Cell N="Font" V="Calibri"/>
          <Cell N="Color" V="#000000"/>
          <Cell N="FontScale" V="1"/>
          <Cell N="Size" V="0.1666666666666667"/>
        </Row>
      </Section>
      <Section N="Paragraph">
        <Row IX="0">
          <Cell N="HorzAlign" V="1"/>
          <Cell N="SpLine" V="-1.2"/>
        </Row>
      </Section>
    </StyleSheet>
  </StyleSheets>
  <DocumentSheet NameU="TheDoc" Name="TheDoc" LineStyle="0" FillStyle="0" TextStyle="0">
    <Cell N="DocLangID" V="en-US"/>
    <Cell N="DrawingScale" V="1"/>
    <Cell N="DrawingSizeType" V="0"/>
  </DocumentSheet>
</VisioDocument>`;
}

function buildDocumentRels() {
    return xmlHeader() +
`<Relationships xmlns="${RELS_NS}">
  <Relationship Id="rId1" Type="http://schemas.microsoft.com/visio/2010/relationships/pages" Target="pages/pages.xml"/>
  <Relationship Id="rId2" Type="http://schemas.microsoft.com/visio/2010/relationships/windows" Target="windows.xml"/>
</Relationships>`;
}

function buildPagesXml(pageW, pageH) {
    return xmlHeader() +
`<Pages xmlns="${VISIO_NS}" xmlns:r="${ORELS_NS}" xml:space="preserve">
  <Page ID="0" NameU="Page-1" Name="Page-1">
    <PageSheet>
      <Cell N="PageWidth" V="${pageW}"/>
      <Cell N="PageHeight" V="${pageH}"/>
      <Cell N="DrawingScale" V="1"/>
      <Cell N="PageScale" V="1"/>
      <Cell N="DrawingSizeType" V="1"/>
    </PageSheet>
    <Rel r:id="rId1"/>
  </Page>
</Pages>`;
}

function buildPagesRels() {
    return xmlHeader() +
`<Relationships xmlns="${RELS_NS}">
  <Relationship Id="rId1" Type="http://schemas.microsoft.com/visio/2010/relationships/page" Target="page1.xml"/>
</Relationships>`;
}

function buildPage1Rels(imageRelMap) {
    if (!imageRelMap || !imageRelMap.size) return null;
    let rels = "";
    for (const info of imageRelMap.values()) {
        rels += `  <Relationship Id="${info.relId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${info.fileName}"/>\n`;
    }
    return xmlHeader() + `<Relationships xmlns="${RELS_NS}">\n${rels}</Relationships>`;
}

function buildPageXml(shapes, imageRelMap) {
    let xml = xmlHeader() +
        `<PageContents xmlns="${VISIO_NS}" xmlns:r="${ORELS_NS}" xml:space="preserve">\n`;

    if (shapes.length > 0) {
        xml += "  <Shapes>\n";
        for (const s of shapes) xml += shapeToXml(s, imageRelMap);
        xml += "  </Shapes>\n";
    }

    const connects = [];
    for (const s of shapes) {
        if (s.kind === "line" && s.beginTarget) connects.push({ from: s.id, to: s.beginTarget.id, fromPart: 9, toPart: 3 });
        if (s.kind === "line" && s.endTarget)   connects.push({ from: s.id, to: s.endTarget.id,   fromPart: 12, toPart: 3 });
    }
    if (connects.length > 0) {
        xml += "  <Connects>\n";
        for (const c of connects) {
            xml += `    <Connect FromSheet="${c.from}" FromCell="BeginX" FromPart="${c.fromPart}" ToSheet="${c.to}" ToCell="PinX" ToPart="${c.toPart}"/>\n`;
        }
        xml += "  </Connects>\n";
    }

    xml += "</PageContents>";
    return xml;
}

function parseOpacity(v) {
    if (v === undefined || v === null || v === "") return 1;
    const f = parseFloat(v);
    return isNaN(f) ? 1 : clamp01(f);
}

function styleCells(s) {
    const st = s.style || {};
    const upi = s._upi || PX_PER_INCH;
    let xml = "";

    if (s.kind === "text") {
        xml += `      <Cell N="FillPattern" V="0"/>\n`;
        xml += `      <Cell N="LinePattern" V="0"/>\n`;
        return xml;
    }

    const fillRaw = st.fill !== undefined ? st.fill : (s.kind === "line" ? "none" : "#000000");
    let fillHex = cssColorToHex(fillRaw);
    if (!fillHex && typeof fillRaw === "string" && fillRaw.startsWith("url(")) fillHex = "#D9D9D9";
    if (!fillHex) {
        xml += `      <Cell N="FillPattern" V="0"/>\n`;
    } else {
        xml += `      <Cell N="FillForegnd" V="${fillHex}"/>\n`;
        xml += `      <Cell N="FillPattern" V="1"/>\n`;
        const fillOp = clamp01(parseOpacity(st.fillOpacity) * parseOpacity(st.opacity));
        if (fillOp < 1) xml += `      <Cell N="FillForegndTrans" V="${fmt(1 - fillOp)}"/>\n`;
    }

    const strokeRaw = st.stroke === undefined && s.kind === "line" ? "#000000" : st.stroke;
    const strokeHex = cssColorToHex(strokeRaw);
    if (!strokeHex) {
        xml += `      <Cell N="LinePattern" V="0"/>\n`;
    } else {
        const sw = parseFloat(st.strokeWidth);
        const weight = (isNaN(sw) ? 1 : sw) / upi;
        xml += `      <Cell N="LineColor" V="${strokeHex}"/>\n`;
        xml += `      <Cell N="LineWeight" V="${fmt(Math.max(weight, 0.003))}"/>\n`;
        const dashed = st.strokeDasharray && st.strokeDasharray !== "none";
        xml += `      <Cell N="LinePattern" V="${dashed ? 2 : 1}"/>\n`;
        const strokeOp = clamp01(parseOpacity(st.strokeOpacity) * parseOpacity(st.opacity));
        if (strokeOp < 1) xml += `      <Cell N="LineColorTrans" V="${fmt(1 - strokeOp)}"/>\n`;
    }

    if (s.kind === "line" || s.kind === "path") {
        if (st.markerStart && st.markerStart !== "none") xml += `      <Cell N="BeginArrow" V="4"/>\n`;
        if (st.markerEnd && st.markerEnd !== "none") xml += `      <Cell N="EndArrow" V="4"/>\n`;
    }

    if (s.rounding) xml += `      <Cell N="Rounding" V="${fmt(s.rounding)}"/>\n`;

    return xml;
}

function shapeToXml(s, imageRelMap) {
    if (s.kind === "line" && (s.beginTarget || s.endTarget)) return connectorToXml(s);
    if (s.kind === "image") return imageShapeToVsdxXml(s, imageRelMap);

    let xml = `    <Shape ID="${s.id}" Type="Shape" LineStyle="0" FillStyle="0" TextStyle="0">\n`;
    xml += `      <Cell N="PinX" V="${fmt(s.pinX)}"/>\n`;
    xml += `      <Cell N="PinY" V="${fmt(s.pinY)}"/>\n`;
    xml += `      <Cell N="Width" V="${fmt(s.width)}"/>\n`;
    xml += `      <Cell N="Height" V="${fmt(s.height)}"/>\n`;
    xml += `      <Cell N="LocPinX" V="${fmt(s.locPinX)}"/>\n`;
    xml += `      <Cell N="LocPinY" V="${fmt(s.locPinY)}"/>\n`;
    xml += `      <Cell N="Angle" V="0"/>\n`;
    xml += styleCells(s);

    if (s.kind === "box") {
        xml += `      <Section N="ConnectionPts">\n`;
        xml += `        <Row IX="0"><Cell N="X" V="${fmt(s.width / 2)}"/><Cell N="Y" V="${fmt(s.height)}"/><Cell N="DirX" V="0"/><Cell N="DirY" V="1"/><Cell N="Type" V="0"/></Row>\n`;
        xml += `        <Row IX="1"><Cell N="X" V="${fmt(s.width)}"/><Cell N="Y" V="${fmt(s.height / 2)}"/><Cell N="DirX" V="1"/><Cell N="DirY" V="0"/><Cell N="Type" V="0"/></Row>\n`;
        xml += `        <Row IX="2"><Cell N="X" V="${fmt(s.width / 2)}"/><Cell N="Y" V="0"/><Cell N="DirX" V="0"/><Cell N="DirY" V="-1"/><Cell N="Type" V="0"/></Row>\n`;
        xml += `        <Row IX="3"><Cell N="X" V="0"/><Cell N="Y" V="${fmt(s.height / 2)}"/><Cell N="DirX" V="-1"/><Cell N="DirY" V="0"/><Cell N="Type" V="0"/></Row>\n`;
        xml += `      </Section>\n`;
    }

    xml += buildGeometry(s, s.kind === "text");

    if (s.textContent) {
        xml += buildTextCells(s);
        xml += `      <Text>${escXml(s.textContent)}</Text>\n`;
    }

    xml += `    </Shape>\n`;
    return xml;
}

function imageShapeToVsdxXml(s, imageRelMap) {
    const info = imageRelMap && imageRelMap.get(s.id);
    let xml = `    <Shape ID="${s.id}" Type="Foreign" LineStyle="0" FillStyle="0" TextStyle="0">\n`;
    xml += `      <Cell N="PinX" V="${fmt(s.pinX)}"/>\n`;
    xml += `      <Cell N="PinY" V="${fmt(s.pinY)}"/>\n`;
    xml += `      <Cell N="Width" V="${fmt(s.width)}"/>\n`;
    xml += `      <Cell N="Height" V="${fmt(s.height)}"/>\n`;
    xml += `      <Cell N="LocPinX" V="${fmt(s.locPinX)}"/>\n`;
    xml += `      <Cell N="LocPinY" V="${fmt(s.locPinY)}"/>\n`;
    xml += `      <Cell N="Angle" V="0"/>\n`;
    xml += `      <Cell N="ImgWidth" V="${fmt(s.width)}"/>\n`;
    xml += `      <Cell N="ImgHeight" V="${fmt(s.height)}"/>\n`;
    if (info) {
        xml += `      <ForeignData ForeignType="Bitmap" CompressionType="MSO" CompressionLevel="0">\n`;
        xml += `        <Rel r:id="${info.relId}"/>\n`;
        xml += `      </ForeignData>\n`;
    } else {
        xml += `      <Cell N="FillForegnd" V="#CCCCCC"/>\n`;
        xml += `      <Cell N="FillPattern" V="1"/>\n`;
        xml += `      <Cell N="LinePattern" V="1"/>\n`;
        xml += `      <Section N="Geometry" IX="0">\n`;
        xml += `        <Row T="RelMoveTo" IX="1"><Cell N="X" V="0"/><Cell N="Y" V="0"/></Row>\n`;
        xml += `        <Row T="RelLineTo" IX="2"><Cell N="X" V="1"/><Cell N="Y" V="0"/></Row>\n`;
        xml += `        <Row T="RelLineTo" IX="3"><Cell N="X" V="1"/><Cell N="Y" V="1"/></Row>\n`;
        xml += `        <Row T="RelLineTo" IX="4"><Cell N="X" V="0"/><Cell N="Y" V="1"/></Row>\n`;
        xml += `        <Row T="RelLineTo" IX="5"><Cell N="X" V="0"/><Cell N="Y" V="0"/></Row>\n`;
        xml += `      </Section>\n`;
    }
    xml += `    </Shape>\n`;
    return xml;
}

function connectorToXml(s) {
    const bp = s.beginPt, ep = s.endPt;
    const dx = ep.x - bp.x, dy = ep.y - bp.y;
    const w = Math.sqrt(dx * dx + dy * dy) || 0.001;

    let xml = `    <Shape ID="${s.id}" Type="Shape" LineStyle="0" FillStyle="0" TextStyle="0">\n`;
    xml += `      <Cell N="BeginX" V="${fmt(bp.x)}"/>\n`;
    xml += `      <Cell N="BeginY" V="${fmt(bp.y)}"/>\n`;
    xml += `      <Cell N="EndX" V="${fmt(ep.x)}"/>\n`;
    xml += `      <Cell N="EndY" V="${fmt(ep.y)}"/>\n`;
    xml += `      <Cell N="PinX" V="${fmt((bp.x + ep.x) / 2)}" F="(BeginX+EndX)/2"/>\n`;
    xml += `      <Cell N="PinY" V="${fmt((bp.y + ep.y) / 2)}" F="(BeginY+EndY)/2"/>\n`;
    xml += `      <Cell N="Width" V="${fmt(w)}" F="SQRT((EndX-BeginX)^2+(EndY-BeginY)^2)"/>\n`;
    xml += `      <Cell N="Height" V="0"/>\n`;
    xml += `      <Cell N="LocPinX" V="${fmt(w / 2)}" F="Width*0.5"/>\n`;
    xml += `      <Cell N="LocPinY" V="0" F="Height*0.5"/>\n`;
    xml += `      <Cell N="Angle" V="${fmt(Math.atan2(dy, dx))}" F="ATAN2(EndY-BeginY,EndX-BeginX)"/>\n`;
    xml += `      <Cell N="ObjType" V="2"/>\n`;
    xml += `      <Cell N="ShapeRouteStyle" V="1"/>\n`;
    xml += `      <Cell N="ConLineRouteExt" V="1"/>\n`;
    if (s.beginTarget) xml += `      <Cell N="BegTrigger" V="2" F="_XFTRIGGER(Sheet.${s.beginTarget.id}!EventXFMod)"/>\n`;
    if (s.endTarget)   xml += `      <Cell N="EndTrigger" V="2" F="_XFTRIGGER(Sheet.${s.endTarget.id}!EventXFMod)"/>\n`;
    xml += styleCells(s);
    xml += `      <Section N="Geometry" IX="0">\n`;
    xml += `        <Row T="MoveTo" IX="1"><Cell N="X" V="0" F="Width*0"/><Cell N="Y" V="0"/></Row>\n`;
    xml += `        <Row T="LineTo" IX="2"><Cell N="X" V="${fmt(w)}" F="Width*1"/><Cell N="Y" V="0"/></Row>\n`;
    xml += `      </Section>\n`;
    xml += `    </Shape>\n`;
    return xml;
}

function buildGeometry(s, hideGeometry) {
    if (!s.geometryRows || s.geometryRows.length === 0) return "";
    let xml = `      <Section N="Geometry" IX="0">\n`;
    if (hideGeometry) {
        xml += `        <Cell N="NoFill" V="1"/>\n`;
        xml += `        <Cell N="NoLine" V="1"/>\n`;
    }
    if (s.geometryRows[0].t === "Ellipse") {
        const r = s.geometryRows[0];
        xml += `        <Row T="Ellipse" IX="1">\n`;
        xml += `          <Cell N="X" V="${fmt(r.cx)}"/><Cell N="Y" V="${fmt(r.cy)}"/>\n`;
        xml += `          <Cell N="A" V="${fmt(r.ax)}"/><Cell N="B" V="${fmt(r.ay)}"/>\n`;
        xml += `          <Cell N="C" V="${fmt(r.bx)}"/><Cell N="D" V="${fmt(r.by)}"/>\n`;
        xml += `        </Row>\n`;
    } else {
        s.geometryRows.forEach((r, idx) => {
            xml += `        <Row T="${r.t}" IX="${idx + 1}">\n`;
            xml += `          <Cell N="X" V="${fmt(r.x)}"/><Cell N="Y" V="${fmt(r.y)}"/>\n`;
            xml += `        </Row>\n`;
        });
    }
    xml += `      </Section>\n`;
    return xml;
}

function buildTextCells(s) {
    let xml = "";
    const fontSize = parseFloat(s.style.fontSize) || 12;
    const sizeIn = s._upi ? (fontSize / s._upi) : (fontSize / PX_PER_INCH);
    const font = escXml((s.style.fontFamily || "Calibri").split(",")[0].trim().replace(/["']/g, "") || "Calibri");
    const color = cssColorToHex(s.style.fill) || "#000000";
    xml += `      <Section N="Character">\n        <Row IX="0">\n`;
    xml += `          <Cell N="Font" V="${font}"/>\n`;
    xml += `          <Cell N="Size" V="${fmt(sizeIn)}"/>\n`;
    xml += `          <Cell N="Color" V="${color}"/>\n`;
    xml += `        </Row>\n      </Section>\n`;

    let hAlign = 1;
    if (s.style.textAnchor === "start") hAlign = 0;
    else if (s.style.textAnchor === "end") hAlign = 2;
    xml += `      <Section N="Paragraph">\n        <Row IX="0">\n`;
    xml += `          <Cell N="HorzAlign" V="${hAlign}"/>\n`;
    xml += `        </Row>\n      </Section>\n`;
    return xml;
}

function buildWindowsXml(pageW, pageH) {
    return xmlHeader() +
`<Windows xmlns="${VISIO_NS}" xmlns:r="${ORELS_NS}" xml:space="preserve">
  <Window ID="0" WindowType="Drawing" WindowState="1073742336" WindowLeft="-17280" WindowTop="-17280" WindowWidth="34560" WindowHeight="19440" ContainerType="Page" Page="0">
    <ShowRulers>1</ShowRulers><ShowGrid>1</ShowGrid><ShowPageBreaks>0</ShowPageBreaks>
    <ShowGuides>1</ShowGuides><ShowConnectionPoints>0</ShowConnectionPoints>
    <GlueSettings>9</GlueSettings><SnapSettings>65847</SnapSettings><SnapExtensions>34</SnapExtensions>
  </Window>
</Windows>`;
}

function buildAppXml() {
    return xmlHeader() +
`<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="${VT_NS}">
  <Application>SVG-to-VSDX Converter</Application>
  <AppVersion>15.00</AppVersion>
  <Pages>1</Pages>
</Properties>`;
}

function buildCoreXml() {
    const now = new Date().toISOString();
    return xmlHeader() +
`<cp:coreProperties xmlns:cp="${CP_NS}" xmlns:dc="${DC_NS}" xmlns:dcterms="${DCTERMS_NS}" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>Converted SVG Drawing</dc:title>
  <dc:creator>SVG-to-VSDX Converter</dc:creator>
  <dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified>
</cp:coreProperties>`;
}

function fmt(v) { return Number(v).toFixed(10).replace(/\.?0+$/, ""); }

function escXml(str) {
    return str.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&apos;");
}

// ============================================================================
//  DRAW.IO XML GENERATION
// ============================================================================

function buildDrawioXml(shapes, pageW, pageH) {
    const PX = 96;
    const pgW = Math.round(pageW * PX);
    const pgH = Math.round(pageH * PX);

    function dioX(vx) { return Math.round(vx * PX * 100) / 100; }
    function dioY(vy) { return Math.round((pageH - vy) * PX * 100) / 100; }
    function dioW(vw) { return Math.round(vw * PX * 100) / 100; }
    function dioH(vh) { return Math.round(vh * PX * 100) / 100; }

    const idMap = new Map();
    let nextId = 2;
    for (const s of shapes) idMap.set(s.id, nextId++);

    let cells = "";

    for (const s of shapes) {
        const dioId = idMap.get(s.id);
        const st = s.style || {};

        if (s.kind === "line" && s.beginPt) {
            const bx = dioX(s.beginPt.x), by = dioY(s.beginPt.y);
            const ex = dioX(s.endPt.x), ey = dioY(s.endPt.y);
            const strokeColor = cssColorToHex(st.stroke) || "#000000";
            const sw = parseFloat(st.strokeWidth);
            const strokeW = isNaN(sw) ? 1 : Math.max(sw / (s._upi || PX_PER_INCH) * PX, 0.5);
            const dashed = st.strokeDasharray && st.strokeDasharray !== "none" ? 1 : 0;
            const startArrow = (st.markerStart && st.markerStart !== "none") ? "classic" : "none";
            const endArrow = (st.markerEnd && st.markerEnd !== "none") ? "classic" : "none";
            const srcId = s.beginTarget ? (idMap.get(s.beginTarget.id) ?? "") : "";
            const tgtId = s.endTarget ? (idMap.get(s.endTarget.id) ?? "") : "";
            const style = `endArrow=${endArrow};startArrow=${startArrow};strokeColor=${strokeColor};strokeWidth=${strokeW.toFixed(1)};` +
                (dashed ? "dashed=1;" : "") + `exitX=0.5;exitY=0.5;exitDx=0;exitDy=0;entryX=0.5;entryY=0.5;entryDx=0;entryDy=0;`;
            cells += `    <mxCell id="${dioId}" value="" style="${escAttr(style)}" edge="1" source="${srcId}" target="${tgtId}" parent="1">\n` +
                `      <mxGeometry relative="1" as="geometry">\n` +
                `        <mxPoint x="${bx}" y="${by}" as="sourcePoint"/>\n` +
                `        <mxPoint x="${ex}" y="${ey}" as="targetPoint"/>\n` +
                `      </mxGeometry>\n    </mxCell>\n`;
            continue;
        }

        const left = s.pinX - s.locPinX;
        const x = dioX(left);
        const y = dioY(s.pinY + s.locPinY);
        const w = dioW(s.width);
        const h = dioH(s.height);

        if (s.kind === "image") {
            if (s.imageDataUri) {
                const imgStyle = `shape=image;aspect=fixed;image=${s.imageDataUri};strokeColor=none;fillColor=none;`;
                cells += `    <mxCell id="${dioId}" value="" style="${escAttr(imgStyle)}" vertex="1" parent="1">\n` +
                    `      <mxGeometry x="${x}" y="${y}" width="${w}" height="${h}" as="geometry"/>\n    </mxCell>\n`;
            } else {
                cells += `    <mxCell id="${dioId}" value="(image)" style="rounded=0;fillColor=#e0e0e0;strokeColor=#999999;fontColor=#666666;fontSize=10;" vertex="1" parent="1">\n` +
                    `      <mxGeometry x="${x}" y="${y}" width="${w}" height="${h}" as="geometry"/>\n    </mxCell>\n`;
            }
            continue;
        }

        const isText = s.kind === "text";
        const fillRaw = isText ? "none" : (st.fill !== undefined ? st.fill : (s.kind === "line" ? "none" : "#FFFFFF"));
        const fillHex = cssColorToHex(fillRaw);
        const fillColor = fillHex || (fillRaw === "none" ? "none" : "#FFFFFF");
        const fillOpacity = fillColor === "none" ? 100 :
            Math.round(clamp01(parseOpacity(st.fillOpacity) * parseOpacity(st.opacity)) * 100);
        const strokeRaw = st.stroke !== undefined ? st.stroke : (isText ? "none" : "#000000");
        const strokeHex = cssColorToHex(strokeRaw);
        const strokeColor = strokeHex || (strokeRaw === "none" ? "none" : "#000000");
        const sw = parseFloat(st.strokeWidth);
        const strokeW = isNaN(sw) ? 1 : Math.max(sw / (s._upi || PX_PER_INCH) * PX, 0.5);
        const dashed = st.strokeDasharray && st.strokeDasharray !== "none" ? 1 : 0;

        let shapeStyle = "";
        if (isText) { shapeStyle = "text;html=1;align=center;verticalAlign=middle;resizable=0;points=[];strokeColor=none;fillColor=none;"; }
        else if (s.geometryRows && s.geometryRows[0] && s.geometryRows[0].t === "Ellipse") { shapeStyle = "ellipse;"; }
        else if (s.rounding) { shapeStyle = `rounded=1;arcSize=${Math.round(s.rounding / Math.max(s.width, s.height) * 100)};`; }
        else { shapeStyle = "rounded=0;"; }

        const fontColor = (isText && cssColorToHex(st.fill)) || "#000000";
        const fontSize = s._upi ? Math.round(parseFloat(st.fontSize || 12) / s._upi * PX) : Math.round(parseFloat(st.fontSize || 12));
        const fontFamily = (st.fontFamily || "Helvetica").split(",")[0].trim().replace(/["']/g, "");

        const style = shapeStyle +
            `fillColor=${fillColor};` + (fillOpacity < 100 ? `fillOpacity=${fillOpacity};` : "") +
            `strokeColor=${strokeColor};strokeWidth=${strokeW.toFixed(1)};` + (dashed ? "dashed=1;" : "") +
            `fontColor=${fontColor};fontSize=${fontSize};fontFamily=${fontFamily};` +
            (st.textAnchor === "start" ? "align=left;" : st.textAnchor === "end" ? "align=right;" : "align=center;");

        const label = s.textContent ? escXml(s.textContent) : "";
        cells += `    <mxCell id="${dioId}" value="${escAttr(label)}" style="${escAttr(style)}" vertex="1" parent="1">\n` +
            `      <mxGeometry x="${x}" y="${y}" width="${w}" height="${h}" as="geometry"/>\n    </mxCell>\n`;
    }

    return `<?xml version="1.0" encoding="UTF-8"?>\n` +
        `<mxGraphModel dx="1422" dy="762" grid="1" gridSize="10" guides="1" tooltips="1" connect="1" arrows="1" fold="1" page="1" pageScale="1" pageWidth="${pgW}" pageHeight="${pgH}" math="0" shadow="0">\n` +
        `  <root>\n    <mxCell id="0"/>\n    <mxCell id="1" parent="0"/>\n` +
        cells +
        `  </root>\n</mxGraphModel>\n`;
}

function escAttr(str) {
    return String(str).replace(/&/g,"&amp;").replace(/"/g,"&quot;").replace(/</g,"&lt;").replace(/>/g,"&gt;");
}

// ============================================================================
//  ZIP PACKAGING → .vsdx
// ============================================================================

async function packageVsdx(parts) {
    const zip = new JSZip();
    zip.file("[Content_Types].xml", parts.contentTypes);
    zip.file("_rels/.rels", parts.rootRels);
    zip.file("visio/document.xml", parts.documentXml);
    zip.file("visio/_rels/document.xml.rels", parts.documentRels);
    zip.file("visio/pages/pages.xml", parts.pagesXml);
    zip.file("visio/pages/_rels/pages.xml.rels", parts.pagesRels);
    zip.file("visio/pages/page1.xml", parts.page1Xml);
    zip.file("visio/windows.xml", parts.windowsXml);
    zip.file("docProps/app.xml", parts.appXml);
    zip.file("docProps/core.xml", parts.coreXml);

    if (parts.imageRelMap && parts.imageRelMap.size) {
        if (parts.page1Rels) zip.file("visio/pages/_rels/page1.xml.rels", parts.page1Rels);
        for (const info of parts.imageRelMap.values()) {
            zip.file(`visio/media/${info.fileName}`, info.b64, { base64: true });
        }
    }

    return await zip.generateAsync({ type: "blob", mimeType: "application/vnd.ms-visio.drawing" });
}

function downloadBlob(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => { document.body.removeChild(a); URL.revokeObjectURL(url); }, 100);
}

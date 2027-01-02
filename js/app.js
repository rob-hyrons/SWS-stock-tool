(function (global) {
  "use strict";

  const { Excel, Store } = global.StockHub;

  let currentPage = 1;
  let activeModalCode = null;
  let stagedBlob = null;
  let stagedDims = null;

  let activePdfCode = null;
  let stagedPdfFile = null;

  let stagedMigrateMap = null;
  let stagedMigrateFiles = null;

  const els = {
    excelInput: document.getElementById("excelInput"),
    importExcelBtn: document.getElementById("importExcelBtn"),
    lastIssuedInput: document.getElementById("lastIssuedInput"),
    importLastIssuedBtn: document.getElementById("importLastIssuedBtn"),
    exportXlsxBtn: document.getElementById("exportXlsxBtn"),
    exportZipBtn: document.getElementById("exportZipBtn"),
    openPublishModalBtn: document.getElementById("openPublishModalBtn"),
    statSource: document.getElementById("statSource"),
    statTotal: document.getElementById("statTotal"),
    statWithImg: document.getElementById("statWithImg"),
    statMissingImg: document.getElementById("statMissingImg"),
    statWithPdf: document.getElementById("statWithPdf"),
    statPending: document.getElementById("statPending"),
    statFilterBtns: document.querySelectorAll(".stat-filter-btn"),
    searchInput: document.getElementById("searchInput"),
    filterSelect: document.getElementById("filterSelect"),
    pageSizeSelect: document.getElementById("pageSizeSelect"),
    dropZone: document.getElementById("dropZone"),
    emptyState: document.getElementById("emptyState"),
    stockTable: document.getElementById("stockTable"),
    stockTbody: document.getElementById("stockTbody"),
    paginationBar: document.getElementById("paginationBar"),
    prevPageBtn: document.getElementById("prevPageBtn"),
    nextPageBtn: document.getElementById("nextPageBtn"),
    pageInfo: document.getElementById("pageInfo"),
    imageModal: document.getElementById("imageModal"),
    imgModalTitle: document.getElementById("imgModalTitle"),
    imgModalSub: document.getElementById("imgModalSub"),
    closeImgModalBtn: document.getElementById("closeImgModalBtn"),
    cancelImgBtn: document.getElementById("cancelImgBtn"),
    imgDropzone: document.getElementById("imgDropzone"),
    partImgInput: document.getElementById("partImgInput"),
    previewStage: document.getElementById("previewStage"),
    metaFile: document.getElementById("metaFile"),
    metaDims: document.getElementById("metaDims"),
    metaBytes: document.getElementById("metaBytes"),
    metaVersion: document.getElementById("metaVersion"),
    webpQualityInput: document.getElementById("webpQualityInput"),
    webpQualityLabel: document.getElementById("webpQualityLabel"),
    saveImgBtn: document.getElementById("saveImgBtn"),
    removeImgBtn: document.getElementById("removeImgBtn"),
    pdfModal: document.getElementById("pdfModal"),
    pdfModalTitle: document.getElementById("pdfModalTitle"),
    pdfModalSub: document.getElementById("pdfModalSub"),
    closePdfModalBtn: document.getElementById("closePdfModalBtn"),
    cancelPdfBtn: document.getElementById("cancelPdfBtn"),
    pdfDropzone: document.getElementById("pdfDropzone"),
    partPdfInput: document.getElementById("partPdfInput"),
    pdfFileMeta: document.getElementById("pdfFileMeta"),
    pdfOrigNameMeta: document.getElementById("pdfOrigNameMeta"),
    pdfSizeMeta: document.getElementById("pdfSizeMeta"),
    pdfVerMeta: document.getElementById("pdfVerMeta"),
    openExistingPdfBtn: document.getElementById("openExistingPdfBtn"),
    removePdfBtn: document.getElementById("removePdfBtn"),
    savePdfBtn: document.getElementById("savePdfBtn"),
    publishModal: document.getElementById("publishModal"),
    closePublishModalBtn: document.getElementById("closePublishModalBtn"),
    workerUrlInput: document.getElementById("workerUrlInput"),
    adminTokenInput: document.getElementById("adminTokenInput"),
    imageBaseUrlInput: document.getElementById("imageBaseUrlInput"),
    publishSummary: document.getElementById("publishSummary"),
    publishLog: document.getElementById("publishLog"),
    saveSettingsBtn: document.getElementById("saveSettingsBtn"),
    publishNowBtn: document.getElementById("publishNowBtn"),
    clearLocalBtn: document.getElementById("clearLocalBtn"),
    migrateSkipExisting: document.getElementById("migrateSkipExisting"),
    migrateJsonInput: document.getElementById("migrateJsonInput"),
    pickMigrateJsonBtn: document.getElementById("pickMigrateJsonBtn"),
    migrateJsonStatus: document.getElementById("migrateJsonStatus"),
    migrateFolderInput: document.getElementById("migrateFolderInput"),
    pickMigrateFolderBtn: document.getElementById("pickMigrateFolderBtn"),
    migrateFolderStatus: document.getElementById("migrateFolderStatus"),
    runLocalMigrateBtn: document.getElementById("runLocalMigrateBtn")
  };

  if (els.adminTokenInput) {
    els.adminTokenInput.setAttribute("autocomplete", "new-password");
  }

  function esc(str) {
    return String(str ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function calcEffectiveEach(it) {
    const div = it.packQty > 1 ? it.packQty : 1;
    return it.costGBP / div;
  }

  function formatEachCost(val) {
    const n = Number(val) || 0;
    if (n === 0) return "0.00";
    if (n < 0.05) return n.toFixed(5);
    if (n < 0.5) return n.toFixed(4);
    return n.toFixed(2);
  }

  function isOlderThanMonths(isoDate, months) {
    if (!isoDate) return false;
    const d = new Date(isoDate + "T00:00:00Z");
    if (isNaN(d.getTime())) return false;
    const cutoff = new Date();
    cutoff.setUTCMonth(cutoff.getUTCMonth() - months);
    return d < cutoff;
  }

  function appendLog(line) {
    els.publishLog.classList.remove("hidden");
    els.publishLog.textContent += line + "\n";
    els.publishLog.scrollTop = els.publishLog.scrollHeight;
  }

  function updatePublishSummary() {
    const st = Store.getState();
    const itemCount = st.stockData ? st.stockData.items.length : 0;
    const imgCount = Object.keys(st.imageIndex.images || {}).length;
    const pdfCount = Object.keys(st.pdfIndex.pdfs || {}).length;
    const extCount = Object.keys(st.extendedDescs || {}).length;
    els.publishSummary.innerHTML = `
      <strong>Ready to publish:</strong> ${itemCount} items &bull; ${imgCount} images &bull; ${pdfCount} PDFs &bull; ${extCount} ext. desc(s) &bull;
      <strong>${st.pendingCodes.size}</strong> img(s), <strong>${st.pendingPdfCodes.size}</strong> PDF(s),
      <strong>${st.pendingOverrideCodes.size}</strong> pack, <strong>${st.pendingExtCodes.size}</strong> ext. desc,
      <strong>${st.pendingLastIssuedCount || 0}</strong> date(s) pending.
    `;
  }

  function syncStatPillActive() {
    const current = els.filterSelect.value;
    els.statFilterBtns.forEach(btn => {
      btn.classList.toggle("active", btn.dataset.statFilter === current);
    });
  }

  function updateStats() {
    const st = Store.getState();
    const items = st.stockData ? st.stockData.items : [];
    const imgs = st.imageIndex.images || {};
    const pdfs = st.pdfIndex.pdfs || {};
    let withImg = 0;
    let withPdf = 0;
    for (const it of items) {
      if (imgs[it.code]) withImg++;
      if (pdfs[it.code]) withPdf++;
    }
    els.statSource.textContent = st.stockData ? st.stockData.sourceFile : "No Excel Loaded";
    els.statTotal.textContent = items.length;
    els.statWithImg.textContent = withImg;
    els.statMissingImg.textContent = Math.max(0, items.length - withImg);
    els.statWithPdf.textContent = withPdf;
    els.statPending.textContent =
      st.pendingCodes.size +
      st.pendingPdfCodes.size +
      st.pendingOverrideCodes.size +
      st.pendingExtCodes.size +
      (st.pendingLastIssuedCount > 0 ? 1 : 0);
    syncStatPillActive();
  }

  function getFilteredItems() {
    const st = Store.getState();
    const items = st.stockData ? st.stockData.items : [];
    const imgs = st.imageIndex.images || {};
    const pdfs = st.pdfIndex.pdfs || {};
    const q = els.searchInput.value.trim().toLowerCase();
    const flt = els.filterSelect.value;

    return items.filter(it => {
      if (q) {
        const hay = `${it.code} ${it.desc} ${it.extendedDesc || ""} ${it.supplier}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      if (flt === "with_img") return !!imgs[it.code];
      if (flt === "missing_img") return !imgs[it.code];
      if (flt === "with_pdf") return !!pdfs[it.code];
      if (flt === "missing_pdf") return !pdfs[it.code];
      if (flt === "with_ext_desc") return !!(it.extendedDesc && it.extendedDesc.trim());
      if (flt === "stale_24m") return isOlderThanMonths(it.lastIssued, 24);
      if (flt === "pack_items") return (it.packQty || 0) > 1;
      if (flt === "pending") {
        return st.pendingCodes.has(it.code) ||
          st.pendingPdfCodes.has(it.code) ||
          st.pendingOverrideCodes.has(it.code) ||
          st.pendingExtCodes.has(it.code);
      }
      if (flt === "linear") return it.weightPerMetre;
      if (flt === "discrete") return !it.weightPerMetre;
      if (flt === "disallowed") return !it.allowPo;
      if (flt === "changed") {
        const d = st.diffMap.get(it.code);
        return d && d.status !== "same";
      }
      return true;
    });
  }

  async function renderTable() {
    updateStats();
    const st = Store.getState();
    if (!st.stockData || !st.stockData.items.length) {
      els.emptyState.classList.remove("hidden");
      els.stockTable.classList.add("hidden");
      els.paginationBar.classList.add("hidden");
      return;
    }

    els.emptyState.classList.add("hidden");
    els.stockTable.classList.remove("hidden");

    const filtered = getFilteredItems();
    const psVal = els.pageSizeSelect.value;
    const pageSize = psVal === "all" ? Math.max(1, filtered.length) : parseInt(psVal, 10);
    const totalPages = Math.max(1, Math.ceil(filtered.length / pageSize));
    if (currentPage > totalPages) currentPage = totalPages;

    const start = (currentPage - 1) * pageSize;
    const slice = filtered.slice(start, start + pageSize);

    const imgs = st.imageIndex.images || {};
    const pdfs = st.pdfIndex.pdfs || {};
    const rowsHtml = slice.map(it => {
      const hasImg = !!imgs[it.code];
      const hasPdf = !!pdfs[it.code];
      const isPending = st.pendingCodes.has(it.code) ||
        st.pendingPdfCodes.has(it.code) ||
        st.pendingOverrideCodes.has(it.code) ||
        st.pendingExtCodes.has(it.code);
      const diff = st.diffMap.get(it.code);

      let statusBadges = "";
      if (isPending) statusBadges += `<span class="badge badge-blue">Pending</span> `;
      if (diff && diff.status === "new") statusBadges += `<span class="badge badge-green">New</span>`;
      else if (diff && diff.status === "up") statusBadges += `<span class="badge badge-red">Price Up</span>`;
      else if (diff && diff.status === "down") statusBadges += `<span class="badge badge-green">Price Down</span>`;
      else if (!it.allowPo) statusBadges += `<span class="badge badge-amber">PO Off</span>`;
      else statusBadges += `<span class="badge badge-gray">OK</span>`;

      const unitTxt = esc(it.cfDesc || it.cfName || "-");
      const weightTxt = it.unitWeightKg > 0
        ? `${it.unitWeightKg.toFixed(3)} ${it.weightPerMetre ? "kg/m" : "kg/ea"}`
        : "-";

      const dateVal = it.lastIssued || "";
      const dateHtml = dateVal
        ? (isOlderThanMonths(dateVal, 24)
            ? `<span class="date-stale" title="Last issued > 24 months ago">${esc(dateVal)}</span>`
            : `<span>${esc(dateVal)}</span>`)
        : `<span class="muted">-</span>`;

      const pdfCellHtml = hasPdf
        ? `<div class="pdf-cell-actions">
             <button type="button" class="btn-pdf-view" data-view-pdf="${esc(it.code)}" title="Open drawing PDF in new tab">&#128196; View</button>
             <button type="button" class="btn btn-sm btn-secondary" data-edit-pdf="${esc(it.code)}" title="Replace or remove PDF">&#9998;</button>
           </div>`
        : `<button type="button" class="btn-pdf-add" data-edit-pdf="${esc(it.code)}" title="Upload drawing PDF for ${esc(it.code)}">+</button>`;

      const eachVal = formatEachCost(calcEffectiveEach(it));
      const divVal = it.packQty > 1 ? it.packQty : "";
      const extVal = it.extendedDesc || "";

      return `
        <tr data-code="${esc(it.code)}">
          <td>
            <div class="thumb-cell" data-edit-img="${esc(it.code)}" title="Click to assign/edit image">
              ${hasImg ? `<img data-lazy-code="${esc(it.code)}" alt="${esc(it.code)}" />` : `<span class="thumb-placeholder">+ Img</span>`}
            </div>
          </td>
          <td><span class="code-chip">${esc(it.code)}</span></td>
          <td>${esc(it.desc)}</td>
          <td>
            <input type="text" class="ext-desc-input ${extVal ? "has-ext" : ""}" data-ext-code="${esc(it.code)}" value="${esc(extVal)}" placeholder="Add extended description..." />
          </td>
          <td>${esc(it.supplier || "-")}</td>
          <td>${unitTxt}</td>
          <td class="num">${it.lengthM > 0 ? it.lengthM.toFixed(2) : "-"}</td>
          <td class="num">${it.costGBP.toFixed(2)}</td>
          <td class="num">
            <input type="number" class="pack-input ${it.packOverridden ? "pack-overridden" : ""}" min="0" step="1" data-pack-code="${esc(it.code)}" value="${divVal}" placeholder="1" title="Auto: ${it.excelPackQty || 1} — enter divisor (e.g. 10000) to override" />
          </td>
          <td class="num each-cost-cell" data-each-code="${esc(it.code)}"><strong>${eachVal}</strong></td>
          <td class="num">${weightTxt}</td>
          <td class="date-cell">${dateHtml}</td>
          <td>${pdfCellHtml}</td>
          <td>${statusBadges}</td>
          <td>
            <button type="button" class="btn btn-sm btn-secondary" data-edit-img="${esc(it.code)}">
              ${hasImg ? "Edit Img" : "Add Img"}
            </button>
          </td>
        </tr>
      `;
    }).join("");

    els.stockTbody.innerHTML = rowsHtml || `<tr><td colspan="15" style="text-align:center;padding:24px;color:var(--muted);">No matching items found.</td></tr>`;

    const imgEls = els.stockTbody.querySelectorAll("img[data-lazy-code]");
    for (const imgEl of imgEls) {
      const url = await Store.getImageUrl(imgEl.dataset.lazyCode);
      if (url) imgEl.src = url;
    }

    if (psVal === "all" || totalPages <= 1) {
      els.paginationBar.classList.add("hidden");
    } else {
      els.paginationBar.classList.remove("hidden");
      els.pageInfo.textContent = `Page ${currentPage} of ${totalPages} (${filtered.length} items)`;
      els.prevPageBtn.disabled = currentPage <= 1;
      els.nextPageBtn.disabled = currentPage >= totalPages;
    }
  }

  function exportXlsx() {
    if (typeof XLSX === "undefined") {
      alert("SheetJS library failed to load.");
      return;
    }
    const st = Store.getState();
    const items = st.stockData ? st.stockData.items : [];
    if (!items.length) {
      alert("Import an Excel sheet first.");
      return;
    }

    const imgs = st.imageIndex.images || {};
    const pdfs = st.pdfIndex.pdfs || {};

    const rows = items.map(it => {
      const imgMeta = imgs[it.code];
      const pdfMeta = pdfs[it.code];
      return {
        "cn_ref": it.code,
        "cn_desc": it.desc,
        "Extended Description": it.extendedDesc || "",
        "cn_fact": it.supplier || "",
        "length": it.lengthM || 0,
        "cf_name": it.cfName || "",
        "cf_desc": it.cfDesc || "",
        "cn_cost": it.rawCostPence,
        "cn_unitw": it.rawUnitWeight,
        "cn_allowpo": it.allowPo ? "TRUE" : "FALSE",
        "Last Issued": it.lastIssued || "",
        "Pack Cost (£)": it.costGBP,
        "Pack Divisor": it.packQty || 1,
        "Each (£)": calcEffectiveEach(it),
        "Calc Weight (kg)": it.unitWeightKg || 0,
        "Weight Unit": it.unitWeightKg > 0 ? (it.weightPerMetre ? "kg/m" : "kg/ea") : "-",
        "Image File": imgMeta ? imgMeta.file : "",
        "Drawing PDF": pdfMeta ? pdfMeta.file : ""
      };
    });

    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Components");
    XLSX.writeFile(wb, "SWS-Stock-Export.xlsx");
  }

  async function handleExcelFile(file) {
    if (typeof XLSX === "undefined") {
      alert("SheetJS library failed to load.");
      return;
    }
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(new Uint8Array(buf), { type: "array" });
      const stockData = Excel.parseWorkbook(wb, file.name);
      await Store.saveStockData(stockData);
      currentPage = 1;
      await renderTable();
    } catch (err) {
      alert("Excel import failed: " + err.message);
    }
  }

  async function handleLastIssuedFile(file) {
    if (typeof XLSX === "undefined") {
      alert("SheetJS library failed to load.");
      return;
    }
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(new Uint8Array(buf), { type: "array" });
      const { map, count } = Excel.parseLastIssuedMap(wb);
      const res = await Store.mergeLastIssuedMap(map);
      await renderTable();
      alert(`Merged Last Issued dates: ${res.matched} matched to current stock items (out of ${count} dated rows). Remember to click "Publish Live" to save to R2/GitHub.`);
    } catch (err) {
      alert("Last Issued import failed: " + err.message);
    }
  }

  async function handleJsonFile(file) {
    try {
      const txt = await file.text();
      const obj = JSON.parse(txt);

      if (Array.isArray(obj.items)) {
        await Store.saveStockData(obj);
        currentPage = 1;
        await renderTable();
        return;
      }

      if (obj.images && typeof obj.images === "object") {
        await Store.importImagesJson(obj);
        currentPage = 1;
        await renderTable();
        return;
      }

      if (obj.pdfs && typeof obj.pdfs === "object") {
        await Store.importPdfsJson(obj);
        currentPage = 1;
        await renderTable();
        return;
      }

      if (obj && typeof obj === "object" && !Array.isArray(obj)) {
        stagedMigrateMap = obj;
        openPublishModal();
        const box = document.getElementById("migrateBox");
        if (box) box.open = true;
        els.migrateJsonStatus.textContent = `Loaded ${Object.keys(obj).length} mapping(s) (${file.name})`;
        els.runLocalMigrateBtn.disabled = !(stagedMigrateMap && stagedMigrateFiles && stagedMigrateFiles.length);
        return;
      }

      throw new Error("Unrecognised JSON structure.");
    } catch (err) {
      alert("JSON import failed: " + err.message);
    }
  }

  async function openImageModal(code) {
    const st = Store.getState();
    const item = st.stockData?.items.find(i => i.code === code);
    const meta = st.imageIndex.images[code];

    activeModalCode = code;
    stagedBlob = null;
    stagedDims = null;

    els.imgModalTitle.textContent = `Part Image — ${code}`;
    els.imgModalSub.textContent = item ? item.desc : "";
    els.saveImgBtn.disabled = true;
    els.removeImgBtn.disabled = !meta;

    const existingUrl = await Store.getImageUrl(code);
    if (existingUrl && meta) {
      els.previewStage.innerHTML = `<img src="${existingUrl}" alt="${esc(code)}" />`;
      els.metaFile.textContent = meta.file;
      els.metaDims.textContent = `${meta.width} × ${meta.height} px`;
      els.metaBytes.textContent = `${(meta.bytes / 1024).toFixed(1)} KB`;
      els.metaVersion.textContent = `v${meta.v || 1}`;
    } else {
      els.previewStage.innerHTML = `<span class="muted">No image assigned</span>`;
      els.metaFile.textContent = "-";
      els.metaDims.textContent = "-";
      els.metaBytes.textContent = "-";
      els.metaVersion.textContent = "New (v1)";
    }

    els.imageModal.classList.remove("hidden");
    els.imgDropzone.focus();
  }

  async function processCandidateImage(fileOrBlob) {
    const quality = (parseInt(els.webpQualityInput.value, 10) || 85) / 100;
    try {
      const res = await Store.resizeToWebp(fileOrBlob, 480, quality);
      stagedBlob = res.blob;
      stagedDims = { width: res.width, height: res.height };

      const previewUrl = URL.createObjectURL(res.blob);
      els.previewStage.innerHTML = `<img src="${previewUrl}" alt="Preview" />`;
      els.metaFile.textContent = `${activeModalCode}.webp (staged)`;
      els.metaDims.textContent = `${res.width} × ${res.height} px`;
      els.metaBytes.textContent = `${(res.blob.size / 1024).toFixed(1)} KB`;
      els.saveImgBtn.disabled = false;
    } catch (err) {
      alert("Could not process image: " + err.message);
    }
  }

  function openPdfModal(code) {
    const st = Store.getState();
    const item = st.stockData?.items.find(i => i.code === code);
    const meta = st.pdfIndex.pdfs[code];

    activePdfCode = code;
    stagedPdfFile = null;

    els.pdfModalTitle.textContent = `Drawing PDF — ${code}`;
    els.pdfModalSub.textContent = item ? item.desc : "";
    els.savePdfBtn.disabled = true;
    els.removePdfBtn.disabled = !meta;
    els.openExistingPdfBtn.disabled = !meta;

    if (meta) {
      els.pdfFileMeta.textContent = meta.file;
      els.pdfOrigNameMeta.textContent = meta.origName || meta.file;
      els.pdfSizeMeta.textContent = `${(meta.bytes / 1024).toFixed(1)} KB`;
      els.pdfVerMeta.textContent = `v${meta.v || 1}`;
    } else {
      els.pdfFileMeta.textContent = "-";
      els.pdfOrigNameMeta.textContent = "-";
      els.pdfSizeMeta.textContent = "-";
      els.pdfVerMeta.textContent = "New (v1)";
    }

    els.pdfModal.classList.remove("hidden");
    els.pdfDropzone.focus();
  }

  function stageCandidatePdf(file) {
    if (!file) return;
    const isPdf = file.type === "application/pdf" || /\.pdf$/i.test(file.name);
    if (!isPdf) {
      alert("Please select a valid PDF (.pdf) file.");
      return;
    }
    stagedPdfFile = file;
    els.pdfFileMeta.textContent = `${activePdfCode}.pdf (staged)`;
    els.pdfOrigNameMeta.textContent = file.name;
    els.pdfSizeMeta.textContent = `${(file.size / 1024).toFixed(1)} KB`;
    els.savePdfBtn.disabled = false;
  }

  function openPublishModal() {
    const st = Store.getState();
    els.workerUrlInput.value = st.settings.workerUrl || "";
    els.adminTokenInput.value = st.settings.adminToken || "";
    els.imageBaseUrlInput.value = st.settings.imageBaseUrl || st.imageIndex.imageBaseUrl || "";
    els.publishLog.classList.add("hidden");
    els.publishLog.textContent = "";
    updatePublishSummary();
    els.publishModal.classList.remove("hidden");
  }

  // Event Listeners
  els.importExcelBtn.addEventListener("click", () => els.excelInput.click());
  els.excelInput.addEventListener("change", (e) => {
    if (e.target.files?.[0]) handleExcelFile(e.target.files[0]);
    e.target.value = "";
  });

  els.importLastIssuedBtn.addEventListener("click", () => els.lastIssuedInput.click());
  els.lastIssuedInput.addEventListener("change", (e) => {
    if (e.target.files?.[0]) handleLastIssuedFile(e.target.files[0]);
    e.target.value = "";
  });

  els.exportXlsxBtn.addEventListener("click", exportXlsx);

  els.exportZipBtn.addEventListener("click", async () => {
    try {
      await Store.exportZipBundle();
    } catch (err) {
      alert("ZIP export failed: " + err.message);
    }
  });

  els.statFilterBtns.forEach(btn => {
    btn.addEventListener("click", () => {
      els.filterSelect.value = btn.dataset.statFilter;
      currentPage = 1;
      renderTable();
    });
  });

  els.searchInput.addEventListener("input", () => { currentPage = 1; renderTable(); });
  els.filterSelect.addEventListener("change", () => { currentPage = 1; renderTable(); });
  els.pageSizeSelect.addEventListener("change", () => { currentPage = 1; renderTable(); });
  els.prevPageBtn.addEventListener("click", () => { if (currentPage > 1) { currentPage--; renderTable(); } });
  els.nextPageBtn.addEventListener("click", () => { currentPage++; renderTable(); });

  els.dropZone.addEventListener("dragover", (e) => {
    e.preventDefault();
    els.dropZone.classList.add("drag-over");
  });
  els.dropZone.addEventListener("dragleave", () => els.dropZone.classList.remove("drag-over"));
  els.dropZone.addEventListener("drop", (e) => {
    e.preventDefault();
    els.dropZone.classList.remove("drag-over");
    const file = e.dataTransfer.files?.[0];
    if (!file) return;
    if (/\.json$/i.test(file.name)) handleJsonFile(file);
    else if (/warehouse/i.test(file.name) && Store.getState().stockData?.items?.length) handleLastIssuedFile(file);
    else handleExcelFile(file);
  });

  // Live Pack Divisor & Extended Description edits
  els.stockTbody.addEventListener("input", async (e) => {
    const packInp = e.target.closest("input.pack-input");
    if (packInp) {
      const code = packInp.dataset.packCode;
      const updatedItem = await Store.setPackOverride(code, packInp.value);
      if (updatedItem) {
        packInp.classList.toggle("pack-overridden", updatedItem.packOverridden);
        const tr = packInp.closest("tr");
        const eachCell = tr?.querySelector(".each-cost-cell");
        if (eachCell) {
          eachCell.innerHTML = `<strong>${formatEachCost(calcEffectiveEach(updatedItem))}</strong>`;
        }
        updateStats();
      }
      return;
    }

    const extInp = e.target.closest("input.ext-desc-input");
    if (extInp) {
      const code = extInp.dataset.extCode;
      await Store.setExtendedDesc(code, extInp.value);
      extInp.classList.toggle("has-ext", !!extInp.value.trim());
      updateStats();
    }
  });

  els.stockTbody.addEventListener("click", async (e) => {
    const imgBtn = e.target.closest("[data-edit-img]");
    if (imgBtn) {
      openImageModal(imgBtn.dataset.editImg);
      return;
    }

    const viewPdfBtn = e.target.closest("[data-view-pdf]");
    if (viewPdfBtn) {
      const url = await Store.getPdfUrl(viewPdfBtn.dataset.viewPdf);
      if (url) global.open(url, "_blank", "noopener");
      return;
    }

    const editPdfBtn = e.target.closest("[data-edit-pdf]");
    if (editPdfBtn) {
      openPdfModal(editPdfBtn.dataset.editPdf);
    }
  });

  // Image modal controls
  const closeImgModal = () => {
    els.imageModal.classList.add("hidden");
    activeModalCode = null;
    stagedBlob = null;
  };
  els.closeImgModalBtn.addEventListener("click", closeImgModal);
  els.cancelImgBtn.addEventListener("click", closeImgModal);

  els.imgDropzone.addEventListener("click", () => els.partImgInput.click());
  els.partImgInput.addEventListener("change", (e) => {
    if (e.target.files?.[0]) processCandidateImage(e.target.files[0]);
    e.target.value = "";
  });
  els.imgDropzone.addEventListener("dragover", (e) => {
    e.preventDefault();
    els.imgDropzone.classList.add("drag-over");
  });
  els.imgDropzone.addEventListener("dragleave", () => els.imgDropzone.classList.remove("drag-over"));
  els.imgDropzone.addEventListener("drop", (e) => {
    e.preventDefault();
    els.imgDropzone.classList.remove("drag-over");
    if (e.dataTransfer.files?.[0]) processCandidateImage(e.dataTransfer.files[0]);
  });

  global.addEventListener("paste", (e) => {
    if (els.imageModal.classList.contains("hidden") || !activeModalCode) return;
    const items = e.clipboardData?.items || [];
    for (const item of items) {
      if (item.type.startsWith("image/")) {
        const blob = item.getAsFile();
        if (blob) processCandidateImage(blob);
        break;
      }
    }
  });

  els.webpQualityInput.addEventListener("input", () => {
    els.webpQualityLabel.textContent = `${els.webpQualityInput.value}%`;
  });

  els.saveImgBtn.addEventListener("click", async () => {
    if (!activeModalCode || !stagedBlob) return;
    await Store.setPartImage(activeModalCode, stagedBlob, stagedDims);
    closeImgModal();
    await renderTable();
  });

  els.removeImgBtn.addEventListener("click", async () => {
    if (!activeModalCode) return;
    if (!confirm(`Remove assigned image for ${activeModalCode}?`)) return;
    await Store.removePartImage(activeModalCode);
    closeImgModal();
    await renderTable();
  });

  // PDF modal controls
  const closePdfModal = () => {
    els.pdfModal.classList.add("hidden");
    activePdfCode = null;
    stagedPdfFile = null;
  };
  els.closePdfModalBtn.addEventListener("click", closePdfModal);
  els.cancelPdfBtn.addEventListener("click", closePdfModal);

  els.pdfDropzone.addEventListener("click", () => els.partPdfInput.click());
  els.partPdfInput.addEventListener("change", (e) => {
    if (e.target.files?.[0]) stageCandidatePdf(e.target.files[0]);
    e.target.value = "";
  });
  els.pdfDropzone.addEventListener("dragover", (e) => {
    e.preventDefault();
    els.pdfDropzone.classList.add("drag-over");
  });
  els.pdfDropzone.addEventListener("dragleave", () => els.pdfDropzone.classList.remove("drag-over"));
  els.pdfDropzone.addEventListener("drop", (e) => {
    e.preventDefault();
    els.pdfDropzone.classList.remove("drag-over");
    if (e.dataTransfer.files?.[0]) stageCandidatePdf(e.dataTransfer.files[0]);
  });

  els.openExistingPdfBtn.addEventListener("click", async () => {
    if (!activePdfCode) return;
    const url = await Store.getPdfUrl(activePdfCode);
    if (url) global.open(url, "_blank", "noopener");
  });

  els.savePdfBtn.addEventListener("click", async () => {
    if (!activePdfCode || !stagedPdfFile) return;
    await Store.setPartPdf(activePdfCode, stagedPdfFile, stagedPdfFile.name);
    closePdfModal();
    await renderTable();
  });

  els.removePdfBtn.addEventListener("click", async () => {
    if (!activePdfCode) return;
    if (!confirm(`Remove assigned PDF drawing for ${activePdfCode}?`)) return;
    await Store.removePartPdf(activePdfCode);
    closePdfModal();
    await renderTable();
  });

  // Local migration controls inside Publish modal
  els.pickMigrateJsonBtn.addEventListener("click", () => els.migrateJsonInput.click());
  els.migrateJsonInput.addEventListener("change", async (e) => {
    const file = e.target.files?.[0];
    e.target.value = "";
    if (!file) return;
    try {
      const parsed = JSON.parse(await file.text());
      if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
        throw new Error("Expected legacy part-images.json object.");
      }
      stagedMigrateMap = parsed;
      els.migrateJsonStatus.textContent = `Loaded ${Object.keys(parsed).length} mapping(s) (${file.name})`;
      els.runLocalMigrateBtn.disabled = !(stagedMigrateMap && stagedMigrateFiles && stagedMigrateFiles.length);
    } catch (err) {
      alert("Invalid JSON: " + err.message);
    }
  });

  els.pickMigrateFolderBtn.addEventListener("click", () => els.migrateFolderInput.click());
  els.migrateFolderInput.addEventListener("change", (e) => {
    const files = e.target.files ? Array.from(e.target.files) : [];
    if (!files.length) return;
    stagedMigrateFiles = files;
    els.migrateFolderStatus.textContent = `${files.length} file(s) selected`;
    els.runLocalMigrateBtn.disabled = !(stagedMigrateMap && stagedMigrateFiles && stagedMigrateFiles.length);
  });

  els.runLocalMigrateBtn.addEventListener("click", async () => {
    if (!stagedMigrateMap || !stagedMigrateFiles) return;
    const skipExisting = !!(els.migrateSkipExisting && els.migrateSkipExisting.checked);
    els.publishLog.classList.remove("hidden");
    els.publishLog.textContent = "";
    els.runLocalMigrateBtn.disabled = true;
    els.publishNowBtn.disabled = true;
    try {
      await Store.importLocalImageFiles(stagedMigrateMap, stagedMigrateFiles, skipExisting, appendLog);
      updatePublishSummary();
      await renderTable();
    } catch (err) {
      appendLog("ERROR: " + err.message);
    } finally {
      els.runLocalMigrateBtn.disabled = false;
      els.publishNowBtn.disabled = false;
    }
  });

  // Publish modal controls
  els.openPublishModalBtn.addEventListener("click", openPublishModal);
  els.closePublishModalBtn.addEventListener("click", () => els.publishModal.classList.add("hidden"));

  els.saveSettingsBtn.addEventListener("click", async () => {
    await Store.saveSettings({
      workerUrl: els.workerUrlInput.value.trim(),
      adminToken: els.adminTokenInput.value.trim(),
      imageBaseUrl: els.imageBaseUrlInput.value.trim()
    });
    alert("Settings saved locally in this browser.");
  });

  els.publishNowBtn.addEventListener("click", async () => {
    await Store.saveSettings({
      workerUrl: els.workerUrlInput.value.trim(),
      adminToken: els.adminTokenInput.value.trim(),
      imageBaseUrl: els.imageBaseUrlInput.value.trim()
    });
    els.publishLog.classList.remove("hidden");
    els.publishLog.textContent = "";
    els.publishNowBtn.disabled = true;
    try {
      await Store.publishLive(appendLog);
      updatePublishSummary();
      await renderTable();
    } catch (err) {
      appendLog("ERROR: " + err.message);
    } finally {
      els.publishNowBtn.disabled = false;
    }
  });

  els.clearLocalBtn.addEventListener("click", async () => {
    if (!confirm("Clear local browser draft (imported Excel & unsaved images/PDFs in IndexedDB)?")) return;
    await Store.clearAllLocal();
    els.publishModal.classList.add("hidden");
    await renderTable();
  });

  (async function boot() {
    await Store.init();
    await renderTable();
  })();
})(window);
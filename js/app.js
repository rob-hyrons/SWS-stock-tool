(function (global) {
  "use strict";

  const { Excel, Store } = global.StockHub;

  let currentPage = 1;
  let activeModalCode = null;
  let stagedBlob = null;
  let stagedDims = null;

  const els = {
    excelInput: document.getElementById("excelInput"),
    jsonInput: document.getElementById("jsonInput"),
    importExcelBtn: document.getElementById("importExcelBtn"),
    importJsonBtn: document.getElementById("importJsonBtn"),
    exportStockJsonBtn: document.getElementById("exportStockJsonBtn"),
    exportImagesJsonBtn: document.getElementById("exportImagesJsonBtn"),
    exportZipBtn: document.getElementById("exportZipBtn"),
    openPublishModalBtn: document.getElementById("openPublishModalBtn"),
    statSource: document.getElementById("statSource"),
    statTotal: document.getElementById("statTotal"),
    statWithImg: document.getElementById("statWithImg"),
    statMissingImg: document.getElementById("statMissingImg"),
    statPending: document.getElementById("statPending"),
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
    publishModal: document.getElementById("publishModal"),
    closePublishModalBtn: document.getElementById("closePublishModalBtn"),
    workerUrlInput: document.getElementById("workerUrlInput"),
    adminTokenInput: document.getElementById("adminTokenInput"),
    imageBaseUrlInput: document.getElementById("imageBaseUrlInput"),
    publishSummary: document.getElementById("publishSummary"),
    publishLog: document.getElementById("publishLog"),
    saveSettingsBtn: document.getElementById("saveSettingsBtn"),
    publishNowBtn: document.getElementById("publishNowBtn"),
    clearLocalBtn: document.getElementById("clearLocalBtn")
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

  function appendLog(line) {
    els.publishLog.classList.remove("hidden");
    els.publishLog.textContent += line + "\n";
    els.publishLog.scrollTop = els.publishLog.scrollHeight;
  }

  function updatePublishSummary() {
    const st = Store.getState();
    const itemCount = st.stockData ? st.stockData.items.length : 0;
    const imgCount = Object.keys(st.imageIndex.images || {}).length;
    els.publishSummary.innerHTML = `
      <strong>Ready to publish:</strong> ${itemCount} stock items &bull; ${imgCount} mapped images &bull; <strong>${st.pendingCodes.size}</strong> pending image upload(s).
    `;
  }

  function updateStats() {
    const st = Store.getState();
    const items = st.stockData ? st.stockData.items : [];
    const imgs = st.imageIndex.images || {};
    let withImg = 0;
    for (const it of items) {
      if (imgs[it.code]) withImg++;
    }
    els.statSource.textContent = st.stockData ? st.stockData.sourceFile : "No Excel Loaded";
    els.statTotal.textContent = items.length;
    els.statWithImg.textContent = withImg;
    els.statMissingImg.textContent = Math.max(0, items.length - withImg);
    els.statPending.textContent = st.pendingCodes.size;
  }

  function getFilteredItems() {
    const st = Store.getState();
    const items = st.stockData ? st.stockData.items : [];
    const imgs = st.imageIndex.images || {};
    const q = els.searchInput.value.trim().toLowerCase();
    const flt = els.filterSelect.value;

    return items.filter(it => {
      if (q) {
        const hay = `${it.code} ${it.desc} ${it.supplier}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      if (flt === "with_img") return !!imgs[it.code];
      if (flt === "missing_img") return !imgs[it.code];
      if (flt === "pending") return st.pendingCodes.has(it.code);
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
    const rowsHtml = slice.map(it => {
      const hasImg = !!imgs[it.code];
      const isPending = st.pendingCodes.has(it.code);
      const diff = st.diffMap.get(it.code);

      let statusBadges = "";
      if (isPending) statusBadges += `<span class="badge badge-blue">Pending</span> `;
      if (diff && diff.status === "new") statusBadges += `<span class="badge badge-green">New</span>`;
      else if (diff && diff.status === "up") statusBadges += `<span class="badge badge-red">Price Up</span>`;
      else if (diff && diff.status === "down") statusBadges += `<span class="badge badge-green">Price Down</span>`;
      else if (!it.allowPo) statusBadges += `<span class="badge badge-amber">PO Off</span>`;
      else statusBadges += `<span class="badge badge-gray">OK</span>`;

      const unitTxt = it.packQty > 0
        ? `${esc(it.cfDesc || it.cfName)} (${it.packQty}/pk)`
        : esc(it.cfDesc || it.cfName || "-");

      const weightTxt = it.unitWeightKg > 0
        ? `${it.unitWeightKg.toFixed(3)} ${it.weightPerMetre ? "kg/m" : "kg/ea"}`
        : "-";

      return `
        <tr data-code="${esc(it.code)}">
          <td>
            <div class="thumb-cell" data-edit-img="${esc(it.code)}" title="Click to assign/edit image">
              ${hasImg ? `<img data-lazy-code="${esc(it.code)}" alt="${esc(it.code)}" />` : `<span class="thumb-placeholder">+ Img</span>`}
            </div>
          </td>
          <td><span class="code-chip">${esc(it.code)}</span></td>
          <td>${esc(it.desc)}</td>
          <td>${esc(it.supplier || "-")}</td>
          <td>${unitTxt}</td>
          <td class="num">${it.lengthM > 0 ? it.lengthM.toFixed(2) : "-"}</td>
          <td class="num"><strong>${it.costGBP.toFixed(it.costGBP < 0.1 ? 4 : 2)}</strong></td>
          <td class="num">${weightTxt}</td>
          <td>${statusBadges}</td>
          <td>
            <button type="button" class="btn btn-sm btn-secondary" data-edit-img="${esc(it.code)}">
              ${hasImg ? "Edit Image" : "Add Image"}
            </button>
          </td>
        </tr>
      `;
    }).join("");

    els.stockTbody.innerHTML = rowsHtml || `<tr><td colspan="10" style="text-align:center;padding:24px;color:var(--muted);">No matching items found.</td></tr>`;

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

      // Legacy flat part-images.json format: { "AX017E0": "images/parts/ax017e0.webp", ... }
      if (obj && typeof obj === "object" && !Array.isArray(obj)) {
        const count = Object.keys(obj).length;
        const baseUrl = prompt(
          `Detected legacy BOM part-images.json (${count} entries).\n\nEnter the live base URL of your BOM calculator where "images/parts/..." are hosted:`,
          "https://rob-hyrons.github.io/EVO95-BOM/"
        );
        if (!baseUrl) return;

        openPublishModal();
        els.publishLog.classList.remove("hidden");
        els.publishLog.textContent = "";
        els.publishNowBtn.disabled = true;
        try {
          await Store.importLegacyImageMap(obj, baseUrl.trim(), appendLog);
          updatePublishSummary();
          await renderTable();
        } finally {
          els.publishNowBtn.disabled = false;
        }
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

  els.importJsonBtn.addEventListener("click", () => els.jsonInput.click());
  els.jsonInput.addEventListener("change", (e) => {
    if (e.target.files?.[0]) handleJsonFile(e.target.files[0]);
    e.target.value = "";
  });

  els.exportStockJsonBtn.addEventListener("click", () => {
    const st = Store.getState();
    if (!st.stockData) return alert("Import an Excel sheet first.");
    Store.exportJsonFile("stock-data.json", st.stockData);
  });

  els.exportImagesJsonBtn.addEventListener("click", () => {
    const st = Store.getState();
    Store.exportJsonFile("part-images.json", st.imageIndex);
  });

  els.exportZipBtn.addEventListener("click", async () => {
    try {
      await Store.exportZipBundle();
    } catch (err) {
      alert("ZIP export failed: " + err.message);
    }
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
    else handleExcelFile(file);
  });

  els.stockTbody.addEventListener("click", (e) => {
    const btn = e.target.closest("[data-edit-img]");
    if (btn) openImageModal(btn.dataset.editImg);
  });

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
    if (!confirm("Clear local browser draft (imported Excel & unsaved images in IndexedDB)?")) return;
    await Store.clearAllLocal();
    els.publishModal.classList.add("hidden");
    await renderTable();
  });

  (async function boot() {
    await Store.init();
    await renderTable();
  })();
})(window);

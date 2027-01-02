(function (global) {
  "use strict";

  const StockHub = (global.StockHub = global.StockHub || {});
  const DB_NAME = "securodoor_stock_hub_v1";
  const DB_VERSION = 2;

  let db = null;
  const objectUrlCache = new Map();
  const pdfUrlCache = new Map();

  const state = {
    stockData: null,
    imageIndex: { schemaVersion: 1, updatedAt: null, imageBaseUrl: "", images: {} },
    pdfIndex: { schemaVersion: 1, updatedAt: null, pdfBaseUrl: "", pdfs: {} },
    packOverrides: {},
    extendedDescs: {},
    lastIssuedMap: {},
    pendingCodes: new Set(),
    pendingPdfCodes: new Set(),
    pendingOverrideCodes: new Set(),
    pendingExtCodes: new Set(),
    pendingLastIssuedCount: 0,
    diffMap: new Map(),
    settings: {
      workerUrl: "",
      adminToken: "",
      imageBaseUrl: ""
    }
  };

  function openDb() {
    return new Promise((resolve, reject) => {
      const req = indexedDB.open(DB_NAME, DB_VERSION);
      req.onupgradeneeded = (e) => {
        const d = e.target.result;
        if (!d.objectStoreNames.contains("meta")) d.createObjectStore("meta");
        if (!d.objectStoreNames.contains("images")) d.createObjectStore("images");
        if (!d.objectStoreNames.contains("pdfs")) d.createObjectStore("pdfs");
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }

  function idbGet(storeName, key) {
    return new Promise((resolve, reject) => {
      const tx = db.transaction(storeName, "readonly");
      const req = tx.objectStore(storeName).get(key);
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }

  function idbPut(storeName, key, val) {
    return new Promise((resolve, reject) => {
      const tx = db.transaction(storeName, "readwrite");
      const req = tx.objectStore(storeName).put(val, key);
      req.onsuccess = () => resolve();
      req.onerror = () => reject(req.error);
    });
  }

  function idbDelete(storeName, key) {
    return new Promise((resolve, reject) => {
      const tx = db.transaction(storeName, "readwrite");
      const req = tx.objectStore(storeName).delete(key);
      req.onsuccess = () => resolve();
      req.onerror = () => reject(req.error);
    });
  }

  function idbClear(storeName) {
    return new Promise((resolve, reject) => {
      const tx = db.transaction(storeName, "readwrite");
      const req = tx.objectStore(storeName).clear();
      req.onsuccess = () => resolve();
      req.onerror = () => reject(req.error);
    });
  }

  function sanitizeFilename(code) {
    return String(code || "").trim().toUpperCase().replace(/[^A-Z0-9._-]+/g, "_");
  }

  function derivePdfBaseUrl() {
    if (state.settings.workerUrl) {
      return state.settings.workerUrl.replace(/\/+$/, "") + "/pdfs/";
    }
    if (state.settings.imageBaseUrl && state.settings.imageBaseUrl.includes("/images")) {
      return state.settings.imageBaseUrl.replace(/\/images\/?$/, "/pdfs/");
    }
    return state.pdfIndex.pdfBaseUrl || "pdfs/";
  }

  async function tryFetchJson(url) {
    try {
      const resp = await fetch(url, { cache: "no-store" });
      if (!resp.ok) return null;
      return await resp.json();
    } catch {
      return null;
    }
  }

  function applyOverridesToStockData() {
    if (!state.stockData || !Array.isArray(state.stockData.items)) return;
    const ov = state.packOverrides || {};
    const exts = state.extendedDescs || {};
    const dates = state.lastIssuedMap || {};

    for (const item of state.stockData.items) {
      if (item.excelPackQty === undefined) {
        item.excelPackQty = item.packOverridden ? 0 : (item.packQty || 0);
      }
      const customDiv = Number(ov[item.code]) || 0;
      if (customDiv > 1) {
        item.packQty = customDiv;
        item.packOverridden = true;
      } else {
        item.packQty = item.excelPackQty || 0;
        item.packOverridden = false;
      }

      if (exts[item.code] !== undefined) {
        item.extendedDesc = exts[item.code];
      } else if (item.extendedDesc === undefined) {
        item.extendedDesc = "";
      }

      if (dates[item.code]) {
        item.lastIssued = dates[item.code];
      } else if (item.lastIssued === undefined) {
        item.lastIssued = "";
      }
    }
  }

  async function init() {
    db = await openDb();
    const savedStock = await idbGet("meta", "stockData");
    const savedImages = await idbGet("meta", "imageIndex");
    const savedPdfs = await idbGet("meta", "pdfIndex");
    const savedOverrides = await idbGet("meta", "packOverrides");
    const savedExtras = await idbGet("meta", "stockExtras");
    const savedPending = await idbGet("meta", "pendingCodes");
    const savedPendingPdfs = await idbGet("meta", "pendingPdfCodes");
    const savedPendingOv = await idbGet("meta", "pendingOverrideCodes");
    const savedPendingExt = await idbGet("meta", "pendingExtCodes");
    const savedPendingDates = await idbGet("meta", "pendingLastIssuedCount");
    const savedSettings = await idbGet("meta", "settings");

    if (savedSettings) {
      state.settings = Object.assign(state.settings, savedSettings);
    }

    if (savedOverrides && typeof savedOverrides === "object") {
      state.packOverrides = savedOverrides;
    } else {
      const remoteOv = await tryFetchJson("pack-overrides.json");
      if (remoteOv && typeof remoteOv === "object") {
        state.packOverrides = remoteOv;
      }
    }

    if (savedExtras && typeof savedExtras === "object") {
      state.extendedDescs = savedExtras.extendedDescs || {};
      state.lastIssuedMap = savedExtras.lastIssued || {};
    } else {
      const remoteExtras = await tryFetchJson("stock-extras.json");
      if (remoteExtras && typeof remoteExtras === "object") {
        state.extendedDescs = remoteExtras.extendedDescs || {};
        state.lastIssuedMap = remoteExtras.lastIssued || {};
      }
    }

    if (savedStock) {
      state.stockData = savedStock;
    } else {
      const remoteStock = await tryFetchJson("stock-data.json");
      if (remoteStock && Array.isArray(remoteStock.items)) {
        state.stockData = remoteStock;
      }
    }

    applyOverridesToStockData();

    if (savedImages && savedImages.images) {
      state.imageIndex = savedImages;
    } else {
      const remoteImgs = await tryFetchJson("part-images.json");
      if (remoteImgs && remoteImgs.images) {
        state.imageIndex = remoteImgs;
      }
    }

    if (savedPdfs && savedPdfs.pdfs) {
      state.pdfIndex = savedPdfs;
    } else {
      const remotePdfs = await tryFetchJson("part-pdfs.json");
      if (remotePdfs && remotePdfs.pdfs) {
        state.pdfIndex = remotePdfs;
      }
    }

    if (Array.isArray(savedPending)) state.pendingCodes = new Set(savedPending);
    if (Array.isArray(savedPendingPdfs)) state.pendingPdfCodes = new Set(savedPendingPdfs);
    if (Array.isArray(savedPendingOv)) state.pendingOverrideCodes = new Set(savedPendingOv);
    if (Array.isArray(savedPendingExt)) state.pendingExtCodes = new Set(savedPendingExt);
    if (typeof savedPendingDates === "number") state.pendingLastIssuedCount = savedPendingDates;
  }

  async function persistExtras() {
    await idbPut("meta", "stockExtras", {
      extendedDescs: state.extendedDescs,
      lastIssued: state.lastIssuedMap
    });
  }

  async function saveStockData(newStockData) {
    const prevItems = state.stockData ? state.stockData.items : [];
    state.diffMap = StockHub.Excel.diffStockItems(newStockData.items, prevItems);

    // Preserve any lastIssued dates found directly inside the imported Excel
    for (const it of newStockData.items) {
      if (it.lastIssued) state.lastIssuedMap[it.code] = it.lastIssued;
    }

    state.stockData = newStockData;
    applyOverridesToStockData();
    await persistExtras();
    await idbPut("meta", "stockData", state.stockData);
  }

  async function setPackOverride(code, divisor) {
    const key = String(code || "").trim().toUpperCase();
    if (!key) return null;
    const d = Math.round(Number(divisor) || 0);
    if (d > 1) {
      state.packOverrides[key] = d;
    } else {
      delete state.packOverrides[key];
    }
    applyOverridesToStockData();
    state.pendingOverrideCodes.add(key);

    await idbPut("meta", "packOverrides", state.packOverrides);
    if (state.stockData) await idbPut("meta", "stockData", state.stockData);
    await idbPut("meta", "pendingOverrideCodes", Array.from(state.pendingOverrideCodes));

    return state.stockData?.items.find(i => i.code === key) || null;
  }

  async function setExtendedDesc(code, text) {
    const key = String(code || "").trim().toUpperCase();
    if (!key) return null;
    const clean = String(text ?? "").trim();
    if (clean) {
      state.extendedDescs[key] = clean;
    } else {
      delete state.extendedDescs[key];
    }
    applyOverridesToStockData();
    state.pendingExtCodes.add(key);

    await persistExtras();
    if (state.stockData) await idbPut("meta", "stockData", state.stockData);
    await idbPut("meta", "pendingExtCodes", Array.from(state.pendingExtCodes));

    return state.stockData?.items.find(i => i.code === key) || null;
  }

  async function mergeLastIssuedMap(newMap) {
    let matched = 0;
    const itemSet = new Set((state.stockData?.items || []).map(i => i.code));
    for (const [code, iso] of Object.entries(newMap || {})) {
      if (!iso) continue;
      state.lastIssuedMap[code] = iso;
      if (itemSet.has(code)) matched++;
    }
    applyOverridesToStockData();
    state.pendingLastIssuedCount = matched;

    await persistExtras();
    if (state.stockData) await idbPut("meta", "stockData", state.stockData);
    await idbPut("meta", "pendingLastIssuedCount", state.pendingLastIssuedCount);
    return { totalInFile: Object.keys(newMap || {}).length, matched };
  }

  async function saveSettings(newSettings) {
    state.settings = Object.assign({}, state.settings, newSettings);
    if (state.imageIndex) {
      state.imageIndex.imageBaseUrl = state.settings.imageBaseUrl || "";
      await idbPut("meta", "imageIndex", state.imageIndex);
    }
    if (state.pdfIndex) {
      state.pdfIndex.pdfBaseUrl = derivePdfBaseUrl();
      await idbPut("meta", "pdfIndex", state.pdfIndex);
    }
    await idbPut("meta", "settings", state.settings);
  }

  async function setPartImage(code, blob, dims) {
    const key = String(code).trim().toUpperCase();
    const existing = state.imageIndex.images[key];
    const nextVersion = existing ? (existing.v || 1) + 1 : 1;
    const ext = blob.type === "image/jpeg" ? "jpg" : "webp";
    const file = `${sanitizeFilename(key)}.${ext}`;

    await idbPut("images", key, blob);
    if (objectUrlCache.has(key)) URL.revokeObjectURL(objectUrlCache.get(key));
    objectUrlCache.set(key, URL.createObjectURL(blob));

    state.imageIndex.updatedAt = new Date().toISOString();
    state.imageIndex.imageBaseUrl = state.settings.imageBaseUrl || state.imageIndex.imageBaseUrl || "";
    state.imageIndex.images[key] = {
      file,
      v: nextVersion,
      width: dims.width,
      height: dims.height,
      bytes: blob.size
    };
    state.pendingCodes.add(key);

    await idbPut("meta", "imageIndex", state.imageIndex);
    await idbPut("meta", "pendingCodes", Array.from(state.pendingCodes));
  }

  async function removePartImage(code) {
    const key = String(code).trim().toUpperCase();
    await idbDelete("images", key);
    if (objectUrlCache.has(key)) {
      URL.revokeObjectURL(objectUrlCache.get(key));
      objectUrlCache.delete(key);
    }
    delete state.imageIndex.images[key];
    state.pendingCodes.delete(key);
    state.imageIndex.updatedAt = new Date().toISOString();
    await idbPut("meta", "imageIndex", state.imageIndex);
    await idbPut("meta", "pendingCodes", Array.from(state.pendingCodes));
  }

  async function getImageUrl(code) {
    const key = String(code).trim().toUpperCase();
    if (objectUrlCache.has(key)) return objectUrlCache.get(key);

    const blob = await idbGet("images", key);
    if (blob) {
      const url = URL.createObjectURL(blob);
      objectUrlCache.set(key, url);
      return url;
    }

    const meta = state.imageIndex.images[key];
    if (!meta) return null;
    const base = state.settings.imageBaseUrl || state.imageIndex.imageBaseUrl || "images/";
    const prefix = base.endsWith("/") ? base : base + "/";
    return `${prefix}${meta.file}?v=${meta.v || 1}`;
  }

  async function setPartPdf(code, fileOrBlob, origName) {
    const key = String(code).trim().toUpperCase();
    const existing = state.pdfIndex.pdfs[key];
    const nextVersion = existing ? (existing.v || 1) + 1 : 1;
    const file = `${sanitizeFilename(key)}.pdf`;

    await idbPut("pdfs", key, fileOrBlob);
    if (pdfUrlCache.has(key)) URL.revokeObjectURL(pdfUrlCache.get(key));
    pdfUrlCache.set(key, URL.createObjectURL(fileOrBlob));

    state.pdfIndex.updatedAt = new Date().toISOString();
    state.pdfIndex.pdfBaseUrl = derivePdfBaseUrl();
    state.pdfIndex.pdfs[key] = {
      file,
      origName: origName || file,
      v: nextVersion,
      bytes: fileOrBlob.size
    };
    state.pendingPdfCodes.add(key);

    await idbPut("meta", "pdfIndex", state.pdfIndex);
    await idbPut("meta", "pendingPdfCodes", Array.from(state.pendingPdfCodes));
  }

  async function removePartPdf(code) {
    const key = String(code).trim().toUpperCase();
    await idbDelete("pdfs", key);
    if (pdfUrlCache.has(key)) {
      URL.revokeObjectURL(pdfUrlCache.get(key));
      pdfUrlCache.delete(key);
    }
    delete state.pdfIndex.pdfs[key];
    state.pendingPdfCodes.delete(key);
    state.pdfIndex.updatedAt = new Date().toISOString();
    await idbPut("meta", "pdfIndex", state.pdfIndex);
    await idbPut("meta", "pendingPdfCodes", Array.from(state.pendingPdfCodes));
  }

  async function getPdfUrl(code) {
    const key = String(code).trim().toUpperCase();
    if (pdfUrlCache.has(key)) return pdfUrlCache.get(key);

    const blob = await idbGet("pdfs", key);
    if (blob) {
      const url = URL.createObjectURL(blob);
      pdfUrlCache.set(key, url);
      return url;
    }

    const meta = state.pdfIndex.pdfs[key];
    if (!meta) return null;
    const base = derivePdfBaseUrl();
    const prefix = base.endsWith("/") ? base : base + "/";
    return `${prefix}${meta.file}?v=${meta.v || 1}`;
  }

  function getImageDims(blob) {
    return new Promise((resolve, reject) => {
      const url = URL.createObjectURL(blob);
      const img = new Image();
      img.onload = () => {
        URL.revokeObjectURL(url);
        resolve({ width: img.naturalWidth || img.width, height: img.naturalHeight || img.height });
      };
      img.onerror = () => {
        URL.revokeObjectURL(url);
        reject(new Error("Could not decode image file."));
      };
      img.src = url;
    });
  }

  function resizeToWebp(fileOrBlob, maxDim = 480, quality = 0.85) {
    return new Promise((resolve, reject) => {
      const url = URL.createObjectURL(fileOrBlob);
      const img = new Image();
      img.onload = () => {
        URL.revokeObjectURL(url);
        let w = img.naturalWidth || img.width;
        let h = img.naturalHeight || img.height;
        if (w > maxDim || h > maxDim) {
          const ratio = Math.min(maxDim / w, maxDim / h);
          w = Math.max(1, Math.round(w * ratio));
          h = Math.max(1, Math.round(h * ratio));
        }
        const canvas = document.createElement("canvas");
        canvas.width = w;
        canvas.height = h;
        const ctx = canvas.getContext("2d");
        ctx.clearRect(0, 0, w, h);
        ctx.drawImage(img, 0, 0, w, h);

        canvas.toBlob(
          (blob) => {
            if (blob) {
              resolve({ blob, width: w, height: h });
            } else {
              canvas.toBlob(
                (jpgBlob) => {
                  if (!jpgBlob) reject(new Error("Canvas image encoding failed."));
                  else resolve({ blob: jpgBlob, width: w, height: h });
                },
                "image/jpeg",
                quality
              );
            }
          },
          "image/webp",
          quality
        );
      };
      img.onerror = () => {
        URL.revokeObjectURL(url);
        reject(new Error("Could not decode image file."));
      };
      img.src = url;
    });
  }

  async function importLocalImageFiles(legacyMap, fileList, skipExisting, onLog) {
    const log = (msg) => { if (onLog) onLog(msg); };
    const entries = Object.entries(legacyMap || {});
    const files = Array.from(fileList || []);

    const byRelPath = [];
    const byName = new Map();
    for (const f of files) {
      const rel = String(f.webkitRelativePath || f.name || "").replace(/\\/g, "/").toLowerCase();
      byRelPath.push({ rel, file: f });
      const base = String(f.name || "").toLowerCase();
      if (base && !byName.has(base)) byName.set(base, f);
    }

    let imported = 0;
    let skipped = 0;
    let missing = 0;

    log(`Scanning ${entries.length} mapping(s) against ${files.length} local file(s)...`);

    for (let i = 0; i < entries.length; i++) {
      const [rawCode, rawPath] = entries[i];
      const code = String(rawCode || "").trim().toUpperCase();
      const relTarget = String(rawPath || "").trim().replace(/^\/+/, "").replace(/\\/g, "/").toLowerCase();
      if (!code || !relTarget) continue;

      if (skipExisting && state.imageIndex.images[code]) {
        skipped++;
        log(`[${i + 1}/${entries.length}] — Skipped ${code} (already has image)`);
        continue;
      }

      const baseTarget = relTarget.split("/").pop();
      let matchFile = null;
      const relHit = byRelPath.find(item => item.rel === relTarget || item.rel.endsWith("/" + relTarget));
      if (relHit) matchFile = relHit.file;
      else if (baseTarget && byName.has(baseTarget)) matchFile = byName.get(baseTarget);

      if (!matchFile) {
        missing++;
        log(`[${i + 1}/${entries.length}] ✗ Missing ${code} (${rawPath})`);
        continue;
      }

      try {
        let finalBlob = matchFile;
        let dims;
        if (matchFile.type === "image/webp") {
          dims = await getImageDims(matchFile);
          if (dims.width > 600 || dims.height > 600) {
            const resized = await resizeToWebp(matchFile, 480, 0.85);
            finalBlob = resized.blob;
            dims = { width: resized.width, height: resized.height };
          }
        } else {
          const converted = await resizeToWebp(matchFile, 480, 0.85);
          finalBlob = converted.blob;
          dims = { width: converted.width, height: converted.height };
        }

        await setPartImage(code, finalBlob, dims);
        imported++;
        log(`[${i + 1}/${entries.length}] ✓ Imported ${code} (${(finalBlob.size / 1024).toFixed(1)} KB)`);
      } catch (err) {
        missing++;
        log(`[${i + 1}/${entries.length}] ✗ Error ${code}: ${err.message}`);
      }
    }

    log(`Done! Imported: ${imported} | Skipped existing: ${skipped} | Missing/Error: ${missing}`);
    return { imported, skipped, missing };
  }

  async function exportZipBundle() {
    if (typeof JSZip === "undefined") {
      throw new Error("JSZip library did not load.");
    }
    const zip = new JSZip();
    if (state.stockData) {
      zip.file("stock-data.json", JSON.stringify(state.stockData, null, 2));
    }
    zip.file("part-images.json", JSON.stringify(state.imageIndex, null, 2));
    zip.file("part-pdfs.json", JSON.stringify(state.pdfIndex, null, 2));
    zip.file("pack-overrides.json", JSON.stringify(state.packOverrides, null, 2));
    zip.file("stock-extras.json", JSON.stringify({
      extendedDescs: state.extendedDescs,
      lastIssued: state.lastIssuedMap
    }, null, 2));

    const imgFolder = zip.folder("images");
    for (const [code, meta] of Object.entries(state.imageIndex.images || {})) {
      const blob = await idbGet("images", code);
      if (blob) imgFolder.file(meta.file, blob);
    }

    const pdfFolder = zip.folder("pdfs");
    for (const [code, meta] of Object.entries(state.pdfIndex.pdfs || {})) {
      const blob = await idbGet("pdfs", code);
      if (blob) pdfFolder.file(meta.file, blob);
    }

    const zipBlob = await zip.generateAsync({ type: "blob" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(zipBlob);
    a.download = "sws-stock-hub-bundle.zip";
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 2000);
  }

  async function respError(resp) {
    try { return await resp.text(); } catch { return ""; }
  }

  async function publishLive(onLog) {
    const log = (msg) => { if (onLog) onLog(msg); };
    const workerUrl = (state.settings.workerUrl || "").replace(/\/+$/, "");
    const token = state.settings.adminToken || "";

    if (!workerUrl) throw new Error("Set your Cloudflare Worker URL first.");
    if (!token) throw new Error("Enter your Admin Passkey first.");

    state.pdfIndex.pdfBaseUrl = derivePdfBaseUrl();
    applyOverridesToStockData();

    const pendingImgs = Array.from(state.pendingCodes);
    log(`Uploading ${pendingImgs.length} pending image(s)...`);

    try {
      for (let i = 0; i < pendingImgs.length; i++) {
        const code = pendingImgs[i];
        const meta = state.imageIndex.images[code];
        const blob = await idbGet("images", code);
        if (!meta || !blob) {
          state.pendingCodes.delete(code);
          continue;
        }

        const resp = await fetch(`${workerUrl}/api/image/${encodeURIComponent(meta.file)}`, {
          method: "PUT",
          headers: {
            "Authorization": `Bearer ${token}`,
            "Content-Type": blob.type || "image/webp"
          },
          body: blob
        });
        if (!resp.ok) {
          throw new Error(`Image upload failed for ${code}: ${resp.status} ${await respError(resp)}`);
        }
        state.pendingCodes.delete(code);
        if ((i + 1) % 10 === 0) {
          await idbPut("meta", "pendingCodes", Array.from(state.pendingCodes));
        }
        log(`  [${i + 1}/${pendingImgs.length}] ✓ Uploaded ${meta.file}`);
      }
    } finally {
      await idbPut("meta", "pendingCodes", Array.from(state.pendingCodes));
    }

    const pendingPdfs = Array.from(state.pendingPdfCodes);
    if (pendingPdfs.length > 0) {
      log(`Uploading ${pendingPdfs.length} pending PDF drawing(s)...`);
      try {
        for (let i = 0; i < pendingPdfs.length; i++) {
          const code = pendingPdfs[i];
          const meta = state.pdfIndex.pdfs[code];
          const blob = await idbGet("pdfs", code);
          if (!meta || !blob) {
            state.pendingPdfCodes.delete(code);
            continue;
          }

          const resp = await fetch(`${workerUrl}/api/pdf/${encodeURIComponent(meta.file)}`, {
            method: "PUT",
            headers: {
              "Authorization": `Bearer ${token}`,
              "Content-Type": "application/pdf"
            },
            body: blob
          });
          if (!resp.ok) {
            throw new Error(`PDF upload failed for ${code}: ${resp.status} ${await respError(resp)}`);
          }
          state.pendingPdfCodes.delete(code);
          await idbDelete("pdfs", code);
          if (pdfUrlCache.has(code)) {
            URL.revokeObjectURL(pdfUrlCache.get(code));
            pdfUrlCache.delete(code);
          }
          await idbPut("meta", "pendingPdfCodes", Array.from(state.pendingPdfCodes));
          log(`  [${i + 1}/${pendingPdfs.length}] ✓ Uploaded ${meta.file}`);
        }
      } finally {
        await idbPut("meta", "pendingPdfCodes", Array.from(state.pendingPdfCodes));
      }
    }

    log("Publishing stock-data.json, part-images.json, part-pdfs.json, pack-overrides.json & stock-extras.json...");
    const pubResp = await fetch(`${workerUrl}/api/publish`, {
      method: "POST",
      headers: {
        "Authorization": `Bearer ${token}`,
        "Content-Type": "application/json"
      },
      body: JSON.stringify({
        stockData: state.stockData,
        partImages: state.imageIndex,
        partPdfs: state.pdfIndex,
        packOverrides: state.packOverrides,
        stockExtras: {
          extendedDescs: state.extendedDescs,
          lastIssued: state.lastIssuedMap
        }
      })
    });
    if (!pubResp.ok) {
      throw new Error(`Publish failed: ${pubResp.status} ${await respError(pubResp)}`);
    }

    state.pendingCodes.clear();
    state.pendingPdfCodes.clear();
    state.pendingOverrideCodes.clear();
    state.pendingExtCodes.clear();
    state.pendingLastIssuedCount = 0;
    await idbPut("meta", "pendingCodes", []);
    await idbPut("meta", "pendingPdfCodes", []);
    await idbPut("meta", "pendingOverrideCodes", []);
    await idbPut("meta", "pendingExtCodes", []);
    await idbPut("meta", "pendingLastIssuedCount", 0);
    log("✓ Live publish complete!");
  }

  async function importImagesJson(jsonObj) {
    if (!jsonObj || typeof jsonObj.images !== "object") {
      throw new Error("Invalid part-images.json format.");
    }
    state.imageIndex = Object.assign(
      { schemaVersion: 1, updatedAt: new Date().toISOString(), imageBaseUrl: "", images: {} },
      jsonObj
    );
    await idbPut("meta", "imageIndex", state.imageIndex);
  }

  async function importPdfsJson(jsonObj) {
    if (!jsonObj || typeof jsonObj.pdfs !== "object") {
      throw new Error("Invalid part-pdfs.json format.");
    }
    state.pdfIndex = Object.assign(
      { schemaVersion: 1, updatedAt: new Date().toISOString(), pdfBaseUrl: "", pdfs: {} },
      jsonObj
    );
    await idbPut("meta", "pdfIndex", state.pdfIndex);
  }

  async function clearAllLocal() {
    await idbClear("meta");
    await idbClear("images");
    await idbClear("pdfs");
    for (const url of objectUrlCache.values()) URL.revokeObjectURL(url);
    for (const url of pdfUrlCache.values()) URL.revokeObjectURL(url);
    objectUrlCache.clear();
    pdfUrlCache.clear();
    state.stockData = null;
    state.imageIndex = { schemaVersion: 1, updatedAt: null, imageBaseUrl: "", images: {} };
    state.pdfIndex = { schemaVersion: 1, updatedAt: null, pdfBaseUrl: "", pdfs: {} };
    state.packOverrides = {};
    state.extendedDescs = {};
    state.lastIssuedMap = {};
    state.pendingCodes.clear();
    state.pendingPdfCodes.clear();
    state.pendingOverrideCodes.clear();
    state.pendingExtCodes.clear();
    state.pendingLastIssuedCount = 0;
    state.diffMap.clear();
  }

  StockHub.Store = {
    init,
    getState: () => state,
    saveStockData,
    setPackOverride,
    setExtendedDesc,
    mergeLastIssuedMap,
    saveSettings,
    setPartImage,
    removePartImage,
    getImageUrl,
    setPartPdf,
    removePartPdf,
    getPdfUrl,
    resizeToWebp,
    importLocalImageFiles,
    exportZipBundle,
    publishLive,
    importImagesJson,
    importPdfsJson,
    clearAllLocal
  };
})(window);
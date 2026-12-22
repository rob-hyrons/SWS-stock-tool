(function (global) {
  "use strict";

  const StockHub = (global.StockHub = global.StockHub || {});
  const DB_NAME = "securodoor_stock_hub_v1";
  const DB_VERSION = 1;

  let db = null;
  const objectUrlCache = new Map();

  const state = {
    stockData: null,
    imageIndex: { schemaVersion: 1, updatedAt: null, imageBaseUrl: "", images: {} },
    pendingCodes: new Set(),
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

  async function tryFetchJson(url) {
    try {
      const resp = await fetch(url, { cache: "no-store" });
      if (!resp.ok) return null;
      return await resp.json();
    } catch {
      return null;
    }
  }

  async function init() {
    db = await openDb();
    const savedStock = await idbGet("meta", "stockData");
    const savedImages = await idbGet("meta", "imageIndex");
    const savedPending = await idbGet("meta", "pendingCodes");
    const savedSettings = await idbGet("meta", "settings");

    if (savedSettings) {
      state.settings = Object.assign(state.settings, savedSettings);
    }

    if (savedStock) {
      state.stockData = savedStock;
    } else {
      const remoteStock = await tryFetchJson("stock-data.json");
      if (remoteStock && Array.isArray(remoteStock.items)) {
        state.stockData = remoteStock;
      }
    }

    if (savedImages && savedImages.images) {
      state.imageIndex = savedImages;
    } else {
      const remoteImgs = await tryFetchJson("part-images.json");
      if (remoteImgs && remoteImgs.images) {
        state.imageIndex = remoteImgs;
      }
    }

    if (Array.isArray(savedPending)) {
      state.pendingCodes = new Set(savedPending);
    }
  }

  async function saveStockData(newStockData) {
    const prevItems = state.stockData ? state.stockData.items : [];
    state.diffMap = StockHub.Excel.diffStockItems(newStockData.items, prevItems);
    state.stockData = newStockData;
    await idbPut("meta", "stockData", newStockData);
  }

  async function saveSettings(newSettings) {
    state.settings = Object.assign({}, state.settings, newSettings);
    if (state.imageIndex) {
      state.imageIndex.imageBaseUrl = state.settings.imageBaseUrl || "";
      await idbPut("meta", "imageIndex", state.imageIndex);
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
    if (objectUrlCache.has(key)) {
      URL.revokeObjectURL(objectUrlCache.get(key));
    }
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

  async function getImageBlob(code) {
    return await idbGet("images", String(code).trim().toUpperCase());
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

  async function importLegacyImageMap(legacyMap, baseUrl, onLog) {
    const log = (msg) => { if (onLog) onLog(msg); };
    const cleanBase = baseUrl.endsWith("/") ? baseUrl : baseUrl + "/";
    const entries = Object.entries(legacyMap || {});
    let imported = 0;
    const failed = [];

    log(`Migrating ${entries.length} image(s) from ${cleanBase}...`);

    for (let i = 0; i < entries.length; i++) {
      const [rawCode, relPath] = entries[i];
      const code = String(rawCode || "").trim().toUpperCase();
      const path = String(relPath || "").trim().replace(/^\/+/, "");
      if (!code || !path) continue;

      const fullUrl = new URL(path, cleanBase).href;
      try {
        const resp = await fetch(fullUrl);
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        const rawBlob = await resp.blob();

        let finalBlob = rawBlob;
        let dims;
        if (rawBlob.type === "image/webp") {
          dims = await getImageDims(rawBlob);
          if (dims.width > 600 || dims.height > 600) {
            const resized = await resizeToWebp(rawBlob, 480, 0.85);
            finalBlob = resized.blob;
            dims = { width: resized.width, height: resized.height };
          }
        } else {
          const converted = await resizeToWebp(rawBlob, 480, 0.85);
          finalBlob = converted.blob;
          dims = { width: converted.width, height: converted.height };
        }

        await setPartImage(code, finalBlob, dims);
        imported++;
        log(`[${i + 1}/${entries.length}] ✓ Imported ${code} (${(finalBlob.size / 1024).toFixed(1)} KB)`);
      } catch (err) {
        failed.push({ code, path, error: err.message });
        log(`[${i + 1}/${entries.length}] ✗ Failed ${code}: ${err.message}`);
      }
    }

    log(`Done! Imported: ${imported}, Failed: ${failed.length}`);
    return { imported, failed };
  }

  function exportJsonFile(filename, dataObj) {
    const json = JSON.stringify(dataObj, null, 2);
    const blob = new Blob([json], { type: "application/json" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = filename;
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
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

    const imgFolder = zip.folder("images");
    const entries = Object.entries(state.imageIndex.images || {});
    for (const [code, meta] of entries) {
      const blob = await idbGet("images", code);
      if (blob) {
        imgFolder.file(meta.file, blob);
      }
    }

    const zipBlob = await zip.generateAsync({ type: "blob" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(zipBlob);
    a.download = "stock-hub-bundle.zip";
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 2000);
  }

  async function publishLive(onLog) {
    const log = (msg) => { if (onLog) onLog(msg); };
    const workerUrl = (state.settings.workerUrl || "").replace(/\/+$/, "");
    const token = state.settings.adminToken || "";

    if (!workerUrl) {
      throw new Error("Set your Cloudflare Worker URL first.");
    }
    if (!token) {
      throw new Error("Enter your Admin Passkey first.");
    }

    const pending = Array.from(state.pendingCodes);
    log(`Uploading ${pending.length} pending image(s)...`);

    try {
      for (let i = 0; i < pending.length; i++) {
        const code = pending[i];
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
          const errTxt = await resp.text();
          throw new Error(`Image upload failed for ${code}: ${resp.status} ${errTxt}`);
        }
        state.pendingCodes.delete(code);
        if ((i + 1) % 10 === 0) {
          await idbPut("meta", "pendingCodes", Array.from(state.pendingCodes));
        }
        log(`  [${i + 1}/${pending.length}] ✓ Uploaded ${meta.file}`);
      }
    } finally {
      await idbPut("meta", "pendingCodes", Array.from(state.pendingCodes));
    }

    log("Publishing stock-data.json & part-images.json...");
    const pubResp = await fetch(`${workerUrl}/api/publish`, {
      method: "POST",
      headers: {
        "Authorization": `Bearer ${token}`,
        "Content-Type": "application/json"
      },
      body: JSON.stringify({
        stockData: state.stockData,
        partImages: state.imageIndex
      })
    });
    if (!pubResp.ok) {
      const errTxt = await pubResp.text();
      throw new Error(`Publish failed: ${pubResp.status} ${errTxt}`);
    }

    state.pendingCodes.clear();
    await idbPut("meta", "pendingCodes", []);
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

  async function clearAllLocal() {
    await idbClear("meta");
    await idbClear("images");
    for (const url of objectUrlCache.values()) {
      URL.revokeObjectURL(url);
    }
    objectUrlCache.clear();
    state.stockData = null;
    state.imageIndex = { schemaVersion: 1, updatedAt: null, imageBaseUrl: "", images: {} };
    state.pendingCodes.clear();
    state.diffMap.clear();
  }

  StockHub.Store = {
    init,
    getState: () => state,
    saveStockData,
    saveSettings,
    setPartImage,
    removePartImage,
    getImageUrl,
    getImageBlob,
    resizeToWebp,
    importLegacyImageMap,
    exportJsonFile,
    exportZipBundle,
    publishLive,
    importImagesJson,
    clearAllLocal
  };
})(window);
